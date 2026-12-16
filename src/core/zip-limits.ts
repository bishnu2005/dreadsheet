/**
 * Zip-bomb limits (Phase 0 P0-2): how far an `.xlsx` package may expand
 * before DreadSheet refuses it, checked twice.
 *
 * 1. Declared sizes, before anything is inflated: `readCentralDirectory`
 *    reads every entry's compressed and uncompressed size from the zip's
 *    central directory (ZIP64 included), and `declaredProblem` refuses a
 *    package whose parts add up to more than MAX_EXPANDED_BYTES, a part over
 *    MAX_PART_BYTES, a part compressed beyond MAX_COMPRESSION_RATIO, or more
 *    than MAX_ZIP_ENTRIES entries. This is instant and allocates nothing.
 * 2. Actual sizes, while inflating: a zip can lie about its sizes, so every
 *    part is inflated as a stream with a running byte counter
 *    (`inflatedProblem`, `readPartBytes`) that stops the moment a part or the
 *    package passes a limit. Nothing is held while counting, so a bomb is
 *    refused after at most one inflated chunk past the limit.
 *
 * The real workbooks in this repository expand to at most 12.8 MB (the
 * 350,087-cell stress workbook: largest part 2.5 MB, at most 14:1), far below
 * every limit. Pure: bytes in, verdicts out; no I/O and no DOM.
 */
import JSZip from "jszip";

/** Most bytes all parts of one package may expand to. */
export const MAX_EXPANDED_BYTES = 256 * 1024 * 1024;
/** Most bytes one part may expand to (a JavaScript string of it stays well inside engine limits). */
export const MAX_PART_BYTES = 128 * 1024 * 1024;
/** Most a part may be compressed, uncompressed bytes per compressed byte; real XML parts stay under 20. */
export const MAX_COMPRESSION_RATIO = 250;
/** The ratio limit applies to parts that expand past this size, so tiny, very regular parts never trip it. */
export const RATIO_CHECK_MIN_BYTES = 16 * 1024 * 1024;
/** Most entries one package may hold. */
export const MAX_ZIP_ENTRIES = 20_000;

export interface ZipEntry {
  /** Name as stored in the central directory. */
  readonly name: string;
  readonly compressedBytes: number;
  /** What the central directory says the entry expands to. */
  readonly expandedBytes: number;
}

export interface CentralDirectory {
  readonly entries: readonly ZipEntry[];
  /** Sum of every entry's declared uncompressed size. */
  readonly expandedBytes: number;
}

export type ExpansionProblem =
  | { readonly kind: "total"; readonly expandedBytes: number; readonly atLeast: boolean }
  | { readonly kind: "part"; readonly part: string; readonly expandedBytes: number; readonly atLeast: boolean }
  | { readonly kind: "ratio"; readonly part: string; readonly expandedBytes: number; readonly compressedBytes: number; readonly atLeast: boolean }
  | { readonly kind: "entries"; readonly entries: number };

/** Thrown by `readPartBytes` when a part passes a limit while it is inflated. */
export class ExpansionLimitError extends Error {
  constructor(readonly problem: ExpansionProblem) {
    super(`The package expands past DreadSheet's limits (${problem.kind}).`);
    this.name = "ExpansionLimitError";
  }
}

const EOCD_SIGNATURE = 0x06054b50;
const ZIP64_LOCATOR_SIGNATURE = 0x07064b50;
const ZIP64_EOCD_SIGNATURE = 0x06064b50;
const CENTRAL_HEADER_SIGNATURE = 0x02014b50;
const EOCD_SIZE = 22;
const MAX_COMMENT = 0xffff;

function view(bytes: Uint8Array): DataView {
  return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
}

function u64(data: DataView, at: number): number {
  return Number(data.getBigUint64(at, true));
}

/** Offset of the End of Central Directory record, searching back over a comment of up to 64 KB. */
function findEocd(data: DataView): number | undefined {
  const last = data.byteLength - EOCD_SIZE;
  for (let at = last; at >= 0 && at >= last - MAX_COMMENT; at--) {
    if (data.getUint32(at, true) === EOCD_SIGNATURE) return at;
  }
  return undefined;
}

/**
 * Every entry of the zip's central directory with its declared sizes, or
 * `undefined` when the bytes have no readable central directory (jszip then
 * decides whether the zip opens at all). Reads at most `MAX_ZIP_ENTRIES + 1`
 * entries, so a directory with millions of entries costs nothing to refuse.
 */
export function readCentralDirectory(bytes: Uint8Array): CentralDirectory | undefined {
  if (bytes.byteLength < EOCD_SIZE) return undefined;
  const data = view(bytes);
  const eocd = findEocd(data);
  if (eocd === undefined) return undefined;
  let total = data.getUint16(eocd + 10, true);
  let size = data.getUint32(eocd + 12, true);
  let offset = data.getUint32(eocd + 16, true);
  if (total === 0xffff || size === 0xffffffff || offset === 0xffffffff) {
    const locator = eocd - 20;
    if (locator < 0 || data.getUint32(locator, true) !== ZIP64_LOCATOR_SIGNATURE) return undefined;
    const record = u64(data, locator + 8);
    if (record + 56 > data.byteLength || data.getUint32(record, true) !== ZIP64_EOCD_SIGNATURE) return undefined;
    total = u64(data, record + 32);
    size = u64(data, record + 40);
    offset = u64(data, record + 48);
  }
  // A zip with bytes in front of it (a self-extractor) records offsets without them: the directory ends at the EOCD.
  let start = offset;
  if (start + 4 > data.byteLength || data.getUint32(start, true) !== CENTRAL_HEADER_SIGNATURE) start = eocd - size;
  if (start < 0 || (total > 0 && (start + 4 > data.byteLength || data.getUint32(start, true) !== CENTRAL_HEADER_SIGNATURE))) return undefined;

  const entries: ZipEntry[] = [];
  let expandedBytes = 0;
  const decoder = new TextDecoder("utf-8");
  let at = start;
  for (let i = 0; i < total && i <= MAX_ZIP_ENTRIES; i++) {
    if (at + 46 > data.byteLength || data.getUint32(at, true) !== CENTRAL_HEADER_SIGNATURE) return undefined;
    let compressedBytes = data.getUint32(at + 20, true);
    let expanded = data.getUint32(at + 24, true);
    const nameLength = data.getUint16(at + 28, true);
    const extraLength = data.getUint16(at + 30, true);
    const commentLength = data.getUint16(at + 32, true);
    const nameStart = at + 46;
    const extraStart = nameStart + nameLength;
    const next = extraStart + extraLength + commentLength;
    if (next > data.byteLength) return undefined;
    const name = decoder.decode(bytes.subarray(nameStart, extraStart));
    if (expanded === 0xffffffff || compressedBytes === 0xffffffff) {
      // ZIP64 extended information: the 8-byte sizes that are 0xFFFFFFFF above, uncompressed first.
      for (let field = extraStart; field + 4 <= extraStart + extraLength; ) {
        const id = data.getUint16(field, true);
        const length = data.getUint16(field + 2, true);
        if (id === 0x0001) {
          let value = field + 4;
          if (expanded === 0xffffffff && value + 8 <= field + 4 + length) {
            expanded = u64(data, value);
            value += 8;
          }
          if (compressedBytes === 0xffffffff && value + 8 <= field + 4 + length) compressedBytes = u64(data, value);
          break;
        }
        field += 4 + length;
      }
    }
    if (!name.endsWith("/")) {
      entries.push({ name, compressedBytes, expandedBytes: expanded });
      expandedBytes += expanded;
    }
    at = next;
  }
  return { entries, expandedBytes };
}

function ratioProblem(part: string, expandedBytes: number, compressedBytes: number, atLeast: boolean): ExpansionProblem | undefined {
  if (expandedBytes <= RATIO_CHECK_MIN_BYTES) return undefined;
  if (expandedBytes <= MAX_COMPRESSION_RATIO * Math.max(1, compressedBytes)) return undefined;
  return { kind: "ratio", part, expandedBytes, compressedBytes, atLeast };
}

/** The first limit the central directory's declared sizes break, or `undefined`. */
export function declaredProblem(directory: CentralDirectory): ExpansionProblem | undefined {
  if (directory.entries.length > MAX_ZIP_ENTRIES) return { kind: "entries", entries: directory.entries.length };
  for (const entry of directory.entries) {
    if (entry.expandedBytes > MAX_PART_BYTES) return { kind: "part", part: entry.name, expandedBytes: entry.expandedBytes, atLeast: false };
    const ratio = ratioProblem(entry.name, entry.expandedBytes, entry.compressedBytes, false);
    if (ratio !== undefined) return ratio;
  }
  if (directory.expandedBytes > MAX_EXPANDED_BYTES) return { kind: "total", expandedBytes: directory.expandedBytes, atLeast: false };
  return undefined;
}

/** jszip's stream of an entry's inflated bytes; public in jszip 3.10 but missing from its typings. */
type StreamingObject = JSZip.JSZipObject & {
  internalStream(type: "uint8array"): JSZip.JSZipStreamHelper<Uint8Array>;
};

/**
 * Streams the inflated bytes of `file` to `onChunk` until it returns
 * `false` (the stream is paused and nothing more is inflated) or the entry
 * ends. Rejects with what jszip reports for damaged data.
 */
function streamEntry(file: JSZip.JSZipObject, onChunk: (chunk: Uint8Array) => boolean): Promise<void> {
  return new Promise((resolve, reject) => {
    let settled = false;
    const helper = (file as StreamingObject).internalStream("uint8array");
    helper
      .on("data", (chunk: Uint8Array) => {
        if (settled) return;
        if (!onChunk(chunk)) {
          settled = true;
          helper.pause();
          resolve();
        }
      })
      .on("error", (error: Error) => {
        if (settled) return;
        settled = true;
        reject(error);
      })
      .on("end", () => {
        if (settled) return;
        settled = true;
        resolve();
      })
      .resume();
  });
}

/** The problem a part's running count shows, if any: over the part limit, or compressed beyond the ratio limit. */
function partProblem(name: string, inflated: number, compressed: number | undefined): ExpansionProblem | undefined {
  if (inflated > MAX_PART_BYTES) return { kind: "part", part: name, expandedBytes: inflated, atLeast: true };
  return compressed === undefined ? undefined : ratioProblem(name, inflated, compressed, true);
}

/**
 * Inflates every part of `zip` as a stream, counting bytes and keeping none,
 * and returns the first limit the actual sizes break, or `undefined` when the
 * whole package stays inside them. After this, a full read of any part
 * (ExcelJS's own included) is bounded by the limits. Rejects with what jszip
 * reports for a damaged entry.
 */
export async function inflatedProblem(zip: JSZip): Promise<ExpansionProblem | undefined> {
  let total = 0;
  for (const [name, file] of Object.entries(zip.files)) {
    if (file.dir) continue;
    let inflated = 0;
    let problem: ExpansionProblem | undefined;
    await streamEntry(file, (chunk) => {
      inflated += chunk.byteLength;
      total += chunk.byteLength;
      problem = partProblem(name, inflated, compressedSizeOf(file));
      if (problem === undefined && total > MAX_EXPANDED_BYTES) problem = { kind: "total", expandedBytes: total, atLeast: true };
      return problem === undefined;
    });
    if (problem !== undefined) return problem;
  }
  return undefined;
}

/**
 * Both checks on the bytes of a zip: declared sizes first, then actual sizes
 * while inflating. `undefined` when the package stays inside every limit or
 * is not a zip jszip can open (the census then reports the damage).
 */
export async function expansionProblem(bytes: Uint8Array): Promise<ExpansionProblem | undefined> {
  const directory = readCentralDirectory(bytes);
  if (directory !== undefined) {
    const declared = declaredProblem(directory);
    if (declared !== undefined) return declared;
  }
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(bytes);
  } catch {
    return undefined;
  }
  try {
    return await inflatedProblem(zip);
  } catch {
    // Damaged deflate data: not a size problem. The census and ExcelJS report it.
    return undefined;
  }
}

/**
 * The inflated bytes of one part, read with the running counter: throws
 * `ExpansionLimitError` as soon as the part passes MAX_PART_BYTES or the
 * ratio limit, before holding more than one chunk past it.
 */
export async function readPartBytes(file: JSZip.JSZipObject, compressedBytes?: number): Promise<Uint8Array> {
  const chunks: Uint8Array[] = [];
  let inflated = 0;
  let problem: ExpansionProblem | undefined;
  await streamEntry(file, (chunk) => {
    inflated += chunk.byteLength;
    problem = partProblem(file.name, inflated, compressedBytes);
    if (problem !== undefined) return false;
    chunks.push(chunk);
    return true;
  });
  if (problem !== undefined) throw new ExpansionLimitError(problem);
  if (chunks.length === 1) return chunks[0];
  const out = new Uint8Array(inflated);
  let at = 0;
  for (const chunk of chunks) {
    out.set(chunk, at);
    at += chunk.byteLength;
  }
  return out;
}

/** `readPartBytes` decoded as UTF-8 (a leading byte-order mark is dropped). */
export async function readPartText(file: JSZip.JSZipObject, compressedBytes?: number): Promise<string> {
  return new TextDecoder("utf-8").decode(await readPartBytes(file, compressedBytes));
}

/** The compressed size jszip read for `file`, for `readPartBytes`; `undefined` when jszip did not record one. */
export function compressedSizeOf(file: JSZip.JSZipObject): number | undefined {
  const compressed = (file as JSZip.JSZipObject & { _data?: { compressedSize?: unknown } })._data?.compressedSize;
  return typeof compressed === "number" ? compressed : undefined;
}
