/**
 * Zip bombs built in memory for the P0-2 tests; no bomb is ever committed.
 *
 * A bomb is an otherwise ordinary `.xlsx` package whose worksheet part is
 * megabytes of spaces inside `<sheetData>`. The part's deflate stream is one
 * 1 MB block of spaces, compressed once with a sync flush (so it ends on a
 * byte boundary and is not final), repeated `megabytes` times, then a final
 * block with the closing tags. Each copy refers only to itself, so the
 * stream is valid and inflates to `megabytes` MB while the test holds about
 * 1 KB per MB: a 300 MB bomb is about 307 KB, a 2.6 GB bomb about 2.6 MB.
 *
 * Not a test file itself.
 */
import { constants, crc32, deflateRawSync } from "node:zlib";

const SPACES_PER_BLOCK = 1024 * 1024;
let spacesBlock: Buffer | undefined;

/** 1 MB of spaces, deflated with a sync flush: a non-final, byte-aligned run of blocks. */
function block(): Buffer {
  spacesBlock ??= deflateRawSync(Buffer.alloc(SPACES_PER_BLOCK, 0x20), { level: 9, finishFlush: constants.Z_SYNC_FLUSH });
  return spacesBlock;
}

interface Part {
  readonly name: string;
  readonly data: Buffer;
  readonly crc: number;
  readonly expandedBytes: number;
  /** What the central directory claims, when it lies. */
  readonly declaredBytes?: number;
}

function deflated(name: string, text: string): Part {
  const raw = Buffer.from(text, "utf8");
  return { name, data: deflateRawSync(raw), crc: crc32(raw), expandedBytes: raw.byteLength };
}

const SHEET_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>';
const SHEET_TAIL = '<row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>';

function packageParts(): Part[] {
  return [
    deflated(
      "[Content_Types].xml",
      '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
    ),
    deflated(
      "_rels/.rels",
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    ),
    deflated(
      "xl/workbook.xml",
      '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheets><sheet name="Bomb" sheetId="1" r:id="rId1"/></sheets></workbook>',
    ),
    deflated(
      "xl/_rels/workbook.xml.rels",
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
    ),
  ];
}

/** The worksheet part: `megabytes` MB of spaces between valid opening and closing tags. */
function bombSheet(megabytes: number): Part {
  const head = deflateRawSync(Buffer.from(SHEET_HEAD), { finishFlush: constants.Z_SYNC_FLUSH });
  const tail = deflateRawSync(Buffer.from(SHEET_TAIL));
  const copies = Array.from({ length: megabytes }, () => block());
  return {
    name: "xl/worksheets/sheet1.xml",
    data: Buffer.concat([head, ...copies, tail]),
    // jszip checks no CRC by default and nothing reads the bomb that far; computing it would mean inflating it.
    crc: 0,
    expandedBytes: SHEET_HEAD.length + megabytes * SPACES_PER_BLOCK + SHEET_TAIL.length,
  };
}

export interface BombOptions {
  /** How many MB of spaces the worksheet part inflates to. */
  readonly megabytes: number;
  /** Declare this uncompressed size for the bomb part instead of the true one (a lying zip). */
  readonly declareBytes?: number;
  /** Record the bomb part's sizes in a ZIP64 extra field, and the directory in a ZIP64 end record. */
  readonly zip64?: boolean;
}

/**
 * Writes a zip by hand: local headers, data, central directory, end record.
 * `zip64` stores the bomb's sizes in a ZIP64 extra field (0xFFFFFFFF in the
 * 32-bit fields) and adds a ZIP64 end record and locator.
 */
function writeZip(parts: readonly Part[], zip64: boolean): Uint8Array {
  const chunks: Buffer[] = [];
  const central: Buffer[] = [];
  let offset = 0;
  for (const part of parts) {
    const name = Buffer.from(part.name, "utf8");
    const declared = part.declaredBytes ?? part.expandedBytes;
    const wide = zip64 && part.name.endsWith("sheet1.xml");
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(wide ? 45 : 20, 4);
    local.writeUInt16LE(0x0800, 6); // UTF-8 names
    local.writeUInt16LE(8, 8); // deflate
    local.writeUInt32LE(part.crc >>> 0, 14);
    local.writeUInt32LE(part.data.byteLength, 18);
    local.writeUInt32LE(wide ? 0xffffffff : declared, 22);
    local.writeUInt16LE(name.byteLength, 26);
    chunks.push(local, name, part.data);

    const extra = Buffer.alloc(wide ? 20 : 0);
    if (wide) {
      extra.writeUInt16LE(0x0001, 0);
      extra.writeUInt16LE(16, 2);
      extra.writeBigUInt64LE(BigInt(declared), 4);
      extra.writeBigUInt64LE(BigInt(part.data.byteLength), 12);
    }
    const header = Buffer.alloc(46);
    header.writeUInt32LE(0x02014b50, 0);
    header.writeUInt16LE(wide ? 45 : 20, 4);
    header.writeUInt16LE(wide ? 45 : 20, 6);
    header.writeUInt16LE(0x0800, 8);
    header.writeUInt16LE(8, 10);
    header.writeUInt32LE(part.crc >>> 0, 16);
    header.writeUInt32LE(wide ? 0xffffffff : part.data.byteLength, 20);
    header.writeUInt32LE(wide ? 0xffffffff : declared, 24);
    header.writeUInt16LE(name.byteLength, 28);
    header.writeUInt16LE(extra.byteLength, 30);
    header.writeUInt32LE(offset, 42);
    central.push(header, name, extra);
    offset += local.byteLength + name.byteLength + part.data.byteLength;
  }
  const directory = Buffer.concat(central);
  const end: Buffer[] = [];
  if (zip64) {
    const record = Buffer.alloc(56);
    record.writeUInt32LE(0x06064b50, 0);
    record.writeBigUInt64LE(BigInt(44), 4);
    record.writeUInt16LE(45, 12);
    record.writeUInt16LE(45, 14);
    record.writeBigUInt64LE(BigInt(parts.length), 24);
    record.writeBigUInt64LE(BigInt(parts.length), 32);
    record.writeBigUInt64LE(BigInt(directory.byteLength), 40);
    record.writeBigUInt64LE(BigInt(offset), 48);
    const locator = Buffer.alloc(20);
    locator.writeUInt32LE(0x07064b50, 0);
    locator.writeBigUInt64LE(BigInt(offset + directory.byteLength), 8);
    locator.writeUInt32LE(1, 16);
    end.push(record, locator);
  }
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(zip64 ? 0xffff : parts.length, 8);
  eocd.writeUInt16LE(zip64 ? 0xffff : parts.length, 10);
  eocd.writeUInt32LE(zip64 ? 0xffffffff : directory.byteLength, 12);
  eocd.writeUInt32LE(zip64 ? 0xffffffff : offset, 16);
  return new Uint8Array(Buffer.concat([...chunks, directory, ...end, eocd]));
}

/** An `.xlsx` package whose one worksheet part inflates to `megabytes` MB. */
export function zipBomb(options: BombOptions): Uint8Array {
  const sheet = bombSheet(options.megabytes);
  const bomb: Part = options.declareBytes === undefined ? sheet : { ...sheet, declaredBytes: options.declareBytes };
  return writeZip([...packageParts(), bomb], options.zip64 === true);
}

/** The true inflated size of `zipBomb`'s worksheet part. */
export function bombPartBytes(megabytes: number): number {
  return SHEET_HEAD.length + megabytes * SPACES_PER_BLOCK + SHEET_TAIL.length;
}
