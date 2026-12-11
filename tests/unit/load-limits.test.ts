/**
 * Zip-bomb protection (Phase 0 P0-2): bombs built in memory are refused as
 * FILE_TOO_LARGE, with how far they expand, in under a second and without
 * the worker's heap growing by 200 MB, while every real workbook in the
 * repository still opens.
 */
import { readFile } from "node:fs/promises";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { isLoadError, type LoadError, loadWorkbook } from "../../src/core/workbook-adapter";
import {
  type CentralDirectory,
  declaredProblem,
  expansionProblem,
  MAX_COMPRESSION_RATIO,
  MAX_EXPANDED_BYTES,
  MAX_PART_BYTES,
  MAX_ZIP_ENTRIES,
  RATIO_CHECK_MIN_BYTES,
  readCentralDirectory,
} from "../../src/core/zip-limits";
import { Session, SessionError } from "../../src/worker/session";
import { bombPartBytes, zipBomb } from "./support/zip-bomb";

const MB = 1024 * 1024;
const HEAP_LIMIT_BYTES = 200 * MB;

/** Heap plus array buffers (where inflated bytes live), sampled every few milliseconds while `run` works. */
async function peakGrowth<T>(run: () => Promise<T>): Promise<{ result: T; growth: number; ms: number }> {
  const used = () => {
    const memory = process.memoryUsage();
    return memory.heapUsed + memory.arrayBuffers;
  };
  const base = used();
  let peak = base;
  const timer = setInterval(() => {
    peak = Math.max(peak, used());
  }, 2);
  const started = performance.now();
  try {
    const result = await run();
    peak = Math.max(peak, used());
    return { result, growth: peak - base, ms: performance.now() - started };
  } finally {
    clearInterval(timer);
  }
}

async function refusal(bytes: Uint8Array, fileName = "bomb.xlsx"): Promise<{ error: LoadError; growth: number; ms: number }> {
  const { result, growth, ms } = await peakGrowth(() => loadWorkbook(bytes, fileName));
  if (!isLoadError(result)) {
    result.hf.destroy();
    throw new Error("expected the bomb to be refused");
  }
  return { error: result, growth, ms };
}

function grouped(value: number): string {
  return String(value).replace(/\B(?=(\d{3})+(?!\d))/g, ",");
}

describe("zip bombs built in memory (P0-2)", () => {
  it("refuses a ~307 KB bomb that expands to 300 MB in under 1 s, heap growth under 200 MB", async () => {
    const bytes = zipBomb({ megabytes: 300 });
    expect(bytes.byteLength).toBeGreaterThan(250_000);
    expect(bytes.byteLength).toBeLessThan(350_000);
    const { error, growth, ms } = await refusal(bytes);
    expect(error.code).toBe("FILE_TOO_LARGE");
    // The declared size gives it away before anything is inflated: one part bigger than any real sheet.
    expect(error.message).toContain(`expands to ${grouped(bombPartBytes(300))} bytes`);
    expect(error.message).toContain("bomb.xlsx is");
    expect(ms).toBeLessThan(1_000);
    expect(growth).toBeLessThan(HEAP_LIMIT_BYTES);
  });

  it("refuses a ~2.6 MB bomb that expands to 2.6 GB in under 1 s, heap growth under 200 MB", async () => {
    const bytes = zipBomb({ megabytes: 2_600 });
    expect(bytes.byteLength).toBeGreaterThan(2_400_000);
    expect(bytes.byteLength).toBeLessThan(2_900_000);
    const { error, growth, ms } = await refusal(bytes);
    expect(error.code).toBe("FILE_TOO_LARGE");
    expect(error.message).toContain(`expands to ${grouped(bombPartBytes(2_600))} bytes`);
    expect(ms).toBeLessThan(1_000);
    expect(growth).toBeLessThan(HEAP_LIMIT_BYTES);
  });

  it("refuses a bomb that lies about its size, while inflating, in under 1 s, heap growth under 200 MB", async () => {
    // The central directory says 2 KB; the running byte counter finds out.
    const bytes = zipBomb({ megabytes: 300, declareBytes: 2_048 });
    expect(declaredProblem(readCentralDirectory(bytes) as CentralDirectory)).toBeUndefined();
    const { error, growth, ms } = await refusal(bytes);
    expect(error.code).toBe("FILE_TOO_LARGE");
    expect(error.message).toMatch(/expands from [\d,]+ bytes to more than [\d,]+ bytes .* when unzipped, more than 250 times its packed size/);
    expect(error.message).toMatch(/looks like a zip bomb/);
    expect(ms).toBeLessThan(1_000);
    expect(growth).toBeLessThan(HEAP_LIMIT_BYTES);
  });

  it("reads ZIP64 sizes and end records, and refuses a part that declares 5 GB", async () => {
    const bytes = zipBomb({ megabytes: 4, declareBytes: 5 * 1024 * MB, zip64: true });
    const directory = readCentralDirectory(bytes);
    expect(directory?.entries.find((entry) => entry.name === "xl/worksheets/sheet1.xml")?.expandedBytes).toBe(5 * 1024 * MB);
    expect(declaredProblem(directory as CentralDirectory)).toMatchObject({ kind: "part", part: "xl/worksheets/sheet1.xml" });
    const { error } = await refusal(bytes);
    expect(error.code).toBe("FILE_TOO_LARGE");
    expect(error.message).toContain(`expands to ${grouped(5 * 1024 * MB)} bytes`);
    expect(error.message).toContain(`the limit for one part is ${grouped(MAX_PART_BYTES)} bytes`);
  });

  it("reaches the UI as FILE_TOO_LARGE from the worker session", async () => {
    const session = new Session();
    try {
      const bytes = zipBomb({ megabytes: 300 });
      const buffer = new ArrayBuffer(bytes.byteLength);
      new Uint8Array(buffer).set(bytes);
      const caught = await session.load("bomb.xlsx", buffer).then(
        () => undefined,
        (error: unknown) => error,
      );
      expect(caught).toBeInstanceOf(SessionError);
      expect(caught).toMatchObject({ code: "FILE_TOO_LARGE" });
    } finally {
      session.dispose();
    }
  });
});

describe("declared-size limits", () => {
  const entry = (name: string, compressedBytes: number, expandedBytes: number) => ({ name, compressedBytes, expandedBytes });
  const directory = (entries: ReturnType<typeof entry>[]): CentralDirectory => ({ entries, expandedBytes: entries.reduce((sum, e) => sum + e.expandedBytes, 0) });

  it("refuses parts that add up past the total limit", () => {
    const parts = Array.from({ length: 3 }, (_, i) => entry(`xl/worksheets/sheet${i + 1}.xml`, 10 * MB, 100 * MB));
    expect(declaredProblem(directory(parts))).toEqual({ kind: "total", expandedBytes: 300 * MB, atLeast: false });
    expect(MAX_EXPANDED_BYTES).toBe(256 * MB);
  });

  it("refuses one part past the per-part limit", () => {
    expect(declaredProblem(directory([entry("xl/sharedStrings.xml", 20 * MB, MAX_PART_BYTES + 1)]))).toMatchObject({ kind: "part" });
  });

  it("refuses a part packed tighter than the ratio limit once it is large, and not before", () => {
    const tight = entry("xl/worksheets/sheet1.xml", 64 * 1024, RATIO_CHECK_MIN_BYTES + MB);
    expect(declaredProblem(directory([tight]))).toMatchObject({ kind: "ratio", compressedBytes: 64 * 1024 });
    // Small and very regular: never a bomb.
    expect(declaredProblem(directory([entry("xl/styles.xml", 1_000, 1_000 * (MAX_COMPRESSION_RATIO + 50))]))).toBeUndefined();
    // Large but packed like real XML.
    expect(declaredProblem(directory([entry("xl/worksheets/sheet1.xml", 4 * MB, 60 * MB)]))).toBeUndefined();
  });

  it("refuses more entries than the entry limit", () => {
    const many = Array.from({ length: MAX_ZIP_ENTRIES + 1 }, (_, i) => entry(`xl/media/image${i}.png`, 10, 10));
    expect(declaredProblem(directory(many))).toEqual({ kind: "entries", entries: MAX_ZIP_ENTRIES + 1 });
  });

  it("gives no central directory for bytes that are not a zip", () => {
    expect(readCentralDirectory(new TextEncoder().encode("Region,Revenue\nNorth,10\n"))).toBeUndefined();
    expect(readCentralDirectory(new Uint8Array(0))).toBeUndefined();
  });
});

describe("real workbooks stay inside the limits", () => {
  const ROOT = process.cwd();
  it.each([
    ["tests/regression-workbooks/05-global-budget-85k.partially-patched.xlsx", 3_494_645],
    ["tests/stress-workbooks/06-mega-scale-350k.xlsx", 12_783_573],
    ["tests/stress-workbooks/05-sibling-rows-and-export-honesty.xlsx", 1_389_511],
    ["fixtures/kiro-demo-excelsheet.xlsx", 431_120],
  ])("%s expands to %i bytes and passes both checks", async (file, expanded) => {
    const bytes = new Uint8Array(await readFile(path.join(ROOT, file)));
    expect(readCentralDirectory(bytes)?.expandedBytes).toBe(expanded);
    expect(await expansionProblem(bytes)).toBeUndefined();
  });

  it("the 85k regression workbook still opens through the adapter", async () => {
    const bytes = new Uint8Array(await readFile(path.join(ROOT, "tests/regression-workbooks/05-global-budget-85k.partially-patched.xlsx")));
    const result = await loadWorkbook(bytes, "05-global-budget-85k.partially-patched.xlsx");
    if (isLoadError(result)) throw new Error(`${result.code}: ${result.message}`);
    try {
      expect(result.model.nonEmptyCellCount).toBe(84_858);
    } finally {
      result.hf.destroy();
    }
  }, 60_000);
});
