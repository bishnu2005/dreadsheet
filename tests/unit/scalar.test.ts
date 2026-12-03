import { describe, expect, it } from "vitest";
import type { CellScalar } from "../../src/core/contracts";
import { normalizeScalar, scalarEqual, withinTolerance } from "../../src/core/scalar";
import { sha256Hex } from "../../src/core/sha256";

const err = (code: "#DIV/0!" | "#N/A" | "#NUM!"): CellScalar => ({ kind: "error", code });

/** Same conversion ExcelJS uses in `utils.excelToDate` for 1900-system serials. */
const excelJsDate = (serial: number): Date => new Date(Math.round((serial - 25569) * 86_400_000));

/** Smallest double greater than a positive finite `x` (big-endian view, no BigInt for ES2017). */
function nextUp(x: number): number {
  const view = new DataView(new ArrayBuffer(8));
  view.setFloat64(0, x);
  const low = view.getUint32(4);
  if (low === 0xffffffff) {
    view.setUint32(4, 0);
    view.setUint32(0, view.getUint32(0) + 1);
  } else {
    view.setUint32(4, low + 1);
  }
  return view.getFloat64(0);
}

describe("withinTolerance (Numeric_Tolerance, Req 6.4)", () => {
  it.each([
    [0, 1e-9, true],
    [0, 2e-9, false],
    [1024, 1024 + 2 ** -20, true],
    [1024, 1024 + 2 ** -19, false],
    [1e12, 1e12 + 1000, true],
    [1e12, 1e12 + 1001, false],
    [-5, -5, true],
    [0.1 + 0.2, 0.3, true],
  ])("withinTolerance(%d, %d) is %s", (a, b, expected) => {
    expect(withinTolerance(a, b)).toBe(expected);
    expect(withinTolerance(b, a)).toBe(expected);
  });

  it("accepts a difference exactly at the 1e-9 floor and rejects the next double above it", () => {
    const justOver = nextUp(1e-9);
    expect(justOver).toBeGreaterThan(1e-9);
    expect(withinTolerance(0, 1e-9)).toBe(true);
    expect(withinTolerance(0, justOver)).toBe(false);
    expect(withinTolerance(justOver, 0)).toBe(false);
  });

  it("uses the absolute floor max(1, ...) = 1 when both magnitudes are below 1", () => {
    // 2^-30 ~ 9.31e-10: inside 1e-9 * 1, but outside a purely relative 1e-9 * 0.25.
    expect(withinTolerance(0.25, 0.25 + 2 ** -30)).toBe(true);
    expect(withinTolerance(0.25, 0.25 + 2 ** -29)).toBe(false);
    expect(withinTolerance(1e-12, 5e-10)).toBe(true);
  });

  it("scales with the larger magnitude for large numbers, positive and negative", () => {
    // Tolerance at 1e12 is 1e-9 * 1e12 = 1000; 2^-13 is one ULP at that magnitude.
    expect(withinTolerance(1e12 - 1000, 1e12)).toBe(true);
    expect(withinTolerance(1e12 - 1000 - 2 ** -13, 1e12)).toBe(false);
    expect(withinTolerance(-1e12, -(1e12 - 1000))).toBe(true);
    expect(withinTolerance(-1e12, -(1e12 - 1000 - 2 ** -13))).toBe(false);
  });
});

describe("normalizeScalar (Req 3.7)", () => {
  it("folds -0 to 0", () => {
    expect(Object.is(normalizeScalar(-0), 0)).toBe(true);
  });

  it("returns undefined for a missing value and null for null", () => {
    expect(normalizeScalar(undefined)).toBeUndefined();
    expect(normalizeScalar(null)).toBeNull();
  });

  it("keeps finite numbers, strings (including whitespace) and booleans", () => {
    expect(normalizeScalar(42.5)).toBe(42.5);
    expect(normalizeScalar("  ")).toBe("  ");
    expect(normalizeScalar(false)).toBe(false);
  });

  it("drops values .xlsx cannot store", () => {
    expect(normalizeScalar(Number.NaN)).toBeUndefined();
    expect(normalizeScalar(Number.POSITIVE_INFINITY)).toBeUndefined();
    expect(normalizeScalar(new Date(Number.NaN))).toBeUndefined();
    expect(normalizeScalar({ unexpected: true })).toBeUndefined();
  });

  it("converts dates to 1900-system serials", () => {
    expect(normalizeScalar(new Date(Date.UTC(2024, 0, 1)))).toBe(45292);
    expect(normalizeScalar(new Date(Date.UTC(1900, 2, 1)))).toBe(61);
    expect(normalizeScalar(new Date(Date.UTC(2024, 0, 1, 12)))).toBe(45292.5);
  });

  it("returns the stored serial for dates ExcelJS built from a serial, including before 1900-03-01", () => {
    for (const serial of [1, 59, 60, 61, 45292.25]) {
      expect(normalizeScalar(excelJsDate(serial))).toBeCloseTo(serial, 9);
    }
  });

  it("maps ExcelJS error values to CellError and rejects unknown codes", () => {
    expect(normalizeScalar({ error: "#DIV/0!" })).toEqual({ kind: "error", code: "#DIV/0!" });
    expect(normalizeScalar({ error: "#N/A" })).toEqual({ kind: "error", code: "#N/A" });
    expect(normalizeScalar({ error: "#BOGUS!" })).toBeUndefined();
  });

  it("concatenates rich text runs", () => {
    expect(normalizeScalar({ richText: [{ text: "Run" }, { text: "way", font: { bold: true } }] })).toBe("Runway");
  });

  it("uses hyperlink display text", () => {
    expect(normalizeScalar({ text: "Docs", hyperlink: "https://example.com" })).toBe("Docs");
    expect(normalizeScalar({ text: { richText: [{ text: "A" }, { text: "B" }] }, hyperlink: "x" })).toBe("AB");
  });

  it("normalizes the result of a formula value", () => {
    expect(normalizeScalar({ formula: "A1/B1", result: { error: "#DIV/0!" } })).toEqual(err("#DIV/0!"));
    expect(normalizeScalar({ sharedFormula: "C3", result: -0 })).toBe(0);
    expect(normalizeScalar({ formula: "B3+B4" })).toBeUndefined();
  });
});

describe("scalarEqual (Scalar_Equality, Req 6.4, 6.5)", () => {
  it.each<[CellScalar, CellScalar, boolean]>([
    [0.1 + 0.2, 0.3, true],
    [1, 1.1, false],
    [err("#DIV/0!"), err("#DIV/0!"), true],
    [err("#DIV/0!"), err("#NUM!"), false],
    ["abc", "abc", true],
    ["abc", "ABC", false],
    [true, true, true],
    [true, false, false],
    [null, null, true],
    [null, 0, false],
    [null, "", false],
    [0, false, false],
    [1, "1", false],
    ["#DIV/0!", err("#DIV/0!"), false],
    [err("#N/A"), null, false],
    [-0, 0, true],
    [false, false, true],
    ["a", "a ", false],
    [null, false, false],
    [1, true, false],
    [true, "TRUE", false],
    [err("#NUM!"), 0, false],
  ])("scalarEqual(%j, %j) is %s", (a, b, expected) => {
    expect(scalarEqual(a, b)).toBe(expected);
    expect(scalarEqual(b, a)).toBe(expected);
  });

  it("compares errors by code alone, ignoring object identity and extra runtime fields", () => {
    const untrusted = { kind: "error", code: "#DIV/0!", message: "from another reader" } as const;
    const withExtra: CellScalar = untrusted;
    expect(scalarEqual(withExtra, err("#DIV/0!"))).toBe(true);
    expect(scalarEqual(withExtra, err("#N/A"))).toBe(false);
  });
});

describe("sha256Hex (Req 3.1, 3.12)", () => {
  it("matches the FIPS 180-2 test vectors", async () => {
    expect(await sha256Hex(new TextEncoder().encode("abc"))).toBe(
      "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad",
    );
    expect(await sha256Hex(new ArrayBuffer(0))).toBe(
      "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855",
    );
  });

  it("gives the same FIPS digests for Uint8Array and ArrayBuffer inputs", async () => {
    const abc = Uint8Array.from([0x61, 0x62, 0x63]);
    const abcDigest = "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad";
    const emptyDigest = "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855";
    expect(await sha256Hex(abc.buffer)).toBe(abcDigest);
    expect(await sha256Hex(new Uint8Array(0))).toBe(emptyDigest);
  });

  it("hashes only the bytes of a Uint8Array view", async () => {
    const backing = new TextEncoder().encode("xxabcxx");
    const view = backing.subarray(2, 5);
    expect(await sha256Hex(view)).toBe(await sha256Hex(new TextEncoder().encode("abc").buffer));
  });

  it("leaves the input bytes unchanged", async () => {
    const bytes = Uint8Array.from([1, 2, 3, 250, 0]);
    const before = Array.from(bytes);
    await sha256Hex(bytes);
    await sha256Hex(bytes.buffer);
    expect(Array.from(bytes)).toEqual(before);
  });
});
