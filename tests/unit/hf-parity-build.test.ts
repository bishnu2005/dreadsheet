/**
 * `buildParityInstance` frees the HyperFormula instance it started when the
 * build fails (Phase 0 P1-3): the caller never receives a half-built
 * instance, so nothing else could destroy it, and a worker that opens many
 * files with a rejected defined name would otherwise keep every one alive.
 */
import { HyperFormula } from "hyperformula";
import { afterEach, describe, expect, it, vi } from "vitest";
import type { WorkbookModel, WorkbookSheet } from "../../src/core/contracts";
import { buildParityInstance } from "../../src/core/hf-parity";

const sheet: WorkbookSheet = {
  name: "Inputs",
  index: 0,
  rowCount: 1,
  columnCount: 1,
  merges: [],
  cells: [{ ref: { sheet: "Inputs", address: "A1", row: 1, col: 1 }, cached: 5 }],
};

type BuildModel = Pick<WorkbookModel, "sheets" | "namedRanges">;

afterEach(() => {
  vi.restoreAllMocks();
});

describe("buildParityInstance failure cleanup (P1-3)", () => {
  it("destroys the instance on each of 50 failing builds (a rejected defined name) and rethrows", () => {
    const destroy = vi.spyOn(HyperFormula.prototype, "destroy");
    // "A1" reads as a cell reference, so HyperFormula rejects it as a name.
    const model: BuildModel = { sheets: [sheet], namedRanges: [{ name: "A1", range: "Inputs!$A$1" }] };
    for (let i = 0; i < 50; i++) {
      expect(() => buildParityInstance(model)).toThrow(/HyperFormula rejected defined name "A1"/);
    }
    expect(destroy).toHaveBeenCalledTimes(50);
  });

  it("destroys the instance when a sheet is not created", () => {
    const destroy = vi.spyOn(HyperFormula.prototype, "destroy");
    vi.spyOn(HyperFormula.prototype, "getSheetId").mockReturnValue(undefined);
    expect(() => buildParityInstance({ sheets: [sheet], namedRanges: [] })).toThrow(/did not create sheet "Inputs"/);
    expect(destroy).toHaveBeenCalledTimes(1);
  });

  it("returns a live instance, not destroyed, when the build succeeds", () => {
    const destroy = vi.spyOn(HyperFormula.prototype, "destroy");
    const hf = buildParityInstance({ sheets: [sheet], namedRanges: [{ name: "Rate", range: "Inputs!$A$1" }] });
    try {
      expect(destroy).not.toHaveBeenCalled();
      expect(hf.getCellValue({ sheet: 0, row: 0, col: 0 })).toBe(5);
    } finally {
      hf.destroy();
    }
  });
});
