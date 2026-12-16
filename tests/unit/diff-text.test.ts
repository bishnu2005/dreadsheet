/**
 * The plain words of the two-file diff (src/components/diff-text.ts): the summary line, the sheet list, and
 * what a changed cell shows.
 */
import { describe, expect, it } from "vitest";
import { changeCount, contentText, diffSummary, entryKindText, resultText, sheetLabel, sheetStatusText } from "../../src/components/diff-text";
import type { SheetCounts, SheetDiff, WorkbookDiff } from "../../src/core/workbook-diff";

const NONE: SheetCounts = { values: 0, formulas: 0, results: 0, rowsAdded: 0, rowsRemoved: 0, columnsAdded: 0, columnsRemoved: 0 };

function sheet(partial: Partial<SheetDiff> & Pick<SheetDiff, "status">): SheetDiff {
  return { cells: 10, counts: NONE, entries: [], unlisted: 0, ...partial };
}

function diff(sheets: readonly SheetDiff[], names: WorkbookDiff["names"] = []): WorkbookDiff {
  return { before: "v1.xlsx", after: "v2.xlsx", sheets, names, same: false };
}

describe("diff summary", () => {
  it("says so when nothing differs", () => {
    expect(diffSummary({ ...diff([sheet({ before: "A", after: "A", status: "same" })]), same: true })).toBe(
      "The two files hold the same cells, formulas, and defined names.",
    );
  });

  it("lists sheets and rows first, then what changed, then recalculated results", () => {
    const text = diffSummary(
      diff(
        [
          sheet({ before: "Model", after: "Model", status: "changed", counts: { ...NONE, formulas: 24, values: 1, results: 3, rowsAdded: 2 } }),
          sheet({ after: "Notes", status: "added", cells: 2 }),
          sheet({ before: "Old", after: "New", status: "same" }),
        ],
        [{ name: "Rate", before: "Sheet1!$B$2", after: "Sheet1!$B$3", hidden: false }],
      ),
    );
    expect(text).toBe(
      "1 sheet added, 1 sheet renamed, and 2 rows added. 1 value, 24 formulas, and 1 defined name changed. 3 formulas kept their formula but saved another result.",
    );
  });

  it("says when the tabs are in another order, alone or after the other changes", () => {
    const tabOrder = { before: ["A", "B"], after: ["B", "A"] };
    const unchanged = sheet({ before: "A", after: "A", status: "same" });
    expect(diffSummary({ ...diff([unchanged]), tabOrder })).toBe("The sheet tabs are in a different order. The cells, formulas, and defined names are the same.");
    expect(diffSummary({ ...diff([sheet({ before: "A", after: "A", status: "changed", counts: { ...NONE, values: 1 } })]), tabOrder })).toBe(
      "1 value changed. The sheet tabs are in a different order.",
    );
  });

  it("uses the singular for one of each", () => {
    expect(diffSummary(diff([sheet({ before: "S", after: "S", status: "changed", counts: { ...NONE, rowsRemoved: 1, columnsAdded: 1, results: 1 } })]))).toBe(
      "1 row removed and 1 column added. 1 formula kept its formula but saved another result.",
    );
  });
});

describe("sheet list", () => {
  it("names a renamed sheet both ways and counts its changes", () => {
    const renamed = sheet({ before: "Q1", after: "Q1 final", status: "changed", counts: { ...NONE, values: 2, results: 5 } });
    expect(sheetLabel(renamed)).toBe("Q1 → Q1 final");
    expect(sheetStatusText(renamed, false)).toBe("Renamed · 2 changes");
    expect(sheetStatusText(renamed, true)).toBe("Renamed · 7 changes");
    expect(changeCount(renamed, false)).toBe(2);
  });

  it("says added, removed, or no changes", () => {
    expect(sheetStatusText(sheet({ after: "Notes", status: "added", cells: 1 }), false)).toBe("Added · 1 cell");
    expect(sheetStatusText(sheet({ before: "Old", status: "removed", cells: 12 }), false)).toBe("Removed · 12 cells");
    expect(sheetStatusText(sheet({ before: "S", after: "S", status: "same" }), false)).toBe("No changes");
    expect(sheetLabel(sheet({ before: "Old", status: "removed" }))).toBe("Old");
  });
});

describe("cell contents", () => {
  it("shows a formula with its saved result, and a constant as itself", () => {
    expect(contentText({ formula: "(B5-C5)/B5", value: 0.79 })).toBe("=(B5-C5)/B5");
    expect(resultText({ formula: "(B5-C5)/B5", value: 0.79 })).toBe("0.79");
    expect(contentText({ value: "Reviewed" })).toBe("Reviewed");
    expect(resultText({ value: "Reviewed" })).toBeUndefined();
    expect(contentText(undefined)).toBe("");
  });

  it("labels each kind of entry", () => {
    expect(entryKindText({ type: "cell", kind: "formula", at: { before: "F5:F28", after: "F5:F28" }, cells: 24 })).toBe("Formula");
    expect(entryKindText({ type: "rows", side: "added", from: 4, to: 4, preview: [], cells: 3 })).toBe("Row added");
    expect(entryKindText({ type: "rows", side: "removed", from: 4, to: 9, preview: [], cells: 3 })).toBe("Rows removed");
    expect(entryKindText({ type: "columns", side: "added", letters: "C", cells: 3 })).toBe("Column added");
  });
});
