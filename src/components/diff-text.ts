/**
 * Plain words for a workbook diff (src/core/workbook-diff.ts): the summary line, sheet labels, and cell contents.
 * Pure: no React, no worker.
 */
import type { CellContent, DiffEntry, SheetDiff, WorkbookDiff } from "@/core/workbook-diff";
import { formatCount, formatScalar } from "./format";

function plural(count: number, one: string, many: string = `${one}s`): string {
  return `${formatCount(count)} ${count === 1 ? one : many}`;
}

/** "a, b, and c" */
function list(parts: readonly string[]): string {
  if (parts.length <= 1) return parts.join("");
  if (parts.length === 2) return `${parts[0]} and ${parts[1]}`;
  return `${parts.slice(0, -1).join(", ")}, and ${parts.at(-1) ?? ""}`;
}

export interface DiffTotals {
  readonly sheetsAdded: number;
  readonly sheetsRemoved: number;
  readonly sheetsRenamed: number;
  readonly rowsAdded: number;
  readonly rowsRemoved: number;
  readonly columnsAdded: number;
  readonly columnsRemoved: number;
  readonly values: number;
  readonly formulas: number;
  readonly results: number;
  readonly names: number;
}

export function diffTotals(diff: WorkbookDiff): DiffTotals {
  const sum = (pick: (sheet: SheetDiff) => number) => diff.sheets.reduce((total, sheet) => total + pick(sheet), 0);
  return {
    sheetsAdded: sum((sheet) => (sheet.status === "added" ? 1 : 0)),
    sheetsRemoved: sum((sheet) => (sheet.status === "removed" ? 1 : 0)),
    sheetsRenamed: sum((sheet) => (sheet.before !== undefined && sheet.after !== undefined && sheet.before !== sheet.after ? 1 : 0)),
    rowsAdded: sum((sheet) => sheet.counts.rowsAdded),
    rowsRemoved: sum((sheet) => sheet.counts.rowsRemoved),
    columnsAdded: sum((sheet) => sheet.counts.columnsAdded),
    columnsRemoved: sum((sheet) => sheet.counts.columnsRemoved),
    values: sum((sheet) => sheet.counts.values),
    formulas: sum((sheet) => sheet.counts.formulas),
    results: sum((sheet) => sheet.counts.results),
    names: diff.names.length,
  };
}

/** One or two sentences: what differs between the two files. */
export function diffSummary(diff: WorkbookDiff): string {
  if (diff.same) return "The two files hold the same cells, formulas, and defined names.";
  const t = diffTotals(diff);
  const sheets = [
    t.sheetsAdded > 0 ? `${plural(t.sheetsAdded, "sheet")} added` : "",
    t.sheetsRemoved > 0 ? `${plural(t.sheetsRemoved, "sheet")} removed` : "",
    t.sheetsRenamed > 0 ? `${plural(t.sheetsRenamed, "sheet")} renamed` : "",
  ];
  const lines = [
    t.rowsAdded > 0 ? `${plural(t.rowsAdded, "row")} added` : "",
    t.rowsRemoved > 0 ? `${plural(t.rowsRemoved, "row")} removed` : "",
    t.columnsAdded > 0 ? `${plural(t.columnsAdded, "column")} added` : "",
    t.columnsRemoved > 0 ? `${plural(t.columnsRemoved, "column")} removed` : "",
  ];
  const changed = [
    t.values > 0 ? plural(t.values, "value") : "",
    t.formulas > 0 ? plural(t.formulas, "formula") : "",
    t.names > 0 ? plural(t.names, "defined name") : "",
  ].filter((part) => part !== "");
  const first = [...sheets, ...lines].filter((part) => part !== "");
  const sentences: string[] = [];
  if (first.length > 0) sentences.push(`${list(first)}.`);
  if (changed.length > 0) sentences.push(`${list(changed)} changed.`);
  if (t.results > 0) sentences.push(`${plural(t.results, "formula")} kept ${t.results === 1 ? "its" : "their"} formula but saved another result.`);
  if (diff.tabOrder !== undefined) {
    const rest = sentences.length === 0 ? " The cells, formulas, and defined names are the same." : "";
    sentences.push(`The sheet tabs are in a different order.${rest}`);
  }
  const text = sentences.join(" ");
  return text.charAt(0).toUpperCase() + text.slice(1);
}

/** A sheet as the list shows it: one name, or "Old → New" when it was renamed. */
export function sheetLabel(sheet: SheetDiff): string {
  if (sheet.before !== undefined && sheet.after !== undefined && sheet.before !== sheet.after) return `${sheet.before} → ${sheet.after}`;
  return sheet.after ?? sheet.before ?? "";
}

/** Entries shown for a sheet: everything, or everything but recalculated results. */
export function changeCount(sheet: SheetDiff, withResults: boolean): number {
  const { values, formulas, results, rowsAdded, rowsRemoved, columnsAdded, columnsRemoved } = sheet.counts;
  return values + formulas + (withResults ? results : 0) + rowsAdded + rowsRemoved + columnsAdded + columnsRemoved;
}

export function sheetStatusText(sheet: SheetDiff, withResults: boolean): string {
  if (sheet.status === "added") return `Added · ${plural(sheet.cells, "cell")}`;
  if (sheet.status === "removed") return `Removed · ${plural(sheet.cells, "cell")}`;
  const count = changeCount(sheet, withResults);
  const renamed = sheet.before !== sheet.after ? "Renamed" : "";
  if (count === 0) return renamed === "" ? "No changes" : renamed;
  return `${renamed === "" ? "" : `${renamed} · `}${plural(count, "change")}`;
}

/** What a cell holds, as one line: its formula, or its value in the cell's number format. */
export function contentText(content: CellContent | undefined): string {
  if (content === undefined) return "";
  if (content.formula !== undefined) return `=${content.formula}`;
  return formatScalar(content.value, content.numFmt);
}

/** The saved result next to a formula, when it has one. */
export function resultText(content: CellContent | undefined): string | undefined {
  if (content?.formula === undefined || content.value === undefined) return undefined;
  return formatScalar(content.value, content.numFmt);
}

const KIND_TEXT: Readonly<Record<Extract<DiffEntry, { type: "cell" }>["kind"], string>> = {
  value: "Value",
  formula: "Formula",
  result: "Result",
};

export function entryKindText(entry: DiffEntry): string {
  if (entry.type === "cell") return KIND_TEXT[entry.kind];
  const what = entry.type === "rows" ? (entry.from === entry.to ? "Row" : "Rows") : "Column";
  return `${what} ${entry.side}`;
}
