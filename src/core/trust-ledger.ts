/**
 * Trust_Ledger: one `CellTrustEntry` per formula cell, comparing Excel's
 * cached value with the HyperFormula recomputation (Requirement 6).
 *
 * Labels, in priority order:
 * 1. flagged by the Preflight_Scanner -> `Unsupported` (never evaluated)
 * 2. no cached value                  -> `No oracle`
 * 3. cached Scalar_Equal to engine    -> `Verified`
 * 4. otherwise                        -> `Divergent`
 *
 * Reads the HF_Instance only; call after every `hf.batch()` has returned.
 */
import type { SimpleCellAddress, SimpleCellRange } from "hyperformula";
import type { CellKey, CellScalar, CellTrustEntry, WorkbookCell, WorkbookModel } from "./contracts";
import { cellKey, type HfInstance, toScalar } from "./hf-parity";
import { describeFinding, type PreflightFinding } from "./preflight-scanner";
import { scalarEqual } from "./scalar";
import { SheetGrid } from "./workbook-grid";
import { foldDepthFirst } from "./workbook-walk";

/** How many Unsupported precedents a reason names before summarizing. */
const MAX_NAMED_PRECEDENTS = 3;

function isRange(value: SimpleCellRange | SimpleCellAddress): value is SimpleCellRange {
  return "start" in value && "end" in value;
}

function formatScalar(value: CellScalar): string {
  if (value === null) return "empty";
  if (typeof value === "string") return JSON.stringify(value);
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "number") return String(value);
  return value.code;
}

function joinList(items: readonly string[]): string {
  if (items.length <= 1) return items.join("");
  if (items.length === 2) return `${items[0]} and ${items[1]}`;
  return `${items.slice(0, -1).join(", ")}, and ${items[items.length - 1]}`;
}

/**
 * One sentence naming every flagged construct, e.g.
 * `DreadSheet does not evaluate this cell because 3D reference "S1:S3!A1" is not supported.`
 * The construct phrase stays lowercase so it reads exactly as Requirement 6.10-6.12 name it.
 */
function unsupportedReason(finding: PreflightFinding): string {
  const parts = describeFinding(finding);
  const verb = parts.length === 1 ? "is" : "are";
  return `DreadSheet does not evaluate this cell because ${joinList(parts)} ${verb} not supported.`;
}

function withPrecedents(sentence: string, precedents: readonly CellKey[]): string {
  if (precedents.length === 0) return sentence;
  const named = precedents.slice(0, MAX_NAMED_PRECEDENTS);
  const extra = precedents.length - named.length;
  const list = joinList(extra > 0 ? [...named, `${extra} more`] : named);
  const noun = precedents.length === 1 ? "cell" : "cells";
  const base = sentence.endsWith(".") ? sentence.slice(0, -1) : sentence;
  return `${base}; it depends on Unsupported ${noun} ${list}, whose values come from Excel's cache.`;
}

/**
 * Resolves direct formula-cell precedents of model cells through the
 * HF_Instance. HyperFormula reports precedents reached through a named
 * expression with `sheet: -1`, so names are resolved separately through
 * `WorkbookModel.namedRanges`.
 */
class PrecedentIndex {
  private readonly sheetIds = new Map<string, number>();
  /** Formula cells of each HF sheet: key and position in `sheet.cells`, so results keep model order. */
  private readonly formulaCellsBySheet = new Map<number, SheetGrid<{ readonly key: CellKey; readonly order: number }>>();
  private readonly namedRanges = new Map<string, string>();

  constructor(
    model: WorkbookModel,
    private readonly hf: HfInstance,
  ) {
    for (const sheet of model.sheets) {
      const id = hf.getSheetId(sheet.name);
      if (id === undefined) continue;
      this.sheetIds.set(sheet.name, id);
      const grid = new SheetGrid<{ readonly key: CellKey; readonly order: number }>();
      sheet.cells.forEach((cell, order) => {
        if (cell.formula !== undefined && cell.readError === undefined) {
          grid.set(cell.ref.row - 1, cell.ref.col - 1, { key: cellKey(cell), order });
        }
      });
      this.formulaCellsBySheet.set(id, grid);
    }
    for (const named of model.namedRanges) this.namedRanges.set(named.name.toLowerCase(), named.range);
  }

  address(cell: WorkbookCell): SimpleCellAddress | undefined {
    const sheet = this.sheetIds.get(cell.ref.sheet);
    return sheet === undefined ? undefined : { sheet, row: cell.ref.row - 1, col: cell.ref.col - 1 };
  }

  /** Formula cells (keys) inside an HF address or range, in model order. Non-formula cells cannot be Unsupported. */
  private formulaCellsIn(target: SimpleCellAddress | SimpleCellRange): CellKey[] {
    const start = isRange(target) ? target.start : target;
    const end = isRange(target) ? target.end : target;
    if (start.sheet < 0) return [];
    const grid = this.formulaCellsBySheet.get(start.sheet);
    if (grid === undefined) return [];
    return grid
      .inRange(start.row, start.col, end.row, end.col)
      .sort((a, b) => a.order - b.order)
      .map((entry) => entry.key);
  }

  private namedTargets(formula: string, contextSheet: number): (SimpleCellAddress | SimpleCellRange)[] {
    if (this.namedRanges.size === 0) return [];
    let names: string[];
    try {
      names = this.hf.getNamedExpressionsFromFormula(`=${formula}`);
    } catch {
      return [];
    }
    const targets: (SimpleCellAddress | SimpleCellRange)[] = [];
    for (const name of names) {
      const range = this.namedRanges.get(name.toLowerCase());
      if (range === undefined) continue;
      const parsed =
        this.hf.simpleCellRangeFromString(range, contextSheet) ??
        this.hf.simpleCellAddressFromString(range, contextSheet);
      if (parsed !== undefined) targets.push(parsed);
    }
    return targets;
  }

  direct(cell: WorkbookCell): CellKey[] {
    const address = this.address(cell);
    if (address === undefined || cell.formula === undefined) return [];
    const targets = [...this.hf.getCellPrecedents(address), ...this.namedTargets(cell.formula, address.sheet)];
    const self = cellKey(cell);
    const keys = new Set<CellKey>();
    for (const target of targets) {
      for (const key of this.formulaCellsIn(target)) if (key !== self) keys.add(key);
    }
    return [...keys];
  }
}

/**
 * Builds the Trust_Ledger. `findings` maps each flagged cell to its
 * Preflight_Scanner result; flagged cells were loaded into `hf` as cached
 * values, so their engine value is never read.
 */
export function buildLedger(
  model: WorkbookModel,
  hf: HfInstance,
  findings: ReadonlyMap<CellKey, PreflightFinding>,
): readonly CellTrustEntry[] {
  const index = new PrecedentIndex(model, hf);
  const cellsByKey = new Map<CellKey, WorkbookCell>();
  for (const sheet of model.sheets) for (const cell of sheet.cells) cellsByKey.set(cellKey(cell), cell);

  // Transitive Unsupported precedents, memoized, without recursion (long chains are common).
  // Flagged cells are leaves. With no flagged cell there is nothing upstream, so the walk is skipped.
  const memo = new Map<CellKey, readonly CellKey[]>();
  const directOf = new Map<CellKey, readonly CellKey[]>();
  const direct = (key: CellKey): readonly CellKey[] => {
    let found = directOf.get(key);
    if (found === undefined) {
      const cell = cellsByKey.get(key);
      found = cell === undefined ? [] : index.direct(cell);
      directOf.set(key, found);
    }
    return found;
  };
  const upstream = (key: CellKey): readonly CellKey[] => {
    if (findings.size === 0) return [];
    return foldDepthFirst<CellKey, readonly CellKey[]>(
      key,
      memo,
      [],
      (at) => direct(at).filter((precedent) => !findings.has(precedent)),
      // `deeper[i]` belongs to the i-th unflagged precedent; precedent order is kept, as the recursion kept it.
      (at, deeper) => {
        const found = new Set<CellKey>();
        let child = 0;
        for (const precedent of direct(at)) {
          if (findings.has(precedent)) found.add(precedent);
          else for (const flagged of deeper[child++] ?? []) found.add(flagged);
        }
        return [...found];
      },
    );
  };

  const entries: CellTrustEntry[] = [];
  for (const sheet of model.sheets) {
    for (const cell of sheet.cells) {
      if (cell.formula === undefined || cell.readError !== undefined) continue;
      const key = cellKey(cell);
      const finding = findings.get(key);

      if (finding !== undefined) {
        entries.push({
          ref: cell.ref,
          label: "Unsupported",
          formula: cell.formula,
          excelValue: cell.cached,
          engineValue: undefined,
          ...(finding.unsupportedFunctions.length > 0
            ? { unsupportedFunctions: [...finding.unsupportedFunctions] }
            : {}),
          reason: unsupportedReason(finding),
        });
        continue;
      }

      const address = index.address(cell);
      // `address` is always defined: buildParityInstance adds one HF sheet per model sheet.
      const engineValue: CellScalar = address === undefined ? null : toScalar(hf.getCellValue(address));
      const precedents = upstream(key);
      const excelValue = cell.cached;
      const absDelta =
        typeof excelValue === "number" && typeof engineValue === "number"
          ? Math.abs(excelValue - engineValue)
          : undefined;
      const numeric = absDelta === undefined ? {} : { absDelta };

      if (excelValue === undefined) {
        entries.push({
          ref: cell.ref,
          label: "No oracle",
          formula: cell.formula,
          excelValue: undefined,
          engineValue,
          reason: withPrecedents(
            "The file stores no cached Excel value to compare with the HyperFormula result.",
            precedents,
          ),
        });
        continue;
      }

      const equal = scalarEqual(excelValue, engineValue);
      const sentence = !equal
        ? `HyperFormula returns ${formatScalar(engineValue)} but Excel cached ${formatScalar(excelValue)}.`
        : absDelta !== undefined && absDelta > 0
          ? `HyperFormula matches Excel's cached value within numeric tolerance (difference ${absDelta}).`
          : "HyperFormula matches Excel's cached value.";
      entries.push({
        ref: cell.ref,
        label: equal ? "Verified" : "Divergent",
        formula: cell.formula,
        excelValue,
        engineValue,
        ...numeric,
        reason: withPrecedents(sentence, precedents),
      });
    }
  }
  return entries;
}
