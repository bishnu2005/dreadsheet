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
import { DetailedCellError, ErrorType, type SimpleCellAddress, type SimpleCellRange } from "hyperformula";
import type { CellKey, CellScalar, CellTrustEntry, WorkbookCell, WorkbookModel } from "./contracts";
import { cellKey, engineFormula, engineHasFunction, type HfInstance, toScalar } from "./hf-parity";
import { calledFunctions, constructFunctionName, describeFinding, type PreflightFinding } from "./preflight-scanner";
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
  const sentences = [`DreadSheet does not evaluate this cell because ${joinList(parts)} ${verb} not supported.`];
  const namesOf = (kind: "engineFunc" | "addInFunc" | "unknownName" | "unknownFunc"): string[] => [
    ...new Set(
      finding.constructs
        .filter((construct) => construct.kind === kind)
        .map((construct) => constructFunctionName(construct) ?? construct.text),
    ),
  ];
  const engine = namesOf("engineFunc");
  if (engine.length > 0) {
    sentences.push(`${joinList(engine)} ${engine.length === 1 ? "is an Excel function" : "are Excel functions"} that DreadSheet's formula engine does not have.`);
  }
  const addIn = namesOf("addInFunc");
  if (addIn.length > 0) {
    sentences.push(`${joinList(addIn)} ${addIn.length === 1 ? "comes" : "come"} from an add-in or a macro, which DreadSheet never runs.`);
  }
  const names = namesOf("unknownName");
  if (names.length > 0) {
    sentences.push(`Excel knew ${joinList(names)}, but the file does not define ${names.length === 1 ? "it" : "them"} in a form DreadSheet can read.`);
  }
  const unknown = namesOf("unknownFunc");
  if (unknown.length > 0) {
    sentences.push(
      `Excel saved a value, so it knew ${joinList(unknown)} (probably from an add-in or a newer Excel), ` +
        "but DreadSheet has no such function and cannot check the cell.",
    );
  }
  if (finding.constructs.some((construct) => construct.kind === "ddeLink")) {
    sentences.push("A DDE link asks another program on the computer for data; DreadSheet never runs it.");
  }
  return sentences.join(" ");
}

/** Reason of a cell that is Unsupported only because it reads cells that are never evaluated. */
function dependsReason(precedents: readonly CellKey[]): string {
  const named = precedents.slice(0, MAX_NAMED_PRECEDENTS);
  const extra = precedents.length - named.length;
  const list = joinList(extra > 0 ? [...named, `${extra} more`] : named);
  const noun = precedents.length === 1 ? "cell" : "cells";
  const whose = precedents.length === 1 ? "whose value comes" : "whose values come";
  return (
    `DreadSheet cannot check this cell: it depends on Unsupported ${noun} ${list}, ${whose} from Excel's cache, ` +
    "so a test could never change it."
  );
}

/** Names HyperFormula did not recognize when it returned `#NAME?` (functions first, then defined names). */
function unrecognized(formula: string, hf: HfInstance, definedNames: ReadonlySet<string>): string[] {
  const functions = calledFunctions(formula).filter((name) => !engineHasFunction(name));
  let names: string[] = [];
  try {
    names = hf.getNamedExpressionsFromFormula(`=${engineFormula(formula)}`).filter((name) => !definedNames.has(name.toLowerCase()));
  } catch {
    // Unparsable text has no names to report.
  }
  return [...new Set([...functions, ...names])];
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
      names = this.hf.getNamedExpressionsFromFormula(`=${engineFormula(formula)}`);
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

  const definedNames = new Set(["true", "false", ...model.namedRanges.map((named) => named.name.toLowerCase())]);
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

      // A cell fed by a cell that is never evaluated cannot be checked either: it is Unsupported too,
      // naming the root cells, so it is never presented as plain Verified.
      const precedents = upstream(key);
      if (precedents.length > 0) {
        entries.push({
          ref: cell.ref,
          label: "Unsupported",
          formula: cell.formula,
          excelValue: cell.cached,
          engineValue: undefined,
          dependsOnUnsupported: precedents,
          reason: dependsReason(precedents),
        });
        continue;
      }

      const address = index.address(cell);
      // `address` is always defined: buildParityInstance adds one HF sheet per model sheet.
      const raw = address === undefined ? null : hf.getCellValue(address);
      const engineValue: CellScalar = toScalar(raw);
      const cycle = raw instanceof DetailedCellError && raw.type === ErrorType.CYCLE;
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
          reason: "The file stores no cached Excel value to compare with the HyperFormula result.",
        });
        continue;
      }

      const equal = scalarEqual(excelValue, engineValue);
      let sentence = !equal
        ? `HyperFormula returns ${formatScalar(engineValue)} but Excel cached ${formatScalar(excelValue)}.`
        : absDelta !== undefined && absDelta > 0
          ? `HyperFormula matches Excel's cached value within numeric tolerance (difference ${absDelta}).`
          : "HyperFormula matches Excel's cached value.";
      if (!equal && cycle) {
        sentence =
          `This cell is part of a circular reference (a loop). Excel saved ${formatScalar(excelValue)} from its last ` +
          "iteration; DreadSheet does not iterate loops, so it cannot recompute this value.";
      }
      if (!equal && typeof engineValue === "object" && engineValue?.code === "#NAME?") {
        const unknown = unrecognized(cell.formula, hf, definedNames);
        if (unknown.length > 0) {
          sentence =
            `HyperFormula returns #NAME? because it does not recognize ${joinList(unknown)}, but Excel cached ${formatScalar(excelValue)}. ` +
            "If the name comes from an add-in, DreadSheet cannot evaluate it.";
        }
      }
      entries.push({
        ref: cell.ref,
        label: equal ? "Verified" : "Divergent",
        formula: cell.formula,
        excelValue,
        engineValue,
        ...numeric,
        reason: sentence,
      });
    }
  }
  return entries;
}
