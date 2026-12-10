/**
 * CLI_Runner (Requirement 16): runs the whole core pipeline over the
 * Fixture_Set and exits 0 only when every check passes.
 *
 *   load -> Trust_Ledger labels vs `expectedLabel` -> instant scan (loops,
 *   merged traps, lost leading zeros) -> Stub_Translator rules ->
 *   fuzz (seed 4242) -> planted failure -> patch -> verify -> export -> reload
 *
 * This is the only module that reads the disk; the core gets each workbook as
 * an `ArrayBuffer`. Every FuzzJobConfig given to the Fuzz_Engine and the
 * Patch_Verifier uses DETERMINISTIC_TIME_LIMIT_MS and the clock is fixed, so
 * stdout holds no timings, paths, or other run-varying text: two runs on
 * unchanged fixtures print the same bytes (Requirement 16.12). Stack traces
 * of thrown core calls go to stderr.
 *
 * Usage: npm run stub   (tsx tools/run-dreadsheet.ts --mode stub)
 */
import { readFile } from "node:fs/promises";
import path from "node:path";
import { parseArgs } from "node:util";
import type { Clock } from "../src/core/clock";
import {
  type CellKey,
  type CellRef,
  type CellScalar,
  DEMO_SEED,
  type EarsOperand,
  type EarsRuleAst,
  type FuzzAssignment,
  type FuzzDomain,
  type FuzzFailureReport,
  type FuzzInput,
  type FuzzJobConfig,
  type InstantScanCounts,
  type PatchProposal,
  TRUST_LABELS,
  type WorkbookCell,
  type WorkbookModel,
} from "../src/core/contracts";
import { compileRules, printRule, stubTranslator, translateRules } from "../src/core/ears-compiler";
import { DETERMINISTIC_TIME_LIMIT_MS, isFuzzPreError, runFuzzJob } from "../src/core/fuzz-engine";
import { type HfInstance, toScalar } from "../src/core/hf-parity";
import { runInstantScan } from "../src/core/instant-scan";
import { isPatchVerifyError, synthesizePatch, verifyPatch } from "../src/core/patch-verifier";
import { scanFormula } from "../src/core/preflight-scanner";
import { scalarEqual } from "../src/core/scalar";
import { isLoadError, type LoadResult, loadWorkbook } from "../src/core/workbook-adapter";
import { exportPatched, isExportError } from "../src/core/xlsx-exporter";
import { FIXTURE_SPECS, type FixtureSpec } from "./fixtures-spec";

const USAGE = "Usage: tsx tools/run-dreadsheet.ts --mode stub";
const FIXTURES_DIR = path.resolve(process.cwd(), "fixtures");
const FIXED_TIME = "1970-01-01T00:00:00.000Z";
const fixedClock: Clock = () => FIXED_TIME;
/** Fuzz runs per rule. The Patch_Verifier adds its own 200 fresh runs (VERIFY_NUM_RUNS). */
const NUM_RUNS = 200;

// ---------------------------------------------------------------------------
// Fuzz plans: input domains and the planted failure of each fixture
// ---------------------------------------------------------------------------

type Domains = readonly (readonly [target: string, domain: FuzzDomain])[];

interface PlantedFailure {
  /** Defined name of the rule subject that must fail. */
  readonly subject: string;
  /** The planted defect, as printed in the check. */
  readonly condition: string;
  /** Whether a counterexample shows the defect; `value` reads a fuzzed input by defined name. */
  readonly holds: (value: (name: string) => number | undefined) => boolean;
}

interface FixturePlan {
  /** Fuzzed value cells, by defined name or `Sheet!A1`. */
  readonly domains: Domains;
  /** Absent when every rule of the fixture must pass. */
  readonly planted?: PlantedFailure;
  /** A cell holding INDIRECT: must be `Unsupported`, and no INDIRECT may reach HyperFormula (Req 16.7). */
  readonly indirectCell?: CellKey;
}

const cents = (minCents: number, maxCents: number): FuzzDomain => ({ kind: "cents", minCents, maxCents });
const integer = (min: number, max: number): FuzzDomain => ({ kind: "integer", min, max });

/**
 * Same domains as `tests/unit/patch-verifier.test.ts` and `xlsx-exporter.test.ts`,
 * which reach every planted failure with seed 4242 and verify the patches.
 */
const PLANS: ReadonlyMap<string, FixturePlan> = new Map<string, FixturePlan>([
  [
    "saas-runway.xlsx",
    {
      domains: [
        ["Revenue", cents(0, 100_000_000)],
        ["OpEx", cents(0, 100_000_000)],
      ],
      planted: {
        subject: "RunwayMonths",
        condition: "Revenue = OpEx",
        holds: (value) => value("Revenue") !== undefined && value("Revenue") === value("OpEx"),
      },
    },
  ],
  [
    "unit-margin.xlsx",
    {
      // With seed 4242, [0, 1000] draws Returns = UnitsSold at run 16.
      domains: [
        ["UnitsSold", integer(0, 1000)],
        ["Returns", integer(0, 1000)],
      ],
      planted: {
        subject: "MarginPerNetUnit",
        condition: "Returns = UnitsSold",
        holds: (value) => value("Returns") !== undefined && value("Returns") === value("UnitsSold"),
      },
    },
  ],
  [
    "loan-irr.xlsx",
    {
      // AnnualRate in whole percent: a `rate` double domain also draws tiny positive rates,
      // where HyperFormula 3.5 PMT returns #NUM!, so the TermMonths guard would not verify.
      domains: [
        ["Principal", cents(100_000, 100_000_000)],
        ["AnnualRate", cents(0, 25)],
        ["TermMonths", integer(0, 360)],
      ],
      planted: {
        subject: "Payment",
        condition: "TermMonths = 0",
        holds: (value) => value("TermMonths") === 0,
      },
    },
  ],
  [
    "kiro-demo-excelsheet.xlsx",
    {
      // This is the presentation fixture. These domains deterministically show
      // both independent failures with the fixed demo seed, then permit the
      // PMT and IRR guards to be verified and exported together.
      domains: [
        ["Principal", cents(100_000, 100_000_000)],
        ["AnnualRate", cents(0, 25)],
        ["TermMonths", integer(0, 360)],
      ],
      planted: {
        subject: "Payment",
        condition: "TermMonths = 0",
        holds: (value) => value("TermMonths") === 0,
      },
    },
  ],
  [
    "ugly-edge-cases.xlsx",
    {
      // Cents, not doubles: HyperFormula 3.5 reads back NaN for |x| < 1e-295.
      domains: ["Edge!B3", "Edge!B4", "Edge!B5", "Edge!B6"].map((key) => [key, cents(-100_000, 100_000)] as const),
      indirectCell: "Edge!D2",
    },
  ],
]);

// ---------------------------------------------------------------------------
// Output and checks
// ---------------------------------------------------------------------------

type ScanTotals = { -readonly [K in keyof InstantScanCounts]: number };

interface Tally {
  passed: number;
  readonly failed: string[];
  /** Instant-scan findings summed over the fixtures. */
  readonly scan: ScanTotals;
}

type Check = (name: string, ok: boolean, detail?: string) => boolean;

function out(line = ""): void {
  console.log(line);
}

function plural(count: number, noun: string): string {
  return `${count} ${noun}${count === 1 ? "" : "s"}`;
}

function show(value: CellScalar | FuzzAssignment | undefined): string {
  return value === undefined ? "(none)" : JSON.stringify(value);
}

/** Prints `value` as indented JSON under `label`. */
function block(label: string, value: unknown): void {
  out(`  ${label}:`);
  for (const line of JSON.stringify(value, null, 2).split("\n")) out(`    ${line}`);
}

/** A check bound to one fixture. A failed check names the fixture (Requirement 16.11). */
function checker(tally: Tally, fixture: string): Check {
  return (name, ok, detail) => {
    if (ok) {
      tally.passed++;
      out(`  ok   ${name}`);
      return true;
    }
    const line = `${fixture}: ${name}${detail === undefined ? "" : ` (${detail})`}`;
    tally.failed.push(line);
    out(`  FAIL ${line}`);
    return false;
  };
}

// ---------------------------------------------------------------------------
// Workbook lookups
// ---------------------------------------------------------------------------

function refKey(ref: CellRef): CellKey {
  return `${ref.sheet}!${ref.address}`;
}

function isCellKey(text: string): text is CellKey {
  return text.includes("!");
}

/** Key of a defined name that points at one cell, e.g. `Runway!$B$5` -> `Runway!B5`. */
function definedNameKey(model: WorkbookModel, name: string): CellKey | undefined {
  const range = model.namedRanges.find((named) => named.name === name)?.range;
  if (range === undefined) return undefined;
  const bang = range.lastIndexOf("!");
  if (bang < 0) return undefined;
  const rawSheet = range.slice(0, bang);
  const quoted = rawSheet.length >= 2 && rawSheet.startsWith("'") && rawSheet.endsWith("'");
  const sheet = quoted ? rawSheet.slice(1, -1).replace(/''/g, "'") : rawSheet;
  const address = range.slice(bang + 1).replace(/\$/g, "").toUpperCase();
  return /^[A-Z]{1,3}[1-9]\d*$/.test(address) ? `${sheet}!${address}` : undefined;
}

/** Key of a plan target: a defined name or `Sheet!A1`. */
function targetKey(model: WorkbookModel, target: string): CellKey | undefined {
  return definedNameKey(model, target) ?? (isCellKey(target) ? target : undefined);
}

function operandKey(model: WorkbookModel, operand: EarsOperand): CellKey | undefined {
  if (operand.kind === "cell") return refKey(operand.ref);
  if (operand.kind === "name") return definedNameKey(model, operand.name);
  return undefined;
}

function cellsByKey(model: WorkbookModel): Map<CellKey, WorkbookCell> {
  return new Map(model.sheets.flatMap((sheet) => sheet.cells.map((cell) => [refKey(cell.ref), cell] as const)));
}

function sameCached(a: CellScalar | undefined, b: CellScalar | undefined): boolean {
  if (a === undefined || b === undefined) return a === b;
  return scalarEqual(a, b);
}

/** Value of `ref` in `hf`. Call only after every `hf.batch()` has returned. */
function hfValue(hf: HfInstance, ref: CellRef): CellScalar | undefined {
  const sheet = hf.getSheetId(ref.sheet);
  if (sheet === undefined) return undefined;
  return toScalar(hf.getCellValue({ sheet, row: ref.row - 1, col: ref.col - 1 }));
}

function a1(row: number, col: number): string {
  let letters = "";
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  return `${letters}${row + 1}`;
}

/** Every cell formula and named expression in `hf` that calls INDIRECT. Empty when none reached HyperFormula. */
function indirectCalls(hf: HfInstance): string[] {
  const callsIndirect = (formula: string): boolean =>
    scanFormula(formula.replace(/^=/, ""))?.unsupportedFunctions.includes("INDIRECT") === true;
  const found: string[] = [];
  for (const name of hf.getSheetNames()) {
    const sheet = hf.getSheetId(name);
    if (sheet === undefined) continue;
    const { width, height } = hf.getSheetDimensions(sheet);
    for (let row = 0; row < height; row++) {
      for (let col = 0; col < width; col++) {
        const formula = hf.getCellFormula({ sheet, row, col });
        if (formula !== undefined && callsIndirect(formula)) found.push(`${name}!${a1(row, col)} ${formula}`);
      }
    }
  }
  for (const named of hf.getAllNamedExpressionsSerialized()) {
    if (typeof named.expression === "string" && callsIndirect(named.expression)) {
      found.push(`name ${named.name} ${named.expression}`);
    }
  }
  return found;
}

// ---------------------------------------------------------------------------
// Pipeline steps
// ---------------------------------------------------------------------------

async function readFixture(fileName: string): Promise<ArrayBuffer> {
  const file = await readFile(path.join(FIXTURES_DIR, fileName));
  // A fresh ArrayBuffer: Node Buffers can be views into a shared pool.
  const bytes = new ArrayBuffer(file.byteLength);
  new Uint8Array(bytes).set(file);
  return bytes;
}

/** Requirement 16.3: every `expectedLabel` in `tools/fixtures-spec.ts`. */
function checkLedger(spec: FixtureSpec, loaded: LoadResult, check: Check): void {
  const counts = TRUST_LABELS.map((label) => `${label} ${loaded.ledger.filter((e) => e.label === label).length}`);
  out(`  ledger: ${loaded.ledger.length} formula cells (${counts.join(", ")})`);
  const byKey = new Map(loaded.ledger.map((entry) => [refKey(entry.ref), entry]));
  for (const sheet of spec.sheets) {
    for (const cell of sheet.cells) {
      if (cell.expectedLabel === undefined) continue;
      const key: CellKey = `${sheet.name}!${cell.address}`;
      const entry = byKey.get(key);
      const detail = entry === undefined ? "no ledger entry" : `labeled ${entry.label}: ${entry.reason}`;
      const formula = cell.formula === undefined ? "" : ` ${cell.formula}`;
      check(`ledger ${key}${formula} is ${cell.expectedLabel}`, entry?.label === cell.expectedLabel, detail);
    }
  }
}

/** Requirement 16.7: the INDIRECT cell is Unsupported and HyperFormula holds no INDIRECT call. */
function checkIndirectLabel(loaded: LoadResult, key: CellKey, check: Check): void {
  const entry = loaded.ledger.find((e) => refKey(e.ref) === key);
  check(
    `${key} is Unsupported for INDIRECT, with no engine value`,
    entry?.label === "Unsupported" &&
      entry.unsupportedFunctions?.includes("INDIRECT") === true &&
      entry.engineValue === undefined,
    entry === undefined ? "no ledger entry" : `${entry.label}, engine value ${show(entry.engineValue)}`,
  );
}

function checkNoIndirect(loaded: LoadResult, when: string, check: Check): void {
  const calls = indirectCalls(loaded.hf);
  check(`HyperFormula holds no INDIRECT call ${when}`, calls.length === 0, calls.join("; "));
}

function scanCounts(counts: InstantScanCounts): string {
  return [
    plural(counts.loops, "loop"),
    plural(counts.mergedTraps, "merged trap"),
    plural(counts.lostLeadingZeros, "lost-leading-zeros column"),
  ].join(", ");
}

/** Structural diagnostics on load, before any rule exists. The scan must not change the model or the HF_Instance. */
function instantScan(loaded: LoadResult, totals: ScanTotals, check: Check): void {
  const state = (): string =>
    JSON.stringify([loaded.model, loaded.hf.getAllSheetsSerialized(), loaded.hf.getAllNamedExpressionsSerialized()]);
  const before = state();
  const report = runInstantScan(loaded.model, loaded.hf);
  out(`  instant scan: ${scanCounts(report.counts)}`);
  for (const loop of report.loops) {
    out(`    loop ${loop.id}: ${loop.chainText}${loop.isPossibleLoop ? " (possible loop: IF/IFS/IFERROR/SWITCH)" : ""}`);
  }
  for (const trap of report.mergedTraps) out(`    merged trap ${trap.id}: table header row ${trap.headerRow}`);
  for (const finding of report.lostLeadingZeros) out(`    lost leading zeros ${finding.id}: ${finding.reason}`);
  totals.loops += report.counts.loops;
  totals.mergedTraps += report.counts.mergedTraps;
  totals.lostLeadingZeros += report.counts.lostLeadingZeros;
  check("instant scan leaves the WorkbookModel and the HF_Instance unchanged", state() === before);
}

function printFailure(failure: FuzzFailureReport, rule: EarsRuleAst | undefined): void {
  out(`  failure ${failure.ruleId}: ${rule === undefined ? "(rule not in job)" : printRule(rule)}`);
  if (failure.errorMessage !== undefined) out(`    message: ${failure.errorMessage}`);
  out(`    counterexample: ${show(failure.counterexample)}`);
  out(`    observed: ${JSON.stringify(failure.observed)}`);
  out(`    precedents: ${failure.precedents.join(" -> ")}`);
  out(`    replay token: ${JSON.stringify({ seed: failure.seed, path: failure.path })}`);
  out(`    shrink spine: ${plural(failure.shrinkTrace.length, "step")}, numShrinks ${failure.numShrinks}`);
  for (const step of failure.shrinkTrace) {
    out(`      ${step.depth} ${step.failed ? "failed" : "passed"} ${show(step.assignment)}`);
  }
}

/** Requirement 15.6 and 15.7 on the reloaded export. */
function checkReload(original: WorkbookModel, reloaded: LoadResult, patches: readonly PatchProposal[], check: Check): void {
  const before = cellsByKey(original);
  const after = cellsByKey(reloaded.model);
  const patched = new Set(patches.map((patch) => refKey(patch.target)));

  for (const patch of patches) {
    const key = refKey(patch.target);
    const cell = after.get(key);
    check(`Req 15.6: reloaded ${key} formula is ${patch.afterFormula}`, cell?.formula === patch.afterFormula, `formula ${cell?.formula ?? "(none)"}`);
    // The HF_Instance value: HyperFormula's recomputation of the patched workbook.
    const engine = hfValue(reloaded.hf, patch.target);
    check(
      `Req 15.6: reloaded ${key} cached ${show(cell?.cached)} equals the HyperFormula value ${show(engine)}`,
      cell?.cached !== undefined && engine !== undefined && scalarEqual(cell.cached, engine),
    );
  }

  const problems: string[] = [];
  const missing = [...before.keys()].filter((key) => !after.has(key));
  const added = [...after.keys()].filter((key) => !before.has(key));
  if (missing.length > 0) problems.push(`missing ${missing.join(", ")}`);
  if (added.length > 0) problems.push(`added ${added.join(", ")}`);
  let unchanged = 0;
  for (const [key, cell] of before) {
    const now = after.get(key);
    if (patched.has(key) || now === undefined) continue;
    if (now.formula !== cell.formula) problems.push(`${key} formula ${now.formula ?? "(none)"}, was ${cell.formula ?? "(none)"}`);
    else if (!sameCached(now.cached, cell.cached)) problems.push(`${key} cached ${show(now.cached)}, was ${show(cell.cached)}`);
    else unchanged++;
  }
  check(`Req 15.7: all ${unchanged} non-patched cells keep their formula and cached value`, problems.length === 0, problems.join("; "));

  const sameNames = JSON.stringify(reloaded.model.namedRanges) === JSON.stringify(original.namedRanges);
  const sheetsBefore = original.sheets.map((sheet) => sheet.name);
  const sheetsAfter = reloaded.model.sheets.map((sheet) => sheet.name);
  const sameSheets = JSON.stringify(sheetsAfter) === JSON.stringify(sheetsBefore);
  check(
    `Req 15.7: ${original.namedRanges.length} named ranges and sheet names [${sheetsBefore.join(", ")}] unchanged`,
    sameNames && sameSheets,
    `named ranges ${JSON.stringify(reloaded.model.namedRanges)}, sheets [${sheetsAfter.join(", ")}]`,
  );
}

/**
 * Patches the planted subject, verifies the patch with the job's seed and
 * time limit, exports it in memory, and reloads the bytes (Req 16.8, 16.9).
 */
async function patchVerifyExport(
  bytes: ArrayBuffer,
  loaded: LoadResult,
  config: FuzzJobConfig,
  subjectKey: CellKey,
  failures: readonly FuzzFailureReport[],
  check: Check,
): Promise<void> {
  const { model, ledger } = loaded;
  const synthesis = synthesizePatch(model, ledger, failures, config.rules);
  if ("reason" in synthesis) {
    check(`Patch_Synthesizer proposes a patch for ${subjectKey}`, false, synthesis.reason);
    return;
  }
  const patch = synthesis.patch;
  block("patch proposal", patch);

  // Every rule in a verification config must pass on the patched workbook: the rules of this cell.
  const rules = config.rules.filter((rule) => operandKey(model, rule.subject) === subjectKey);
  const ruleIds = rules.map((rule) => rule.id).join(", ");
  const verifyConfig: FuzzJobConfig = { ...config, rules };
  const receipt = await verifyPatch(model, patch, verifyConfig, fixedClock);
  if (isPatchVerifyError(receipt)) {
    const name =
      receipt.code === "INTERRUPTED"
        ? `verification of ${patch.patchId} (rules ${ruleIds}) finished within the time limit`
        : `Patch_Verifier issues a receipt for ${patch.patchId}`;
    check(name, false, `${receipt.code}: ${receipt.message}`);
    return;
  }
  if (!receipt.passed) {
    block("verification receipt", receipt);
    const remaining = receipt.remainingFailure;
    const detail = remaining === undefined ? undefined : `rule ${remaining.ruleId} still fails at ${show(remaining.counterexample)}`;
    check(`receipt for ${patch.patchId} has passed: true`, false, detail);
    return;
  }
  check(`receipt for ${patch.patchId} passed: Fix_Property and Preservation_Property, rules ${ruleIds}`, true);

  const exported = await exportPatched(bytes, model, [{ patch, receipt }]);
  if (isExportError(exported)) {
    block("verification receipt", receipt);
    check("Xlsx_Exporter writes the patched workbook", false, `${exported.code}: ${exported.message}`);
    return;
  }
  // The receipt as the exporter returns it: the Patch_Verifier's receipt plus patchedSha256.
  block("verification receipt", exported.receipts[0]);
  check("Xlsx_Exporter wrote the patched workbook in memory", true);

  const reloaded = await loadWorkbook(exported.bytes, model.fileName);
  if (isLoadError(reloaded)) {
    check("the patched workbook reloads", false, `${reloaded.code}: ${reloaded.message}`);
    return;
  }
  try {
    checkReload(model, reloaded, [patch], check);
  } finally {
    reloaded.hf.destroy();
  }
}

async function auditFixture(
  spec: FixtureSpec,
  plan: FixturePlan,
  bytes: ArrayBuffer,
  loaded: LoadResult,
  totals: ScanTotals,
  check: Check,
): Promise<void> {
  const { model, ledger, hf } = loaded;
  out(
    `  loaded: ${plural(model.sheets.length, "sheet")}, ${plural(model.nonEmptyCellCount, "non-empty cell")}, ` +
      `${plural(model.formulaCount, "formula")}`,
  );
  checkLedger(spec, loaded, check);
  if (plan.indirectCell !== undefined) {
    checkIndirectLabel(loaded, plan.indirectCell, check);
    checkNoIndirect(loaded, "after loading", check);
  }
  instantScan(loaded, totals, check);

  // Rules from the Stub_Translator (Requirement 16.2).
  const compiled = compileRules(translateRules(model.fileName, model, stubTranslator), model, ledger);
  if ("error" in compiled) {
    const { source, offset, message } = compiled.error;
    check("Stub_Translator rules compile", false, `"${source}" at offset ${offset}: ${message}`);
    return;
  }
  out("  rules (Stub_Translator):");
  for (const ast of compiled.asts) out(`    ${ast.id} ${printRule(ast)}`);

  const inputs: FuzzInput[] = [];
  const cells = cellsByKey(model);
  for (const [target, domain] of plan.domains) {
    const key = targetKey(model, target);
    const cell = key === undefined ? undefined : cells.get(key);
    if (cell === undefined) {
      check(`fuzz input ${target} is a cell of the workbook`, false);
      return;
    }
    inputs.push({ ref: cell.ref, domain });
  }

  const config: FuzzJobConfig = {
    jobId: `stub-${path.basename(model.fileName, ".xlsx")}`,
    mode: "demo",
    seed: DEMO_SEED,
    numRuns: NUM_RUNS,
    timeLimitMs: DETERMINISTIC_TIME_LIMIT_MS,
    inputs,
    rules: compiled.asts,
  };
  out(`  fuzz job ${config.jobId}: mode ${config.mode}, seed ${config.seed}, numRuns ${config.numRuns}, timeLimitMs ${config.timeLimitMs}`);
  for (const [i, input] of inputs.entries()) {
    const key = refKey(input.ref);
    const target = plan.domains[i][0];
    out(`    input ${key}${target === key ? "" : ` (${target})`} ${JSON.stringify(input.domain)}`);
  }

  const summary = runFuzzJob(model, hf, ledger, config, fixedClock);
  if (isFuzzPreError(summary)) {
    check("Fuzz_Engine accepts the job", false, `${summary.code}: ${summary.message}`);
    return;
  }
  const failedIds = summary.failures.map((failure) => failure.ruleId);
  out(
    `  fuzz result: ${plural(summary.runsCompleted, "run")}, passed [${summary.passedRuleIds.join(", ")}], ` +
      `failed [${failedIds.join(", ")}], interrupted ${summary.interrupted}`,
  );
  check(`fuzz seed is ${DEMO_SEED}`, summary.seed === DEMO_SEED, `seed ${summary.seed}`);

  // Requirement 16.15, 16.16: an interrupted rule is in neither passedRuleIds nor failures.
  const settled = new Set([...summary.passedRuleIds, ...failedIds]);
  const interrupted = config.rules.filter((rule) => !settled.has(rule.id));
  for (const rule of interrupted) {
    check(`rule ${rule.id} finished within the time limit`, false, `interrupted after ${config.timeLimitMs} ms: ${printRule(rule)}`);
  }
  if (interrupted.length === 0) {
    // A failure whose shrinking was cut short is in `failures`, but its counterexample depends on timing.
    const detail = `the time limit cut shrinking short for one of rules ${failedIds.join(", ")}`;
    check("no rule was interrupted by the time limit", !summary.interrupted, detail);
  }
  if (plan.indirectCell !== undefined) checkNoIndirect(loaded, "after fuzzing", check);

  const ruleById = new Map(config.rules.map((rule) => [rule.id, rule]));
  for (const failure of summary.failures) printFailure(failure, ruleById.get(failure.ruleId));

  const subjectOf = (failure: FuzzFailureReport): CellKey | undefined => {
    const rule = ruleById.get(failure.ruleId);
    return rule === undefined ? undefined : operandKey(model, rule.subject);
  };

  const planted = plan.planted;
  if (planted === undefined) {
    check(
      "every rule passes",
      failedIds.length === 0 && summary.passedRuleIds.length === config.rules.length,
      `passed [${summary.passedRuleIds.join(", ")}], failed [${failedIds.join(", ")}]`,
    );
    return;
  }
  const subjectKey = definedNameKey(model, planted.subject);
  if (subjectKey === undefined) {
    check(`${planted.subject} is a defined name for one cell`, false);
    return;
  }
  const onSubject = summary.failures.filter((failure) => subjectOf(failure) === subjectKey);
  const elsewhere = summary.failures.filter((failure) => subjectOf(failure) !== subjectKey);
  check(
    `every failing rule is on ${planted.subject} (${subjectKey})`,
    elsewhere.length === 0,
    `unexpected failures: ${elsewhere.map((failure) => `${failure.ruleId} on ${subjectOf(failure) ?? "?"}`).join(", ")}`,
  );
  const showsDefect = (failure: FuzzFailureReport): boolean =>
    planted.holds((name) => {
      const key = definedNameKey(model, name);
      return key === undefined ? undefined : failure.counterexample[key];
    });
  const matching = onSubject.filter(showsDefect).map((failure) => failure.ruleId);
  check(
    `${planted.subject} fails with ${planted.condition}${matching.length > 0 ? ` (rules ${matching.join(", ")})` : ""}`,
    matching.length > 0,
    onSubject.length === 0
      ? `no failure on ${subjectKey}`
      : `counterexamples ${onSubject.map((failure) => `${failure.ruleId} ${show(failure.counterexample)}`).join(", ")}`,
  );
  if (onSubject.length > 0) await patchVerifyExport(bytes, loaded, config, subjectKey, onSubject, check);
}

async function runFixture(spec: FixtureSpec, tally: Tally): Promise<void> {
  const fixture = spec.fileName;
  const check = checker(tally, fixture);
  out(`== ${fixture}`);
  const plan = PLANS.get(fixture);
  if (plan === undefined) {
    check("has a fuzz plan in tools/run-dreadsheet.ts", false);
    return;
  }
  let bytes: ArrayBuffer;
  try {
    bytes = await readFixture(fixture);
  } catch (error) {
    const code = error instanceof Error && "code" in error ? String(error.code) : "read error";
    check("fixture file is readable", false, code);
    return;
  }
  let loaded: LoadResult | undefined;
  try {
    const result = await loadWorkbook(bytes, fixture);
    if (isLoadError(result)) {
      check("Workbook_Adapter loads the fixture", false, `${result.code}: ${result.message}`);
      return;
    }
    loaded = result;
    await auditFixture(spec, plan, bytes, loaded, tally.scan, check);
  } catch (error) {
    // Requirement 16.11: a thrown core call is a failed check. The stack goes to stderr, off the compared stdout.
    check("no core call throws", false, error instanceof Error ? error.message : String(error));
    console.error(error);
  } finally {
    loaded?.hf.destroy();
  }
}

function parseMode(argv: readonly string[]): string | undefined {
  try {
    const { values } = parseArgs({ args: [...argv], options: { mode: { type: "string" } }, strict: true });
    return values.mode;
  } catch {
    return undefined;
  }
}

async function main(): Promise<void> {
  const mode = parseMode(process.argv.slice(2));
  if (mode !== "stub") {
    console.error(`${USAGE}\nOnly --mode stub is supported.`);
    process.exitCode = 2;
    return;
  }

  out(`DreadSheet CLI_Runner --mode stub`);
  out(`seed ${DEMO_SEED}, timeLimitMs ${DETERMINISTIC_TIME_LIMIT_MS}, clock ${FIXED_TIME}, ${FIXTURE_SPECS.length} fixtures`);
  const tally: Tally = { passed: 0, failed: [], scan: { loops: 0, mergedTraps: 0, lostLeadingZeros: 0 } };
  for (const spec of FIXTURE_SPECS) {
    out();
    await runFixture(spec, tally);
  }

  out();
  out(`== summary`);
  out(`instant scan: ${scanCounts(tally.scan)} across ${plural(FIXTURE_SPECS.length, "fixture")}`);
  out(`${tally.passed} checks passed, ${tally.failed.length} failed`);
  for (const line of tally.failed) out(`FAIL ${line}`);
  process.exitCode = tally.failed.length === 0 ? 0 : 1;
}

main().catch((error: unknown) => {
  out(`FAIL runner: ${error instanceof Error ? error.message : String(error)}`);
  console.error(error);
  process.exitCode = 1;
});
