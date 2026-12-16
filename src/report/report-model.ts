/**
 * The Audit Sign-Off Report as data (Phase 2 item 1): everything the PDF
 * prints, worked out from the audit the worker already ran and the receipts it
 * already issued. No React, no drawing, nothing recalculated here, so a test
 * can compare each figure with its source (tests/unit/sign-off-report.test.ts).
 *
 * The model is plain data of modest size: Batch mode keeps one per file after
 * the workbook itself is closed.
 */
import {
  type CellKey,
  CONTRACTS_VERSION,
  type EngineVersions,
  type InstantScanReport,
  type OmittedPart,
  type PatchProposal,
  type TrustLabel,
  type VerificationReceipt,
} from "@/core/contracts";
import { omittedPartText } from "@/core/export-loss";
import type { LinkReport } from "@/core/link-finder";
import type { CompiledRule, CutShort, PatchCandidate, ResponseOf, RuleOutcome, RuleSpec } from "@/worker/protocol";
import { auditVerdict, isOriginRuleId, isVerified, nameRules, patchCoverage, provenRuleIds, trustDisplay, verifyFailureText, withOriginRules } from "@/components/audit-state";
import { formatCount, formatMonotonicDrop, formatScalar } from "@/components/format";
import { cellName, cellTitle, describeRule } from "@/components/labels";
import type { VerifyState } from "@/components/types";
import type { WorkbookView } from "@/components/workbook-view";

/** A rule as the workspace holds it: the ones turned off are in the report too, as not run. */
export interface ReportRuleInput {
  readonly spec: RuleSpec;
  readonly compiled: CompiledRule;
  readonly enabled: boolean;
}

/** The last download of the fixed workbook, when it still matches the audit on screen. */
export interface ReportDownload {
  readonly fileName: string;
  readonly byteLength: number;
  readonly receipts: readonly VerificationReceipt[];
}

export interface ReportInput {
  readonly view: WorkbookView;
  readonly scan: InstantScanReport;
  readonly links?: LinkReport;
  /** Scan findings the analyst marked as intentional, by id. */
  readonly intentional?: ReadonlySet<string>;
  readonly rules: readonly ReportRuleInput[];
  readonly result: Omit<ResponseOf<"FUZZ_DONE">, "type" | "requestId">;
  readonly verifications: ReadonlyMap<string, VerifyState>;
  /** Cells whose last check stopped before enough tests held, so their fixes are not proven. */
  readonly cutShort?: readonly CutShort[];
  readonly download?: ReportDownload;
  /** When the report was made (ISO-8601). */
  readonly generatedAt: string;
  /** "Priya Shah, licence F-001". */
  readonly licensedTo?: string;
}

/** How a line reads at a glance; the PDF also says it in words. */
export type ReportTone = "good" | "bad" | "open" | "plain";

export interface ReportRule {
  readonly id: string;
  readonly text: string;
  readonly source: "Suggested" | "Added by you";
  readonly result: string;
  readonly tone: ReportTone;
  /** Tests run, as text: "10,000" or "312 of 10,000". */
  readonly tests: string;
  readonly note?: string;
}

export interface ReportFormula {
  readonly cell: CellKey;
  readonly before: string;
  readonly after: string;
}

export interface ReportFinding {
  readonly title: string;
  readonly status: string;
  readonly tone: ReportTone;
  /** The broken rules, as sentences with their ids. */
  readonly rules: readonly string[];
  /** The failing example: each changed input, then what went wrong. */
  readonly example?: { readonly changes: readonly string[]; readonly outcome: string };
  readonly formula?: ReportFormula;
  /** The receipt that covers the fix, by its number in this report. */
  readonly receipt?: number;
  readonly notes: readonly string[];
}

export interface ReportReceipt {
  readonly number: number;
  readonly patchId: string;
  readonly cell: CellKey;
  readonly passed: boolean;
  readonly seed: number;
  readonly numRuns: number;
  readonly ruleIds: readonly string[];
  readonly cellsWritten: number;
  readonly copiesTested: readonly CellKey[];
  readonly loadedErrorsFixed: number;
  readonly sourceSha256: string;
  readonly patchedSha256?: string;
  readonly createdAt: string;
  readonly engines: EngineVersions;
  readonly omitted: readonly string[];
  readonly failure?: string;
}

export interface AuditReport {
  readonly generatedAt: string;
  readonly licensedTo?: string;
  readonly headline: string;
  readonly tone: ReportTone;
  /** One or two sentences under the headline. */
  readonly summary: readonly string[];
  readonly file: {
    readonly name: string;
    readonly byteLength: number;
    readonly sha256: string;
    readonly sheets: readonly string[];
    readonly cells: number;
    readonly formulas: number;
    readonly inputs: number;
    /** Cells changed in DreadSheet before the audit ran. */
    readonly edits: number;
  };
  readonly download?: { readonly name: string; readonly byteLength: number; readonly sha256: string };
  readonly contractsVersion: string;
  readonly engines: EngineVersions;
  readonly seed: number;
  readonly plannedTests: number;
  readonly testsRun: number;
  readonly parity: readonly { readonly label: string; readonly count: number }[];
  readonly parityNotes: readonly string[];
  readonly scan: readonly string[];
  /** What a copy written by DreadSheet leaves out, in words; empty when it keeps everything. */
  readonly omitted: readonly { readonly text: string; readonly parts: readonly string[] }[];
  readonly rules: readonly ReportRule[];
  readonly findings: readonly ReportFinding[];
  readonly receipts: readonly ReportReceipt[];
  /** Figures for one row of the Batch summary. */
  readonly totals: {
    readonly rules: number;
    readonly held: number;
    readonly broke: number;
    readonly fixed: number;
    readonly unchecked: number;
    /** Broken cells where the fix held so far, but its last check stopped before enough tests counted. */
    readonly cutShort: number;
    /** Formula cells the engine cannot calculate, so they were not tested. */
    readonly unsupported: number;
    readonly scanFindings: number;
    readonly externalLinks: number;
  };
}

/** Cells a line lists before "and N more". */
const MAX_CELLS_LISTED = 8;

function keyOf(ref: { readonly sheet: string; readonly address: string }): CellKey {
  return `${ref.sheet}!${ref.address}`;
}

function counted(count: number, one: string, many = `${one}s`): string {
  return `${formatCount(count)} ${count === 1 ? one : many}`;
}

function cellList(cells: readonly string[]): string {
  const shown = cells.slice(0, MAX_CELLS_LISTED);
  return cells.length > shown.length ? `${shown.join(", ")}, and ${formatCount(cells.length - shown.length)} more` : shown.join(", ");
}

/** The fix of a candidate with a passing receipt, else the one tried last, else the proposal. */
function shownPatch(candidate: PatchCandidate, verifications: ReadonlyMap<string, VerifyState>): PatchProposal | undefined {
  const options = [candidate.patch, candidate.singlePatch].filter((patch) => patch !== undefined);
  return options.find((patch) => isVerified(verifications.get(patch.patchId))) ?? options.findLast((patch) => verifications.has(patch.patchId)) ?? options[0];
}

function scanLines(scan: InstantScanReport, links: LinkReport | undefined, intentional: ReadonlySet<string>): string[] {
  const marked = (id: string) => (intentional.has(id) ? " (marked intentional)" : "");
  const lines = [
    ...scan.loops.map((loop) => `${loop.isPossibleLoop ? "Possible circular reference" : "Circular reference"}: ${loop.chainText}${marked(loop.id)}`),
    ...scan.mergedTraps.map((trap) => `Merged cells inside a data table: ${trap.sheet}!${trap.range}${marked(trap.id)}`),
    ...scan.lostLeadingZeros.map((finding) => `Lost leading zeros: ${finding.sheet}, column ${finding.column} (${finding.header}), ${counted(finding.affectedCells.length, "cell")}${marked(finding.id)}`),
  ];
  for (const link of links?.links ?? []) lines.push(`Link to another workbook: ${link.fileName} (${counted(link.places.length, "place")})`);
  return lines;
}

/** Everything the PDF prints about one audited workbook. */
export function buildReport(input: ReportInput): AuditReport {
  const { view, result, verifications, download } = input;
  const ruleById = new Map(input.rules.map((rule) => [rule.spec.id, rule]));
  const sentenceOf = (ruleId: string): string | undefined => {
    const rule = ruleById.get(ruleId);
    return rule?.compiled.ok === true ? describeRule(view, rule.compiled.ast) : rule?.spec.text;
  };
  const named = (ruleId: string): string => {
    const sentence = sentenceOf(ruleId);
    return sentence === undefined ? ruleId : `${ruleId}: ${sentence}`;
  };
  const outcomes = new Map(result.outcomes.map((outcome) => [outcome.ruleId, outcome]));
  const proven = provenRuleIds(verifications);
  const verdict = auditVerdict(result.outcomes);
  const coverage = patchCoverage(result, verifications);
  // A cell another fix proved in the meantime needs no further check.
  const openSubjects = new Set(
    result.outcomes.flatMap((outcome) => {
      const compiled = ruleById.get(outcome.ruleId)?.compiled;
      return outcome.kind === "failed" && !proven.has(outcome.ruleId) && compiled?.ok === true ? [compiled.subjectKey] : [];
    }),
  );
  const cutShort = (input.cutShort ?? []).filter((cut) => openSubjects.has(cut.subject));

  // Receipts, in the order of the findings they belong to. The download's receipts carry the hash of the fixed file.
  const written = new Map((download?.receipts ?? []).map((receipt) => [receipt.patchId, receipt]));
  const patches = new Map<string, PatchProposal>();
  for (const candidate of result.candidates) for (const patch of [candidate.patch, candidate.singlePatch]) if (patch !== undefined) patches.set(patch.patchId, patch);
  const receipts: ReportReceipt[] = [];
  const receiptNumber = new Map<string, number>();
  for (const [patchId, patch] of patches) {
    const state = verifications.get(patchId);
    if (state?.status !== "done") continue;
    const receipt = written.get(patchId) ?? state.receipt;
    const cell = keyOf(patch.target);
    const names = withOriginRules(sentenceOf, `${cellTitle(view, cell)} (${cell})`);
    const failure = verifyFailureText(receipt, names);
    receiptNumber.set(patchId, receipts.length + 1);
    receipts.push({
      number: receipts.length + 1,
      patchId,
      cell,
      passed: receipt.passed,
      seed: receipt.seed,
      numRuns: receipt.numRuns,
      ruleIds: receipt.ruleIdsChecked.map((ruleId) => (isOriginRuleId(ruleId) ? `${cell} never shows an error` : ruleId)),
      cellsWritten: receipt.cellsPatched ?? 1 + (patch.siblings?.length ?? 0),
      copiesTested: receipt.familyCellsChecked ?? [],
      loadedErrorsFixed: receipt.loadedErrorsFixed?.length ?? 0,
      sourceSha256: receipt.sourceSha256,
      ...(receipt.patchedSha256 === undefined ? {} : { patchedSha256: receipt.patchedSha256 }),
      createdAt: receipt.createdAt,
      engines: receipt.engines,
      omitted: (receipt.omittedParts ?? []).map(omittedPartText),
      ...(failure === undefined ? {} : { failure }),
    });
  }

  const rules: ReportRule[] = input.rules.map((rule) => {
    const { id, origin, text } = rule.spec;
    const base = { id, text: sentenceOf(id) ?? text, source: origin === "inferred" ? "Suggested" : "Added by you" } as const;
    const outcome = rule.enabled ? outcomes.get(id) : undefined;
    if (outcome === undefined) return { ...base, result: "Not run", tone: "open", tests: "0", note: rule.enabled ? "This rule was not part of the audit." : "Turned off before the audit." };
    return { ...base, ...ruleResult(outcome, proven.has(id), result.numRuns, sentenceOf) };
  });

  const finding = (candidate: PatchCandidate): ReportFinding => {
    const failed = candidate.ruleIds.map((ruleId) => outcomes.get(ruleId)).find((outcome) => outcome?.kind === "failed");
    const patch = shownPatch(candidate, verifications);
    const state = patch === undefined ? undefined : verifications.get(patch.patchId);
    const subjectsFixed = candidate.ruleIds.every((ruleId) => proven.has(ruleId));
    const target = patch === undefined ? undefined : keyOf(patch.target);
    const names = target === undefined ? sentenceOf : withOriginRules(sentenceOf, `${cellTitle(view, target)} (${target})`);
    const notes: string[] = [];
    if (candidate.subjects.length > 1) notes.push(`Cells where these rules broke: ${cellList(candidate.subjects)}.`);
    if (candidate.followUpOf !== undefined) notes.push("A second fix: with the first one in place, this cell still broke for another reason.");
    if (candidate.prerequisiteOf !== undefined) notes.push("Added while another fix was verified, because the error starts in this cell.");
    if (target !== undefined && candidate.upstream !== undefined) notes.push(`The error starts in ${cellTitle(view, target)} (${target}), so the fix goes there.`);
    if (patch === undefined) notes.push(nameRules(candidate.reason ?? "DreadSheet found no automatic fix.", sentenceOf));
    else notes.push(nameRules(patch.rationale, names));
    if (state?.status === "error") notes.push(`Not verified: ${nameRules(state.message, names)}`);
    if (state?.status === "done" && state.receipt.passed && !subjectsFixed) notes.push("The fix holds where it was tested, but some rules listed here still have no verified fix.");
    for (const cut of cutShort) {
      if (!candidate.subjects.includes(cut.subject)) continue;
      notes.push(
        `The last check of ${cellTitle(view, cut.subject)} (${cut.subject}) stopped ${cut.stopped ? "on request" : "at the time limit"} after ${formatCount(cut.runsCompleted)} of ${formatCount(cut.planned)} inputs. ` +
          `None broke, but a fix counts only after ${formatCount(cut.needed)}.`,
      );
    }
    const [status, tone]: readonly [string, ReportTone] =
      patch === undefined
        ? ["No automatic fix", "bad"]
        : isVerified(state)
          ? subjectsFixed
            ? ["Fixed and verified", "good"]
            : ["Partly fixed", "open"]
          : state?.status === "done"
            ? ["Fix did not verify", "bad"]
            : ["Fix proposed, not verified", "open"];
    const number = patch === undefined ? undefined : receiptNumber.get(patch.patchId);
    // A rule that needed several fixes is proven by the receipt of the last one.
    const elsewhere = receipts.filter((receipt) => receipt.passed && receipt.number !== number && receipt.ruleIds.some((ruleId) => candidate.ruleIds.includes(ruleId)));
    const own = receipts.find((receipt) => receipt.number === number)?.ruleIds ?? [];
    for (const receipt of elsewhere) {
      const covered = receipt.ruleIds.filter((ruleId) => candidate.ruleIds.includes(ruleId) && !own.includes(ruleId));
      if (covered.length > 0) notes.push(`${covered.length === 1 ? "Rule" : "Rules"} ${covered.join(", ")} also ${covered.length === 1 ? "needs" : "need"} another fix; receipt ${receipt.number} covers ${covered.length === 1 ? "it" : "them"}.`);
    }
    const example = failed?.kind === "failed" ? exampleOf(view, candidate.subjectKey, failed) : undefined;
    return {
      title: cellTitle(view, candidate.subjectKey) === candidate.subjectKey ? candidate.subjectKey : `${cellName(view, candidate.subjectKey)} (${candidate.subjectKey})`,
      status,
      tone,
      rules: candidate.ruleIds.map(named),
      ...(example === undefined ? {} : { example }),
      ...(patch === undefined || target === undefined ? {} : { formula: { cell: target, before: `=${patch.beforeFormula}`, after: `=${patch.afterFormula}` } }),
      ...(number === undefined ? {} : { receipt: number }),
      notes,
    };
  };
  const listed = new Set(result.candidates.flatMap((candidate) => candidate.ruleIds));
  const findings: ReportFinding[] = [
    ...result.candidates.map(finding),
    // A broken rule no candidate lists: never left out of the report.
    ...result.outcomes
      .filter((outcome) => outcome.kind === "failed" && !listed.has(outcome.ruleId))
      .map((outcome): ReportFinding => ({ title: sentenceOf(outcome.ruleId) ?? outcome.ruleId, status: proven.has(outcome.ruleId) ? "Fixed and verified" : "No automatic fix", tone: proven.has(outcome.ruleId) ? "good" : "bad", rules: [named(outcome.ruleId)], notes: [] })),
  ];

  const open = coverage.failures - coverage.patched;
  const headline = verdict.kind === "breaks" ? (open === 0 ? "Every break found has a verified fix" : `${counted(open, "broken rule")} without a verified fix`) : verdict.text;
  const tone: ReportTone = verdict.kind === "clean" ? "good" : verdict.kind === "breaks" ? (open === 0 ? "good" : "bad") : "open";
  const summary = [
    `${counted(verdict.total, "rule")} tested: ${formatCount(verdict.passed)} held, ${formatCount(verdict.failed)} broke${verdict.unchecked > 0 ? `, ${formatCount(verdict.unchecked)} could not be checked` : ""}.`,
    ...(coverage.failures === 0 ? [] : [`${formatCount(coverage.patched)} of ${counted(coverage.failures, "broken rule")} ${coverage.patched === 1 ? "has" : "have"} a verified fix.`]),
    ...(cutShort.length === 0 ? [] : [`${counted(cutShort.length, "last check")} stopped before enough inputs were tested, so the fix is not proven there. Keep checking in DreadSheet goes on from that point.`]),
    ...(coverage.uncoveredFamilies.map((family) => `${formatCount(family.patched)} of ${counted(family.cells, "copy", "copies")} of the formula in ${family.range} carry a fix; the others still break the same way.`)),
    download === undefined
      ? coverage.verifiedPatchIds.length > 0
        ? "No fixed copy had been downloaded when this report was made, so the fixes are proven but not yet in a file."
        : undefined
      : `The fixes were written to ${download.fileName}, which DreadSheet opened again and re-tested.`,
  ].filter((line) => line !== undefined);

  const scan = scanLines(input.scan, input.links, input.intentional ?? new Set());
  const downloadSha = download?.receipts.find((receipt) => receipt.patchedSha256 !== undefined)?.patchedSha256;
  return {
    generatedAt: input.generatedAt,
    ...(input.licensedTo === undefined ? {} : { licensedTo: input.licensedTo }),
    headline,
    tone,
    summary,
    file: {
      name: view.fileName,
      byteLength: view.byteLength,
      sha256: view.sha256,
      sheets: view.sheets.map((sheet) => sheet.name),
      cells: view.nonEmptyCellCount,
      formulas: view.formulaCount,
      inputs: view.inputCount,
      edits: result.editCount,
    },
    ...(download === undefined || downloadSha === undefined ? {} : { download: { name: download.fileName, byteLength: download.byteLength, sha256: downloadSha } }),
    contractsVersion: CONTRACTS_VERSION,
    engines: result.engines,
    seed: result.summary.seed,
    plannedTests: result.numRuns,
    testsRun: result.summary.runsCompleted,
    parity: (["Verified", "Divergent", "Unsupported", "No oracle"] satisfies TrustLabel[]).map((label) => ({ label: trustDisplay(label), count: view.counts[label] })),
    parityNotes: result.parityWarnings.map((warning) => warning.message),
    scan,
    omitted: view.omittedParts.map((part: OmittedPart) => ({ text: omittedPartText(part), parts: part.parts })),
    rules,
    findings,
    receipts,
    totals: {
      rules: verdict.total,
      held: verdict.passed,
      broke: verdict.failed,
      fixed: coverage.patched,
      unchecked: verdict.unchecked,
      cutShort: cutShort.length,
      unsupported: view.counts.Unsupported,
      scanFindings: input.scan.loops.length + input.scan.mergedTraps.length + input.scan.lostLeadingZeros.length,
      externalLinks: input.links?.links.length ?? 0,
    },
  };
}

function ruleResult(
  outcome: RuleOutcome,
  proven: boolean,
  planned: number,
  sentenceOf: (ruleId: string) => string | undefined,
): Pick<ReportRule, "result" | "tone" | "tests" | "note"> {
  switch (outcome.kind) {
    case "passed":
      return {
        result: "Held",
        tone: "good",
        tests: outcome.planned === undefined ? formatCount(outcome.runsCompleted) : `${formatCount(outcome.runsCompleted)} of ${formatCount(outcome.planned)}`,
        ...(outcome.planned === undefined ? {} : { note: "Each test is slow on this workbook, so DreadSheet ran the tests that fit its time budget." }),
      };
    case "failed":
      return {
        result: proven ? "Broke, fix verified" : "Broke",
        tone: proven ? "good" : "bad",
        tests: formatCount(outcome.runsCompleted),
        ...(outcome.shrinkInterrupted ? { note: "Narrowing the failing example stopped at the time limit; a smaller one may exist." } : {}),
      };
    case "interrupted":
      return { result: "Not finished", tone: "open", tests: `${formatCount(outcome.runsCompleted)} of ${formatCount(planned)}`, note: "Stopped by the time limit with too few tests to count. This is not a pass." };
    case "rejected":
    case "skipped":
      return { result: "Not checked", tone: "open", tests: "0", note: nameRules(outcome.message, sentenceOf) };
  }
}

/** The failing example in words, as the What breaks it panel shows it. */
function exampleOf(view: WorkbookView, subject: CellKey, outcome: Extract<RuleOutcome, { kind: "failed" }>): { changes: string[]; outcome: string } {
  const { failure, example } = outcome;
  const assignment = example?.assignment ?? failure.counterexample;
  const keys = example?.changed ?? (Object.keys(assignment) as CellKey[]);
  const shown = (key: CellKey, value: Parameters<typeof formatScalar>[0]) => formatScalar(value, view.cell(key)?.numFmt) || "empty";
  const changes = keys.slice(0, MAX_CELLS_LISTED).map((key) => `${cellTitle(view, key)}: ${shown(key, view.cell(key)?.value)} changed to ${shown(key, assignment[key])}`);
  if (keys.length > MAX_CELLS_LISTED) changes.push(`and ${formatCount(keys.length - MAX_CELLS_LISTED)} more inputs`);
  if (keys.length === 0) changes.push("No change needed: the rule breaks with the values in the file");
  const pair = example?.monotonicPair ?? failure.monotonicPair;
  if (pair !== undefined) {
    const drop = formatMonotonicDrop(pair, {
      inputLabel: cellName(view, pair.input) || pair.input,
      outputLabel: pair.subject === undefined ? "Output" : cellName(view, pair.subject) || pair.subject,
      inputFormat: view.cell(pair.input)?.numFmt,
      outputFormat: pair.subject === undefined ? undefined : view.cell(pair.subject)?.numFmt,
    });
    return { changes, outcome: drop };
  }
  const observed = (example?.observed ?? failure.observed)[subject];
  const name = cellTitle(view, subject);
  return { changes, outcome: observed === undefined ? `${name} breaks the rule` : `${name} then shows ${shown(subject, observed)} (${shown(subject, view.cell(subject)?.value)} in the file)` };
}

/** "saas-operating-model.audit-report.pdf". */
export function reportFileName(workbook: string): string {
  return `${workbook.replace(/\.xlsx$/i, "")}.audit-report.pdf`;
}
