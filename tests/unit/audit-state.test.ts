/**
 * Pure UI-logic helpers in src/components/audit-state.ts: the audit verdict,
 * patch coverage, the per-cell display state, staleness, and the narrator.
 */
import { describe, expect, it } from "vitest";
import type { CellKey, FuzzFailureReport, VerificationReceipt, WorkbookWarning } from "../../src/core/contracts";
import {
  auditBlockedReason,
  auditSnapshot,
  auditVerdict,
  busyReason,
  cellDisplayState,
  exportReadiness,
  familyCoverageText,
  isStale,
  nameRules,
  narrateState,
  patchCoverage,
  prominentNotices,
  replayStepMs,
  trustDisplay,
  verifyFailureText,
} from "../../src/components/audit-state";
import type { RuleRow, VerifyState } from "../../src/components/types";
import type { PatchCandidate, RuleOutcome } from "../../src/worker/protocol";

const passed = (ruleId: string): RuleOutcome => ({ kind: "passed", ruleId, runsCompleted: 10_000 });
const skipped = (ruleId: string): RuleOutcome => ({ kind: "skipped", ruleId, message: "No input reaches it." });
const timedOut = (ruleId: string): RuleOutcome => ({ kind: "interrupted", ruleId, runsCompleted: 4_400 });
const rejected = (ruleId: string): RuleOutcome => ({
  kind: "rejected",
  ruleId,
  code: "UNSUPPORTED_PRECEDENT",
  message: "depends on INDIRECT",
});

function failureOf(ruleId: string, subject: CellKey): FuzzFailureReport {
  return {
    jobId: "job-1",
    ruleId,
    seed: 4242,
    path: "7:0",
    numRuns: 8,
    numShrinks: 1,
    counterexample: { "Runway!B2": 0, "Runway!B3": 0 },
    observed: { "Runway!B4": 0, [subject]: { kind: "error", code: "#DIV/0!" } },
    shrinkTrace: [{ depth: 0, assignment: { "Runway!B2": 0, "Runway!B3": 0 }, failed: true }],
    precedents: ["Runway!B2", "Runway!B3", "Runway!B4"],
  };
}

const failed = (ruleId: string, subject: CellKey = "Runway!B5"): RuleOutcome => ({
  kind: "failed",
  ruleId,
  runsCompleted: 8,
  shrinkInterrupted: false,
  failure: failureOf(ruleId, subject),
});

function candidate(subjectKey: CellKey, ruleIds: readonly string[], patchId?: string, family?: { range: string; cells: number }): PatchCandidate {
  const ref = { sheet: "Runway", address: subjectKey.split("!")[1], row: 5, col: 2 };
  return {
    subjectKey,
    subjects: [subjectKey],
    ruleIds,
    ...(patchId === undefined
      ? { reason: "No automatic guard available." }
      : {
          patch: {
            patchId,
            ruleId: ruleIds[0],
            target: ref,
            beforeFormula: "B1/B4",
            afterFormula: "IF(B4=0,0,B1/B4)",
            rationale: "guard",
          },
        }),
    ...(family === undefined ? {} : { family }),
    verifyConfig: { jobId: "job-1", mode: "demo", seed: 4242, numRuns: 10_000, timeLimitMs: 2_500, inputs: [], rules: [] },
  };
}

function receipt(patchId: string, passedProof = true, ruleIdsChecked: readonly string[] = ["I1"]): VerificationReceipt {
  return {
    patchId,
    sourceSha256: "a".repeat(64),
    seed: 4242,
    numRuns: 10_000,
    ruleIdsChecked,
    passed: passedProof,
    ledgerChanges: [],
    engines: { hyperformula: "3.5.0", exceljs: "4.4.0", fastCheck: "4.11.0" },
    createdAt: "2026-12-05T00:00:00.000Z",
  };
}

/** A finished verification; its receipt proves `ruleIdsChecked`, as a real receipt proves the rules of its candidate. */
const done = (patchId: string, passedProof = true, ruleIdsChecked: readonly string[] = ["I1"]): VerifyState => ({
  status: "done",
  receipt: receipt(patchId, passedProof, ruleIdsChecked),
  preservationRuns: 200,
  elapsedMs: 40,
});

describe("auditVerdict", () => {
  it("says Nothing to test when no rule exists", () => {
    expect(auditVerdict([])).toMatchObject({ kind: "nothing", text: "Nothing to test" });
  });

  it("says No break found only when at least one rule ran and every rule passed", () => {
    expect(auditVerdict([passed("I1"), passed("I2")])).toMatchObject({ kind: "clean", text: "No break found", total: 2 });
  });

  it.each([
    ["every rule was skipped", [skipped("I1"), skipped("I2")], "Couldn't check 2 of 2 rules"],
    ["a rule timed out", [passed("I1"), timedOut("I2")], "Couldn't check 1 of 2 rules"],
    ["a rule depends on an unsupported cell", [passed("I1"), passed("I2"), rejected("I3")], "Couldn't check 1 of 3 rules"],
    ["the only rule was skipped", [skipped("R1")], "Couldn't check 1 of 1 rule"],
  ] as const)("never says No break found when %s", (_why, outcomes, text) => {
    const verdict = auditVerdict(outcomes);
    expect(verdict.kind).toBe("unchecked");
    expect(verdict.text).toBe(text);
  });

  it("counts breaks first and still reports rules it could not check", () => {
    expect(auditVerdict([failed("I1"), passed("I2")]).text).toBe("1 of 2 rules breaks");
    expect(auditVerdict([failed("I1"), failed("I2"), timedOut("I3")])).toMatchObject({
      kind: "breaks",
      failed: 2,
      unchecked: 1,
      text: "2 of 3 rules break · couldn't check 1",
    });
  });
});

describe("patchCoverage", () => {
  const result = (candidates: readonly PatchCandidate[], outcomes: readonly RuleOutcome[], parityWarnings = [] as const) => ({
    outcomes,
    candidates,
    parityWarnings,
  });

  it("counts a broken rule as patched only when it has its own verified patch", () => {
    const coverage = patchCoverage(
      result([candidate("Runway!B5", ["I1"], "p1"), candidate("Runway!B7", ["I2"])], [failed("I1"), failed("I2", "Runway!B7")]),
      new Map([["p1", done("p1")]]),
    );
    expect(coverage).toMatchObject({ failures: 2, patched: 1, unpatchedRuleIds: ["I2"], verifiedPatchIds: ["p1"], verdict: "partial" });
  });

  it("is verified only when every broken rule is patched, every family is covered, and no parity warning exists", () => {
    const outcomes = [failed("I1")];
    const verified = patchCoverage(result([candidate("Runway!B5", ["I1"], "p1", { range: "Runway!B5", cells: 1 })], outcomes), new Map([["p1", done("p1")]]));
    expect(verified).toMatchObject({ patched: 1, familyCells: 1, patchedFamilyCells: 1, verdict: "verified" });

    const family = patchCoverage(result([candidate("Runway!B5", ["I1"], "p1", { range: "Ledger!J2:J26", cells: 25 })], outcomes), new Map([["p1", done("p1")]]));
    expect(family).toMatchObject({ patched: 1, familyCells: 25, patchedFamilyCells: 1, verdict: "partial" });
    expect(family.uncoveredFamilies).toEqual([{ range: "Ledger!J2:J26", cells: 25, patched: 1 }]);
    expect(familyCoverageText(family)).toBe("Patched 1 of 25 matching formula cells");

    const parity = patchCoverage(
      {
        outcomes,
        candidates: [candidate("Runway!B5", ["I1"], "p1")],
        parityWarnings: [{ cell: "Runway!B5", ruleIds: ["I1"], excelValue: 5, engineValue: 10, message: "Excel shows 5 here; DreadSheet computes 10." }],
      },
      new Map([["p1", done("p1")]]),
    );
    expect(parity.verdict).toBe("patched");
  });

  it("does not count a failed verification or one still running", () => {
    const outcomes = [failed("I1"), failed("I2", "Runway!B7"), failed("I3", "Runway!B9")];
    const candidates = [candidate("Runway!B5", ["I1"], "p1"), candidate("Runway!B7", ["I2"], "p2"), candidate("Runway!B9", ["I3"], "p3")];
    const coverage = patchCoverage(result(candidates, outcomes), new Map<string, VerifyState>([["p1", done("p1", false)], ["p2", { status: "running" }]]));
    expect(coverage).toMatchObject({ patched: 0, ready: 1, verifying: 1, notVerified: 1, verdict: "none" });
  });

  it("counts only the rules the receipt proved when one fix covers several broken cells", () => {
    // One upstream fix offered for I1 and I2; the verification proved it for I1 only (I2's cell still breaks).
    const outcomes = [failed("I1"), failed("I2", "Runway!B7")];
    const shared = { ...candidate("Runway!B5", ["I1", "I2"], "p1"), subjects: ["Runway!B5", "Runway!B7"] as CellKey[] };
    const coverage = patchCoverage(result([shared], outcomes), new Map([["p1", { ...done("p1", true, ["I1"]), uncoveredSubjects: ["Runway!B7"] as CellKey[] }]]));
    expect(coverage).toMatchObject({ failures: 2, patched: 1, unpatchedRuleIds: ["I2"], verdict: "partial" });
  });
});

describe("cellDisplayState", () => {
  const failure = failureOf("I1", "Runway!B5");
  const active = { failure, subjectKey: "Runway!B5" as CellKey, patchId: "p1" };

  it("marks the broken output, the test inputs, and the cells in between differently", () => {
    const none = new Map<string, VerifyState>();
    expect(cellDisplayState("Runway!B5", active, none)).toBe("broken");
    expect(cellDisplayState("Runway!B2", active, none)).toBe("whatIf");
    expect(cellDisplayState("Runway!B4", active, none)).toBe("chain");
    expect(cellDisplayState("Runway!A1", active, none)).toBe("real");
    expect(cellDisplayState("Runway!B5", undefined, none)).toBe("real");
  });

  it("turns the broken output into a fixed cell once its patch verifies", () => {
    expect(cellDisplayState("Runway!B5", active, new Map([["p1", { status: "running" } as VerifyState]]))).toBe("broken");
    expect(cellDisplayState("Runway!B5", active, new Map([["p1", done("p1", false)]]))).toBe("broken");
    expect(cellDisplayState("Runway!B5", active, new Map([["p1", done("p1")]]))).toBe("fixed");
  });
});

describe("staleness", () => {
  const row = (id: string, text: string, enabled = true): RuleRow => ({
    spec: { id, text, origin: "inferred" },
    compiled: {
      ok: true,
      spec: { id, text, origin: "inferred" },
      ast: { id, source: text, pattern: "ubiquitous", subject: { kind: "name", name: "X" }, assertion: { kind: "isNumber", operand: { kind: "name", name: "X" } } },
      canonical: text,
    },
    enabled,
  });
  const rules = [row("I1", "THE A SHALL have no errors"), row("I2", "THE B SHALL have no errors")];
  const audited = auditSnapshot(rules, 4242);

  it("keeps results fresh while the rules and the seed are unchanged", () => {
    expect(isStale(audited, auditSnapshot(rules, 4242))).toBe(false);
  });

  it.each([
    ["a rule is toggled off", auditSnapshot([rules[0], { ...rules[1], enabled: false }], 4242)],
    ["a rule is removed", auditSnapshot([rules[0]], 4242)],
    ["a rule is added", auditSnapshot([...rules, row("R1", "THE C SHALL be >= 0")], 4242)],
    ["the seed changes", auditSnapshot(rules, 7)],
    ["the seed becomes invalid", auditSnapshot(rules, undefined)],
  ])("marks results stale when %s", (_why, current) => {
    expect(isStale(audited, current)).toBe(true);
  });

  it("clears export readiness for stale results", () => {
    expect(exportReadiness({ verifiedPatchIds: ["p1"] }, false)).toEqual({ ready: true });
    expect(exportReadiness({ verifiedPatchIds: ["p1"] }, true)).toEqual({
      ready: false,
      reason: "The rules or the test ID changed after this audit. Start audit again before downloading.",
    });
    expect(exportReadiness({ verifiedPatchIds: [] }, false)).toEqual({ ready: false, reason: "Verify at least one fix first." });
  });
});

describe("narrateState", () => {
  it("says there is nothing to test for a workbook without formulas", () => {
    expect(narrateState({ phase: "ready", fileName: "values.xlsx", formulaCount: 0, inputCount: 0, ruleCount: 0 })).toEqual({
      text: "Nothing to test: values.xlsx has no formulas.",
    });
  });

  it("summarizes a loaded workbook with thousands separators", () => {
    expect(narrateState({ phase: "ready", fileName: "model.xlsx", formulaCount: 23_303, inputCount: 73_924, ruleCount: 12 })).toEqual({
      text: "Opened model.xlsx · 23,303 formulas · 73,924 inputs · 12 suggested rules. Start audit to stress-test them.",
    });
  });

  it("reports progress while auditing and while stopping", () => {
    expect(narrateState({ phase: "running", rulesDone: 2, ruleCount: 12, cancelling: false })).toEqual({ text: "Auditing rule 3 of 12…" });
    expect(narrateState({ phase: "running", rulesDone: 2, ruleCount: 12, cancelling: true })).toEqual({ text: "Stopping after the current rule…" });
  });

  it("offers a View action when problems are found, without switching anything itself", () => {
    const verdict = auditVerdict([failed("I1"), failed("I2", "Runway!B7")]);
    expect(narrateState({ phase: "audited", verdict, stale: false })).toEqual({ text: "2 problems found", action: { label: "View", tab: "trigger" } });
  });

  it("points at ready fixes, then at the download once every problem is fixed", () => {
    const verdict = auditVerdict([failed("I1"), failed("I2", "Runway!B7")]);
    const result = { outcomes: [failed("I1"), failed("I2", "Runway!B7")], candidates: [candidate("Runway!B5", ["I1"], "p1"), candidate("Runway!B7", ["I2"], "p2")], parityWarnings: [] };
    const ready = patchCoverage(result, new Map());
    expect(narrateState({ phase: "audited", verdict, coverage: ready, stale: false })).toEqual({
      text: "2 problems found · 2 fixes ready to verify",
      action: { label: "Review fixes", tab: "patch" },
    });
    const fixed = patchCoverage(result, new Map([["p1", done("p1")], ["p2", done("p2", true, ["I2"])]]));
    expect(narrateState({ phase: "audited", verdict, coverage: fixed, stale: false })).toEqual({
      text: "2 of 2 problems fixed. The verified file is ready to download.",
      action: { label: "Download", tab: "patch" },
    });
  });

  it("covers the clean, unchecked, stale, and error states", () => {
    expect(narrateState({ phase: "audited", verdict: auditVerdict([passed("I1")]), stale: false })).toEqual({ text: "No break found in 1 rule." });
    expect(narrateState({ phase: "audited", verdict: auditVerdict([skipped("I1")]), stale: false })).toEqual({
      text: "Couldn't check 1 of 1 rule",
      action: { label: "See why", tab: "rules" },
    });
    expect(narrateState({ phase: "audited", verdict: auditVerdict([failed("I1")]), stale: true })).toEqual({
      text: "Results are out of date: the rules or the test ID changed. Start audit again.",
    });
    expect(narrateState({ phase: "error", message: "budget.xlsx did not open: This file is not a valid .xlsx workbook." })).toEqual({
      text: "budget.xlsx did not open: This file is not a valid .xlsx workbook.",
    });
  });
});

describe("plain language", () => {
  const sentences: Readonly<Record<string, string>> = {
    I1: "Runway B5 never shows an error",
    I2: "Cash per head B7 never shows an error",
    I3: "Take-home B5 never drops when Gross income B2 rises",
  };
  const sentenceOf = (ruleId: string): string | undefined => sentences[ruleId];

  it("names rules by their sentence instead of their id", () => {
    expect(nameRules("DreadSheet has no automatic fix for rule I2 because B7 is #DIV/0! with the failing test values.", sentenceOf)).toBe(
      "DreadSheet has no automatic fix for “Cash per head B7 never shows an error” because B7 is #DIV/0! with the failing test values.",
    );
    expect(nameRules("Return 0 when B4=0 instead of dividing by zero (rules I1 and I2).", sentenceOf)).toBe(
      "Return 0 when B4=0 instead of dividing by zero (“Runway B5 never shows an error” and “Cash per head B7 never shows an error”).",
    );
    expect(nameRules("Applied together, the verified fixes break rules I1, I2, and I3, so the workbook was not exported.", sentenceOf)).toBe(
      "Applied together, the verified fixes break “Runway B5 never shows an error”, “Cash per head B7 never shows an error”, and “Take-home B5 never drops when Gross income B2 rises”, so the workbook was not exported.",
    );
    expect(nameRules("Rule I1 cannot be tested because its subject Runway!B5 depends on the Unsupported cell Runway!B2.", sentenceOf)).toBe(
      "“Runway B5 never shows an error” cannot be tested because its subject Runway!B5 depends on the Unsupported cell Runway!B2.",
    );
  });

  it("leaves cell addresses that look like rule ids, and unknown rule ids, alone", () => {
    const text = "S!R2 and Sheet!I1 feed the output; rule R9 was removed.";
    expect(nameRules(text, sentenceOf)).toBe(text);
  });

  it("shows the No oracle label in plain words and keeps the other labels", () => {
    expect(trustDisplay("No oracle")).toBe("No Excel value");
    expect(trustDisplay("Verified")).toBe("Verified");
    expect(trustDisplay("Divergent")).toBe("Divergent");
    expect(trustDisplay("Unsupported")).toBe("Unsupported");
  });

  it("explains a failed verification without engine wording", () => {
    const base = receipt("p1", false);
    const stillBreaks = { ...base, remainingFailure: { ...failureOf("I1", "Runway!B5"), errorMessage: 'Rule I1 failed: "THE RunwayMonths SHALL have no errors".' } };
    expect(verifyFailureText(stillBreaks, sentenceOf)).toBe("The fixed formula still breaks “Runway B5 never shows an error”.");
    const drop = {
      ...base,
      remainingFailure: {
        ...failureOf("I3", "Tax!B5"),
        monotonicPair: { input: "Tax!B2" as const, inputBefore: 38_890, inputAfter: 50_001, subject: "Tax!B5" as const, subjectBefore: 35_001, subjectAfter: 35_000.7 },
      },
    };
    expect(verifyFailureText(drop, sentenceOf)).toBe(
      "The fixed formula still breaks “Take-home B5 never drops when Gross income B2 rises”: Input: 38,890 → 50,001 · Output dropped: 35,001 → 35,000.70.",
    );
    const changes = {
      ...base,
      remainingFailure: {
        ...failureOf("I1", "Runway!B5"),
        observed: { "Runway!B5": 0, "Runway!B9": 3 },
        errorMessage: "Patch p1 changes Runway!B5 (8 -> 0) and Runway!B9 (4 -> 3) on an assignment where the original passes.",
      },
    };
    expect(verifyFailureText(changes, sentenceOf)).toBe("The fixed formula changes your current results in Runway!B5 and Runway!B9.");
    expect(verifyFailureText(receipt("p1"), sentenceOf)).toBeUndefined();
  });
});

describe("small UI rules", () => {
  it("caps the whole shrink replay at about 2.5 s", () => {
    expect(replayStepMs(1)).toBe(0);
    expect(replayStepMs(2)).toBe(650);
    for (const steps of [3, 5, 10, 24, 40, 200]) expect(replayStepMs(steps) * (steps - 1)).toBeLessThanOrEqual(2_500);
  });

  it("explains every reason Start audit is disabled", () => {
    const free = { busyReason: undefined };
    expect(auditBlockedReason({ hasWorkbook: false, formulaCount: 0, enabledRules: 0, seedValid: true, ...free })).toBe("Open a workbook first");
    expect(auditBlockedReason({ hasWorkbook: true, formulaCount: 0, enabledRules: 0, seedValid: true, ...free })).toBe("No formulas in this workbook to test");
    expect(auditBlockedReason({ hasWorkbook: true, formulaCount: 4, enabledRules: 0, seedValid: true, ...free })).toBe("No rules selected. Add or tick a rule in Logic Rules");
    expect(auditBlockedReason({ hasWorkbook: true, formulaCount: 4, enabledRules: 2, seedValid: false, ...free })).toBe("The test ID must be a whole number (Technical details)");
    expect(auditBlockedReason({ hasWorkbook: true, formulaCount: 4, enabledRules: 2, seedValid: true, busyReason: "Wait for the fix being verified to finish." })).toBe(
      "Wait for the fix being verified to finish.",
    );
    expect(auditBlockedReason({ hasWorkbook: true, formulaCount: 4, enabledRules: 2, seedValid: true, ...free })).toBeUndefined();
  });

  it("says what a disabled control is waiting for", () => {
    const idle = { workerDown: false, loading: undefined, running: false, cancelling: false, verifying: false, exporting: false };
    expect(busyReason(idle)).toBeUndefined();
    expect(busyReason({ ...idle, loading: "budget.xlsx" })).toBe("Wait for budget.xlsx to finish opening.");
    expect(busyReason({ ...idle, running: true })).toBe("Wait for the audit to finish, or press Stop.");
    expect(busyReason({ ...idle, running: true, cancelling: true })).toBe("Wait: the audit stops after the current rule.");
    expect(busyReason({ ...idle, verifying: true })).toBe("Wait for the fix being verified to finish.");
    expect(busyReason({ ...idle, exporting: true })).toBe("Wait for the patched file to finish writing.");
    expect(busyReason({ ...idle, workerDown: true, running: true })).toBe("DreadSheet's background worker stopped. Reload the page to continue.");
  });

  it("lifts macro, 1904-date, and pivot warnings out of the collapsed list", () => {
    const warnings: WorkbookWarning[] = [
      { code: "UNSUPPORTED_FUNCTION", message: "S!B1 uses function INDIRECT." },
      { code: "VBA_PRESENT", message: "macros" },
      { code: "DATE_1904", message: "1904" },
      { code: "PIVOT_PRESENT", message: "pivots" },
    ];
    expect(prominentNotices(warnings)).toEqual(["macros", "1904", "pivots"]);
  });
});
