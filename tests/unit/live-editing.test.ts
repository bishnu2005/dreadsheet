/**
 * Excel-like editing: what typed text means (`parseInput`), live
 * recalculation through the worker session (`setCells`), the view the grid
 * reads after an edit (`WorkbookView.withChanges`), and how an edit makes the
 * last audit, its fixes, and their "verified" badges stale until the next audit.
 */
import { readFile } from "node:fs/promises";
import path from "node:path";
import * as ExcelJS from "exceljs";
import { afterEach, describe, expect, it } from "vitest";
import { auditSnapshot, exportReadiness, staleReason, staleText } from "../../src/components/audit-state";
import type { RuleRow } from "../../src/components/types";
import { contentText, RECALCULATED_REASON, WorkbookView } from "../../src/components/workbook-view";
import { DEMO_SEED } from "../../src/core/contracts";
import { MAX_CELLS_PER_EDIT, parseInput, Session, SessionError } from "../../src/worker/session";

const sessions: Session[] = [];
afterEach(() => {
  for (const session of sessions.splice(0)) session.dispose();
});

async function fixture(fileName: string): Promise<ArrayBuffer> {
  const file = await readFile(path.join(process.cwd(), "fixtures", fileName));
  const bytes = new ArrayBuffer(file.byteLength);
  new Uint8Array(bytes).set(file);
  return bytes;
}

/** saas-runway: B1 Cash 1,200,000, B2 Revenue 85,000, B3 OpEx 235,000, B4 = OpEx-Revenue, B5 = Cash/MonthlyBurn (8). */
async function runway() {
  const session = new Session();
  sessions.push(session);
  const loaded = await session.load("saas-runway.xlsx", await fixture("saas-runway.xlsx"));
  return { session, loaded, view: new WorkbookView(loaded.snapshot) };
}

async function rejection(promise: Promise<unknown>): Promise<SessionError> {
  try {
    await promise;
  } catch (error) {
    if (error instanceof SessionError) return error;
    throw error;
  }
  throw new Error("expected a SessionError");
}

describe("parseInput: Excel's reading of typed text", () => {
  it.each([
    ["=B1/B2", { formula: "B1/B2", value: null }],
    ["=  SUM(A1:A3) ", { formula: "SUM(A1:A3)", value: null }],
    ["1234", { value: 1234 }],
    ["1,234.5", { value: 1234.5 }],
    ["$1,000", { value: 1000 }],
    ["-€2.50", { value: -2.5 }],
    ["12.5%", { value: 0.125 }],
    ["1e3", { value: 1000 }],
    [".5", { value: 0.5 }],
    ["-0", { value: 0 }],
    ["TRUE", { value: true }],
    ["false", { value: false }],
    ["#DIV/0!", { value: { kind: "error", code: "#DIV/0!" } }],
    ["#n/a", { value: { kind: "error", code: "#N/A" } }],
    ["'00123", { value: "00123" }],
    ["'=not a formula", { value: "=not a formula" }],
    ["", { value: null }],
    ["Q3 forecast", { value: "Q3 forecast" }],
    ["1,23", { value: "1,23" }],
    ["=", { value: "=" }],
  ])("%j", (text, expected) => {
    const parsed = parseInput(text);
    expect(parsed).toEqual(expected);
    if (typeof parsed.value === "number") expect(Object.is(parsed.value, -0)).toBe(false);
  });
});

describe("live recalculation", () => {
  it("recalculates every dependent at once and the view shows the new values as DreadSheet's own", async () => {
    const { session, view } = await runway();
    expect(view.cell("Runway!B5")?.value).toBe(8);
    const result = session.setCells([{ key: "Runway!B3", text: "385,000" }]);
    expect(result.edited).toEqual([{ key: "Runway!B3", value: 385_000 }]);
    expect(result.editCount).toBe(1);
    // The typed cell first, then every recalculated cell.
    expect(result.changes.count).toBe(3);
    const after = view.withChanges(result.edited, result.changes, result.editCount);
    expect(after.version).toBe(view.version + 1);
    expect(after.editCount).toBe(1);
    expect(after.cell("Runway!B3")).toMatchObject({ value: 385_000, edited: true, input: false });
    expect(after.cell("Runway!B4")).toMatchObject({ value: 300_000, recalculated: true, engineValue: true, formula: "OpEx-Revenue" });
    expect(after.cell("Runway!B5")).toMatchObject({ value: 4, recalculated: true });
    // Excel never computed the new value: the Trust Ledger says so instead of "Matches Excel".
    expect(after.trust("Runway!B5")).toMatchObject({ label: "No oracle", reason: RECALCULATED_REASON });
    // The old view is untouched (React gets a new object; the snapshot is shared).
    expect(view.cell("Runway!B5")?.value).toBe(8);
    expect(after.snapshot).toBe(view.snapshot);
  });

  it("evaluates a typed formula, and an error it raises flows to its dependents", async () => {
    const { session, view } = await runway();
    const formula = session.setCells([{ key: "Runway!B3", text: "=B2" }]);
    expect(formula.edited).toEqual([{ key: "Runway!B3", formula: "B2", value: 85_000 }]);
    const shown = view.withChanges(formula.edited, formula.changes, formula.editCount);
    expect(shown.cell("Runway!B4")?.value).toBe(0);
    expect(shown.cell("Runway!B5")?.value).toEqual({ kind: "error", code: "#DIV/0!" });
    expect(contentText(shown, "Runway!B3")).toBe("=B2");
  });

  it("typing the file's own value back is no edit any more", async () => {
    const { session } = await runway();
    expect(session.setCells([{ key: "Runway!B3", text: "1" }]).editCount).toBe(1);
    const undone = session.setCells([{ key: "Runway!B3", text: "235000" }]);
    expect(undone.editCount).toBe(0);
    expect(session.editCount).toBe(0);
  });

  it("writes a new cell, clears one, and refuses keys and batches it cannot take", async () => {
    const { session, view } = await runway();
    const added = session.setCells([{ key: "Runway!D9", text: "Note" }]);
    expect(added.editCount).toBe(1);
    expect(view.withChanges(added.edited, added.changes, added.editCount).cell("Runway!D9")?.value).toBe("Note");
    const cleared = session.setCells([{ key: "Runway!D9", text: "" }]);
    expect(cleared.editCount).toBe(0);
    expect(() => session.setCells([{ key: "Nowhere!A1", text: "1" }])).toThrow(/not a cell of this workbook/);
    expect(() => session.setCells([])).toThrow(SessionError);
    const tooMany = Array.from({ length: MAX_CELLS_PER_EDIT + 1 }, (_, i) => ({ key: `Runway!Z${i + 1}` as const, text: "1" }));
    expect(() => session.setCells(tooMany)).toThrow(/at most 20,000 cells/);
  });
});

describe("edits make the last audit and its verified badges stale", () => {
  it("refuses to verify or export fixes of an audit that ran before the edit", async () => {
    const { session, loaded } = await runway();
    const done = await session.runFuzz(DEMO_SEED, 10_000, loaded.rules.map((rule) => rule.spec));
    const candidate = done.candidates[0];
    expect(candidate.patch).toBeDefined();
    if (candidate.patch === undefined) return;
    const verified = await session.verifyProposal(candidate.patch.patchId);
    expect(verified.receipt.passed).toBe(true);
    session.setCells([{ key: "Runway!B2", text: "100000" }]);
    expect((await rejection(session.verifyProposal(candidate.patch.patchId))).code).toBe("PATCH_NOT_VERIFIED");
    const exported = await rejection(session.exportXlsx([verified.patchId]));
    expect(exported.code).toBe("PATCH_NOT_VERIFIED");
  });

  it("the next audit rebuilds the workbook from the file plus the edits and finds the break again", async () => {
    const { session, loaded } = await runway();
    session.setCells([{ key: "Runway!B2", text: "100000" }]);
    const done = await session.runFuzz(DEMO_SEED, 10_000, loaded.rules.map((rule) => rule.spec));
    expect(done.outcomes.map((outcome) => outcome.kind)).toEqual(["failed"]);
    const candidate = done.candidates[0];
    if (candidate.patch === undefined) throw new Error("expected a fix");
    const verified = await session.verifyProposal(candidate.patch.patchId);
    expect(verified.receipt.passed).toBe(true);
    const exported = await session.exportXlsx([verified.patchId]);
    expect(exported.coverage.editsWritten).toBe(1);
    const reread = new ExcelJS.Workbook();
    await reread.xlsx.load(exported.bytes);
    expect(reread.getWorksheet("Runway")?.getCell("B2").value).toBe(100_000);
  });

  it("rebase relabels recalculated formulas No oracle and keeps the edit", async () => {
    const { session } = await runway();
    session.setCells([{ key: "Runway!B3", text: "385000" }]);
    const rebased = session.rebase();
    const view = new WorkbookView(rebased.snapshot);
    expect(view.cell("Runway!B3")?.value).toBe(385_000);
    expect(view.cell("Runway!B5")).toMatchObject({ value: 4, label: "No oracle" });
    expect(view.counts["No oracle"]).toBe(2);
  });

  it("downloads the edited copy without fixes, named .edited.xlsx", async () => {
    const { session } = await runway();
    await expect(session.exportEdits()).rejects.toThrow(/no edits/);
    session.setCells([{ key: "Runway!B1", text: "2,400,000" }]);
    const edited = await session.exportEdits();
    expect(edited.fileName).toBe("saas-runway.edited.xlsx");
    expect(edited.editCount).toBe(1);
    const reread = new ExcelJS.Workbook();
    await reread.xlsx.load(edited.bytes);
    const sheet = reread.getWorksheet("Runway");
    expect(sheet?.getCell("B1").value).toBe(2_400_000);
    expect(sheet?.getCell("B5").formula).toBe("Cash/MonthlyBurn");
  });

  it("the UI marks results stale on any edit, and blocks the download until the next audit", () => {
    const rows: RuleRow[] = [
      {
        spec: { id: "I1", text: "THE RunwayMonths SHALL have no errors", origin: "inferred" },
        compiled: { ok: true, ast: { id: "I1" } as never, canonical: "THE RunwayMonths SHALL have no errors", subjectKey: "Runway!B5" } as never,
        enabled: true,
      },
    ];
    const audited = auditSnapshot(rows, DEMO_SEED, 0);
    expect(staleReason(audited, auditSnapshot(rows, DEMO_SEED, 0))).toBeUndefined();
    const reason = staleReason(audited, auditSnapshot(rows, DEMO_SEED, 1));
    expect(reason).toBe("edits");
    expect(staleText(reason)).toMatch(/You edited the workbook after this audit/);
    const readiness = exportReadiness({ verifiedPatchIds: ["p1"] }, reason);
    expect(readiness.ready).toBe(false);
    // A rule change is a different reason.
    expect(staleReason(audited, auditSnapshot([{ ...rows[0], enabled: false }], DEMO_SEED, 0))).toBe("rules");
  });
});
