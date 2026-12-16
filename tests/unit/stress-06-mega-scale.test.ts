/**
 * tests/stress-workbooks/06-mega-scale-350k.xlsx through the worker session:
 * load, audit, Verify all, download, and a re-audit of the download in a new
 * session. The other stress workbooks are in stress-workbooks.test.ts, whose
 * coverage test also requires this file.
 *
 * Under the run-count budget (Requirement 11.13) every rule makes its whole
 * plan, so this flow is by far the longest test. It is the `scale` Vitest
 * project: `npm test` leaves it out, `npm run test:scale` runs it, and CI runs
 * it in a job of its own.
 */
import path from "node:path";
import { afterAll, describe, expect, it } from "vitest";
import { provenRuleIds } from "../../src/components/audit-state";
import { WorkbookView } from "../../src/components/workbook-view";
import { type CellKey, DEMO_SEED, MAX_CELLS } from "../../src/core/contracts";
import { Session, type SessionLoad } from "../../src/worker/session";
import { bytesOf, NUM_RUNS, reaudit, verifyAll } from "./support/flow";

const FILE = path.resolve(process.cwd(), "tests/stress-workbooks/06-mega-scale-350k.xlsx");

/**
 * Runaway guards, not speed targets. Under the run-count budget a test's
 * result does not depend on the machine, and its time does: on a 2026
 * Windows laptop (16 logical CPUs) this flow takes about 330 s, the LATAM
 * verification about 56 s (its 200 consolidation re-tests cost about 160 ms
 * each there, 12 ms on an Apple-silicon laptop). The browser's wall-clock
 * budgets (AUDIT_RULE_TIME_LIMIT_MS, VERIFY_TIME_LIMIT_MS) are tested in
 * fuzz-engine.test.ts and patch-verifier.test.ts.
 */
const RUNAWAY_RESPONSE_MS = 180_000;
const RUNAWAY_FLOW_MS = 900_000;

const sessions: Session[] = [];
afterAll(() => {
  for (const session of sessions.splice(0)) session.dispose();
});

function labels(loaded: SessionLoad): Record<string, number> {
  const counts: Record<string, number> = {};
  for (const entry of loaded.ledger) counts[entry.label] = (counts[entry.label] ?? 0) + 1;
  return counts;
}

function subjects(loaded: SessionLoad): (CellKey | undefined)[] {
  return loaded.rules.map((rule) => (rule.ok ? rule.subjectKey : undefined));
}

const specsOf = (loaded: SessionLoad) => loaded.rules.filter((rule) => rule.ok).map((rule) => rule.spec);

describe("06 mega scale (350,087 cells)", () => {
  it(
    "loads, audits, fixes all 12 rules with 4 regional family fixes, downloads .verified.xlsx, and the re-audit holds without a timeout",
    async () => {
      const t0 = performance.now();
      const session = new Session();
      sessions.push(session);
      const loaded = await session.load("06-mega-scale-350k.xlsx", await bytesOf(FILE));
      const view = new WorkbookView(loaded.snapshot);
      const loadMs = performance.now() - t0;
      expect(loaded.model.nonEmptyCellCount).toBe(350_087);
      expect(loaded.model.nonEmptyCellCount).toBeLessThan(MAX_CELLS);
      expect(loaded.model.formulaCount).toBe(20_011);
      expect(labels(loaded)).toEqual({ Verified: 20_011 });
      expect(subjects(loaded)).toEqual([
        "APAC!N2",
        "APAC!N3",
        "EMEA!N2",
        "EMEA!N3",
        "AMER!N2",
        "AMER!N3",
        "LATAM!N2",
        "LATAM!N3",
        "Consolidation!C2",
        "Consolidation!C3",
        "Consolidation!B6",
        "Consolidation!B9",
      ]);
      // The 70,000-cell Raw_Data sheet: decoded on demand, last cell included.
      const raw = loaded.snapshot.sheets.findIndex((sheet) => sheet.name === "Raw_Data");
      expect(view.extent(raw)).toEqual({ rows: 7_000, cols: 10 });
      expect(view.cellAt(raw, 7_000, 10)?.value).toBe(70_000);

      const t1 = performance.now();
      const done = await session.runFuzz(DEMO_SEED, NUM_RUNS, specsOf(loaded));
      const auditMs = performance.now() - t1;
      expect(done.outcomes.every((outcome) => outcome.kind === "failed")).toBe(true);
      // One family fix per region, each written into its 5,000 rows.
      const regional = done.candidates.filter((candidate) => candidate.family?.cells === 5_000);
      expect(regional.map((candidate) => candidate.family?.range)).toEqual(["APAC!N2:N5001", "EMEA!N2:N5001", "AMER!N2:N5001", "LATAM!N2:N5001"]);

      const t2 = performance.now();
      const { verifiedIds, responses, states } = await verifyAll(session, done.candidates);
      const verifyMs = performance.now() - t2;
      expect(responses.every((response) => response.verified.receipt.passed)).toBe(true);
      // Regional fixes prove their own row and sampled copies; the last one also re-tests the four consolidation
      // totals together, every planned run of them.
      for (const response of responses) expect(response.ms, response.patchId).toBeLessThan(RUNAWAY_RESPONSE_MS);
      expect([...provenRuleIds(states)].filter((id) => /^I\d+$/.test(id)).length).toBe(12);

      const t3 = performance.now();
      const exported = await session.exportXlsx(verifiedIds);
      const exportMs = performance.now() - t3;
      expect(exported.fileName).toBe("06-mega-scale-350k.verified.xlsx");
      expect(exported.coverage).toMatchObject({ failures: 12, patched: 12, unpatchedRuleIds: [], familyCells: 20_000, patchedFamilyCells: 20_000 });
      expect(exported.omittedParts).toEqual([]);
      session.dispose();

      const t4 = performance.now();
      const again = await reaudit(exported.fileName, exported.bytes);
      const reauditMs = performance.now() - t4;
      expect(again.outcomes).toHaveLength(12);
      // No rule may stop at a time limit: every one finishes and holds.
      expect(again.outcomes.map((outcome) => outcome.kind)).toEqual(Array.from({ length: 12 }, () => "passed"));
      expect(loadMs + auditMs + verifyMs + exportMs + reauditMs).toBeLessThan(RUNAWAY_FLOW_MS);
    },
    RUNAWAY_FLOW_MS + 300_000,
  );
});
