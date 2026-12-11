/**
 * demo/saas-operating-model.xlsx, the Try Demo workbook (Phase 1A, P2-3/P2-4), through the worker
 * session as the UI drives it. Written by tools/generate-demo-workbook.ts; a copy re-saved by desktop
 * Excel or LibreOffice may replace it, so these checks are about properties, not bytes.
 */
import { readFile, stat } from "node:fs/promises";
import path from "node:path";
import JSZip from "jszip";
import { afterAll, describe, expect, it } from "vitest";
import { DEMO_SEED } from "../../src/core/contracts";
import { readExternalLinks } from "../../src/core/external-links";
import { Session, type SessionLoad } from "../../src/worker/session";
import { bytesOf, NUM_RUNS, reaudit, verifyAll } from "./support/flow";

const FILE = path.resolve(process.cwd(), "demo/saas-operating-model.xlsx");
const sessions: Session[] = [];
afterAll(() => {
  for (const session of sessions.splice(0)) session.dispose();
});

async function open(): Promise<{ session: Session; loaded: SessionLoad }> {
  const session = new Session();
  sessions.push(session);
  return { session, loaded: await session.load("saas-operating-model.xlsx", await bytesOf(FILE)) };
}

describe("the Try Demo workbook", () => {
  it("is a 3-sheet SaaS operating model of about 20,000 cells in at most 150 KB, every formula matching its saved value", async () => {
    expect((await stat(FILE)).size).toBeLessThanOrEqual(150 * 1024);
    const { loaded } = await open();
    expect(loaded.model.sheets.map((sheet) => sheet.name)).toEqual(["Assumptions", "Customers", "Model"]);
    expect(loaded.model.nonEmptyCellCount).toBeGreaterThanOrEqual(18_000);
    expect(loaded.model.nonEmptyCellCount).toBeLessThanOrEqual(22_000);
    expect(loaded.model.warnings).toEqual([]);
    expect(loaded.ledger.length).toBe(loaded.model.formulaCount);
    expect(loaded.ledger.every((entry) => entry.label === "Verified")).toBe(true);
  });

  it("holds one phantom link: a defined name into another workbook that no formula reads", async () => {
    const zip = await JSZip.loadAsync(await readFile(FILE));
    const links = await readExternalLinks(zip);
    expect(links).toHaveLength(1);
    expect(links[0].rels).toContain('Target="FX%20Rates%202024.xlsx" TargetMode="External"');
    const { loaded } = await open();
    const phantom = loaded.model.namedRanges.find((named) => named.name === "FX_EUR_USD");
    expect(phantom?.range).toMatch(/^'?\[1\]Rates'?!\$B\$2$/);
    const formulas = loaded.model.sheets.flatMap((sheet) => sheet.cells.flatMap((cell) => (cell.formula === undefined ? [] : [cell.formula])));
    expect(formulas.some((formula) => /FX_EUR_USD|\[\d+\]/i.test(formula))).toBe(false);
  });

  it("audits to exactly the 3 planted bug families, fixes every copy, and downloads a verified file that keeps the link", async () => {
    const { session, loaded } = await open();
    const specs = loaded.rules.flatMap((rule) => (rule.ok ? [rule.spec] : []));
    const done = await session.runFuzz(DEMO_SEED, NUM_RUNS, specs);
    expect(done.outcomes.every((outcome) => outcome.kind === "failed")).toBe(true);
    expect(done.candidates.map((candidate) => [candidate.family?.range, candidate.family?.cells])).toEqual([
      ["Customers!K2:K1601", 1_600],
      ["Model!F5:F28", 24],
      ["Model!I5:I28", 24],
    ]);
    expect(done.candidates.every((candidate) => candidate.patch !== undefined)).toBe(true);

    const { verifiedIds, responses } = await verifyAll(session, done.candidates);
    expect(responses.every((response) => response.verified.receipt.passed)).toBe(true);
    const exported = await session.exportXlsx(verifiedIds);
    expect(exported.fileName).toBe("saas-operating-model.verified.xlsx");
    expect(exported.coverage).toMatchObject({ unpatchedRuleIds: [], familyCells: 1_648, patchedFamilyCells: 1_648, uncoveredFamilies: [] });
    expect(exported.omittedParts).toEqual([]);
    expect(await readExternalLinks(await JSZip.loadAsync(exported.bytes))).toHaveLength(1);

    const again = await reaudit(exported.fileName, exported.bytes);
    expect(again.outcomes.length).toBeGreaterThan(0);
    expect(again.outcomes.every((outcome) => outcome.kind === "passed")).toBe(true);
  });
});
