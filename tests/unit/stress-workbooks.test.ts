/**
 * Every workbook in tests/stress-workbooks/ through the worker session, the
 * same code the browser tab runs, against what tests/stress-workbooks/INDEX.md
 * says it must do: load, Trust Ledger, Structural Scan, suggested rules,
 * audit, Verify all (refined, follow-up, and first-guarded fixes included),
 * download, and a re-audit of the downloaded file in a new session.
 *
 * A file added to the folder without a case here fails the coverage test.
 */
import { readdirSync } from "node:fs";
import path from "node:path";
import { createElement } from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { afterAll, describe, expect, it } from "vitest";
import { auditBlockedReason, auditVerdict, familyCoverageText, narrateState, prominentNotices, provenRuleIds } from "../../src/components/audit-state";
import { formatMonotonicDrop, formatScalar } from "../../src/components/format";
import ScanPanel from "../../src/components/inspector/ScanPanel";
import { WorkbookView } from "../../src/components/workbook-view";
import { type CellKey, DEMO_SEED, MAX_CELLS } from "../../src/core/contracts";
import { fileNameProblem } from "../../src/core/workbook-signature";
import { Session, SessionError, type SessionLoad } from "../../src/worker/session";
import { bytesOf, NUM_RUNS, reaudit, verifyAll } from "./support/flow";

const DIR = path.resolve(process.cwd(), "tests/stress-workbooks");
const HOSTILE_DIR = path.join(DIR, "08-hostile-and-security-suite");

const sessions: Session[] = [];
afterAll(() => {
  for (const session of sessions.splice(0)) session.dispose();
});

async function open(fileName: string, dir = DIR): Promise<{ session: Session; loaded: SessionLoad; view: WorkbookView }> {
  const session = new Session();
  sessions.push(session);
  const loaded = await session.load(fileName, await bytesOf(path.join(dir, fileName)));
  return { session, loaded, view: new WorkbookView(loaded.snapshot) };
}

function labels(loaded: SessionLoad): Record<string, number> {
  const counts: Record<string, number> = {};
  for (const entry of loaded.ledger) counts[entry.label] = (counts[entry.label] ?? 0) + 1;
  return counts;
}

function subjects(loaded: SessionLoad): (CellKey | undefined)[] {
  return loaded.rules.map((rule) => (rule.ok ? rule.subjectKey : undefined));
}

const specsOf = (loaded: SessionLoad) => loaded.rules.filter((rule) => rule.ok).map((rule) => rule.spec);

const WORKBOOKS = [
  "01-clean-and-false-positive-traps.xlsx",
  "02-structural-nightmare.xlsx",
  "03-modern-excel-and-parity.xlsx",
  "04-financial-cliffs-and-guards.xlsx",
  "05-sibling-rows-and-export-honesty.xlsx",
  "06-mega-scale-350k.xlsx",
  "07-zero-formula-and-all-unsupported.xlsx",
  "07b-zero-formula.xlsx",
];

const HOSTILE: Readonly<Record<string, RegExp | "opens">> = {
  "encrypted-password.xlsx": /^This workbook is password-protected \(encrypted\)/,
  "legacy-xls-renamed.xlsx": /^This is an older Excel 97-2003 \(\.xls\) workbook with an \.xlsx name/,
  "xlsb-renamed.xlsx": /^This is an Excel Binary Workbook \(\.xlsb\) with an \.xlsx name/,
  "csv-renamed.xlsx": /^This file is plain text \(it looks like a CSV or a text export\) renamed to \.xlsx/,
  "empty-file.xlsx": /^This file is empty \(0 bytes\)/,
  "empty-zip.xlsx": /^This file is a zip archive, not a valid Excel \.xlsx workbook\.$/,
  "docx-renamed.xlsx": /^This file is a Word document, not an Excel workbook\.$/,
  "pptx-renamed.xlsx": /^This file is a PowerPoint presentation, not an Excel workbook\.$/,
  "truncated.xlsx": /Its zip package is damaged or incomplete\.$/,
  "macro-enabled.xlsm": /save a copy as \.xlsx/i,
  "vba-inside.xlsx": "opens",
  "xss-payloads.xlsx": "opens",
  "dde-cmd.xlsx": "opens",
};

describe("the stress folder", () => {
  it("has a case here for every file, and INDEX.md lists each of them", async () => {
    expect(readdirSync(DIR).filter((name) => /\.xlsx$/.test(name)).sort()).toEqual(WORKBOOKS);
    expect(readdirSync(HOSTILE_DIR).sort()).toEqual(Object.keys(HOSTILE).sort());
    const index = (await bytesOf(path.join(DIR, "INDEX.md"))).byteLength > 0 ? new TextDecoder().decode(await bytesOf(path.join(DIR, "INDEX.md"))) : "";
    for (const name of [...WORKBOOKS, ...Object.keys(HOSTILE)]) expect(index).toContain(name);
  });
});

describe("01 clean model and false-positive traps", () => {
  it("finds no structural issue, matches Excel everywhere, and every rule holds: a true negative", async () => {
    const { session, loaded, view } = await open("01-clean-and-false-positive-traps.xlsx");
    expect([loaded.model.sheets.length, loaded.model.nonEmptyCellCount, loaded.model.formulaCount]).toEqual([3, 6_697, 644]);
    expect(loaded.scan.counts).toEqual({ loops: 0, mergedTraps: 0, lostLeadingZeros: 0 });
    expect(labels(loaded)).toEqual({ Verified: 644 });
    expect(subjects(loaded)).toEqual(["Customers!K4", "Customers!K5", "Dashboard!B3", "Dashboard!B5", "Dashboard!B6"]);
    // No rule on a division by 12: it cannot fail.
    for (const key of subjects(loaded)) expect(view.cell(key as CellKey)?.formula).not.toMatch(/\/12\b/);
    const done = await session.runFuzz(DEMO_SEED, NUM_RUNS, specsOf(loaded));
    expect(done.outcomes.map((outcome) => outcome.kind)).toEqual(["passed", "passed", "passed", "passed", "passed"]);
    expect(auditVerdict(done.outcomes)).toMatchObject({ kind: "clean", text: "No break found" });
    expect(done.candidates).toEqual([]);
    const html = renderToStaticMarkup(createElement(ScanPanel, scanProps(view, loaded)));
    expect(html).toContain("No structural issues in 3 sheets.");
  }, 60_000);
});

function scanProps(view: WorkbookView, loaded: SessionLoad) {
  return {
    view,
    scan: loaded.scan,
    focus: undefined,
    intentional: new Set<string>(),
    needsRecheck: false,
    busy: false,
    busyReason: undefined,
    onRecheck: () => undefined,
    onFocus: () => undefined,
    onToggleIntentional: () => undefined,
    onSelectCell: () => undefined,
  };
}

describe("02 structural nightmare", () => {
  it("reports 3 loops, 2 merged-cell traps, and 1 ID column missing zeros, and suggests no rule", async () => {
    const { loaded, view } = await open("02-structural-nightmare.xlsx");
    const { scan } = loaded;
    expect(scan.counts).toEqual({ loops: 3, mergedTraps: 2, lostLeadingZeros: 1 });
    expect(scan.loops.map((loop) => [loop.cells.length, loop.isPossibleLoop])).toEqual([
      [120, false],
      [3, false],
      [2, true],
    ]);
    expect(scan.loops[1].cells.map((ref) => `${ref.sheet}!${ref.address}`).sort()).toEqual(["Finance!B2", "Ops!B2", "Ops!B3"]);
    expect(scan.mergedTraps.map((trap) => `${trap.sheet}!${trap.range}`)).toEqual(["Inventory!C10:C11", "Inventory!B90:C90"]);
    expect(scan.lostLeadingZeros.map((column) => [`${column.sheet}!${column.column}`, column.header, column.affectedCells.length])).toEqual([
      ["Inventory!A", "SKU", 29],
    ]);
    // Every loop cell is Differs from Excel, with the circular-reference reason.
    const loopCells = new Set(scan.loops.flatMap((loop) => loop.cells.map((ref) => `${ref.sheet}!${ref.address}`)));
    expect(loopCells.size).toBe(125);
    for (const key of loopCells) {
      const entry = loaded.ledger.find((candidate) => `${candidate.ref.sheet}!${candidate.ref.address}` === key);
      expect(entry?.label, key).toBe("Divergent");
      expect(entry?.reason, key).toMatch(/circular/i);
    }
    expect(loaded.rules).toEqual([]);
    // The 120-cell loop is one summary line with the cells behind a toggle; the IF loop may be intentional.
    const html = renderToStaticMarkup(createElement(ScanPanel, scanProps(view, loaded)));
    expect(html).toContain("Loop of 120 cells across Loop");
    expect(html).toContain("Show the 120 cells");
    expect(html).not.toContain(scan.loops[0].chainText);
    expect(html).toContain("May be intentional (uses IF)");
    expect((html.match(/May be intentional \(uses IF\)/g) ?? []).length).toBe(1);
  });
});

describe("03 modern Excel and parity", () => {
  it("evaluates modern lookups, refuses to guess INDIRECT/OFFSET/LET/add-ins, and flags stale caches", async () => {
    const { session, loaded, view } = await open("03-modern-excel-and-parity.xlsx");
    expect(labels(loaded)).toEqual({ Verified: 10, Unsupported: 7, Divergent: 2 });
    const unsupported = loaded.ledger.filter((entry) => entry.label === "Unsupported");
    expect(unsupported.map((entry) => `${entry.ref.sheet}!${entry.ref.address}`)).toEqual([
      "Unsupported!B2",
      "Unsupported!B3",
      "Unsupported!B4",
      "Unsupported!B5",
      "Unsupported!B7",
      "Unsupported!B8",
      "Unsupported!B10",
    ]);
    const reasonOf = (address: string) => unsupported.find((entry) => entry.ref.address === address)?.reason ?? "";
    expect(reasonOf("B2")).toMatch(/INDIRECT/);
    expect(reasonOf("B3")).toMatch(/Unsupported!B2/);
    expect(reasonOf("B4")).toMatch(/OFFSET/);
    expect(reasonOf("B5")).toMatch(/Unsupported!B4/);
    expect(reasonOf("B7")).toMatch(/LET/);
    expect(reasonOf("B8")).toMatch(/RISKSCORE/);
    expect(reasonOf("B10")).toMatch(/FORECASTX/);
    // Evaluated, and matching Excel: XLOOKUP, IFS, exact VLOOKUP, SUMIF; SUMM is #NAME? in both.
    for (const key of ["Lookup!F2", "Lookup!F3", "Lookup!F4", "Lookup!F5", "Unsupported!B9"] as const) expect(view.cell(key)?.label, key).toBe("Verified");
    expect(loaded.ledger.filter((entry) => entry.label === "Divergent").map((entry) => `${entry.ref.sheet}!${entry.ref.address}`)).toEqual(["Stale!B3", "Stale!B4"]);
    // Percent formats as Excel shows them.
    const percents = ["B2", "B3", "B4", "B5", "B6", "B7", "B8"].map((address) => {
      const cell = view.cell(`Percents!${address}`);
      return formatScalar(cell?.value, cell?.numFmt);
    });
    expect(percents).toEqual(["12.5%", "-3.4%", "50%", "-25%", "9.1%", "(5.0%)", "0.0%"]);
    expect(subjects(loaded)).toEqual(["Lookup!F2", "Lookup!F3", "Lookup!F8", "Stale!B4"]);
    const done = await session.runFuzz(DEMO_SEED, NUM_RUNS, specsOf(loaded));
    expect(done.outcomes.map((outcome) => `${outcome.ruleId}=${outcome.kind}`)).toEqual(["I1=passed", "I2=passed", "I3=failed", "I4=failed"]);
    const { verifiedIds, responses } = await verifyAll(session, done.candidates);
    expect(responses.map((response) => response.verified.receipt.passed)).toEqual([true, true]);
    const exported = await session.exportXlsx(verifiedIds);
    // Stale!B4 differs from Excel, so the proof used DreadSheet's values: patched, not verified.
    expect(exported.fileName).toBe("03-modern-excel-and-parity.patched.xlsx");
    expect(exported.coverage.parityWarnings.map((warning) => warning.cell)).toEqual(["Stale!B4"]);
    const again = await reaudit(exported.fileName, exported.bytes);
    expect(again.outcomes.every((outcome) => outcome.kind === "passed")).toBe(true);
  }, 60_000);
});

describe("04 financial cliffs and guards", () => {
  it("fixes the runway, the payment, the DSCR behind it, and both IRRs; the tax and discount cliffs stay open by design", async () => {
    const { session, loaded } = await open("04-financial-cliffs-and-guards.xlsx");
    expect(labels(loaded)).toEqual({ Verified: 416 });
    expect(loaded.rules.map((rule) => (rule.ok ? `${rule.subjectKey} ${rule.ast.assertion.kind}` : "?"))).toEqual([
      "Runway!B5 not",
      "Loan!B4 not",
      "Loan!B8 not",
      "Returns!E1 not",
      "Returns!I1 not",
      "Returns!E4 not",
      "Tax!B7 monotonic",
      "Discount!B6 monotonic",
    ]);
    expect(subjects(loaded).some((key) => key?.startsWith("Monthly!"))).toBe(false);
    const done = await session.runFuzz(DEMO_SEED, NUM_RUNS, specsOf(loaded));
    expect(done.outcomes.filter((outcome) => outcome.kind === "failed").map((outcome) => outcome.ruleId)).toEqual(["I1", "I2", "I3", "I4", "I5", "I7", "I8"]);
    expect(done.outcomes.find((outcome) => outcome.ruleId === "I6")?.kind).toBe("passed");
    // A cliff shows both points of the drop it found.
    for (const id of ["I7", "I8"]) {
      const outcome = done.outcomes.find((candidate) => candidate.ruleId === id);
      if (outcome?.kind !== "failed") throw new Error(`${id} should fail`);
      const pair = outcome.failure.monotonicPair;
      expect(pair).toBeDefined();
      if (pair === undefined) continue;
      expect(pair.inputAfter).toBeGreaterThan(pair.inputBefore);
      const { subjectBefore, subjectAfter } = pair;
      expect(typeof subjectBefore === "number" && typeof subjectAfter === "number" && subjectAfter < subjectBefore).toBe(true);
      expect(formatMonotonicDrop(pair)).toMatch(/^Input: .+ → .+ · Output dropped: .+ → .+$/);
    }
    const { list, verifiedIds, states, responses } = await verifyAll(session, done.candidates);
    expect(list.filter((candidate) => candidate.patch === undefined).map((candidate) => candidate.subjectKey)).toEqual(["Tax!B7", "Discount!B6"]);
    for (const candidate of list.filter((entry) => entry.patch === undefined)) expect(candidate.reason).toMatch(/no automatic fix/);
    const dscr = list.find((candidate) => candidate.subjectKey === "Loan!B8" && candidate.followUpOf !== undefined);
    expect(dscr?.patch?.afterFormula).toBe("IF(B7=0,0,B6/B7)");
    expect(responses.every((response) => response.verified.receipt.passed)).toBe(true);
    expect([...provenRuleIds(states)].filter((id) => /^I\d+$/.test(id)).sort()).toEqual(["I1", "I2", "I3", "I4", "I5"]);
    const exported = await session.exportXlsx(verifiedIds);
    expect(exported.fileName).toBe("04-financial-cliffs-and-guards.partially-patched.xlsx");
    expect(exported.coverage).toMatchObject({ failures: 7, patched: 5, unpatchedRuleIds: ["I7", "I8"] });
    const again = await reaudit(exported.fileName, exported.bytes);
    expect(again.outcomes.map((outcome) => `${outcome.ruleId}=${outcome.kind}`)).toEqual([
      "I1=passed",
      "I2=passed",
      "I3=passed",
      "I4=passed",
      "I5=passed",
      "I6=passed",
      "I7=failed",
      "I8=failed",
    ]);
  }, 120_000);
});

describe("05 sibling rows and export honesty", () => {
  it("writes one guard into all 3,000 copies across 6 blocks, and the downloaded file holds", async () => {
    const { session, loaded } = await open("05-sibling-rows-and-export-honesty.xlsx");
    expect(subjects(loaded)).toEqual(["Ledger!J5", "Ledger!J6", "Summary!B3", "Summary!B4"]);
    const done = await session.runFuzz(DEMO_SEED, NUM_RUNS, specsOf(loaded));
    expect(done.outcomes.map((outcome) => `${outcome.ruleId}=${outcome.kind}`)).toEqual(["I1=failed", "I2=failed", "I3=passed", "I4=failed"]);
    expect(done.candidates).toHaveLength(1);
    const [candidate] = done.candidates;
    expect(candidate.patch?.afterFormula).toBe("IF(G5=0,0,I5/G5)");
    expect(candidate.family).toEqual({ range: "Ledger!J5:J3014", cells: 3_000, blocks: 6 });
    expect(candidate.patch?.siblings).toHaveLength(2_999);
    const { verifiedIds, responses } = await verifyAll(session, done.candidates);
    const { receipt } = responses[0].verified;
    expect(receipt.passed).toBe(true);
    expect(receipt.cellsPatched).toBe(3_000);
    expect(receipt.familyCellsChecked?.[0]).toBe("Ledger!J7");
    expect(receipt.familyCellsChecked?.at(-1)).toBe("Ledger!J3014");
    expect([...receipt.ruleIdsChecked].sort()).toEqual(["I1", "I2", "I4"]);
    const exported = await session.exportXlsx(verifiedIds);
    expect(exported.fileName).toBe("05-sibling-rows-and-export-honesty.verified.xlsx");
    expect(familyCoverageText(exported.coverage)).toBe("Patched 3,000 of 3,000 matching formula cells");
    const again = await reaudit(exported.fileName, exported.bytes);
    expect(again.outcomes.every((outcome) => outcome.kind === "passed")).toBe(true);
    // In the written file, rows of later blocks return 0 when their revenue is 0.
    const written = new Session();
    sessions.push(written);
    const reloaded = await written.load(exported.fileName, exported.bytes.slice(0));
    const view = new WorkbookView(reloaded.snapshot);
    expect(view.cell("Ledger!J2000")?.formula).toBe("IF(G2000=0,0,I2000/G2000)");
    const edit = written.setCells([
      { key: "Ledger!D2000", text: "0" },
      { key: "Ledger!D2950", text: "0" },
    ]);
    const after = view.withChanges(edit.edited, edit.changes, edit.editCount);
    expect(after.cell("Ledger!G2000")?.value).toBe(0);
    expect(after.cell("Ledger!J2000")?.value).toBe(0);
    expect(after.cell("Ledger!J2950")?.value).toBe(0);
  }, 120_000);
});

describe("06 mega scale (350,087 cells)", () => {
  it(
    "loads, audits, fixes all 12 rules with 4 regional family fixes, downloads .verified.xlsx, and the re-audit holds without a timeout",
    async () => {
      const t0 = performance.now();
      const { session, loaded, view } = await open("06-mega-scale-350k.xlsx");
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
      // Regional fixes take seconds, not a minute: each proves its own row and sampled copies.
      for (const response of responses) expect(response.ms, response.patchId).toBeLessThan(45_000);
      expect([...provenRuleIds(states)].filter((id) => /^I\d+$/.test(id)).length).toBe(12);

      const t3 = performance.now();
      const exported = await session.exportXlsx(verifiedIds);
      const exportMs = performance.now() - t3;
      expect(exported.fileName).toBe("06-mega-scale-350k.verified.xlsx");
      expect(exported.coverage).toMatchObject({ failures: 12, patched: 12, unpatchedRuleIds: [], familyCells: 20_000, patchedFamilyCells: 20_000 });
      session.dispose();

      const t4 = performance.now();
      const again = await reaudit(exported.fileName, exported.bytes);
      const reauditMs = performance.now() - t4;
      expect(again.outcomes).toHaveLength(12);
      // No rule may stop at a time limit: every one finishes and holds.
      expect(again.outcomes.map((outcome) => outcome.kind)).toEqual(Array.from({ length: 12 }, () => "passed"));
      expect(loadMs + auditMs + verifyMs + exportMs + reauditMs).toBeLessThan(240_000);
    },
    300_000,
  );
});

describe("07 zero formulas and all-unsupported", () => {
  it("07: every formula is Can't check, no rule is suggested, and a rule on Linked!B4 is refused with its reason", async () => {
    const { session, loaded } = await open("07-zero-formula-and-all-unsupported.xlsx");
    expect(labels(loaded)).toEqual({ Unsupported: 4 });
    expect(loaded.rules).toEqual([]);
    const spec = { id: "R1", text: "THE Linked!B4 SHALL have no errors", origin: "analyst" as const };
    expect(session.compile([spec])[0].ok).toBe(true);
    const done = await session.runFuzz(DEMO_SEED, NUM_RUNS, [spec]);
    expect(done.outcomes).toHaveLength(1);
    const [outcome] = done.outcomes;
    expect(outcome.kind).toBe("rejected");
    if (outcome.kind !== "rejected") return;
    expect(outcome.message).toMatch(/Linked!B2/);
    expect(outcome.message).toMatch(/INDIRECT/);
    const verdict = auditVerdict(done.outcomes);
    expect(verdict.kind).toBe("unchecked");
    expect(verdict.text).not.toBe("No break found");
    expect(auditVerdict([])).toMatchObject({ kind: "nothing", text: "Nothing to test" });
  });

  it("07b: no formulas, so Start audit is disabled and says why", async () => {
    const { loaded, view } = await open("07b-zero-formula.xlsx");
    expect(loaded.model.formulaCount).toBe(0);
    expect(loaded.model.nonEmptyCellCount).toBe(4_008);
    expect(loaded.rules).toEqual([]);
    expect(auditBlockedReason({ hasWorkbook: true, formulaCount: view.formulaCount, enabledRules: 0, seedValid: true, busyReason: undefined })).toBe(
      "No formulas in this workbook to test",
    );
    const narrated = narrateState({ phase: "ready", fileName: view.fileName, formulaCount: view.formulaCount, inputCount: view.inputCount, ruleCount: 0 });
    expect(narrated.text).toBe("Nothing to test: 07b-zero-formula.xlsx has no formulas.");
  });
});

describe("08 hostile and security suite", () => {
  const LIBRARY_TEXT = /jszip|central directory|TypeError|undefined|Cannot read|stack/i;

  for (const [name, expected] of Object.entries(HOSTILE)) {
    if (expected === "opens") continue;
    it(`${name}: a plain message, no library text`, async () => {
      const refusedByName = fileNameProblem(name);
      if (name.endsWith(".xlsm")) {
        // Refused by name before a byte is read.
        expect(refusedByName).toMatch(expected);
        return;
      }
      expect(refusedByName).toBeUndefined();
      const session = new Session();
      sessions.push(session);
      let error: unknown;
      try {
        await session.load(name, await bytesOf(path.join(HOSTILE_DIR, name)));
      } catch (caught) {
        error = caught;
      }
      expect(error).toBeInstanceOf(SessionError);
      const message = (error as SessionError).message;
      expect(message).toMatch(expected);
      expect(message).not.toMatch(LIBRARY_TEXT);
    });
  }

  it("vba-inside.xlsx opens with the macro banner and never runs the macros", async () => {
    const { loaded } = await open("vba-inside.xlsx", HOSTILE_DIR);
    expect(prominentNotices(loaded.model.warnings)).toEqual([expect.stringMatching(/^This workbook contains macros \(VBA\)\. DreadSheet never runs them/)]);
    expect(labels(loaded)).toEqual({ Verified: 1 });
  });

  it("xss-payloads.xlsx opens and every payload stays text", async () => {
    const { loaded, view } = await open("xss-payloads.xlsx", HOSTILE_DIR);
    expect(view.sheets.map((sheet) => sheet.name)).toEqual(["<svg onload=alert(1)>", "Notes"]);
    const texts: string[] = [];
    for (const [index, sheet] of view.sheets.entries()) {
      const { rows, cols } = view.extent(index);
      for (let r = 1; r <= rows; r++) {
        for (let c = 1; c <= cols; c++) {
          const value = view.cellAt(index, r, c)?.value;
          if (typeof value === "string") texts.push(value);
        }
      }
      expect(sheet.name.length).toBeGreaterThan(0);
    }
    expect(texts.some((text) => text.includes("<script>"))).toBe(true);
    expect(texts.some((text) => /<img[^>]*onerror/i.test(text))).toBe(true);
    expect(texts.some((text) => text.startsWith("javascript:"))).toBe(true);
    expect(texts.some((text) => text.length >= 5_000)).toBe(true);
    // React escapes text: rendering the scan of this workbook emits no live markup from its cells.
    const html = renderToStaticMarkup(createElement(ScanPanel, scanProps(view, loaded)));
    expect(html).not.toMatch(/<script|<svg onload|<img[^>]*onerror/i);
  });

  it("dde-cmd.xlsx: the DDE cell is Can't check with an external-link warning; nothing is run or fetched", async () => {
    const { loaded } = await open("dde-cmd.xlsx", HOSTILE_DIR);
    const unsupported = loaded.ledger.filter((entry) => entry.label === "Unsupported").map((entry) => `${entry.ref.sheet}!${entry.ref.address}`);
    expect(unsupported).toEqual(["Links!B1", "Links!B2", "Links!B3"]);
    expect(loaded.ledger.find((entry) => entry.ref.address === "B1")?.reason).toMatch(/DDE link .*never runs it/);
    expect(loaded.ledger.find((entry) => entry.ref.address === "B3")?.reason).toMatch(/WEBSERVICE/);
    const codes = loaded.model.warnings.map((warning) => warning.code);
    expect(codes).toContain("EXTERNAL_LINK");
    expect(loaded.model.warnings.find((warning) => warning.code === "EXTERNAL_LINK")?.message).toMatch(/never runs/);
  });
});
