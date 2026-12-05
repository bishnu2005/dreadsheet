/**
 * Excel parity fixes: OOXML function prefixes, functions the engine lacks,
 * `#NAME?` against a normal cached value, Unsupported propagation to
 * dependents, parity warnings on Divergent subjects, and both points of a
 * failed "never drops" rule.
 */
import * as ExcelJS from "exceljs";
import { afterEach, describe, expect, it } from "vitest";
import { type CellTrustEntry, DEMO_SEED } from "../../src/core/contracts";
import { compileRules } from "../../src/core/ears-compiler";
import { engineFormula } from "../../src/core/hf-parity";
import { isLoadError, type LoadResult, loadWorkbook } from "../../src/core/workbook-adapter";
import type { RuleSpec } from "../../src/worker/protocol";
import { Session } from "../../src/worker/session";

type Spec = {
  readonly address: string;
  readonly value?: number | string;
  readonly formula?: string;
  readonly result?: number | string | boolean | ExcelJS.CellErrorValue;
};

async function bytesOf(sheets: Readonly<Record<string, readonly Spec[]>>, names: readonly { name: string; range: string }[] = []): Promise<Uint8Array> {
  const workbook = new ExcelJS.Workbook();
  for (const [name, cells] of Object.entries(sheets)) {
    const sheet = workbook.addWorksheet(name);
    for (const cell of cells) {
      if (cell.formula !== undefined) {
        sheet.getCell(cell.address).value =
          cell.result === undefined ? { formula: cell.formula } : ({ formula: cell.formula, result: cell.result } as ExcelJS.CellFormulaValue);
      } else if (cell.value !== undefined) {
        sheet.getCell(cell.address).value = cell.value;
      }
    }
  }
  for (const named of names) workbook.definedNames.add(named.range, named.name);
  return new Uint8Array(await workbook.xlsx.writeBuffer());
}

const loads: LoadResult[] = [];
const sessions: Session[] = [];
afterEach(() => {
  for (const loaded of loads.splice(0)) loaded.hf.destroy();
  for (const session of sessions.splice(0)) session.dispose();
});

async function load(sheets: Readonly<Record<string, readonly Spec[]>>, names: readonly { name: string; range: string }[] = []): Promise<LoadResult> {
  const result = await loadWorkbook(await bytesOf(sheets, names), "parity.xlsx");
  if (isLoadError(result)) throw new Error(`${result.code} ${result.message}`);
  loads.push(result);
  return result;
}

function entry(result: LoadResult, key: string): CellTrustEntry {
  const found = result.ledger.find((e) => `${e.ref.sheet}!${e.ref.address}` === key);
  if (found === undefined) throw new Error(`no ledger entry for ${key}`);
  return found;
}

async function session(sheets: Readonly<Record<string, readonly Spec[]>>) {
  const bytes = await bytesOf(sheets);
  const buffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
  const created = new Session();
  sessions.push(created);
  const payload = await created.load("parity.xlsx", buffer);
  return { session: created, payload };
}

describe("engineFormula: OOXML prefixes", () => {
  it.each([
    ["_xlfn.XLOOKUP(1,A1:A3,B1:B3)", "XLOOKUP(1,A1:A3,B1:B3)"],
    ["_xlfn.IFS(A1>0,1,TRUE,0)+_xlfn.MAXIFS(B1:B3,A1:A3,\">0\")", "IFS(A1>0,1,TRUE,0)+MAXIFS(B1:B3,A1:A3,\">0\")"],
    ["_xlfn._xlws.SORT(A1:A3)", "SORT(A1:A3)"],
    ["_xlfn.LET(_xlpm.x,A1,_xlpm.x*2)", "LET(x,A1,x*2)"],
    ["_XLFN.textjoin(\",\",TRUE,A1:A3)", "textjoin(\",\",TRUE,A1:A3)"],
  ])("strips the prefixes from %j", (formula, expected) => {
    expect(engineFormula(formula)).toBe(expected);
  });

  it("leaves prefixes inside strings, quoted sheet names, and longer identifiers alone", () => {
    expect(engineFormula('IF(A1="_xlfn.X",1,0)')).toBe('IF(A1="_xlfn.X",1,0)');
    expect(engineFormula("'_xlfn.data'!A1*2")).toBe("'_xlfn.data'!A1*2");
    expect(engineFormula("my_xlfn.rate*2")).toBe("my_xlfn.rate*2");
    expect(engineFormula("SUM(A1:A3)")).toBe("SUM(A1:A3)");
  });
});

describe("Trust Ledger: modern Excel functions", () => {
  const LOOKUP: readonly Spec[] = [
    { address: "A1", value: "a" },
    { address: "A2", value: "b" },
    { address: "A3", value: "c" },
    { address: "B1", value: 10 },
    { address: "B2", value: 20 },
    { address: "B3", value: 30 },
  ];

  it("evaluates _xlfn.XLOOKUP, _xlfn.IFS, _xlfn.TEXTJOIN, and _xlfn.MAXIFS and verifies them against Excel", async () => {
    const result = await load({
      S: [
        ...LOOKUP,
        { address: "C1", formula: '_xlfn.XLOOKUP("b",A1:A3,B1:B3)', result: 20 },
        { address: "C2", formula: '_xlfn.IFS(B1>15,"big",TRUE,"small")', result: "small" },
        { address: "C3", formula: '_xlfn.TEXTJOIN("-",TRUE,A1:A3)', result: "a-b-c" },
        { address: "C4", formula: '_xlfn.MAXIFS(B1:B3,A1:A3,"<>c")', result: 20 },
        { address: "C5", formula: "C1*2", result: 40 },
      ],
    });
    for (const key of ["S!C1", "S!C2", "S!C3", "S!C4", "S!C5"]) expect(entry(result, key).label, key).toBe("Verified");
    // The model keeps the formula as the file stores it, so a patch export writes it back unchanged.
    expect(result.model.sheets[0].cells.find((cell) => cell.ref.address === "C1")?.formula).toBe('_xlfn.XLOOKUP("b",A1:A3,B1:B3)');
  });

  it("labels Excel functions the engine does not have Unsupported, naming the function", async () => {
    const result = await load({
      S: [
        ...LOOKUP,
        { address: "C1", formula: "_xlfn.LET(_xlpm.x,B1,_xlpm.x*2)", result: 20 },
        { address: "C2", formula: '_xlfn.TEXTBEFORE("a-b","-")', result: "a" },
        { address: "C3", formula: "_xlfn.XMATCH(20,B1:B3)", result: 2 },
      ],
    });
    for (const [key, name] of [
      ["S!C1", "LET"],
      ["S!C2", "TEXTBEFORE"],
      ["S!C3", "XMATCH"],
    ] as const) {
      const e = entry(result, key);
      expect(e.label, key).toBe("Unsupported");
      expect(e.unsupportedFunctions, key).toEqual([name]);
      expect(e.reason, key).toContain(name);
      expect(e.engineValue, key).toBeUndefined();
    }
  });

  it("labels add-in functions and defined names the file does not carry Unsupported when Excel cached a normal value", async () => {
    const result = await load({
      S: [
        { address: "A1", value: 3 },
        { address: "B1", formula: "_xludf.MYFUNC(A1)", result: 9 },
        { address: "B2", formula: "MissingRate*A1", result: 0.3 },
      ],
    });
    const addIn = entry(result, "S!B1");
    expect(addIn.label).toBe("Unsupported");
    expect(addIn.unsupportedFunctions).toEqual(["MYFUNC"]);
    expect(addIn.reason).toContain("MYFUNC");
    const name = entry(result, "S!B2");
    expect(name.label).toBe("Unsupported");
    expect(name.reason).toContain("MissingRate");
    expect(name.engineValue).toBeUndefined();
  });

  it("labels a function neither Excel's list nor the engine knows Unsupported when Excel saved a value, and names it", async () => {
    // Excel computed 5, so it knew the function (an add-in or a newer Excel); DreadSheet cannot check the cell.
    const result = await load({ S: [{ address: "A1", formula: "NO_SUCH_FUNCTION()", result: 5 }] });
    const e = entry(result, "S!A1");
    expect(e.label).toBe("Unsupported");
    expect(e.unsupportedFunctions).toEqual(["NO_SUCH_FUNCTION"]);
    expect(e.reason).toContain("NO_SUCH_FUNCTION");
    expect(e.engineValue).toBeUndefined();
  });

  it("keeps an unknown function Verified when Excel saved #NAME? too: Excel did not know it either", async () => {
    const result = await load({ S: [{ address: "A1", formula: "NO_SUCH_FUNCTION()", result: { error: "#NAME?" } }] });
    expect(entry(result, "S!A1")).toMatchObject({ label: "Verified", engineValue: { kind: "error", code: "#NAME?" } });
  });

  it("flags a DDE formula as never run, with an external-link warning", async () => {
    const result = await load({ S: [{ address: "A1", formula: "cmd|'/C calc'!A0", result: 0 }] });
    const e = entry(result, "S!A1");
    expect(e.label).toBe("Unsupported");
    expect(e.reason).toContain("DDE link");
    expect(result.model.warnings.some((warning) => warning.code === "EXTERNAL_LINK" && warning.message.includes("DDE"))).toBe(true);
  });
});

describe("Trust Ledger: cells fed by Unsupported cells", () => {
  const SHEET: readonly Spec[] = [
    { address: "A1", value: 5 },
    { address: "B1", formula: 'INDIRECT("A1")', result: 5 },
    { address: "B2", formula: "B1+1", result: 6 },
    { address: "B3", formula: "OFFSET(A1,0,0)", result: 5 },
    { address: "B4", formula: "B3*2", result: 10 },
    { address: "B5", formula: "B2+B4", result: 16 },
    { address: "B6", formula: "B1*3" },
    { address: "C1", formula: "A1*2", result: 10 },
  ];

  it("is never plain Verified: dependents inherit Unsupported and name the root cells", async () => {
    const result = await load({ S: SHEET });
    expect(entry(result, "S!B2")).toMatchObject({ label: "Unsupported", dependsOnUnsupported: ["S!B1"], engineValue: undefined });
    expect(entry(result, "S!B4")).toMatchObject({ label: "Unsupported", dependsOnUnsupported: ["S!B3"] });
    expect(entry(result, "S!B5")).toMatchObject({ label: "Unsupported", dependsOnUnsupported: ["S!B1", "S!B3"] });
    expect(entry(result, "S!B6")).toMatchObject({ label: "Unsupported", dependsOnUnsupported: ["S!B1"] });
    expect(entry(result, "S!B2").reason).toContain("S!B1");
    expect(entry(result, "S!B1").dependsOnUnsupported).toBeUndefined();
    expect(entry(result, "S!C1").label).toBe("Verified");
  });

  it("still compiles a rule on a dependent, and the audit names the unsupported precedent instead of 'No detected input'", async () => {
    const loaded = await load({ S: SHEET });
    expect("asts" in compileRules(["THE S!B2 SHALL have no errors"], loaded.model, loaded.ledger)).toBe(true);
    expect("error" in compileRules(["THE S!B1 SHALL have no errors"], loaded.model, loaded.ledger)).toBe(true);

    const { session: s } = await session({ S: SHEET });
    const specs: RuleSpec[] = [{ id: "R1", text: "THE S!B2 SHALL have no errors", origin: "analyst" }];
    const done = await s.runFuzz(DEMO_SEED, 100, specs);
    const [outcome] = done.outcomes;
    expect(outcome.kind).toBe("rejected");
    if (outcome.kind !== "rejected") return;
    expect(outcome.code).toBe("UNSUPPORTED_PRECEDENT");
    expect(outcome.message).toBe(
      "S!B2 depends on S!B1, which uses INDIRECT. DreadSheet does not evaluate INDIRECT, so this rule cannot be tested.",
    );
  });
});

describe("parity warnings on Divergent subjects", () => {
  // B3 holds a stale cached value: Excel saved 5, the formula gives 100/10 = 10.
  const STALE: readonly Spec[] = [
    { address: "A1", value: "Cash" },
    { address: "B1", value: 100 },
    { address: "A2", value: "Burn" },
    { address: "B2", value: 10 },
    { address: "A3", value: "Runway" },
    { address: "B3", formula: "B1/B2", result: 5 },
  ];

  it("attaches a parity warning to the audit and never names the export verified", async () => {
    const { session: s, payload } = await session({ S: STALE });
    expect(payload.ledger.find((e) => e.ref.address === "B3")?.label).toBe("Divergent");
    const done = await s.runFuzz(DEMO_SEED, 10_000, payload.rules.map((rule) => rule.spec));
    expect(done.parityWarnings).toEqual([
      {
        cell: "S!B3",
        ruleIds: ["I1"],
        excelValue: 5,
        engineValue: 10,
        message: "Excel saved 5 in S!B3 but DreadSheet computes 10, so results for this cell may not match Excel.",
      },
    ]);
    const candidate = done.candidates.find((c) => c.subjectKey === "S!B3");
    if (candidate?.patch === undefined) throw new Error("no patch for S!B3");
    const verified = await s.verify(candidate.patch, candidate.verifyConfig);
    expect(verified.receipt.passed).toBe(true);
    const exported = await s.exportXlsx([candidate.patch.patchId]);
    expect(exported.fullyPatched).toBe(false);
    expect(exported.fileName).toBe("parity.patched.xlsx");
    expect(exported.coverage.parityWarnings.map((warning) => warning.cell)).toEqual(["S!B3"]);
  }, 60_000);
});

describe("never-drops failures carry both points", () => {
  it("reports the input and output on both sides of the drop", async () => {
    const { session: s } = await session({
      S: [
        { address: "A1", value: "Gross income" },
        { address: "B1", value: 40_000 },
        { address: "A2", value: "Take-home" },
        { address: "B2", formula: "IF(B1>50000,B1*0.7,B1*0.9)", result: 36_000 },
      ],
    });
    const specs: RuleSpec[] = [{ id: "R1", text: "THE S!B2 SHALL be non-decreasing in S!B1", origin: "analyst" }];
    const done = await s.runFuzz(DEMO_SEED, 10_000, specs);
    const [outcome] = done.outcomes;
    expect(outcome.kind).toBe("failed");
    if (outcome.kind !== "failed") return;
    const pair = outcome.failure.monotonicPair;
    expect(pair).toBeDefined();
    if (pair === undefined) return;
    expect(pair.input).toBe("S!B1");
    expect(pair.subject).toBe("S!B2");
    expect(pair.inputBefore).toBeLessThan(pair.inputAfter);
    expect(pair.inputBefore).toBeLessThanOrEqual(50_000);
    expect(pair.inputAfter).toBeGreaterThan(50_000);
    expect(typeof pair.subjectBefore === "number" && typeof pair.subjectAfter === "number" && pair.subjectAfter < pair.subjectBefore).toBe(true);
    expect(outcome.failure.counterexample["S!B1"]).toBe(pair.inputBefore);
  }, 60_000);
});
