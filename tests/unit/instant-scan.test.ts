import { readFile } from "node:fs/promises";
import path from "node:path";
import * as ExcelJS from "exceljs";
import { describe, expect, it } from "vitest";
import type { InstantScanReport } from "../../src/core/contracts";
import { isIdentifierHeader, MERGED_CELL_TIP, runInstantScan } from "../../src/core/instant-scan";
import { calledFunctions } from "../../src/core/preflight-scanner";
import { isLoadError, type LoadResult, loadWorkbook } from "../../src/core/workbook-adapter";
import { FIXTURE_SPECS } from "../../tools/fixtures-spec";

const FIXTURES_DIR = path.resolve(process.cwd(), "fixtures");

type Content = string | number | boolean | Date | { readonly formula: string };

interface SheetBuild {
  readonly cells: Readonly<Record<string, Content>>;
  readonly merges?: readonly string[];
  readonly numFmts?: Readonly<Record<string, string>>;
}

/** Writes a workbook with ExcelJS and loads it with the Workbook_Adapter, as an upload would. */
async function build(
  sheets: Readonly<Record<string, SheetBuild>>,
  names: readonly { name: string; range: string }[] = [],
): Promise<LoadResult> {
  const workbook = new ExcelJS.Workbook();
  for (const [name, spec] of Object.entries(sheets)) {
    const sheet = workbook.addWorksheet(name);
    for (const [address, content] of Object.entries(spec.cells)) {
      sheet.getCell(address).value =
        typeof content === "object" && !(content instanceof Date) ? { formula: content.formula } : content;
    }
    for (const [address, numFmt] of Object.entries(spec.numFmts ?? {})) sheet.getCell(address).numFmt = numFmt;
    for (const range of spec.merges ?? []) sheet.mergeCells(range);
  }
  for (const named of names) workbook.definedNames.add(named.range, named.name);
  const result = await loadWorkbook(new Uint8Array(await workbook.xlsx.writeBuffer()), "built.xlsx");
  if (isLoadError(result)) throw new Error(`${result.code} ${result.message}`);
  return result;
}

async function scan(sheets: Readonly<Record<string, SheetBuild>>, names: readonly { name: string; range: string }[] = []): Promise<InstantScanReport> {
  const loaded = await build(sheets, names);
  try {
    return runInstantScan(loaded.model, loaded.hf);
  } finally {
    loaded.hf.destroy();
  }
}

const f = (formula: string): Content => ({ formula });

/** Opening balance, interest on the average balance, closing balance: the classic interest circularity. */
const LOAN: SheetBuild = {
  cells: {
    A8: "Opening Balance",
    C8: 1000,
    A9: "Interest",
    C9: f("C10*0.05"),
    A10: "Avg Balance",
    C10: f("(C8+C12)/2"),
    A11: "Repayment",
    C11: 100,
    A12: "Closing Balance",
    C12: f("C8+C9-C11"),
  },
};

describe("runInstantScan: circular references", () => {
  it("orders an interest circularity as a closed chain in calculation order with row labels", async () => {
    const report = await scan({ Loan: LOAN });
    expect(report.counts.loops).toBe(1);
    const [loop] = report.loops;
    expect(loop.id).toBe("loop:Loan!C9");
    expect(loop.cells.map((ref) => ref.address)).toStrictEqual(["C9", "C12", "C10"]);
    expect(loop.labels).toStrictEqual(["Interest", "Closing Balance", "Avg Balance"]);
    expect(loop.chainText).toBe("Interest (C9) -> Closing Balance (C12) -> Avg Balance (C10) -> Interest (C9)");
    expect(loop.isPossibleLoop).toBe(false);
    expect(loop.intentional).toBe(false);
  });

  it.each(["IF(C10>0,C10*0.05,0)", "IFS(C10>0,C10*0.05,TRUE(),0)", "IFERROR(C10*0.05,0)", "SWITCH(C11,100,C10*0.05,0)"])(
    "marks the loop as a possible loop when a member is %s",
    async (formula) => {
      const report = await scan({ Loan: { cells: { ...LOAN.cells, C9: f(formula) } } });
      expect(report.loops.map((loop) => [loop.id, loop.isPossibleLoop])).toStrictEqual([["loop:Loan!C9", true]]);
    },
  );

  it("does not count IF text inside a string literal as branching", async () => {
    const report = await scan({ Loan: { cells: { ...LOAN.cells, C9: f('C10*0.05+LEN("IF(")*0') } } });
    expect(report.loops[0]?.isPossibleLoop).toBe(false);
  });

  it("reports a cell that reads itself through a whole-column range, clamped to the populated rows", async () => {
    const report = await scan({ Sheet1: { cells: { A1: "Amounts", A2: 5, A3: f("SUM(A:A)"), C7: f("SUM(7:7)"), D5000: 1 } } });
    expect(report.loops.map((loop) => loop.chainText)).toStrictEqual(["Amounts (A3) -> Amounts (A3)", "C7 -> C7"]);
    expect(report.loops.map((loop) => loop.cells.length)).toStrictEqual([1, 1]);
  });

  it("does not report acyclic formulas, including one that reads the range next to it", async () => {
    const report = await scan({ Sheet1: { cells: { A1: 1, A2: 2, B1: f("SUM(A:A)"), C1: f("B1*2"), C2: f("C1+B1") } } });
    expect(report.loops).toStrictEqual([]);
    expect(report.counts.loops).toBe(0);
  });

  it("follows defined names across sheets and qualifies addresses when a loop spans sheets", async () => {
    const report = await scan(
      {
        Calc: { cells: { A2: "Scaled", B2: f("Rate*100") } },
        "Rate Inputs": { cells: { A1: "Rate", B1: f("Calc!B2/1000") } },
      },
      [{ name: "Rate", range: "'Rate Inputs'!$B$1" }],
    );
    expect(report.loops.map((loop) => loop.chainText)).toStrictEqual([
      "Scaled (Calc!B2) -> Rate ('Rate Inputs'!B1) -> Scaled (Calc!B2)",
    ]);
  });

  it("visits every member of a component that is not a simple cycle, along real edges only", async () => {
    // A1 <-> B1 and A1 <-> C1: one component, no single cycle through all three.
    const report = await scan({ Sheet1: { cells: { A1: f("B1+C1"), B1: f("A1"), C1: f("A1") } } });
    expect(report.loops.map((loop) => loop.chainText)).toStrictEqual(["A1 -> B1 -> A1 -> C1 -> A1"]);
    expect(report.loops[0].cells.map((ref) => ref.address)).toStrictEqual(["A1", "B1", "C1"]);
  });

  it("does not build edges from cells loaded from Excel's cache (Unsupported constructs)", async () => {
    const report = await scan({ Sheet1: { cells: { A1: f('INDIRECT("B1")'), B1: f("A1+1") } } });
    expect(report.loops).toStrictEqual([]);
  });
});

describe("runInstantScan: merged-cell traps", () => {
  const TABLE: SheetBuild = {
    cells: {
      A1: "Region",
      B1: "Q1",
      D1: "Total",
      A2: "North",
      B2: 10,
      C2: 11,
      D2: 21,
      A3: "South",
      B3: 12,
      D3: 12,
      A4: "East",
      B4: 1,
      C4: 2,
      D4: 3,
    },
    merges: ["B1:C1", "B3:C3"],
  };

  it("flags merged ranges in a table's header and data rows, with the tip", async () => {
    const report = await scan({ Sales: TABLE });
    expect(report.mergedTraps).toStrictEqual([
      { id: "merge:Sales!B1:C1", sheet: "Sales", range: "B1:C1", headerRow: 1, tip: MERGED_CELL_TIP },
      { id: "merge:Sales!B3:C3", sheet: "Sales", range: "B3:C3", headerRow: 1, tip: MERGED_CELL_TIP },
    ]);
    expect(MERGED_CELL_TIP).toBe("Use Center Across Selection instead of merging so filters and lookups keep working.");
    expect(report.counts.mergedTraps).toBe(2);
  });

  it("ignores merged titles and notes separated from the table by an empty row", async () => {
    const shifted: Record<string, Content> = { A1: "Sales report", A12: "Prepared by FP&A" };
    for (const [address, value] of Object.entries(TABLE.cells)) {
      const [, col, row] = /^([A-Z]+)(\d+)$/.exec(address) ?? [];
      shifted[`${col}${Number(row) + 2}`] = value;
    }
    const report = await scan({ Sales: { cells: shifted, merges: ["A1:D1", "A12:C12", "B5:C5"] } });
    expect(report.mergedTraps.map((trap) => [trap.range, trap.headerRow])).toStrictEqual([["B5:C5", 3]]);
  });

  it("needs a header of two or more text labels followed by two data rows", async () => {
    const report = await scan({
      OneRow: { cells: { A1: "Name", B1: "City", A2: "Acme", B2: "Paris" }, merges: ["A2:B2"] },
      NumberHeader: { cells: { A1: "Name", B1: 2026, A2: "x", B2: 1, A3: "y", B3: 2 }, merges: ["A3:B3"] },
      Labels: { cells: { A1: "Name", B1: "City", A2: "Acme", B2: "Paris", A3: "Beta", B3: "Rome" }, merges: ["A3:B3"] },
    });
    expect(report.mergedTraps.map((trap) => `${trap.sheet}!${trap.range}`)).toStrictEqual(["Labels!A3:B3"]);
  });
});

describe("runInstantScan: lost leading zeros", () => {
  const table = (ids: readonly Content[], header = "Invoice No"): SheetBuild => {
    const cells: Record<string, Content> = { A1: header, B1: "Customer" };
    ids.forEach((id, i) => {
      cells[`A${i + 2}`] = id;
      cells[`B${i + 2}`] = `Customer ${i}`;
    });
    return { cells };
  };
  const LOOKUP_MISS =
    'Excel strips leading zeros from numeric IDs, so VLOOKUP, XLOOKUP, and MATCH silently miss when one side holds "00142" and the other 142.';

  it("flags stripped numbers next to zero-padded text IDs, pointing at the numbers", async () => {
    const report = await scan({ Invoices: table(["00418", 419, 421]) });
    expect(report.lostLeadingZeros).toStrictEqual([
      {
        id: "zeros:Invoices!A1",
        sheet: "Invoices",
        column: "A",
        header: "Invoice No",
        affectedCells: [
          { sheet: "Invoices", address: "A3", row: 3, col: 1 },
          { sheet: "Invoices", address: "A4", row: 4, col: 1 },
        ],
        reason: `"Invoice No" holds zero-padded IDs ("00418" in A2) next to shorter IDs (419 in A3) that look like they lost their leading zeros. ${LOOKUP_MISS}`,
      },
    ]);
    expect(report.counts.lostLeadingZeros).toBe(1);
  });

  it.each([
    ["Month Number", [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]],
    ["Week Number", [1, 2, 3, 40, 52]],
    ["Number of Customers", [410, 445, 480]],
    ["No. of Dependents", [0, 1, 2, 3, 4]],
    ["# of Units", [5, 12, 30]],
    ["ID", [101, 102, 103]],
    ["OrderID", [101, 102, 103]],
    ["Invoice No", [142, 143, 1044]],
    ["Customer ID", ["142", 143, "144"]],
  ] as const)("does not flag %j holding plain numbers without evidence of stripped zeros", async (header, ids) => {
    const report = await scan({ Data: table(ids, header) });
    expect(report.lostLeadingZeros).toStrictEqual([]);
  });

  it("flags a postal-code column whose numbers are shorter than its fixed width", async () => {
    const report = await scan({ Customers: table([90210, 2134, 10001], "ZIP") });
    const [finding] = report.lostLeadingZeros;
    expect(finding.affectedCells.map((ref) => ref.address)).toStrictEqual(["A3"]);
    expect(finding.reason).toBe(
      `"ZIP" is a fixed-width code, but 2134 in A3 has fewer digits than 90210 in A2, so it looks like it lost its leading zeros. ${LOOKUP_MISS}`,
    );
  });

  it("flags numeric IDs whose number format pads them with zeros", async () => {
    const sheet = table([4501, 4502, 4503], "Account No");
    const report = await scan({ Accounts: { ...sheet, numFmts: { A2: "000000", A3: "000000", A4: "000000" } } });
    const [finding] = report.lostLeadingZeros;
    expect(finding.affectedCells.map((ref) => ref.address)).toStrictEqual(["A2", "A3", "A4"]);
    expect(finding.reason).toBe(
      `"Account No" stores IDs as numbers shown with leading zeros (4501 in A2 uses the format 000000), so text lookups for "004501" miss. ${LOOKUP_MISS}`,
    );
  });

  it("flags zero-padded text next to shorter IDs, as text or as numbers", async () => {
    const report = await scan({ Invoices: table(["00142", "143", 7, "00150"], "SKU") });
    const [finding] = report.lostLeadingZeros;
    expect(finding.affectedCells.map((ref) => ref.address)).toStrictEqual(["A3", "A4"]);
    expect(finding.reason).toBe(
      `"SKU" holds zero-padded IDs ("00142" in A2) next to shorter IDs ("143" in A3) that look like they lost their leading zeros. ${LOOKUP_MISS}`,
    );
  });

  it("leaves consistent text IDs, date columns, and non-identifier headers alone", async () => {
    const report = await scan({
      Text: table(["INV-001", "INV-002", "INV-003"]),
      Padded: table(["00142", "00143", "01044"]),
      Dates: {
        cells: { A1: "Invoice Date", B1: "Customer", A2: new Date(Date.UTC(2026, 0, 5)), B2: "x", A3: new Date(Date.UTC(2026, 0, 6)), B3: "y" },
        numFmts: { A2: "yyyy-mm-dd", A3: "[$-409]d mmm yyyy" },
      },
      Amounts: table([142, 143, 144], "Amount Paid"),
      Formulas: table([f("ROW()*100"), f("ROW()*100"), f("ROW()*100")]),
    });
    expect(report.lostLeadingZeros).toStrictEqual([]);
  });

  it.each([
    ["Invoice No", true],
    ["InvoiceNo", true],
    ["inv. no.", true],
    ["Customer ID", true],
    ["customerId", true],
    ["GSTINNumber", true],
    ["PAN", true],
    ["HSN Code", true],
    ["SKU-12", true],
    ["Ref #", true],
    ["Voucher", true],
    ["Bill", true],
    ["Doc", true],
    ["Account No", true],
    ["Account #", true],
    ["Order ID", true],
    ["OrderID", true],
    ["Employee Number", true],
    ["ZIP", true],
    ["Postal Code", true],
    ["Month Number", false],
    ["Week Number", false],
    ["Year No", false],
    ["Number of Customers", false],
    ["No. of Dependents", false],
    ["# of Units", false],
    ["Number", false],
    ["No", false],
    ["Count", false],
    ["Qty", false],
    ["Paid", false],
    ["Invoices", false],
    ["Reference", false],
    ["Panel", false],
    ["Video", false],
    ["Amount", false],
  ])("isIdentifierHeader(%j) is %s", (header, expected) => {
    expect(isIdentifierHeader(header)).toBe(expected);
  });
});

describe("runInstantScan: purity and fixtures", () => {
  it("leaves the model and the HF_Instance unchanged and returns the same report twice", async () => {
    const loaded = await build({
      Loan: LOAN,
      Sales: { cells: { A1: "Invoice No", B1: "Amount", A2: 142, B2: 1, A3: "00143", B3: 2 }, merges: ["A3:B3"] },
    });
    try {
      const model = structuredClone(loaded.model);
      const sheets = loaded.hf.getAllSheetsSerialized();
      const names = loaded.hf.getAllNamedExpressionsSerialized();
      const first = runInstantScan(loaded.model, loaded.hf);
      const second = runInstantScan(loaded.model, loaded.hf);
      expect(second).toStrictEqual(first);
      expect(first.counts).toStrictEqual({ loops: 1, mergedTraps: 1, lostLeadingZeros: 1 });
      expect(loaded.model).toStrictEqual(model);
      expect(loaded.hf.getAllSheetsSerialized()).toStrictEqual(sheets);
      expect(loaded.hf.getAllNamedExpressionsSerialized()).toStrictEqual(names);
    } finally {
      loaded.hf.destroy();
    }
  });

  it.each(FIXTURE_SPECS.map((spec) => spec.fileName))("reports no structural issue in %s", async (fileName) => {
    const result = await loadWorkbook(await readFile(path.join(FIXTURES_DIR, fileName)), fileName);
    if (isLoadError(result)) throw new Error(`${fileName}: ${result.code} ${result.message}`);
    try {
      const report = runInstantScan(result.model, result.hf);
      expect(report).toStrictEqual({
        loops: [],
        mergedTraps: [],
        lostLeadingZeros: [],
        counts: { loops: 0, mergedTraps: 0, lostLeadingZeros: 0 },
      });
    } finally {
      result.hf.destroy();
    }
  });
});

describe("calledFunctions", () => {
  it.each([
    ["IF(A1>0,SUM(B1:B3),0)", ["IF", "SUM"]],
    ["_xlfn.IFS(A1>0,1)+_xlfn.SWITCH(A1,1,2)", ["IFS", "SWITCH"]],
    ['IFERROR(A1,"IF(")', ["IFERROR"]],
    ["'IF Sheet'!A1+if (B1,1,2)", ["IF"]],
    ["IFRATE*2+Sheet1!A1", []],
    ["SUM(A1)+sum(A2)", ["SUM"]],
  ])("%s calls %j", (formula, expected) => {
    expect(calledFunctions(formula)).toStrictEqual(expected);
  });
});
