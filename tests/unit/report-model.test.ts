/**
 * The report in the states the gate workbooks do not reach: fixes not verified
 * yet, rules turned off, an audit on edited cells, parts a copy leaves out,
 * names the PDF's fonts cannot write, and formulas longer than a page.
 */
import { describe, expect, it } from "vitest";
import { summaryRows, timeLimitNote } from "../../src/components/batch/batch-summary";
import { WorkbookView } from "../../src/components/workbook-view";
import { type CellKey, DEMO_SEED } from "../../src/core/contracts";
import { omittedPartText } from "../../src/core/export-loss";
import { renderReportPdf } from "../../src/report/pdf-report";
import { type GlyphPainter, pieces, plainLine, withoutForeign, wrap } from "../../src/report/pdf-text";
import { type AuditReport, buildReport, reportFileName, type ReportInput } from "../../src/report/report-model";
import type { CellInput } from "../../src/worker/protocol";
import { Session } from "../../src/worker/session";
import { bytesOf } from "./support/flow";
import { pdfText } from "./support/report";

const latin = (codePoint: number): boolean => codePoint >= 32 && codePoint < 256;

/** A one-pixel PNG, standing in for a word drawn on a canvas. */
const DOT = Uint8Array.from(Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==", "base64"));

async function audited(file: string, change: (input: ReportInput) => ReportInput = (input) => input, edits: readonly CellInput[] = []): Promise<AuditReport> {
  const session = new Session();
  try {
    const loaded = await session.load(file.slice(file.lastIndexOf("/") + 1), await bytesOf(file));
    let view = new WorkbookView(loaded.snapshot);
    let { rules } = loaded;
    if (edits.length > 0) {
      session.setCells(edits);
      const rebased = session.rebase();
      view = new WorkbookView(rebased.snapshot);
      rules = rebased.rules;
    }
    const result = await session.runFuzz(DEMO_SEED, 300, rules.filter((rule) => rule.ok).map((rule) => rule.spec));
    return buildReport(
      change({
        view,
        scan: loaded.scan,
        rules: rules.map((compiled) => ({ spec: compiled.spec, compiled, enabled: true })),
        result,
        verifications: new Map(),
        generatedAt: "2026-12-16T09:30:00.000Z",
      }),
    );
  } finally {
    session.dispose();
  }
}

async function textOf(report: AuditReport): Promise<string> {
  return (await pdfText(await renderReportPdf(report))).flat().join(" ");
}

describe("the report before every fix is verified", () => {
  it("says how many broken rules have no verified fix, and prints no receipt", async () => {
    const report = await audited("demo/saas-operating-model.xlsx");
    expect(report.totals.broke).toBeGreaterThan(0);
    expect(report.headline).toBe(`${report.totals.broke} broken rules without a verified fix`);
    expect(report.tone).toBe("bad");
    expect(report.receipts).toEqual([]);
    expect(report.download).toBeUndefined();
    expect(report.findings.map((finding) => finding.status)).not.toContain("Fixed and verified");
    const text = await textOf(report);
    expect(text).toContain("FIX PROPOSED, NOT VERIFIED");
    expect(text).toContain("No fix has been verified.");
    expect(text).not.toContain("Fixed copy SHA-256");
  });

  it("says where the time limit stopped the last check of a fix, and drops a cell that is proven", async () => {
    const report = await audited("demo/saas-operating-model.xlsx", (input) => {
      const failed = new Set(input.result.outcomes.filter((outcome) => outcome.kind === "failed").map((outcome) => outcome.ruleId));
      const subjects = input.rules.flatMap(({ spec, compiled }) => (compiled.ok && compiled.subjectKey !== undefined && failed.has(spec.id) ? [compiled.subjectKey] : []));
      const cut = { runsCompleted: 36, planned: 10_000, needed: 200, stopped: false };
      return { ...input, cutShort: [...subjects.slice(0, 1), "Model!A1" as CellKey].map((subject) => ({ ...cut, subject })) };
    });
    expect(report.totals.cutShort).toBe(1);
    expect(report.summary.join(" ")).toContain("1 last check stopped before enough inputs were tested");
    const text = await textOf(report);
    expect(text).toContain("stopped at the time limit after 36 of 10,000 inputs.");
    expect(text).not.toContain("Model!A1");
    expect(timeLimitNote(report)).toBe("1 check ran out of time. Open the file, verify its fixes, and press Keep checking.");
    const note = summaryRows([{ id: "a", fileName: "a.xlsx", byteLength: 1, state: { status: "done", report, elapsedMs: 1 } }])[1].at(-1);
    expect(note).toBe(`${report.headline}. ${timeLimitNote(report)}`);
  });

  it("lists a rule that was turned off as not run", async () => {
    const report = await audited("demo/saas-operating-model.xlsx", (input) => {
      const [first, ...rest] = input.rules;
      const { spec } = first;
      return {
        ...input,
        rules: [{ ...first, enabled: false }, ...rest],
        result: { ...input.result, outcomes: input.result.outcomes.filter((outcome) => outcome.ruleId !== spec.id) },
      };
    });
    expect(report.rules[0]).toMatchObject({ result: "Not run", tests: "0", note: "Turned off before the audit." });
  });

  it("says when the audit ran on cells changed after the file was opened", async () => {
    const untouched = await audited("fixtures/saas-runway.xlsx");
    expect(untouched.file.edits).toBe(0);
    const report = await audited("fixtures/saas-runway.xlsx", undefined, [{ key: "Runway!B3", text: "385,000" }]);
    expect(report.file.edits).toBe(1);
    expect(report.file.sha256).toBe(untouched.file.sha256);
    expect(await textOf(report)).toContain("1 cell was changed in DreadSheet after the file was opened.");
  });

  it("lists the parts a copy leaves out, with their file names", async () => {
    const report = await audited("tests/stress-workbooks/03-modern-excel-and-parity.xlsx", (input) => {
      const part = { kind: "slicer", count: 2, parts: ["xl/slicers/slicer1.xml", "xl/slicers/slicer2.xml"] } as const;
      return { ...input, view: Object.create(input.view, { omittedParts: { value: [part] } }) as WorkbookView };
    });
    expect(report.omitted).toHaveLength(1);
    const text = await textOf(report);
    expect(text).toContain(omittedPartText({ kind: "slicer", count: 2, parts: ["xl/slicers/slicer1.xml", "xl/slicers/slicer2.xml"] }));
    expect(text).toContain("xl/slicers/slicer2.xml");
  });
});

describe("the PDF for awkward text", () => {
  const base = audited("fixtures/unit-margin.xlsx");

  it("draws words the fonts cannot write as pictures, once each, and writes the rest as text", async () => {
    const painted: string[] = [];
    const painter: GlyphPainter = {
      measure: (text, size) => (text.length * size) / 4,
      paint: (text, size) => {
        painted.push(text);
        return Promise.resolve({ png: DOT, width: (text.length * size) / 4, height: size * 1.2, descent: size * 0.2 });
      },
    };
    const report = await base;
    const named = { ...report, file: { ...report.file, name: "予算 2026 final.xlsx", sheets: ["Übersicht", "Łódź", "مبيعات"] } };
    const bytes = await renderReportPdf(named, { painter });
    const text = (await pdfText(bytes)).flat().join(" ");
    expect(new Set(painted)).toEqual(new Set(["予算", "Łódź, مبيعات"]));
    expect(text).toContain("2026 final.xlsx");
    expect(text).toContain("Übersicht");
  });

  it("still makes a report without a painter", async () => {
    const report = await base;
    const text = await textOf({ ...report, file: { ...report.file, name: "Łódź 予算 😀.xlsx" } });
    expect(text).toContain("Lódz ?? ?.xlsx");
  });

  it("prints all of a formula that needs more than one page", async () => {
    const report = await base;
    const long = `=SUM(${Array.from({ length: 1_500 }, (_, i) => `A${i + 1}`).join(",")})`;
    const finding = { title: "Total (Sheet1!B1)", status: "Fix proposed, not verified", tone: "open", rules: ["R1: B1 never shows an error"], formula: { cell: "Sheet1!B1", before: long, after: `=IF(B2=0,0,${long.slice(1)})` }, notes: [] } as const;
    const text = (await textOf({ ...report, findings: [finding] })).replace(/\s+/g, "");
    // Page footers fall between the parts of the formula.
    const without = text.replace(/Auditedfile:SHA-256[0-9a-f]{16}…Page\d+of\d+/g, "");
    expect(without).toContain(`Before${long}`);
    expect(without).toContain(`After=IF(B2=0,0,${long.slice(1)})`);
  });
});

describe("text for the PDF", () => {
  it("keeps text on one line and spells out symbols the fonts lack", () => {
    expect(plainLine("a\r\nb\tc\u0000 ≤ 5 %")).toBe("a b c <= 5 %");
    expect(withoutForeign("Žluťoučký 100 €", latin)).toBe("Zlutoucký 100 ?");
  });

  it("splits text into what the fonts can write and what they cannot", () => {
    expect(pieces("Sheet 売上 高 total", latin)).toEqual([
      { text: "Sheet ", foreign: false },
      { text: "売上 高", foreign: true },
      { text: " total", foreign: false },
    ]);
    expect(pieces("", latin)).toEqual([]);
  });

  it("wraps at spaces, inside formulas after operators, and inside long words anywhere, losing nothing", () => {
    const measure = (text: string) => text.length;
    expect(wrap("one two three", 7, measure)).toEqual(["one two", "three"]);
    expect(wrap("=SUM(A1,B2)/C3", 8, measure, true)).toEqual(["=SUM(A1,", "B2)/C3"]);
    expect(wrap("abcdefghij", 4, measure)).toEqual(["abcd", "efgh", "ij"]);
    expect(wrap("", 4, measure)).toEqual([""]);
  });

  it("names the PDF after the workbook", () => {
    expect(reportFileName("Budget 2026.XLSX")).toBe("Budget 2026.audit-report.pdf");
  });
});
