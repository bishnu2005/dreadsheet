/**
 * Phase 2 item 1, the gate: the PDF made for the demo workbook and for the 85k
 * workbook says what their files and receipts say. The PDF is read back from
 * its bytes, and every figure is compared with a source of its own: hashes
 * from node:crypto, formulas from the two .xlsx files read with ExcelJS,
 * versions from the packages installed.
 */
import { createHash } from "node:crypto";
import { readFile } from "node:fs/promises";
import ExcelJS from "exceljs";
import { PDFDocument } from "pdf-lib";
import { beforeAll, describe, expect, it } from "vitest";
import { CONTRACTS_VERSION } from "../../src/core/contracts";
import { omittedPartText } from "../../src/core/export-loss";
import { renderReportPdf } from "../../src/report/pdf-report";
import { bytesOf } from "./support/flow";
import { type AuditedFile, auditedFile, pdfText } from "./support/report";

const FILES = [
  { name: "the demo workbook", path: "demo/saas-operating-model.xlsx", sha256: "f3ecdabbdd782c243844ee2024986ca856d82b9bcd01a30beaf0abc8016cca09" },
  // tests/regression-workbooks/INDEX.md records this hash.
  { name: "the 85k workbook", path: "tests/regression-workbooks/05-global-budget-85k.partially-patched.xlsx", sha256: "a7c8957becb31d8237ec23a11a99dbac58d2df001cefb5cbe16f1807655529d4" },
] as const;

function sha256(bytes: ArrayBuffer): string {
  return createHash("sha256").update(new Uint8Array(bytes)).digest("hex");
}

/** Without spaces, so a line break inside a formula or a list does not matter. */
function packed(text: string): string {
  return text.replace(/\s+/g, "");
}

async function installedVersion(name: string): Promise<string> {
  const parsed: unknown = JSON.parse(await readFile(`node_modules/${name}/package.json`, "utf8"));
  if (typeof parsed !== "object" || parsed === null || !("version" in parsed) || typeof parsed.version !== "string") throw new Error(`no version in ${name}`);
  return parsed.version;
}

async function formulaIn(bytes: ArrayBuffer, cell: string): Promise<string> {
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(bytes);
  const at = cell.lastIndexOf("!");
  return book.getWorksheet(cell.slice(0, at))?.getCell(cell.slice(at + 1)).formula ?? "";
}

describe.each(FILES)("the sign-off report for $name", ({ path, sha256: known }) => {
  let original: ArrayBuffer;
  let audited: AuditedFile;
  let pdf: Uint8Array;
  let strings: string[];
  let text: string;

  beforeAll(async () => {
    original = await bytesOf(path);
    audited = await auditedFile(path.slice(path.lastIndexOf("/") + 1), original, { download: true });
    pdf = await renderReportPdf(audited.report);
    strings = (await pdfText(pdf)).flat();
    text = packed(strings.join(" "));
  }, 300_000);

  it("prints the SHA-256 of the file that was opened and of the fixed copy", () => {
    const { exported } = audited;
    expect(exported).toBeDefined();
    if (exported === undefined) return;
    expect(sha256(original)).toBe(known);
    const fixed = sha256(exported.bytes);
    expect(fixed).not.toBe(known);
    expect(text).toContain(`SHA-256${known}`);
    expect(text).toContain(`FixedcopySHA-256${fixed}`);
    // Every SHA-256 in the PDF is one of the two.
    expect([...new Set(strings.filter((line) => /^[0-9a-f]{64}$/.test(line)))].sort()).toEqual([known, fixed].sort());
  });

  it("prints every receipt the download carries, field by field", () => {
    const { exported, report } = audited;
    expect(exported?.receipts.length).toBeGreaterThan(0);
    expect(report.receipts).toHaveLength(exported?.receipts.length ?? 0);
    for (const receipt of exported?.receipts ?? []) {
      expect(receipt.passed).toBe(true);
      expect(receipt.sourceSha256).toBe(known);
      expect(receipt.patchedSha256).toBe(exported === undefined ? "" : sha256(exported.bytes));
      const printed = [
        `Fix ID ${receipt.patchId}`,
        `Source SHA-256 ${receipt.sourceSha256}`,
        `Fixed file SHA-256 ${receipt.patchedSha256}`,
        `Rules checked ${receipt.ruleIdsChecked.join(", ")}`,
        `Tests The failing example, then ${receipt.numRuns.toLocaleString("en-US")} new inputs per rule. Test ID (seed) ${receipt.seed}`,
        `Cells written ${(receipt.cellsPatched ?? 1).toLocaleString("en-US")}`,
      ].join("");
      expect(text).toContain(packed(printed));
    }
  });

  it("prints the formula in the file and the formula in the fixed copy for every fix", async () => {
    const { exported, report } = audited;
    if (exported === undefined) throw new Error("nothing was exported");
    const formulas = report.findings.flatMap((finding) => (finding.formula === undefined ? [] : [finding.formula]));
    expect(formulas.length).toBeGreaterThan(0);
    for (const { cell, before, after } of formulas) {
      expect(before).toBe(`=${await formulaIn(original, cell)}`);
      expect(after).toBe(`=${await formulaIn(exported.bytes, cell)}`);
      expect(text).toContain(packed(`Formula in ${cell} Before ${before} After ${after}`));
    }
  }, 120_000);

  it("prints the rules with their results, the seed, the runs, and the versions", async () => {
    const { report, result } = audited;
    expect(text).toContain(`TestID(seed)${result.summary.seed}.`);
    expect(text).toContain(packed(`Up to ${result.numRuns.toLocaleString("en-US")} inputs per rule, ${result.summary.runsCompleted.toLocaleString("en-US")} run in all`));
    expect(text).toContain(packed(`HyperFormula ${await installedVersion("hyperformula")}, ExcelJS ${await installedVersion("exceljs")}, fast-check ${await installedVersion("fast-check")}`));
    expect(text).toContain(`Version${CONTRACTS_VERSION}`);
    expect(report.rules.map((rule) => rule.id)).toEqual(audited.loaded.rules.map((rule) => rule.spec.id));
    for (const outcome of result.outcomes) {
      const rule = report.rules.find((entry) => entry.id === outcome.ruleId);
      expect(rule?.result).toBe(outcome.kind === "passed" ? "Held" : "Broke, fix verified");
      expect(text).toContain(packed(`${rule?.id}${rule?.text}${rule?.source}${rule?.result}`));
    }
    expect(report.totals).toMatchObject({ rules: result.outcomes.length, fixed: result.outcomes.filter((outcome) => outcome.kind === "failed").length });
  });

  it("lists what a copy leaves out, and ends with an empty sign-off block", async () => {
    for (const part of audited.loaded.snapshot.omittedParts ?? []) expect(text).toContain(packed(omittedPartText(part)));
    if ((audited.loaded.snapshot.omittedParts ?? []).length === 0) expect(text).toContain(packed("Nothing DreadSheet knows of."));
    const doc = await PDFDocument.load(pdf);
    expect(doc.getSubject()).toBe(`SHA-256 ${known}`);
    const form = doc.getForm();
    expect(form.getFields().map((field) => field.getName()).sort()).toEqual(
      ["decision.approved", "decision.approvedWithNotes", "decision.notApproved", "prepared.date", "prepared.name", "prepared.role", "reviewed.date", "reviewed.name", "reviewed.notes", "reviewed.role"].sort(),
    );
    for (const id of ["prepared.name", "prepared.role", "prepared.date", "reviewed.name", "reviewed.role", "reviewed.date", "reviewed.notes"]) expect(form.getTextField(id).getText() ?? "").toBe("");
    for (const id of ["decision.approved", "decision.approvedWithNotes", "decision.notApproved"]) expect(form.getCheckBox(id).isChecked()).toBe(false);
  });
});
