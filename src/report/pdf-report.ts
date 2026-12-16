/**
 * Draws an `AuditReport` as a PDF with pdf-lib (Phase 2 item 1). This module
 * and pdf-writer.ts are the only ones that import pdf-lib, and they load with
 * a dynamic `import()` when someone makes a report (make-report.ts), so
 * neither the start page nor the workbook editor carries it. Everything
 * happens on this computer: no font, picture, or template is downloaded.
 */
import { PDFDocument, StandardFonts } from "pdf-lib";
import { formatCount } from "@/components/format";
import { dateText } from "@/core/licence";
import type { GlyphPainter } from "./pdf-text";
import { BOTTOM, MARGIN, PAGE, rgbOf, type TextStyle, TONE, WIDTH, Writer, type Ink } from "./pdf-writer";
import type { AuditReport, ReportFinding, ReportReceipt } from "./report-model";

const MONO = { font: "mono", size: 8.5 } as const;
/** Room a finding's title and failing example, or a whole receipt, should have before a page ends. */
const FINDING_HEIGHT = 110;
const RECEIPT_HEIGHT = 170;

/** "16 December 2026, 15:47 UTC". */
function timeText(iso: string): string {
  return `${dateText(iso.slice(0, 10))}, ${iso.slice(11, 16)} UTC`;
}

function enginesText(engines: AuditReport["engines"]): string {
  return `HyperFormula ${engines.hyperformula}, ExcelJS ${engines.exceljs}, fast-check ${engines.fastCheck}`;
}

async function titleAndResult(writer: Writer, report: AuditReport): Promise<void> {
  writer.gap(8);
  await writer.line("DREADSHEET", MARGIN, writer.y, { font: "bold", size: 9, color: "pencil" });
  writer.gap(24);
  await writer.line("AUDIT SIGN-OFF REPORT", MARGIN, writer.y, { font: "bold", size: 22 });
  writer.gap(8);
  writer.rule(2.4);
  writer.gap(4);
  await writer.paragraph(report.file.name, { font: "bold", size: 12 });
  await writer.paragraph(`Made on ${timeText(report.generatedAt)}${report.licensedTo === undefined ? "" : ` with DreadSheet Pro, licensed to ${report.licensedTo}`}`, { size: 9, color: "pencil" });
  writer.gap(12);

  // The result in one box: the only part many readers will look at.
  const inside = WIDTH - 28;
  const headline = writer.lines(report.headline, inside, { font: "bold", size: 14 });
  const lines = report.summary.flatMap((text) => writer.lines(text, inside));
  const height = headline.length * 18 + lines.length * 13 + 20;
  const bottom = writer.y - height;
  writer.box(MARGIN + 4, bottom - 4, WIDTH - 4, height, "ink");
  writer.box(MARGIN, bottom, WIDTH - 4, height, report.tone === "good" ? "lime" : TONE[report.tone].fill, { color: "ink", width: 1.6 });
  let y = writer.y - 5;
  for (const line of headline) {
    y -= 17;
    await writer.line(line, MARGIN + 12, y + 1, { font: "bold", size: 14 });
  }
  for (const line of lines) {
    y -= 13;
    await writer.line(line, MARGIN + 12, y);
  }
  writer.y = bottom - 6;
}

async function fileFacts(writer: Writer, report: AuditReport): Promise<void> {
  const { file, download } = report;
  await writer.heading("The file");
  await writer.fact("Name", file.name);
  await writer.fact("SHA-256", file.sha256, MONO);
  await writer.fact("Size", `${formatCount(file.byteLength)} bytes`);
  await writer.fact(
    "Contents",
    `${formatCount(file.cells)} filled cells, ${formatCount(file.formulas)} formulas, and ${formatCount(file.inputs)} inputs on ${formatCount(file.sheets.length)} ${file.sheets.length === 1 ? "sheet" : "sheets"}: ${file.sheets.join(", ")}`,
  );
  if (file.edits > 0) {
    await writer.fact(
      "Edits before the audit",
      `${formatCount(file.edits)} ${file.edits === 1 ? "cell was" : "cells were"} changed in DreadSheet after the file was opened. The SHA-256 above is the file as opened; the audit ran on it with those edits.`,
      { font: "bold" },
    );
  }
  if (download !== undefined) {
    await writer.fact("Fixed copy", `${download.name}, ${formatCount(download.byteLength)} bytes`);
    await writer.fact("Fixed copy SHA-256", download.sha256, MONO);
  }
}

async function method(writer: Writer, report: AuditReport): Promise<void> {
  await writer.heading("How it was checked");
  await writer.fact("Tests", `Up to ${formatCount(report.plannedTests)} inputs per rule, ${formatCount(report.testsRun)} run in all`);
  await writer.fact("Test ID (seed)", `${report.seed}. The same file, rules, and seed give the same result again.`);
  await writer.fact("Engines", enginesText(report.engines));
  await writer.fact("DreadSheet contracts", `Version ${report.contractsVersion}`);
  await writer.fact("Formulas and Excel", report.parity.map(({ label, count }) => `${label} ${formatCount(count)}`).join(", "));
  await writer.paragraph(
    "Verified: DreadSheet calculates the value Excel saved. Divergent: it calculates another one. Unsupported: it cannot calculate the formula, so it did not test it. No Excel value: the file holds no saved value to compare with.",
    { size: 8.5, indent: 128, color: "pencil" },
  );
  for (const note of report.parityNotes) await writer.paragraph(note, { size: 9, bullet: true });
}

async function rulesTable(writer: Writer, report: AuditReport): Promise<void> {
  const widths = { id: 38, source: 74, result: 92, tests: 74 };
  const columns = [
    { title: "Rule", width: widths.id },
    { title: "What must hold", width: WIDTH - widths.id - widths.source - widths.result - widths.tests },
    { title: "Source", width: widths.source },
    { title: "Result", width: widths.result },
    { title: "Tests run", width: widths.tests },
  ];
  const size = 8.5;
  const step = size * 1.34;
  const header = async () => {
    writer.gap(13);
    let x = MARGIN;
    for (const column of columns) {
      await writer.line(column.title, x, writer.y, { font: "bold", size: 8, color: "pencil" });
      x += column.width;
    }
    writer.gap(4);
    writer.rule(0.8);
  };
  await header();
  for (const rule of report.rules) {
    const cells: readonly { readonly lines: readonly string[]; readonly style: TextStyle }[] = [
      { lines: writer.lines(rule.id, columns[0].width - 4, { font: "bold", size }), style: { font: "bold", size } },
      { lines: writer.lines(rule.text, columns[1].width - 10, { size }), style: { size } },
      { lines: writer.lines(rule.source, columns[2].width - 6, { size }), style: { size } },
      { lines: writer.lines(rule.result, columns[3].width - 6, { font: "bold", size }), style: { font: "bold", size, color: TONE[rule.tone].text } },
      { lines: writer.lines(rule.tests, columns[4].width, { size }), style: { size } },
    ];
    const note = rule.note === undefined ? [] : writer.lines(rule.note, WIDTH - columns[0].width, { size: 8 });
    const rows = Math.max(...cells.map(({ lines }) => lines.length));
    if (writer.ensure(rows * step + note.length * 10.5 + 8)) await header();
    const top = writer.y - 3;
    let x = MARGIN;
    for (const [i, { lines, style }] of cells.entries()) {
      for (const [row, line] of lines.entries()) await writer.line(line, x, top - (row + 1) * step + 2, style);
      x += columns[i].width;
    }
    writer.y = top - rows * step;
    for (const line of note) {
      writer.gap(10.5);
      await writer.line(line, MARGIN + columns[0].width, writer.y, { size: 8, color: "pencil" });
    }
    writer.gap(4);
    writer.rule(0.6, "grid");
  }
}

/** A formula in a bordered box, in as many page-sized boxes as it needs (Excel allows 8,192 characters). */
async function formulaBox(writer: Writer, label: string, formula: string, fill: Ink): Promise<void> {
  const step = 11.5;
  const left = MARGIN + 11;
  let rest = writer.lines(formula, WIDTH - 11 - 52 - 8, { ...MONO, formula: true });
  writer.ensure(Math.min(rest.length, 4) * step + 10);
  for (let first = true; rest.length > 0; first = false) {
    if (!first) writer.newPage();
    const part = rest.slice(0, Math.max(1, Math.floor((writer.y - BOTTOM - 10) / step)));
    rest = rest.slice(part.length);
    const height = part.length * step + 8;
    writer.box(left, writer.y - height, WIDTH - 11, height, fill, { color: "ink", width: 0.8 });
    if (first) await writer.line(label, left + 7, writer.y - 12.5, { font: "bold", size: 8 });
    for (const [i, line] of part.entries()) await writer.line(line, left + 52, writer.y - 12.5 - i * step, MONO);
    writer.gap(height);
  }
}

async function findingBlock(writer: Writer, finding: ReportFinding, number: number): Promise<void> {
  writer.ensure(FINDING_HEIGHT);
  writer.gap(17);
  const badge = await writer.badge(finding.status, finding.tone);
  const bold = { font: "bold", size: 10.5 } as const;
  for (const [i, line] of writer.lines(`${number}. ${finding.title}`, WIDTH - badge - 12, bold).entries()) {
    if (i > 0) writer.gap(13);
    await writer.line(line, MARGIN, writer.y, bold);
  }
  writer.gap(3);
  const inside = { size: 9, indent: 11 } as const;
  for (const rule of finding.rules) await writer.paragraph(`Broken rule ${rule}`, inside);
  if (finding.example !== undefined) {
    await writer.paragraph("Failing example", { ...inside, font: "bold" });
    for (const change of finding.example.changes) await writer.paragraph(change, { ...inside, bullet: true });
    await writer.paragraph(finding.example.outcome, { ...inside, bullet: true, color: "red" });
  }
  if (finding.formula !== undefined) {
    writer.ensure(64);
    writer.gap(3);
    await writer.paragraph(`Formula in ${finding.formula.cell}`, { ...inside, font: "bold" });
    writer.gap(4);
    await formulaBox(writer, "Before", finding.formula.before, "white");
    await formulaBox(writer, "After", finding.formula.after, "wash");
    writer.gap(2);
  }
  for (const note of finding.notes) await writer.paragraph(note, { ...inside, color: "pencil" });
  if (finding.receipt !== undefined) await writer.paragraph(`Verification receipt ${finding.receipt} covers this fix.`, inside);
  writer.gap(6);
  writer.rule(0.6, "grid");
}

async function receiptBlock(writer: Writer, receipt: ReportReceipt): Promise<void> {
  writer.ensure(RECEIPT_HEIGHT);
  writer.gap(17);
  await writer.badge(receipt.passed ? "Passed" : "Did not pass", receipt.passed ? "good" : "bad");
  await writer.line(`Receipt ${receipt.number}: the fix in ${receipt.cell}`, MARGIN, writer.y, { font: "bold", size: 10.5 });
  writer.gap(5);
  const small = { size: 9 } as const;
  await writer.fact("Fix ID", receipt.patchId, MONO);
  await writer.fact("Source SHA-256", receipt.sourceSha256, MONO);
  if (receipt.patchedSha256 === undefined) await writer.fact("Fixed file SHA-256", "No fixed copy was downloaded before this report", small);
  else await writer.fact("Fixed file SHA-256", receipt.patchedSha256, MONO);
  await writer.fact("Rules checked", receipt.ruleIds.join(", "), small);
  await writer.fact("Tests", `The failing example, then ${formatCount(receipt.numRuns)} new inputs per rule. Test ID (seed) ${receipt.seed}`, small);
  await writer.fact("Cells written", `${formatCount(receipt.cellsWritten)}${receipt.copiesTested.length === 0 ? "" : `. Copies tested one by one: ${receipt.copiesTested.join(", ")}`}`, small);
  if (receipt.loadedErrorsFixed > 0) await writer.fact("Errors cleared", `${formatCount(receipt.loadedErrorsFixed)} of these cells already showed an error in the file`, small);
  await writer.fact("Engines", enginesText(receipt.engines), small);
  await writer.fact("Checked", timeText(receipt.createdAt), small);
  if (receipt.omitted.length > 0) await writer.fact("Not in the fixed copy", receipt.omitted.join(", "), small);
  if (receipt.failure !== undefined) await writer.fact("Why it did not pass", receipt.failure, { size: 9, color: "red" });
  writer.gap(4);
  writer.rule(0.6, "grid");
}

/** The sign-off block: two people, with fields to type into, or to fill in by hand on paper. */
async function signOff(writer: Writer): Promise<void> {
  const height = 322;
  writer.ensure(height);
  await writer.heading("Sign-off", height - 40);
  await writer.paragraph("Fill this in on screen, or print the report and sign by hand. DreadSheet fills in nothing here.", { size: 9, color: "pencil" });
  writer.gap(8);
  const form = writer.doc.getForm();
  const { page } = writer;
  const top = writer.y;
  const gutter = 18;
  const column = (WIDTH - gutter) / 2;
  const field = async (id: string, label: string, x: number, y: number, width: number, lineHeight: number) => {
    await writer.line(label, x, y, { size: 8, color: "pencil" });
    const input = form.createTextField(id);
    if (lineHeight > 30) input.enableMultiline();
    input.addToPage(page, { x, y: y - lineHeight - 4, width, height: lineHeight, borderWidth: 0, backgroundColor: rgbOf("wash") });
    input.setFontSize(10);
    writer.box(x, y - lineHeight - 5, width, 1, "ink");
  };
  for (const [i, [id, title]] of ([["prepared", "Prepared by"], ["reviewed", "Reviewed by"]] as const).entries()) {
    const x = MARGIN + i * (column + gutter);
    await writer.line(title, x, top - 12, { font: "bold", size: 10.5 });
    await field(`${id}.name`, "Name", x, top - 27, column, 17);
    await field(`${id}.role`, "Role", x, top - 62, column * 0.56, 17);
    await field(`${id}.date`, "Date", x + column * 0.56 + 8, top - 62, column * 0.44 - 8, 17);
    await writer.line("Signature", x, top - 97, { size: 8, color: "pencil" });
    writer.box(x, top - 134, column, 1, "ink");
  }
  writer.y = top - 156;
  await writer.line("Reviewer's decision", MARGIN, writer.y, { font: "bold" });
  let x = MARGIN + 112;
  for (const [id, label] of [["approved", "Approved"], ["approvedWithNotes", "Approved with notes"], ["notApproved", "Not approved"]] as const) {
    form.createCheckBox(`decision.${id}`).addToPage(page, { x, y: writer.y - 2, width: 11, height: 11, borderWidth: 1.2, borderColor: rgbOf("ink"), backgroundColor: rgbOf("white") });
    await writer.line(label, x + 17, writer.y);
    x += 17 + writer.measure(label, "regular", 9.5) + 22;
  }
  writer.gap(20);
  await field("reviewed.notes", "Notes", MARGIN, writer.y, WIDTH, 62);
  writer.gap(74);
}

async function footers(writer: Writer, report: AuditReport): Promise<void> {
  const font = await writer.doc.embedFont(StandardFonts.Helvetica);
  const pages = writer.doc.getPages();
  const style = { y: 30, size: 7.5, font, color: rgbOf("pencil") };
  for (const [i, page] of pages.entries()) {
    const number = `Page ${i + 1} of ${pages.length}`;
    page.drawRectangle({ x: MARGIN, y: 42, width: WIDTH, height: 0.8, color: rgbOf("ink") });
    page.drawText(`Audited file: SHA-256 ${report.file.sha256.slice(0, 16)}…`, { ...style, x: MARGIN });
    page.drawText(number, { ...style, x: PAGE.width - MARGIN - font.widthOfTextAtSize(number, style.size) });
  }
}

export interface RenderOptions {
  /** Draws words the standard PDF fonts cannot write. */
  readonly painter?: GlyphPainter;
}

/** The report as the bytes of a PDF file. */
export async function renderReportPdf(report: AuditReport, options: RenderOptions = {}): Promise<Uint8Array> {
  const doc = await PDFDocument.create({ updateMetadata: false });
  const made = new Date(report.generatedAt);
  doc.setTitle(`Audit sign-off report: ${report.file.name}`, { showInWindowTitleBar: true });
  doc.setSubject(`SHA-256 ${report.file.sha256}`);
  doc.setCreator("DreadSheet");
  doc.setProducer("DreadSheet, with pdf-lib");
  doc.setCreationDate(made);
  doc.setModificationDate(made);
  doc.setLanguage("en");
  const writer = await Writer.create(doc, options.painter);

  await titleAndResult(writer, report);
  await fileFacts(writer, report);
  await method(writer, report);

  await writer.heading(`Rules (${formatCount(report.rules.length)})`, 60);
  if (report.rules.length === 0) await writer.paragraph("This workbook has no rules, so nothing was tested.");
  else await rulesTable(writer, report);

  await writer.heading(`Findings (${formatCount(report.findings.length)})`, report.findings.length === 0 ? 20 : FINDING_HEIGHT);
  if (report.findings.length === 0) await writer.paragraph(report.totals.rules === 0 ? "No rule ran, so there is nothing to report." : "No rule broke in the tests that ran.");
  for (const [i, finding] of report.findings.entries()) await findingBlock(writer, finding, i + 1);

  await writer.heading(`Verification receipts (${formatCount(report.receipts.length)})`, report.receipts.length === 0 ? 20 : RECEIPT_HEIGHT);
  if (report.receipts.length === 0) await writer.paragraph(report.findings.length === 0 ? "There was nothing to fix, so no fix was verified." : "No fix has been verified.");
  for (const receipt of report.receipts) await receiptBlock(writer, receipt);

  await writer.heading(`Structure and links (${formatCount(report.scan.length)})`);
  if (report.scan.length === 0) await writer.paragraph("No circular references, merged cells inside tables, lost leading zeros, or links to other workbooks were found.");
  for (const line of report.scan) await writer.paragraph(line, { size: 9, bullet: true });

  await writer.heading("What a copy from DreadSheet leaves out");
  if (report.omitted.length === 0) {
    await writer.paragraph("Nothing DreadSheet knows of. The original file is never changed.");
  } else {
    await writer.paragraph("DreadSheet writes a fixed copy with ExcelJS, which cannot keep these parts of this workbook. The original file is never changed.", { size: 9 });
    for (const part of report.omitted) await writer.paragraph(`${part.text}: ${part.parts.join(", ")}`, { size: 9, bullet: true });
  }

  await writer.heading("What this report does not say", 70);
  for (const text of [
    "A rule that held was tested on a large but limited number of inputs. It is not proven for every input.",
    "A fix was checked against the rules listed here and the file's current values, not against what the model is meant to do.",
    "Unsupported cells were not tested. Charts, formats, macros, and the other workbooks this one links to were not checked.",
  ]) {
    await writer.paragraph(text, { size: 9, bullet: true });
  }

  await signOff(writer);
  await footers(writer, report);
  return doc.save();
}
