/**
 * A workbook taken through the app's whole flow in Node (open, audit with the
 * suggested rules, Verify all, and optionally Download) and turned into the
 * Audit Sign-Off Report, plus the text of a PDF read back from its bytes.
 * Not a test file itself.
 */
import { decodePDFRawStream, PDFArray, PDFDocument, PDFRawStream, PDFStream } from "pdf-lib";
import { DEMO_SEED } from "../../../src/core/contracts";
import { buildReport, type AuditReport, type ReportInput } from "../../../src/report/report-model";
import { WorkbookView } from "../../../src/components/workbook-view";
import { type ExportedPayload, type FuzzDonePayload, Session, type SessionLoad } from "../../../src/worker/session";
import { NUM_RUNS, verifyAll, type VerifyAllResult } from "./flow";

export interface AuditedFile {
  readonly loaded: SessionLoad;
  readonly result: FuzzDonePayload;
  readonly verified: VerifyAllResult;
  readonly exported: ExportedPayload | undefined;
  readonly input: ReportInput;
  readonly report: AuditReport;
}

export async function auditedFile(fileName: string, bytes: ArrayBuffer, options: { readonly download: boolean; readonly generatedAt?: string }): Promise<AuditedFile> {
  const session = new Session();
  try {
    const loaded = await session.load(fileName, bytes.slice(0));
    const result = await session.runFuzz(DEMO_SEED, NUM_RUNS, loaded.rules.filter((rule) => rule.ok).map((rule) => rule.spec));
    const verified = await verifyAll(session, result.candidates);
    const exported = options.download && verified.verifiedIds.length > 0 ? await session.exportXlsx(verified.verifiedIds) : undefined;
    const input: ReportInput = {
      view: new WorkbookView(loaded.snapshot),
      scan: loaded.scan,
      ...(loaded.links === undefined ? {} : { links: loaded.links }),
      rules: loaded.rules.map((compiled) => ({ spec: compiled.spec, compiled, enabled: true })),
      result: { ...result, candidates: verified.list },
      verifications: verified.states,
      ...(exported === undefined ? {} : { download: { fileName: exported.fileName, byteLength: exported.bytes.byteLength, receipts: exported.receipts } }),
      generatedAt: options.generatedAt ?? "2026-12-16T09:30:00.000Z",
    };
    return { loaded, result, verified, exported, input, report: buildReport(input) };
  } finally {
    session.dispose();
  }
}

/** Windows-1252 bytes 0x80 to 0x9F; the rest are the same as Latin-1. */
const CP1252 = "\u20ac\u0081\u201a\u0192\u201e\u2026\u2020\u2021\u02c6\u2030\u0160\u2039\u0152\u008d\u017d\u008f\u0090\u2018\u2019\u201c\u201d\u2022\u2013\u2014\u02dc\u2122\u0161\u203a\u0153\u009d\u017e\u0178";

function shown(hex: string): string {
  return [...Buffer.from(hex, "hex")].map((byte) => (byte >= 0x80 && byte <= 0x9f ? CP1252[byte - 0x80] : String.fromCharCode(byte))).join("");
}

/** The text a PDF shows, one string per drawing call, page by page: read from the file's bytes, not from the report data. */
export async function pdfText(bytes: Uint8Array): Promise<string[][]> {
  const doc = await PDFDocument.load(bytes);
  return doc.getPages().map((page) => {
    const contents = page.node.Contents();
    const streams = contents instanceof PDFArray ? contents.asArray().map((ref) => doc.context.lookup(ref)) : [contents];
    const source = streams
      .map((stream) => (stream instanceof PDFRawStream ? Buffer.from(decodePDFRawStream(stream).decode()).toString("latin1") : stream instanceof PDFStream ? Buffer.from(stream.getContents()).toString("latin1") : ""))
      .join("\n");
    return [...source.matchAll(/<([0-9A-Fa-f]*)>\s*Tj/g)].map((match) => shown(match[1]));
  });
}
