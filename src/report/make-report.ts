/**
 * Makes the PDF report in the browser. The report's code and pdf-lib are a
 * script chunk of their own that loads here, when a report is asked for, so
 * the start page and the workbook editor stay as small as before. Loading a
 * chunk runs a script of this site, so it works under `connect-src 'none'`.
 */
import type { AuditReport } from "./report-model";

/** The report chunk did not load, for example because the connection was lost after the page opened. */
export class ReportLoadError extends Error {
  constructor() {
    super("The report part of DreadSheet did not load. Check your connection, then try again.");
    this.name = "ReportLoadError";
  }
}

async function reportCode() {
  try {
    const [{ renderReportPdf }, { canvasPainter }] = await Promise.all([import("./pdf-report"), import("./canvas-glyphs")]);
    return { renderReportPdf, canvasPainter };
  } catch {
    throw new ReportLoadError();
  }
}

export async function makeReportPdf(report: AuditReport): Promise<Uint8Array> {
  const { renderReportPdf, canvasPainter } = await reportCode();
  const painter = canvasPainter();
  return renderReportPdf(report, painter === undefined ? {} : { painter });
}
