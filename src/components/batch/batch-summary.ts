/** The Batch summary as plain data: the verdict of each file in words, the CSV, and file names for the downloads. */
import type { CsvValue } from "@/core/csv";
import { reportFileName, type AuditReport, type ReportTone } from "@/report/report-model";
import { BATCH_SEED, type BatchRowState } from "./batch-runner";

export interface BatchRow {
  readonly id: string;
  readonly fileName: string;
  readonly byteLength: number;
  readonly state: BatchRowState;
}

/** A finished file in two or three words. The report's headline says it in full. */
export function verdictOf(report: AuditReport): { readonly text: string; readonly tone: ReportTone } {
  const { totals } = report;
  if (totals.rules === 0) return { text: "Nothing to test", tone: "open" };
  if (totals.broke > totals.fixed) return { text: totals.fixed === 0 ? "Breaks" : "Partly fixed", tone: "bad" };
  if (totals.unchecked > 0) return { text: "Not fully checked", tone: "open" };
  return totals.broke > 0 ? { text: "Fixes verified", tone: "good" } : { text: "No break found", tone: "good" };
}

/** Why a file is only partly fixed, when the time limit is the reason; its Keep checking button is in the file's own tab. */
export function timeLimitNote(report: AuditReport): string | undefined {
  const { cutShort } = report.totals;
  if (cutShort === 0) return undefined;
  return `${cutShort} ${cutShort === 1 ? "check" : "checks"} ran out of time. Open the file, verify its fixes, and press Keep checking.`;
}

const HEADER = [
  "File",
  "Result",
  "SHA-256",
  "Bytes",
  "Sheets",
  "Filled cells",
  "Formulas",
  "Rules tested",
  "Rules held",
  "Rules broken",
  "Broken rules with a verified fix",
  "Rules not checked",
  "Formulas not checked",
  "Structure findings",
  "Links to other workbooks",
  "Left out of a fixed copy",
  "Test ID (seed)",
  "Tests run",
  "Report made (UTC)",
  "Note",
] as const;

/** One line per file, finished or not, under a header line. */
export function summaryRows(rows: readonly BatchRow[]): CsvValue[][] {
  return [
    [...HEADER],
    ...rows.map((row): CsvValue[] => {
      const { state } = row;
      if (state.status !== "done") {
        const result = { waiting: "Not run", running: "Not finished", failed: "Could not be checked", stopped: "Stopped" }[state.status];
        const cells: CsvValue[] = HEADER.map(() => undefined);
        cells[0] = row.fileName;
        cells[1] = result;
        cells[3] = row.byteLength;
        cells[HEADER.length - 1] = state.status === "failed" ? state.message : undefined;
        return cells;
      }
      const { report } = state;
      const { file, totals } = report;
      return [
        row.fileName,
        verdictOf(report).text,
        file.sha256,
        file.byteLength,
        file.sheets.length,
        file.cells,
        file.formulas,
        totals.rules,
        totals.held,
        totals.broke,
        totals.fixed,
        totals.unchecked,
        totals.unsupported,
        totals.scanFindings,
        totals.externalLinks,
        report.omitted.map((part) => part.text).join("; "),
        BATCH_SEED,
        report.testsRun,
        report.generatedAt,
        `${report.headline}${timeLimitNote(report) === undefined ? "" : `. ${timeLimitNote(report)}`}`,
      ];
    }),
  ];
}

/** A report name for each finished file; two files of the same name get "(2)", "(3)". */
export function reportNames(rows: readonly BatchRow[]): ReadonlyMap<string, string> {
  const names = new Map<string, string>();
  const used = new Set<string>();
  for (const row of rows) {
    if (row.state.status !== "done") continue;
    const base = reportFileName(row.fileName);
    let name = base;
    for (let n = 2; used.has(name.toLowerCase()); n++) name = base.replace(/\.audit-report\.pdf$/, ` (${n}).audit-report.pdf`);
    used.add(name.toLowerCase());
    names.set(row.id, name);
  }
  return names;
}
