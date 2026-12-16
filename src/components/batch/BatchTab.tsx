"use client";

/**
 * Batch mode (Pro): up to 20 workbooks audited two at a time, with a summary
 * table, a CSV, and one PDF report per file. The work is in batch-runner.ts;
 * this screen keeps the list of files and each one's state.
 */
import { Download, ExternalLink, FileText, FolderOpen, Loader2, Play, Square, X } from "lucide-react";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { MAX_CELLS, MAX_FILE_BYTES } from "@/core/contracts";
import { csvBytes } from "@/core/csv";
import { makeReportPdf } from "@/report/make-report";
import type { AuditReport, ReportTone } from "@/report/report-model";
import { DreadsheetWorkerClient } from "@/worker/client";
import { CSV_MIME, downloadBytes, PDF_MIME, ZIP_MIME } from "../download";
import { formatCount, formatMs } from "../format";
import { BUTTON_PRIMARY, BUTTON_SECONDARY, BUTTON_SMALL } from "../inspector/ui";
import { LicenceForm, LicenceStatus } from "../pro/LicencePanel";
import { licensedTo, useLicence } from "../pro/licence-store";
import { screenFiles } from "../tab-state";
import type { TabSummary } from "../types";
import { BATCH_LANES, BATCH_RUNS, BATCH_SEED, type BatchRowState, MAX_BATCH_FILES, runBatch } from "./batch-runner";
import { type BatchRow, reportNames, summaryRows, timeLimitNote, verdictOf } from "./batch-summary";

interface Row extends BatchRow {
  readonly file: File;
}

interface Props {
  readonly id: string;
  readonly active: boolean;
  /** Reports what the tab bar shows for this tab. */
  readonly onSummary: (id: string, summary: TabSummary) => void;
  /** Opens files from the batch in workbook tabs of their own. */
  readonly onOpen: (files: readonly File[]) => void;
  /** Gives the shell the function that takes files dropped on the window while this tab is in front. */
  readonly onDropTarget: (take: ((files: readonly File[]) => void) | undefined) => void;
}

const TONE_CLASS: Readonly<Record<ReportTone, string>> = {
  good: "border-cool bg-cool text-paper",
  bad: "border-ink bg-red-ink text-paper",
  open: "border-dashed border-ink",
  plain: "border-ink",
};

function Badge({ text, tone }: { readonly text: string; readonly tone: ReportTone }) {
  return <span className={`inline-block border-2 px-1 text-[10px] leading-4 font-bold whitespace-nowrap uppercase ${TONE_CLASS[tone]}`}>{text}</span>;
}

function StateCell({ state }: { readonly state: BatchRowState }) {
  switch (state.status) {
    case "waiting":
      return <span className="text-pencil">Waiting</span>;
    case "running":
      return (
        <span className="inline-flex items-center gap-1.5 font-semibold">
          <Loader2 size={13} className="shrink-0 animate-spin motion-reduce:animate-none" aria-hidden />
          {state.step}
        </span>
      );
    case "stopped":
      return <span className="text-pencil">Stopped</span>;
    case "failed":
      return (
        <span className="block max-w-[26rem] space-y-1">
          <Badge text="Could not be checked" tone="bad" />
          <span className="block font-semibold text-red-ink">{state.message}</span>
        </span>
      );
    case "done": {
      const note = timeLimitNote(state.report);
      return (
        <span className="block max-w-[26rem] space-y-1">
          <Badge {...verdictOf(state.report)} />
          {note === undefined ? null : <span className="block">{note}</span>}
        </span>
      );
    }
  }
}

/** A figure of a finished file, or a dash. */
function Figure({ state, of }: { readonly state: BatchRowState; readonly of: (report: AuditReport) => number }) {
  return <td className="px-2 py-1.5 text-right tabular-nums">{state.status === "done" ? formatCount(of(state.report)) : <span className="text-pencil">–</span>}</td>;
}

async function readFile(file: File): Promise<ArrayBuffer> {
  try {
    return await file.arrayBuffer();
  } catch {
    throw new Error("The file could not be read. It may have been moved, changed, or deleted since you added it.");
  }
}

export default function BatchTab({ id, active, onSummary, onOpen, onDropTarget }: Props) {
  const licence = useLicence();
  const [rows, setRows] = useState<readonly Row[]>([]);
  const [problems, setProblems] = useState<readonly string[]>([]);
  const [running, setRunning] = useState(false);
  /** What the download buttons are doing, or why one failed. */
  const [saving, setSaving] = useState<{ readonly busy: boolean; readonly text: string; readonly error?: boolean }>();
  /** Results not saved yet: closing the tab asks first. */
  const [unsaved, setUnsaved] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);
  const runRef = useRef<AbortController | undefined>(undefined);
  const counterRef = useRef(0);
  const rowsRef = useRef<readonly Row[]>([]);

  const update = useCallback((change: (rows: readonly Row[]) => readonly Row[]) => {
    rowsRef.current = change(rowsRef.current);
    setRows(rowsRef.current);
  }, []);

  const add = useCallback(
    (files: readonly File[]) => {
      if (runRef.current !== undefined) {
        setProblems(["This batch is running. Stop it, or wait until it is done, to add files."]);
        return;
      }
      const { accepted, refused } = screenFiles(files.map((file) => ({ fileName: file.name, file })));
      const room = Math.max(0, MAX_BATCH_FILES - rowsRef.current.length);
      const left = accepted.slice(room);
      setProblems([
        ...refused,
        ...(left.length === 0
          ? []
          : [`A batch holds up to ${MAX_BATCH_FILES} files. Not added: ${left.map((item) => item.fileName).join(", ")}.`]),
      ]);
      update((prev) => [
        ...prev,
        ...accepted.slice(0, room).map((item): Row => {
          counterRef.current += 1;
          return { id: `file-${counterRef.current}`, fileName: item.fileName, byteLength: item.file.size, file: item.file, state: { status: "waiting" } };
        }),
      ]);
    },
    [update],
  );

  useEffect(() => {
    if (!active) return;
    onDropTarget(add);
    return () => onDropTarget(undefined);
  }, [active, add, onDropTarget]);

  // Closing the tab ends its workers.
  useEffect(() => () => runRef.current?.abort(), []);

  const done = rows.filter((row) => row.state.status === "done").length;
  const failed = rows.filter((row) => row.state.status === "failed").length;
  const left = rows.filter((row) => row.state.status !== "done" && row.state.status !== "failed").length;

  const names = reportNames(rows);

  const start = async () => {
    // Files already finished keep their reports; a file that failed is tried again.
    const todo = rowsRef.current.filter((row) => row.state.status !== "done");
    if (licence === undefined || todo.length === 0 || runRef.current !== undefined) return;
    const controller = new AbortController();
    runRef.current = controller;
    const ids = new Set(todo.map((row) => row.id));
    update((prev) => prev.map((row) => (ids.has(row.id) ? { ...row, state: { status: "waiting" } } : row)));
    setProblems([]);
    setSaving(undefined);
    setRunning(true);
    await runBatch(
      todo.map((row) => ({ id: row.id, fileName: row.fileName, byteLength: row.byteLength, read: () => readFile(row.file) })),
      {
        createClient: (onCrash) => new DreadsheetWorkerClient(onCrash),
        onRow: (rowId, state) => {
          if (state.status === "done") setUnsaved(true);
          update((prev) => prev.map((row) => (row.id === rowId ? { ...row, state } : row)));
        },
        signal: controller.signal,
      },
    );
    runRef.current = undefined;
    setRunning(false);
  };

  const pdfOf = async (report: AuditReport) => makeReportPdf(licence === undefined ? report : { ...report, licensedTo: licensedTo(licence) });

  const save = async (text: string, work: () => Promise<string>) => {
    setSaving({ busy: true, text });
    try {
      setSaving({ busy: false, text: await work() });
    } catch (error) {
      setSaving({ busy: false, error: true, text: error instanceof Error ? error.message : String(error) });
    }
  };

  const savePdf = (row: Row) =>
    save(`Making the report for ${row.fileName}…`, async () => {
      if (row.state.status !== "done") return "";
      const name = names.get(row.id) ?? row.fileName;
      downloadBytes(await pdfOf(row.state.report), name, PDF_MIME);
      return `Downloaded ${name}`;
    });

  const saveAll = () =>
    save("Making the reports…", async () => {
      const { default: JSZip } = await import("jszip");
      const zip = new JSZip();
      let made = 0;
      for (const row of rowsRef.current) {
        if (row.state.status !== "done") continue;
        zip.file(names.get(row.id) ?? row.fileName, await pdfOf(row.state.report));
        made += 1;
        setSaving({ busy: true, text: `Making the reports, ${made} of ${done} done…` });
      }
      const summary = csvBytes(summaryRows(rowsRef.current));
      zip.file("batch-summary.csv", summary);
      downloadBytes(await zip.generateAsync({ type: "uint8array" }), "dreadsheet-batch-reports.zip", ZIP_MIME);
      setUnsaved(false);
      return `Downloaded dreadsheet-batch-reports.zip with ${formatCount(made)} ${made === 1 ? "report" : "reports"} and the summary`;
    });

  const saveCsv = () => {
    downloadBytes(csvBytes(summaryRows(rowsRef.current)), "batch-summary.csv", CSV_MIME);
    setSaving({ busy: false, text: "Downloaded batch-summary.csv" });
  };

  const detail = rows.length === 0 ? "Batch: no files yet" : `Batch: ${formatCount(done)} of ${formatCount(rows.length)} files done${failed > 0 ? `, ${formatCount(failed)} could not be checked` : ""}`;
  const summary: TabSummary = useMemo(
    () => ({ phase: running ? "busy" : "ready", unsaved: running || unsaved, detail }),
    [running, unsaved, detail],
  );
  useEffect(() => {
    onSummary(id, summary);
  }, [id, onSummary, summary]);

  if (!active) return null;

  const todo = rows.length - done;
  /** Only files that could not be checked are left. */
  const retry = failed > 0 && failed === todo;
  const blocked = licence === undefined ? "Unlock Pro with your licence key to start." : rows.length === 0 ? "Add .xlsx files to start." : todo === 0 ? "Every file is done. Add more files, or clear the list." : undefined;
  return (
    <main data-testid="batch" className="ds-grid-paper min-h-0 flex-1 overflow-y-auto">
      <div className="mx-auto max-w-6xl space-y-5 px-6 py-8">
        <header className="space-y-2">
          <h1 className="ds-display text-3xl leading-none">Batch</h1>
          <p className="max-w-[46rem] text-[15px] leading-snug">
            Audit up to {MAX_BATCH_FILES} workbooks with their suggested rules, {BATCH_LANES} at a time, and get a summary and a PDF report for each. Up to {formatCount(MAX_CELLS)} cells and{" "}
            {MAX_FILE_BYTES / (1024 * 1024)} MB per file. Your files stay on this computer and are not changed.
          </p>
        </header>

        {licence === undefined ? (
          <div className="max-w-[34rem]">
            <LicenceForm feature="Batch mode is part of DreadSheet Pro. Auditing, fixing, and downloading one workbook at a time stay free." />
          </div>
        ) : (
          <LicenceStatus />
        )}

        <div className="nb space-y-3 bg-paper p-4">
          <div className="flex flex-wrap items-center gap-3">
            <button type="button" onClick={() => inputRef.current?.click()} disabled={running} className={BUTTON_SECONDARY}>
              <FolderOpen size={14} aria-hidden />
              Add files
            </button>
            {running ? (
              <button type="button" onClick={() => runRef.current?.abort()} className={BUTTON_SECONDARY}>
                <Square size={12} aria-hidden />
                Stop
              </button>
            ) : (
              <button type="button" onClick={() => void start()} disabled={blocked !== undefined} aria-describedby={blocked === undefined ? undefined : "batch-blocked"} className={retry ? BUTTON_SECONDARY : BUTTON_PRIMARY}>
                <Play size={14} aria-hidden />
                {todo === 0 ? "Audit files" : `${retry ? "Try" : "Audit"} ${formatCount(todo)} ${todo === 1 ? "file" : "files"}${retry ? " again" : ""}`}
              </button>
            )}
            {rows.length > 0 && !running ? (
              <button
                type="button"
                onClick={() => {
                  update(() => []);
                  setProblems([]);
                  setSaving(undefined);
                  setUnsaved(false);
                }}
                className={BUTTON_SMALL}
              >
                Clear the list
              </button>
            ) : null}
            <p role="status" className="text-xs font-semibold tabular-nums">
              {running ? `${formatCount(done + failed)} of ${formatCount(rows.length)} files done, ${formatCount(left)} to go` : rows.length > 0 ? detail.replace(/^Batch: /, "") : ""}
            </p>
          </div>
          {!running && blocked !== undefined ? (
            <p id="batch-blocked" className="text-xs font-semibold text-pencil">
              {blocked}
            </p>
          ) : null}
          {problems.length > 0 ? (
            <ul role="alert" className="space-y-1 border-2 border-red-ink bg-red-wash px-3 py-2 text-xs font-semibold text-red-ink">
              {problems.map((problem) => (
                <li key={problem}>{problem}</li>
              ))}
            </ul>
          ) : null}
          <input
            ref={inputRef}
            type="file"
            multiple
            accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            className="hidden"
            data-testid="batch-input"
            onChange={(event) => {
              const files = [...(event.target.files ?? [])];
              event.target.value = "";
              if (files.length > 0) add(files);
            }}
          />

          {rows.length === 0 ? (
            <p className="border-[3px] border-dashed border-ink px-4 py-10 text-center text-sm font-semibold">Drop .xlsx files here, or press Add files.</p>
          ) : (
            <div className="overflow-x-auto border-2 border-ink">
              <table className="w-full min-w-[56rem] text-left text-xs">
                <thead>
                  <tr className="ds-condensed border-b-2 border-ink text-[11px]">
                    <th scope="col" className="px-2 py-1.5">File</th>
                    <th scope="col" className="px-2 py-1.5">Result</th>
                    <th scope="col" className="px-2 py-1.5 text-right">Cells</th>
                    <th scope="col" className="px-2 py-1.5 text-right">Rules tested</th>
                    <th scope="col" className="px-2 py-1.5 text-right">Broken</th>
                    <th scope="col" className="px-2 py-1.5 text-right">Fix verified</th>
                    <th scope="col" className="px-2 py-1.5 text-right" title="Circular references, merged cells inside tables, and lost leading zeros">Structure</th>
                    <th scope="col" className="px-2 py-1.5 text-right">Time</th>
                    <th scope="col" className="px-2 py-1.5">
                      <span className="sr-only">Actions</span>
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {rows.map((row) => (
                    <tr key={row.id} data-testid="batch-row" data-status={row.state.status} className="border-b border-grid align-top last:border-b-0">
                      <th scope="row" className="max-w-[18rem] truncate px-2 py-1.5 font-bold" title={row.fileName}>
                        {row.fileName}
                      </th>
                      <td className="px-2 py-1.5">
                        <StateCell state={row.state} />
                      </td>
                      <Figure state={row.state} of={(report) => report.file.cells} />
                      <Figure state={row.state} of={(report) => report.totals.rules} />
                      <Figure state={row.state} of={(report) => report.totals.broke} />
                      <Figure state={row.state} of={(report) => report.totals.fixed} />
                      <Figure state={row.state} of={(report) => report.totals.scanFindings} />
                      <td className="whitespace-nowrap px-2 py-1.5 text-right tabular-nums">{row.state.status === "done" ? formatMs(row.state.elapsedMs) : <span className="text-pencil">–</span>}</td>
                      <td className="px-2 py-1">
                        <span className="flex justify-end gap-1.5">
                          {row.state.status === "done" ? (
                            <button type="button" onClick={() => void savePdf(row)} disabled={saving?.busy === true || licence === undefined} aria-label={`Download the PDF report for ${row.fileName}`} className={BUTTON_SMALL}>
                              <FileText size={12} aria-hidden />
                              PDF
                            </button>
                          ) : null}
                          <button type="button" onClick={() => onOpen([row.file])} aria-label={`Open ${row.fileName} in a tab`} title="Open this workbook in a tab, to see and fix its problems" className={BUTTON_SMALL}>
                            <ExternalLink size={12} aria-hidden />
                            Open
                          </button>
                          {running ? null : (
                            <button type="button" onClick={() => update((prev) => prev.filter((entry) => entry.id !== row.id))} aria-label={`Remove ${row.fileName} from the batch`} title="Remove from the batch" className={BUTTON_SMALL}>
                              <X size={12} aria-hidden />
                            </button>
                          )}
                        </span>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}

          {done + failed > 0 ? (
            <div className="flex flex-wrap items-center gap-3">
              <button type="button" onClick={() => void saveAll()} disabled={running || done === 0 || saving?.busy === true || licence === undefined} aria-describedby={running ? "batch-saving" : undefined} className={!running && done > 0 ? BUTTON_PRIMARY : BUTTON_SECONDARY}>
                <Download size={14} aria-hidden />
                Download all reports (.zip)
              </button>
              <button type="button" onClick={saveCsv} disabled={running || licence === undefined} aria-describedby={running ? "batch-saving" : undefined} className={BUTTON_SECONDARY}>
                <Download size={14} aria-hidden />
                Download summary (.csv)
              </button>
              {running ? (
                <p id="batch-saving" className="text-xs font-semibold text-pencil">
                  These open when the batch is done.
                </p>
              ) : saving !== undefined ? (
                <p role={saving.error === true ? "alert" : "status"} className={`text-xs font-semibold ${saving.error === true ? "text-red-ink" : saving.busy ? "" : "text-cool"}`}>
                  {saving.text}
                </p>
              ) : null}
            </div>
          ) : null}
        </div>

        <p className="max-w-[46rem] text-xs text-pencil">
          Every file gets the audit a workbook tab runs by default: its suggested rules, up to {formatCount(BATCH_RUNS)} inputs per rule, and test ID {BATCH_SEED}. To add rules of your own or download a fixed
          copy, open the file in a tab.
        </p>
      </div>
    </main>
  );
}
