"use client";

/**
 * DreadSheet audit surface. Owns UI state and the worker client; every
 * number, label, finding, run, and file comes from a worker response.
 */
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  type CellKey,
  type CellScalar,
  type CellTrustEntry,
  DEMO_SEED,
  TRUST_LABELS,
  type TrustLabel,
  type WorkbookCell,
} from "@/core/contracts";
import { DreadsheetWorkerClient, WorkerRequestError } from "@/worker/client";
import type { CompiledRule, DetectedInput, PatchCandidate, ResponseOf, RuleSpec } from "@/worker/protocol";
import FormulaBar from "./FormulaBar";
import { formatCount, formatMs, formatScalar, splitKey } from "./format";
import EarsInvariants from "./inspector/EarsInvariants";
import PatchExport from "./inspector/PatchExport";
import ShrinkStepper from "./inspector/ShrinkStepper";
import StructuralScan from "./inspector/StructuralScan";
import LedgerGrid from "./LedgerGrid";
import SheetTabs from "./SheetTabs";
import StatusBar from "./StatusBar";
import TopBar from "./TopBar";
import type { ExportState, Focus, FuzzResult, Highlight, RuleRow, RunState, VerifyState, WorkbookView } from "./types";

/** Runs per rule for the primary action. */
export const NUM_RUNS = 10_000;
const STEP_MS = 650;
const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const SINGLE_CELL_RANGE = /^(?:'((?:[^']|'')*)'|([^'!]+))!\$?([A-Za-z]{1,3})\$?(\d+)$/;

function keyOfRef(ref: { readonly sheet: string; readonly address: string }): CellKey {
  return `${ref.sheet}!${ref.address}`;
}

function buildView(loaded: ResponseOf<"WORKBOOK_LOADED">, fileName: string): WorkbookView {
  const cells = new Map<CellKey, WorkbookCell>();
  for (const sheet of loaded.model.sheets) for (const cell of sheet.cells) cells.set(keyOfRef(cell.ref), cell);
  const trust = new Map<CellKey, CellTrustEntry>(loaded.ledger.map((entry) => [keyOfRef(entry.ref), entry]));
  const inputByKey = new Map<CellKey, DetectedInput>(loaded.inputs.map((input) => [input.key, input]));
  const names = new Map<CellKey, string>();
  for (const named of loaded.model.namedRanges) {
    const match = SINGLE_CELL_RANGE.exec(named.range.trim());
    if (match === null) continue;
    const rawSheet = match[1] !== undefined ? match[1].replace(/''/g, "'") : match[2];
    const sheet = loaded.model.sheets.find((s) => s.name.toLowerCase() === rawSheet.toLowerCase())?.name;
    if (sheet === undefined) continue;
    const key: CellKey = `${sheet}!${match[3].toUpperCase()}${match[4]}`;
    if (!names.has(key)) names.set(key, named.name);
  }
  const counts = Object.fromEntries(TRUST_LABELS.map((label) => [label, 0])) as Record<TrustLabel, number>;
  for (const entry of loaded.ledger) counts[entry.label] += 1;
  return {
    fileName,
    model: loaded.model,
    ledger: loaded.ledger,
    scan: loaded.scan,
    inputs: loaded.inputs,
    cells,
    trust,
    inputByKey,
    names,
    counts,
    loadMs: loaded.elapsedMs,
  };
}

function describeError(error: unknown): { code: string; message: string } {
  if (error instanceof WorkerRequestError) return { code: error.coreCode ?? error.code, message: error.message };
  return { code: "INTERNAL", message: error instanceof Error ? error.message : String(error) };
}

function parseSeed(text: string): number | undefined {
  if (!/^-?\d+$/.test(text.trim())) return undefined;
  const seed = Number(text.trim());
  return Number.isSafeInteger(seed) ? seed : undefined;
}

function prefersReducedMotion(): boolean {
  return typeof window !== "undefined" && window.matchMedia("(prefers-reduced-motion: reduce)").matches;
}

function downloadBytes(bytes: ArrayBuffer, fileName: string): void {
  const url = URL.createObjectURL(new Blob([bytes], { type: XLSX_MIME }));
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = fileName;
  anchor.rel = "noopener";
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 30_000);
}

export default function DreadSheetApp({ fixtures }: { readonly fixtures: readonly string[] }) {
  const clientRef = useRef<DreadsheetWorkerClient | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const [workerDown, setWorkerDown] = useState<string>();
  const [loading, setLoading] = useState<string>();
  const [notice, setNotice] = useState<{ readonly tone: "info" | "error"; readonly text: string }>();
  const [view, setView] = useState<WorkbookView>();
  const [activeSheet, setActiveSheet] = useState("");
  const [selected, setSelected] = useState<CellKey>();
  const [rules, setRules] = useState<readonly RuleRow[]>([]);
  const [ruleCounter, setRuleCounter] = useState(0);
  const [seedText, setSeedText] = useState(String(DEMO_SEED));
  const [run, setRun] = useState<RunState>();
  const [result, setResult] = useState<FuzzResult>();
  const [focus, setFocus] = useState<Focus>();
  const [step, setStep] = useState(0);
  const [playing, setPlaying] = useState(false);
  const [intentional, setIntentional] = useState<ReadonlySet<string>>(() => new Set());
  const [verifications, setVerifications] = useState<ReadonlyMap<string, VerifyState>>(() => new Map());
  const [exportsById, setExportsById] = useState<ReadonlyMap<string, ExportState>>(() => new Map());
  const [dragging, setDragging] = useState(false);

  useEffect(() => {
    const client = new DreadsheetWorkerClient((message) => setWorkerDown(message));
    clientRef.current = client;
    return () => {
      client.terminate();
      clientRef.current = null;
    };
  }, []);

  // Elapsed time while a fuzz run is in flight.
  const runId = run?.requestId;
  useEffect(() => {
    if (runId === undefined) return;
    const timer = window.setInterval(() => {
      setRun((prev) => (prev === undefined ? prev : { ...prev, elapsedMs: performance.now() - prev.startedAt }));
    }, 100);
    return () => window.clearInterval(timer);
  }, [runId]);

  const seed = parseSeed(seedText);
  const verifying = [...verifications.values()].some((state) => state.status === "running");
  const exporting = [...exportsById.values()].some((state) => state.status === "running");
  const busy = loading !== undefined || run !== undefined || verifying || exporting || workerDown !== undefined;
  const enabledRules = rules.filter((row) => row.enabled && row.compiled.ok);

  // ---------------------------------------------------------------------------
  // Active failure and shrink replay
  // ---------------------------------------------------------------------------

  const activeOutcome =
    focus?.kind === "failure" ? result?.outcomes.find((outcome) => outcome.ruleId === focus.ruleId) : undefined;
  const activeFailure = activeOutcome?.kind === "failed" ? activeOutcome.failure : undefined;
  const activeRow = focus?.kind === "failure" ? rules.find((row) => row.spec.id === focus.ruleId) : undefined;
  const activeSubject = activeRow?.compiled.ok === true ? activeRow.compiled.subjectKey : undefined;
  const lastStep = activeFailure === undefined ? 0 : activeFailure.shrinkTrace.length - 1;
  const stepIndex = Math.min(step, lastStep);
  const activeCandidate: PatchCandidate | undefined =
    activeFailure === undefined || activeSubject === undefined
      ? undefined
      : result?.candidates.find((candidate) => candidate.subjectKey === activeSubject);

  useEffect(() => {
    if (!playing) return;
    const timer = window.setTimeout(() => {
      if (stepIndex >= lastStep) {
        setPlaying(false);
        return;
      }
      setStep(stepIndex + 1);
      if (stepIndex + 1 >= lastStep) setPlaying(false);
    }, STEP_MS);
    return () => window.clearTimeout(timer);
  }, [playing, stepIndex, lastStep]);

  const highlight: Highlight = useMemo(() => {
    const chain = new Map<CellKey, number>();
    const overlay = new Map<CellKey, string>();
    if (focus?.kind === "scan") {
      focus.cells.forEach((key, i) => chain.set(key, i));
      return { chain, overlay, muted: intentional.has(focus.id) };
    }
    if (activeFailure === undefined || view === undefined) return { chain, overlay, muted: false };
    activeFailure.precedents.forEach((key, i) => chain.set(key, i));
    if (activeSubject !== undefined) chain.set(activeSubject, activeFailure.precedents.length);
    const assignment = activeFailure.shrinkTrace[stepIndex]?.assignment ?? activeFailure.counterexample;
    for (const [key, value] of Object.entries(assignment) as [CellKey, number][]) {
      overlay.set(key, formatScalar(value, view.cells.get(key)?.numFmt));
    }
    if (stepIndex >= lastStep) {
      for (const [key, value] of Object.entries(activeFailure.observed) as [CellKey, CellScalar][]) {
        if (!overlay.has(key)) overlay.set(key, formatScalar(value, view.cells.get(key)?.numFmt));
      }
    }
    return { chain, overlay, muted: false };
  }, [focus, intentional, activeFailure, activeSubject, stepIndex, lastStep, view]);

  // ---------------------------------------------------------------------------
  // Loading
  // ---------------------------------------------------------------------------

  const loadBytes = useCallback(async (fileName: string, bytes: ArrayBuffer) => {
    const client = clientRef.current;
    if (client === null) return;
    setLoading(fileName);
    setNotice(undefined);
    try {
      const loaded = await client.load(fileName, bytes);
      const next = buildView(loaded, fileName);
      const firstSheet = next.model.sheets[0];
      const firstCell = firstSheet?.cells[0];
      setView(next);
      setActiveSheet(firstSheet?.name ?? "");
      setSelected(firstCell === undefined ? undefined : keyOfRef(firstCell.ref));
      setRules(loaded.rules.map((compiled) => ({ spec: compiled.spec, compiled, enabled: true })));
      setRuleCounter(0);
      setResult(undefined);
      setFocus(undefined);
      setStep(0);
      setPlaying(false);
      setIntentional(new Set());
      setVerifications(new Map());
      setExportsById(new Map());
      setNotice({
        tone: "info",
        text:
          `Loaded ${fileName} in ${formatMs(loaded.elapsedMs)}: ${loaded.model.sheets.length} sheets, ` +
          `${formatCount(loaded.model.formulaCount)} formulas, ${loaded.inputs.length} inputs.`,
      });
    } catch (error) {
      const { code, message } = describeError(error);
      setNotice({ tone: "error", text: `${fileName} was not loaded (${code}): ${message}` });
    } finally {
      setLoading(undefined);
    }
  }, []);

  const loadFile = useCallback(
    async (file: File) => {
      if (!file.name.toLowerCase().endsWith(".xlsx")) {
        setNotice({ tone: "error", text: `${file.name} is not an .xlsx workbook. Only .xlsx files are read.` });
        return;
      }
      await loadBytes(file.name, await file.arrayBuffer());
    },
    [loadBytes],
  );

  const loadFixture = useCallback(
    async (name: string) => {
      try {
        // Same-origin static file bundled with the app; no workbook data leaves the browser.
        const response = await fetch(`/fixtures/${encodeURIComponent(name)}`);
        if (!response.ok) throw new Error(`HTTP ${response.status}`);
        await loadBytes(name, await response.arrayBuffer());
      } catch (error) {
        setNotice({ tone: "error", text: `Fixture ${name} could not be read: ${describeError(error).message}` });
      }
    },
    [loadBytes],
  );

  // ---------------------------------------------------------------------------
  // Rules
  // ---------------------------------------------------------------------------

  const addRule = useCallback(
    async (text: string): Promise<CompiledRule | undefined> => {
      const client = clientRef.current;
      if (client === null) return undefined;
      const spec: RuleSpec = { id: `R${ruleCounter + 1}`, text, origin: "analyst" };
      const response = await client.compile([spec]);
      const compiled = response.rules[0];
      if (compiled?.ok === true) {
        setRules((prev) => [...prev, { spec, compiled, enabled: true }]);
        setRuleCounter((prev) => prev + 1);
      }
      return compiled;
    },
    [ruleCounter],
  );

  const toggleRule = useCallback((id: string) => {
    setRules((prev) => prev.map((row) => (row.spec.id === id ? { ...row, enabled: !row.enabled } : row)));
  }, []);

  const removeRule = useCallback((id: string) => {
    setRules((prev) => prev.filter((row) => row.spec.id !== id));
  }, []);

  // ---------------------------------------------------------------------------
  // Fuzzing
  // ---------------------------------------------------------------------------

  const focusFailure = useCallback(
    (ruleId: string, done: FuzzResult | undefined = result) => {
      const outcome = done?.outcomes.find((candidate) => candidate.ruleId === ruleId);
      if (outcome?.kind !== "failed") return;
      const row = rules.find((candidate) => candidate.spec.id === ruleId);
      const subject = row?.compiled.ok === true ? row.compiled.subjectKey : undefined;
      setFocus({ kind: "failure", ruleId });
      if (subject !== undefined) {
        setActiveSheet(splitKey(subject).sheet);
        setSelected(subject);
      }
      const reduce = prefersReducedMotion();
      setStep(reduce ? outcome.failure.shrinkTrace.length - 1 : 0);
      setPlaying(!reduce && outcome.failure.shrinkTrace.length > 1);
    },
    [result, rules],
  );

  const runFuzz = useCallback(async () => {
    const client = clientRef.current;
    if (client === null || seed === undefined) return;
    const specs = rules.filter((row) => row.enabled && row.compiled.ok).map((row) => row.spec);
    if (specs.length === 0) return;
    const { requestId, promise } = client.fuzz(seed, NUM_RUNS, specs, (progress) => {
      setRun((prev) => (prev?.requestId === progress.requestId ? { ...prev, progress } : prev));
    });
    setRun({ requestId, startedAt: performance.now(), elapsedMs: 0, cancelling: false });
    setResult(undefined);
    setFocus(undefined);
    setPlaying(false);
    setVerifications(new Map());
    setExportsById(new Map());
    setNotice(undefined);
    try {
      const done = await promise;
      setResult(done);
      const failed = done.outcomes.filter((outcome) => outcome.kind === "failed");
      const unsettled = done.outcomes.length - failed.length - done.summary.passedRuleIds.length;
      setNotice({
        tone: "info",
        text:
          `Seed ${done.summary.seed}: ${failed.length} failed, ${done.summary.passedRuleIds.length} passed` +
          `${unsettled > 0 ? `, ${unsettled} not settled` : ""}. ${formatCount(done.summary.runsCompleted)} runs in ` +
          `${formatMs(done.elapsedMs)}${failed.length > 0 ? "; a failing rule stops at its first counterexample" : ""}.`,
      });
      if (failed[0] !== undefined) focusFailure(failed[0].ruleId, done);
    } catch (error) {
      const { code, message } = describeError(error);
      setNotice({ tone: code === "CANCELLED" ? "info" : "error", text: code === "CANCELLED" ? message : `Fuzz failed (${code}): ${message}` });
    } finally {
      setRun(undefined);
    }
  }, [focusFailure, rules, seed]);

  const cancelRun = useCallback(() => {
    if (run === undefined) return;
    clientRef.current?.cancel(run.requestId);
    setRun((prev) => (prev === undefined ? prev : { ...prev, cancelling: true }));
  }, [run]);

  // ---------------------------------------------------------------------------
  // Patch verification and export
  // ---------------------------------------------------------------------------

  const verifyPatch = useCallback(async (candidate: PatchCandidate) => {
    const client = clientRef.current;
    const patch = candidate.patch;
    if (client === null || patch === undefined) return;
    setVerifications((prev) => new Map(prev).set(patch.patchId, { status: "running" }));
    try {
      const verified = await client.verify(patch, candidate.verifyConfig);
      setVerifications((prev) =>
        new Map(prev).set(patch.patchId, { status: "done", receipt: verified.receipt, elapsedMs: verified.elapsedMs }),
      );
    } catch (error) {
      setVerifications((prev) => new Map(prev).set(patch.patchId, { status: "error", ...describeError(error) }));
    }
  }, []);

  const exportPatch = useCallback(async (patchId: string) => {
    const client = clientRef.current;
    if (client === null) return;
    setExportsById((prev) => new Map(prev).set(patchId, { status: "running" }));
    try {
      const exported = await client.exportXlsx([patchId]);
      downloadBytes(exported.bytes, exported.fileName);
      const receipt = exported.receipts[0];
      setExportsById((prev) =>
        new Map(prev).set(
          patchId,
          receipt === undefined
            ? { status: "error", code: "INTERNAL", message: "The export returned no receipt." }
            : { status: "done", fileName: exported.fileName, byteLength: exported.bytes.byteLength, receipt },
        ),
      );
    } catch (error) {
      setExportsById((prev) => new Map(prev).set(patchId, { status: "error", ...describeError(error) }));
    }
  }, []);

  // ---------------------------------------------------------------------------
  // Structural scan focus
  // ---------------------------------------------------------------------------

  const focusScan = useCallback((next: Focus & { kind: "scan" }) => {
    setFocus((prev) => (prev?.kind === "scan" && prev.id === next.id ? undefined : next));
    setPlaying(false);
    const first = next.cells[0];
    if (first !== undefined) {
      setActiveSheet(splitKey(first).sheet);
      setSelected(first);
    }
  }, []);

  const selectCell = useCallback((key: CellKey) => {
    setActiveSheet(splitKey(key).sheet);
    setSelected(key);
  }, []);

  const toggleIntentional = useCallback((id: string) => {
    setIntentional((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  }, []);

  // ---------------------------------------------------------------------------
  // Render
  // ---------------------------------------------------------------------------

  const sheet = view?.model.sheets.find((candidate) => candidate.name === activeSheet) ?? view?.model.sheets[0];
  const markedSheets = useMemo(() => new Set([...highlight.chain.keys()].map((key) => splitKey(key).sheet)), [highlight]);

  const statusText =
    workerDown !== undefined
      ? `Worker stopped: ${workerDown}`
      : loading !== undefined
        ? `Reading ${loading}`
        : run !== undefined
          ? run.cancelling
            ? "Stopping at the next rule boundary"
            : `Fuzzing ${run.progress?.nextRuleId ?? ""}`.trim()
          : verifying
            ? "Verifying patch"
            : exporting
              ? "Writing patched workbook"
              : (notice?.text ?? (view === undefined ? "No workbook loaded" : ""));

  return (
    <div
      className="flex h-screen min-h-0 flex-col bg-paper text-ink"
      onDragOver={(event) => {
        if (!event.dataTransfer.types.includes("Files")) return;
        event.preventDefault();
        setDragging(true);
      }}
      onDragLeave={(event) => {
        if (event.currentTarget === event.target) setDragging(false);
      }}
      onDrop={(event) => {
        event.preventDefault();
        setDragging(false);
        const file = event.dataTransfer.files[0];
        if (file !== undefined && !busy) void loadFile(file);
      }}
    >
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        className="hidden"
        onChange={(event) => {
          const file = event.target.files?.[0];
          event.target.value = "";
          if (file !== undefined) void loadFile(file);
        }}
      />

      <TopBar
        fixtures={fixtures}
        view={view}
        activeSheet={sheet?.name ?? ""}
        onSheet={setActiveSheet}
        onUpload={() => fileInputRef.current?.click()}
        onFixture={(name) => void loadFixture(name)}
        busy={busy}
        loading={loading}
        canRun={view !== undefined && enabledRules.length > 0 && seed !== undefined && !busy}
        running={run !== undefined}
        cancelling={run?.cancelling === true}
        numRuns={NUM_RUNS}
        onRun={() => void runFuzz()}
        onCancel={cancelRun}
      />

      {notice?.tone === "error" ? (
        <div role="alert" className="border-b border-rule px-4 py-1.5 text-sm font-semibold text-ink">
          {notice.text}
        </div>
      ) : null}

      <div className="flex min-h-0 flex-1">
        <main className="flex min-w-0 flex-[65_1_0%] flex-col border-r border-rule">
          <FormulaBar view={view} selected={selected} />
          <div className="relative min-h-0 flex-1">
            {view !== undefined && sheet !== undefined ? (
              <LedgerGrid
                sheet={sheet}
                view={view}
                selected={selected}
                onSelect={setSelected}
                highlight={highlight}
                fuzzing={run !== undefined}
              />
            ) : (
              <EmptyState onUpload={() => fileInputRef.current?.click()} loading={loading} />
            )}
            {dragging ? (
              <div className="pointer-events-none absolute inset-2 flex items-center justify-center border-2 border-dashed border-ink bg-paper/90 text-sm font-semibold">
                Drop the .xlsx file to load it
              </div>
            ) : null}
          </div>
          {view !== undefined ? (
            <SheetTabs sheets={view.model.sheets.map((s) => s.name)} active={sheet?.name ?? ""} marked={markedSheets} onSelect={setActiveSheet} />
          ) : null}
        </main>

        <aside className="flex w-[35%] min-w-[340px] max-w-[480px] flex-col overflow-y-auto" aria-label="Inspector">
          <StructuralScan
            view={view}
            focus={focus}
            intentional={intentional}
            onFocus={focusScan}
            onToggleIntentional={toggleIntentional}
            onSelectCell={selectCell}
          />
          <EarsInvariants
            view={view}
            rules={rules}
            result={result}
            selected={selected}
            busy={busy}
            focusedRuleId={focus?.kind === "failure" ? focus.ruleId : undefined}
            onAdd={addRule}
            onToggle={toggleRule}
            onRemove={removeRule}
            onFocusFailure={(ruleId) => focusFailure(ruleId)}
          />
          <ShrinkStepper
            view={view}
            run={run}
            result={result}
            rules={rules}
            focusedRuleId={focus?.kind === "failure" ? focus.ruleId : undefined}
            failure={activeFailure}
            step={stepIndex}
            playing={playing}
            onFocusFailure={(ruleId) => focusFailure(ruleId)}
            onStep={(next) => {
              setPlaying(false);
              setStep(Math.max(0, Math.min(lastStep, next)));
            }}
            onPlay={() => {
              if (stepIndex >= lastStep) setStep(0);
              setPlaying(true);
            }}
            onPause={() => setPlaying(false)}
            onCancel={cancelRun}
          />
          <PatchExport
            view={view}
            failure={activeFailure}
            subjectKey={activeSubject}
            candidate={activeCandidate}
            verification={activeCandidate?.patch === undefined ? undefined : verifications.get(activeCandidate.patch.patchId)}
            exportState={activeCandidate?.patch === undefined ? undefined : exportsById.get(activeCandidate.patch.patchId)}
            busy={busy}
            onVerify={(candidate) => void verifyPatch(candidate)}
            onExport={(patchId) => void exportPatch(patchId)}
          />
        </aside>
      </div>

      <StatusBar
        seedText={seedText}
        seedValid={seed !== undefined}
        onSeedText={setSeedText}
        seedLocked={busy}
        sha256={view?.model.sha256}
        status={statusText}
      />
    </div>
  );
}

function EmptyState({ onUpload, loading }: { readonly onUpload: () => void; readonly loading: string | undefined }) {
  return (
    <div className="flex h-full items-center justify-center p-8">
      <div className="max-w-md border-y border-rule py-6 text-sm">
        <p className="text-base font-semibold">{loading === undefined ? "Load workbook" : `Reading ${loading}`}</p>
        <p className="mt-2 text-pencil">
          Drop an .xlsx file anywhere on this page, or choose one. The file is parsed in a Web Worker in this tab
          and is never uploaded.
        </p>
        <button
          type="button"
          onClick={onUpload}
          disabled={loading !== undefined}
          className="mt-4 h-8 bg-ink px-3 text-sm font-semibold text-paper hover:bg-ink/85 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-ink disabled:bg-pencil/50"
        >
          Choose .xlsx file
        </button>
      </div>
    </div>
  );
}
