"use client";

/**
 * DreadSheet app shell: the landing view, the cell-cascade transition, and
 * the forensic ledger workspace. Owns UI state and the worker client; every
 * number, label, finding, run, and file comes from a worker response.
 */
import { TriangleAlert } from "lucide-react";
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
import CellCascade, { CASCADE_MS } from "./CellCascade";
import FormulaBar from "./FormulaBar";
import { formatCount, formatMs, formatScalar, splitKey } from "./format";
import Inspector, { type TabBadge } from "./inspector/Inspector";
import PatchPanel from "./inspector/PatchPanel";
import RulesPanel from "./inspector/RulesPanel";
import ScanPanel from "./inspector/ScanPanel";
import TriggerPanel from "./inspector/TriggerPanel";
import Landing from "./landing/Landing";
import LedgerGrid, { type ScrollRequest } from "./LedgerGrid";
import SheetTabs from "./SheetTabs";
import StatusBar from "./StatusBar";
import Toolbar from "./Toolbar";
import type {
  ExportState,
  Focus,
  FuzzResult,
  Highlight,
  InspectorTab,
  Notice,
  PatchCoverage,
  RuleRow,
  RunState,
  Screen,
  VerifyState,
  WorkbookView,
} from "./types";

/** Runs per rule for an audit. */
const NUM_RUNS = 10_000;
const STEP_MS = 650;
const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const SINGLE_CELL_RANGE = /^(?:'((?:[^']|'')*)'|([^'!]+))!\$?([A-Za-z]{1,3})\$?(\d+)$/;
const PREFERRED_SAMPLE = "saas-runway.xlsx";

function keyOfRef(ref: { readonly sheet: string; readonly address: string }): CellKey {
  return `${ref.sheet}!${ref.address}`;
}

/** Nearest literal text to the left of each formula cell, for readable names. */
function rowLabels(loaded: ResponseOf<"WORKBOOK_LOADED">): Map<CellKey, string> {
  const labels = new Map<CellKey, string>();
  for (const sheet of loaded.model.sheets) {
    const byRow = new Map<number, WorkbookCell[]>();
    for (const cell of sheet.cells) {
      const row = byRow.get(cell.ref.row);
      if (row === undefined) byRow.set(cell.ref.row, [cell]);
      else row.push(cell);
    }
    for (const cell of sheet.cells) {
      if (cell.formula === undefined) continue;
      let best: WorkbookCell | undefined;
      for (const candidate of byRow.get(cell.ref.row) ?? []) {
        const isText = candidate.formula === undefined && typeof candidate.cached === "string" && candidate.cached.trim() !== "";
        if (isText && candidate.ref.col < cell.ref.col && (best === undefined || candidate.ref.col > best.ref.col)) best = candidate;
      }
      if (typeof best?.cached === "string") labels.set(keyOfRef(cell.ref), best.cached.trim());
    }
  }
  return labels;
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
    rowLabels: rowLabels(loaded),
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
  /** Tool to open after the file picked from a landing capability button loads. */
  const pendingTabRef = useRef<InspectorTab | undefined>(undefined);
  const cascadeTimerRef = useRef<number | undefined>(undefined);

  const [screen, setScreen] = useState<Screen>("landing");
  const [cascade, setCascade] = useState<number>();
  const [tab, setTab] = useState<InspectorTab>("scan");
  const [workerDown, setWorkerDown] = useState<string>();
  const [loading, setLoading] = useState<string>();
  const [notice, setNotice] = useState<Notice>();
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
  const [exportState, setExportState] = useState<ExportState>();
  const [dragging, setDragging] = useState(false);
  /** The cell an inspector item jumped to (red ink), and the pending scroll to it. */
  const [target, setTarget] = useState<CellKey>();
  const [scrollRequest, setScrollRequest] = useState<ScrollRequest>();
  const scrollNonceRef = useRef(0);

  useEffect(() => {
    const client = new DreadsheetWorkerClient((message) => setWorkerDown(message));
    clientRef.current = client;
    return () => {
      client.terminate();
      clientRef.current = null;
      window.clearTimeout(cascadeTimerRef.current);
    };
  }, []);

  // Elapsed time while an audit is in flight.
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
  const exporting = exportState?.status === "running";
  const busy = loading !== undefined || run !== undefined || verifying || exporting || workerDown !== undefined;
  const enabledRules = rules.filter((row) => row.enabled && row.compiled.ok);
  const canAudit = view !== undefined && enabledRules.length > 0 && seed !== undefined && !busy;
  const defaultSample = fixtures.includes(PREFERRED_SAMPLE) ? PREFERRED_SAMPLE : fixtures[0];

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
  // Screens and the cell-cascade transition
  // ---------------------------------------------------------------------------

  const openWorkspace = useCallback(() => {
    setScreen("workspace");
    if (prefersReducedMotion()) return;
    window.clearTimeout(cascadeTimerRef.current);
    setCascade((prev) => (prev ?? 0) + 1);
    cascadeTimerRef.current = window.setTimeout(() => setCascade(undefined), CASCADE_MS);
  }, []);

  const goHome = useCallback(() => {
    setPlaying(false);
    setScreen("landing");
  }, []);

  // ---------------------------------------------------------------------------
  // Jumping to a cell from an inspector item: sheet, selection, red ink, scroll
  // ---------------------------------------------------------------------------

  const jumpTo = useCallback((key: CellKey) => {
    setActiveSheet(splitKey(key).sheet);
    setSelected(key);
    setTarget(key);
    scrollNonceRef.current += 1;
    setScrollRequest({ key, nonce: scrollNonceRef.current });
  }, []);

  const onScrollHandled = useCallback((nonce: number) => {
    setScrollRequest((prev) => (prev?.nonce === nonce ? undefined : prev));
  }, []);

  /** A click in the grid selects the cell; the red target clears once the analyst moves on. */
  const selectInGrid = useCallback((key: CellKey) => {
    setSelected(key);
    setTarget((prev) => (prev === key ? prev : undefined));
  }, []);

  // ---------------------------------------------------------------------------
  // Loading
  // ---------------------------------------------------------------------------

  const loadBytes = useCallback(
    async (fileName: string, bytes: ArrayBuffer, nextTab: InspectorTab = "scan") => {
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
        setExportState(undefined);
        setTarget(undefined);
        setScrollRequest(undefined);
        setTab(nextTab);
        setNotice({
          tone: "info",
          text: `Opened ${fileName} in ${formatMs(loaded.elapsedMs)} · ${formatCount(loaded.model.formulaCount)} formulas · ${loaded.inputs.length} inputs`,
        });
        openWorkspace();
      } catch (error) {
        const { code, message } = describeError(error);
        setNotice({ tone: "error", text: `${fileName} did not open (${code}): ${message}` });
      } finally {
        setLoading(undefined);
      }
    },
    [openWorkspace],
  );

  const loadFile = useCallback(
    async (file: File, nextTab?: InspectorTab) => {
      if (!file.name.toLowerCase().endsWith(".xlsx")) {
        setNotice({ tone: "error", text: `${file.name} is not an .xlsx workbook. Only .xlsx files are read.` });
        return;
      }
      await loadBytes(file.name, await file.arrayBuffer(), nextTab);
    },
    [loadBytes],
  );

  const loadFixture = useCallback(
    async (name: string, nextTab?: InspectorTab) => {
      try {
        // Same-origin static file bundled with the app; no workbook data leaves the browser.
        const response = await fetch(`/fixtures/${encodeURIComponent(name)}`);
        if (!response.ok) throw new Error(`HTTP ${response.status}`);
        await loadBytes(name, await response.arrayBuffer(), nextTab);
      } catch (error) {
        setNotice({ tone: "error", text: `Sample ${name} could not be read: ${describeError(error).message}` });
      }
    },
    [loadBytes],
  );

  const pickFile = useCallback((nextTab?: InspectorTab) => {
    pendingTabRef.current = nextTab;
    fileInputRef.current?.click();
  }, []);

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
  // Audit
  // ---------------------------------------------------------------------------

  const focusFailure = useCallback(
    /** `nextTab: null` keeps the current tab. */
    (ruleId: string, done: FuzzResult | undefined = result, nextTab: InspectorTab | null = "trigger") => {
      const outcome = done?.outcomes.find((candidate) => candidate.ruleId === ruleId);
      if (outcome?.kind !== "failed") return;
      const row = rules.find((candidate) => candidate.spec.id === ruleId);
      const subject = row?.compiled.ok === true ? row.compiled.subjectKey : undefined;
      setFocus({ kind: "failure", ruleId });
      if (nextTab !== null) setTab(nextTab);
      if (subject !== undefined) jumpTo(subject);
      const reduce = prefersReducedMotion();
      setStep(reduce ? outcome.failure.shrinkTrace.length - 1 : 0);
      setPlaying(!reduce && outcome.failure.shrinkTrace.length > 1);
    },
    [jumpTo, result, rules],
  );

  const startAudit = useCallback(async () => {
    const client = clientRef.current;
    if (client === null || seed === undefined) return;
    const specs = rules.filter((row) => row.enabled && row.compiled.ok).map((row) => row.spec);
    if (specs.length === 0) return;
    const { requestId, promise } = client.fuzz(seed, NUM_RUNS, specs, (progress) => {
      setRun((prev) => (prev?.requestId === progress.requestId ? { ...prev, progress } : prev));
    });
    setRun({ requestId, startedAt: performance.now(), elapsedMs: 0, cancelling: false });
    setTab("trigger");
    setResult(undefined);
    setFocus(undefined);
    setPlaying(false);
    setVerifications(new Map());
    setExportState(undefined);
    setNotice(undefined);
    try {
      const done = await promise;
      setResult(done);
      const failed = done.outcomes.filter((outcome) => outcome.kind === "failed");
      setNotice({
        tone: "info",
        text:
          failed.length === 0
            ? `No break found · ${formatCount(done.summary.runsCompleted)} runs · seed ${done.summary.seed}`
            : `${failed.length} of ${done.outcomes.length} ${done.outcomes.length === 1 ? "rule" : "rules"} ${failed.length === 1 ? "breaks" : "break"} · seed ${done.summary.seed} · ${formatMs(done.elapsedMs)}`,
      });
      if (failed[0] !== undefined) focusFailure(failed[0].ruleId, done);
    } catch (error) {
      const { code, message } = describeError(error);
      setNotice(code === "CANCELLED" ? { tone: "info", text: "Audit stopped." } : { tone: "error", text: `Audit failed (${code}): ${message}` });
    } finally {
      setRun(undefined);
    }
  }, [focusFailure, rules, seed]);

  const cancelAudit = useCallback(() => {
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
    // A new receipt changes what an export would hold, so an earlier export result no longer applies.
    setExportState(undefined);
    try {
      const verified = await client.verify(patch, candidate.verifyConfig);
      setVerifications((prev) =>
        new Map(prev).set(patch.patchId, {
          status: "done",
          receipt: verified.receipt,
          preservationRuns: verified.preservationRuns,
          elapsedMs: verified.elapsedMs,
        }),
      );
    } catch (error) {
      setVerifications((prev) => new Map(prev).set(patch.patchId, { status: "error", ...describeError(error) }));
    }
  }, []);

  /** Broken rules of the last audit, and the verified patches that cover them. */
  const coverage: PatchCoverage | undefined = useMemo(() => {
    if (result === undefined) return undefined;
    const failed = result.outcomes.filter((outcome) => outcome.kind === "failed").map((outcome) => outcome.ruleId);
    const verifiedPatchIds: string[] = [];
    const covered = new Set<string>();
    for (const candidate of result.candidates) {
      const patch = candidate.patch;
      const state = patch === undefined ? undefined : verifications.get(patch.patchId);
      if (patch === undefined || state?.status !== "done" || !state.receipt.passed) continue;
      verifiedPatchIds.push(patch.patchId);
      for (const ruleId of candidate.ruleIds) covered.add(ruleId);
    }
    return {
      failures: failed.length,
      patched: failed.filter((ruleId) => covered.has(ruleId)).length,
      verifiedPatchIds,
      unpatchedRuleIds: failed.filter((ruleId) => !covered.has(ruleId)),
    };
  }, [result, verifications]);

  /** One file with every verified patch; the worker names it after re-auditing the bytes. */
  const exportVerified = useCallback(async () => {
    const client = clientRef.current;
    const patchIds = coverage?.verifiedPatchIds ?? [];
    if (client === null || patchIds.length === 0) return;
    setExportState({ status: "running" });
    try {
      const exported = await client.exportXlsx(patchIds);
      downloadBytes(exported.bytes, exported.fileName);
      setExportState({
        status: "done",
        fileName: exported.fileName,
        fullyPatched: exported.fullyPatched,
        byteLength: exported.bytes.byteLength,
        coverage: exported.coverage,
        receipts: exported.receipts,
        elapsedMs: exported.elapsedMs,
      });
    } catch (error) {
      setExportState({ status: "error", ...describeError(error) });
    }
  }, [coverage]);

  // ---------------------------------------------------------------------------
  // Structural scan focus
  // ---------------------------------------------------------------------------

  const focusScan = useCallback(
    (next: Focus & { kind: "scan" }) => {
      setFocus((prev) => (prev?.kind === "scan" && prev.id === next.id ? undefined : next));
      setPlaying(false);
      const first = next.cells[0];
      if (first !== undefined) jumpTo(first);
    },
    [jumpTo],
  );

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
            ? "Stopping after the current rule"
            : `Auditing ${run.progress?.nextRuleId ?? ""}`.trim()
          : verifying
            ? "Verifying the fix"
            : exporting
              ? "Writing the patched workbook"
              : notice?.tone === "info"
                ? notice.text
                : "";

  const failedCount = result?.outcomes.filter((outcome) => outcome.kind === "failed").length;
  const scanTotal = view === undefined ? 0 : view.scan.counts.loops + view.scan.counts.mergedTraps + view.scan.counts.lostLeadingZeros;
  const badges: Partial<Record<InspectorTab, TabBadge>> = {
    scan: { text: String(scanTotal), tone: scanTotal > 0 ? "red" : "plain" },
    rules: { text: String(enabledRules.length), tone: "plain" },
    ...(run !== undefined
      ? { trigger: { text: "…", tone: "lime" } }
      : failedCount !== undefined
        ? { trigger: { text: String(failedCount), tone: failedCount > 0 ? "red" : "lime" } }
        : {}),
    ...(coverage !== undefined && coverage.failures > 0
      ? { patch: { text: `${coverage.patched}/${coverage.failures}`, tone: coverage.patched === coverage.failures ? "lime" : "plain" } }
      : {}),
  };

  return (
    <div
      className="h-screen min-h-0 bg-paper text-ink"
      onDragOver={(event) => {
        if (!event.dataTransfer.types.includes("Files")) return;
        event.preventDefault();
        setDragging(true);
      }}
      onDragLeave={(event) => {
        if (event.relatedTarget === null || !event.currentTarget.contains(event.relatedTarget as Node)) setDragging(false);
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
          const nextTab = pendingTabRef.current;
          pendingTabRef.current = undefined;
          if (file !== undefined) void loadFile(file, nextTab);
        }}
      />

      {screen === "landing" || view === undefined ? (
        <Landing
          fixtures={fixtures}
          defaultSample={defaultSample}
          loading={loading}
          error={notice?.tone === "error" ? notice.text : workerDown}
          dragging={dragging}
          resumeName={view?.fileName}
          onUpload={pickFile}
          onSample={(name, nextTab) => void loadFixture(name, nextTab)}
          onResume={openWorkspace}
        />
      ) : (
        <div className="flex h-full min-h-0 flex-col">
          <Toolbar
            view={view}
            busy={busy}
            canAudit={canAudit}
            running={run !== undefined}
            cancelling={run?.cancelling === true}
            progress={run?.progress}
            onHome={goHome}
            onUpload={() => pickFile(tab)}
            onAudit={() => void startAudit()}
            onCancel={cancelAudit}
          />
          {notice?.tone === "error" ? (
            <div role="alert" className="flex items-center gap-2 border-b-2 border-ink bg-red-wash px-4 py-1.5 text-sm font-semibold">
              <TriangleAlert size={16} aria-hidden />
              {notice.text}
            </div>
          ) : null}
          <div className="flex min-h-0 flex-1">
            <main className="relative flex min-w-0 flex-[65_1_0%] flex-col">
              <FormulaBar view={view} selected={selected} />
              <div className="relative min-h-0 flex-1">
                {sheet !== undefined ? (
                  <LedgerGrid
                    sheet={sheet}
                    view={view}
                    selected={selected}
                    onSelect={selectInGrid}
                    highlight={highlight}
                    fuzzing={run !== undefined}
                    target={target}
                    scrollRequest={scrollRequest}
                    onScrollHandled={onScrollHandled}
                  />
                ) : null}
                {dragging ? (
                  <div className="pointer-events-none absolute inset-3 z-30 flex items-center justify-center border-4 border-dashed border-ink bg-lime/60">
                    <span className="nb ds-display bg-paper px-6 py-3 text-2xl">Drop .xlsx to open</span>
                  </div>
                ) : null}
              </div>
              <SheetTabs sheets={view.model.sheets.map((s) => s.name)} active={sheet?.name ?? ""} marked={markedSheets} onSelect={setActiveSheet} />
            </main>

            <Inspector active={tab} badges={badges} onSelect={setTab}>
              {tab === "scan" ? (
                <ScanPanel
                  view={view}
                  focus={focus}
                  intentional={intentional}
                  onFocus={focusScan}
                  onToggleIntentional={toggleIntentional}
                  onSelectCell={jumpTo}
                />
              ) : tab === "rules" ? (
                <RulesPanel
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
                  onJump={jumpTo}
                />
              ) : tab === "trigger" ? (
                <TriggerPanel
                  view={view}
                  run={run}
                  result={result}
                  rules={rules}
                  focusedRuleId={focus?.kind === "failure" ? focus.ruleId : undefined}
                  failure={activeFailure}
                  subjectKey={activeSubject}
                  step={stepIndex}
                  playing={playing}
                  canAudit={canAudit}
                  onAudit={() => void startAudit()}
                  onCancel={cancelAudit}
                  onFocusFailure={(ruleId) => focusFailure(ruleId)}
                  onJump={jumpTo}
                  onStep={(next) => {
                    setPlaying(false);
                    setStep(Math.max(0, Math.min(lastStep, next)));
                  }}
                  onPlay={() => {
                    if (stepIndex >= lastStep) setStep(0);
                    setPlaying(true);
                  }}
                  onPause={() => setPlaying(false)}
                />
              ) : (
                <PatchPanel
                  view={view}
                  result={result}
                  candidate={activeCandidate}
                  verifications={verifications}
                  coverage={coverage}
                  exportState={exportState}
                  busy={busy}
                  onPickSubject={(subjectKey) => {
                    const ruleId = result?.candidates.find((candidate) => candidate.subjectKey === subjectKey)?.ruleIds[0];
                    if (ruleId !== undefined) focusFailure(ruleId, result, null);
                    else jumpTo(subjectKey);
                  }}
                  onJump={jumpTo}
                  onVerify={(candidate) => void verifyPatch(candidate)}
                  onExport={() => void exportVerified()}
                />
              )}
            </Inspector>
          </div>
          <StatusBar
            seedText={seedText}
            seedValid={seed !== undefined}
            onSeedText={setSeedText}
            seedLocked={busy}
            sha256={view.model.sha256}
            status={statusText}
          />
        </div>
      )}

      {cascade !== undefined ? <CellCascade key={cascade} /> : null}
    </div>
  );
}
