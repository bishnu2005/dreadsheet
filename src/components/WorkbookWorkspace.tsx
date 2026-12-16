"use client";

/**
 * One open workbook: its own worker, grid, inspector, and audit state. The
 * shell keeps every open tab's workspace mounted, so switching tabs keeps
 * the sheet, scroll positions, selection, rules, results, and fixes exactly
 * as they were; an inactive workspace renders nothing, so only the visible
 * tab costs DOM nodes. Unmounting (closing the tab) terminates the worker,
 * which releases the workbook's engine memory at once.
 */
import { TriangleAlert, X } from "lucide-react";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { type CellKey, type CellScalar, DEMO_SEED } from "@/core/contracts";
import { type StageProgress, DreadsheetWorkerClient, WorkerRequestError } from "@/worker/client";
import type { CellInput, CompiledRule, CutShort, PatchCandidate, RuleSpec } from "@/worker/protocol";
import { reversedDiff, type WorkbookDiff } from "@/core/workbook-diff";
import {
  type ActiveFailure,
  type AuditSnapshot,
  auditBlockedReason,
  auditSnapshot,
  auditVerdict,
  busyReason,
  candidatesAfterRecheck,
  candidatesAfterVerify,
  type CellDisplayState,
  cellDisplayState,
  exportReadiness,
  hasUnsavedWork,
  isVerified,
  type NarratorState,
  narrateState,
  patchCoverage,
  prominentNotices,
  provenRuleIds,
  replayStepMs,
  staleReason,
  verificationsAfterRecheck,
  verificationsAfterVerify,
} from "./audit-state";
import CellCascade, { CASCADE_MS } from "./CellCascade";
import { demoWorkbookBytes } from "./demo-workbook";
import DiffView from "./DiffView";
import { downloadBytes, XLSX_MIME } from "./download";
import { type DownloadKind, downloadStep, omittedSentence } from "./download-gate";
import FormulaBar, { type ScenarioValue } from "./FormulaBar";
import GridLegend from "./GridLegend";
import { EMPTY_HISTORY, type EditHistory, type EditRequest, runEdit } from "./edit-history";
import { columnIndex, formatCount, formatScalar, splitKey } from "./format";
import { describeRule } from "./labels";
import Inspector, { type TabBadge } from "./inspector/Inspector";
import PatchPanel from "./inspector/PatchPanel";
import RulesPanel from "./inspector/RulesPanel";
import ScanPanel from "./inspector/ScanPanel";
import TriggerPanel from "./inspector/TriggerPanel";
import LedgerGrid, { type ScrollRequest, type Selection } from "./LedgerGrid";
import { DownloadAnyway } from "./OmittedParts";
import ReportSection from "./pro/ReportSection";
import SheetTabs from "./SheetTabs";
import StatusBar from "./StatusBar";
import Toolbar from "./Toolbar";
import type {
  CheckingState,
  ExportState,
  Focus,
  FuzzResult,
  Highlight,
  InspectorTab,
  Notice,
  RuleRow,
  RunState,
  StageState,
  TabEntry,
  TabSummary,
  VerifyState,
  WorkbookState,
} from "./types";
import { WorkbookView } from "./workbook-view";

/** Runs per rule for an audit. */
const NUM_RUNS = 10_000;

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

function stageOf(progress: StageProgress): StageState {
  return { stage: progress.stage, done: progress.done, total: progress.total };
}

interface Props {
  readonly entry: Extract<TabEntry, { kind: "workbook" }>;
  readonly active: boolean;
  /** Reports what the tab bar shows for this tab. */
  readonly onSummary: (id: string, summary: TabSummary) => void;
  /** The file did not open: the shell closes the tab and shows the message. */
  readonly onFailed: (id: string, message: string) => void;
  /** Closes this tab (the shell asks first when there is unsaved work). */
  readonly onClose: (id: string) => void;
  /** Opens the file picker for another workbook, in a new tab. */
  readonly onOpenAnother: () => void;
}

export default function WorkbookWorkspace({ entry, active, onSummary, onFailed, onClose, onOpenAnother }: Props) {
  const clientRef = useRef<DreadsheetWorkerClient | null>(null);
  const cascadeTimerRef = useRef<number | undefined>(undefined);
  const [cascade, setCascade] = useState<number>();
  const [tab, setTab] = useState<InspectorTab>(entry.openTab ?? "scan");
  const [workerDown, setWorkerDown] = useState<string>();
  const [loading, setLoading] = useState<{ stage?: StageState }>({});
  const [loaded, setLoaded] = useState(false);
  const [notice, setNotice] = useState<Notice>();
  const [workbook, setWorkbook] = useState<WorkbookState>();
  const [activeSheet, setActiveSheet] = useState("");
  const [selection, setSelection] = useState<Selection>();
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
  /** Cells whose re-test stopped early, as the worker last listed them. */
  const [cutShort, setCutShort] = useState<readonly CutShort[]>([]);
  const [checking, setChecking] = useState<CheckingState>();
  const [exportState, setExportState] = useState<ExportState>();
  const [target, setTarget] = useState<CellKey>();
  const [scrollRequest, setScrollRequest] = useState<ScrollRequest>();
  const scrollNonceRef = useRef(0);
  const [audited, setAudited] = useState<AuditSnapshot>();
  const [showOriginal, setShowOriginal] = useState(false);
  const scrollMemory = useRef(new Map<string, { top: number; left: number }>()).current;
  const [widths, setWidths] = useState<ReadonlyMap<string, ReadonlyMap<number, number>>>(() => new Map());
  const [rebasing, setRebasing] = useState(false);
  /** Edits since the last rebase: the Trust Ledger, scan, and inputs describe the workbook before them. */
  const [needsRebase, setNeedsRebase] = useState(false);
  const [savingEdits, setSavingEdits] = useState(false);
  /** The last comparison with another file (Diff MVP): the workbook in this tab is `before` unless swapped. */
  const [comparison, setComparison] = useState<{ readonly diff: WorkbookDiff; readonly file: File; readonly editCount: number; readonly swapped: boolean }>();
  const [comparing, setComparing] = useState<{ readonly fileName: string; readonly stage?: StageState }>();
  const compareInputRef = useRef<HTMLInputElement>(null);
  /** A download waiting for "Download anyway" because the copy will not include parts of the workbook (P0-1). */
  const [confirming, setConfirming] = useState<DownloadKind | undefined>(undefined);
  const [downloaded, setDownloaded] = useState(false);
  /** A file downloaded since the last edit holds every edit. `editSerial` counts edits, so one made during a download stays unsaved. */
  const [editsSaved, setEditsSaved] = useState(false);
  const editSerial = useRef(0);
  const historyRef = useRef<EditHistory>(EMPTY_HISTORY);
  const [canUndoRedo, setCanUndoRedo] = useState({ undo: false, redo: false });
  /** The view after every edit already applied; queued edits read `previous` from it, not from a stale render. */
  const viewRef = useRef<WorkbookView | undefined>(undefined);
  const editQueue = useRef<Promise<void>>(Promise.resolve());
  const gridFocusRef = useRef<HTMLDivElement>(null);
  const tabRef = useRef<InspectorTab>(tab);
  useEffect(() => {
    tabRef.current = tab;
  }, [tab]);
  // Verify all reads the latest candidates and verifications between its awaits, not the ones it started with.
  const resultRef = useRef<FuzzResult | undefined>(undefined);
  const verificationsRef = useRef<ReadonlyMap<string, VerifyState>>(new Map());
  const cutShortRef = useRef<readonly CutShort[]>([]);
  const noteCutShort = useCallback((next: readonly CutShort[]) => {
    cutShortRef.current = next;
    setCutShort(next);
  }, []);
  useEffect(() => {
    resultRef.current = result;
  }, [result]);
  useEffect(() => {
    verificationsRef.current = verifications;
  }, [verifications]);

  const view = workbook?.view;

  // ---------------------------------------------------------------------------
  // Worker lifecycle: created with the tab, terminated with it
  // ---------------------------------------------------------------------------

  const failedRef = useRef(onFailed);
  useEffect(() => {
    failedRef.current = onFailed;
  });

  useEffect(() => {
    const client = new DreadsheetWorkerClient((message) => setWorkerDown(message));
    clientRef.current = client;
    let cancelled = false;
    const open = async () => {
      try {
        // The demo comes from a script chunk of the app itself (demo-workbook.ts), never from `fetch`.
        const bytes = entry.source.kind === "file" ? await entry.source.file.arrayBuffer() : await demoWorkbookBytes();
        if (cancelled) return;
        const response = await client.load(entry.fileName, bytes, (progress) => {
          if (!cancelled) setLoading({ stage: stageOf(progress) });
        }).promise;
        if (cancelled) return;
        const next = new WorkbookView(response.snapshot);
        viewRef.current = next;
        setWorkbook({
          view: next,
          scan: response.scan,
          coverage: response.coverage,
          ...(response.links === undefined ? {} : { links: response.links }),
          loadMs: response.elapsedMs,
        });
        const first = next.sheets[0];
        setActiveSheet(first?.name ?? "");
        const firstKey: CellKey | undefined = first === undefined ? undefined : `${first.name}!A1`;
        setSelection(firstKey === undefined ? undefined : { anchor: firstKey, active: firstKey });
        setRules(response.rules.map((compiled) => ({ spec: compiled.spec, compiled, enabled: true })));
        setLoaded(true);
        if (!prefersReducedMotion()) {
          setCascade(1);
          cascadeTimerRef.current = window.setTimeout(() => setCascade(undefined), CASCADE_MS);
        }
      } catch (error) {
        if (cancelled) return;
        failedRef.current(entry.id, `${entry.fileName} did not open: ${describeError(error).message}`);
      } finally {
        if (!cancelled) setLoading({});
      }
    };
    void open();
    return () => {
      cancelled = true;
      client.terminate();
      clientRef.current = null;
      window.clearTimeout(cascadeTimerRef.current);
    };
    // One worker per tab: the entry of a tab never changes.
    // eslint-disable-next-line react-hooks/exhaustive-deps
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
  const verifying = checking !== undefined || [...verifications.values()].some((state) => state.status === "running");
  const exporting = exportState?.status === "running";
  const isLoading = !loaded && workerDown === undefined;
  const busy = isLoading || run !== undefined || verifying || exporting || rebasing || savingEdits || comparing !== undefined || workerDown !== undefined;
  const enabledRules = rules.filter((row) => row.enabled && row.compiled.ok);
  const busyText =
    busyReason({
      workerDown: workerDown !== undefined,
      loading: isLoading ? entry.fileName : undefined,
      running: run !== undefined,
      cancelling: run?.cancelling === true,
      verifying,
      exporting,
    }) ??
    (rebasing
      ? "Wait: DreadSheet is re-checking your edited workbook."
      : savingEdits
        ? "Wait for the edited copy to finish writing."
        : comparing !== undefined
          ? `Wait for the comparison with ${comparing.fileName} to finish.`
          : undefined);
  const editBlocked = busyText;
  const auditBlocked = auditBlockedReason({
    hasWorkbook: view !== undefined,
    formulaCount: view?.formulaCount ?? 0,
    enabledRules: enabledRules.length,
    seedValid: seed !== undefined,
    busyReason: busyText,
  });
  const ruleSentence = useCallback(
    (ruleId: string): string | undefined => {
      const row = rules.find((candidate) => candidate.spec.id === ruleId);
      return view !== undefined && row?.compiled.ok === true ? describeRule(view, row.compiled.ast) : undefined;
    },
    [rules, view],
  );
  const canAudit = auditBlocked === undefined;
  const stale = result === undefined ? undefined : staleReason(audited, auditSnapshot(rules, seed, view?.version ?? 0));
  const verdict = useMemo(() => (result === undefined ? undefined : auditVerdict(result.outcomes)), [result]);

  // ---------------------------------------------------------------------------
  // Active failure and shrink replay
  // ---------------------------------------------------------------------------

  const activeOutcome = focus?.kind === "failure" ? result?.outcomes.find((outcome) => outcome.ruleId === focus.ruleId) : undefined;
  const activeFailure = activeOutcome?.kind === "failed" ? activeOutcome.failure : undefined;
  const activeExample = activeOutcome?.kind === "failed" ? activeOutcome.example : undefined;
  const activeRow = focus?.kind === "failure" ? rules.find((row) => row.spec.id === focus.ruleId) : undefined;
  const activeSubject = activeRow?.compiled.ok === true ? activeRow.compiled.subjectKey : undefined;
  const lastStep = activeFailure === undefined ? 0 : activeFailure.shrinkTrace.length - 1;
  const stepIndex = Math.min(step, lastStep);
  /** The fix of a candidate the analyst verified: the family fix, or its single-cell form. */
  const verifiedPatchOf = useCallback(
    (candidate: PatchCandidate | undefined) =>
      candidate === undefined ? undefined : [candidate.patch, candidate.singlePatch].find((patch) => patch !== undefined && isVerified(verifications.get(patch.patchId))),
    [verifications],
  );
  /** Failing rule ids per subject cell of the last audit. */
  const failedRulesOf = useCallback(
    (subject: CellKey | undefined): string[] => {
      if (subject === undefined || result === undefined) return [];
      return result.outcomes
        .filter((outcome) => outcome.kind === "failed")
        .map((outcome) => outcome.ruleId)
        .filter((ruleId) => {
          const row = rules.find((candidate) => candidate.spec.id === ruleId);
          return row?.compiled.ok === true && row.compiled.subjectKey === subject;
        });
    },
    [result, rules],
  );
  const proven = useMemo(() => provenRuleIds(verifications), [verifications]);
  // The candidate for the active failure: one whose verified fix covers the cell, else the first not verified
  // yet (a follow-up fix waits there after a first fix left the cell broken), else the first that lists it.
  const activeCandidate: PatchCandidate | undefined = (() => {
    if (activeFailure === undefined || activeSubject === undefined) return undefined;
    const listing = result?.candidates.filter((candidate) => candidate.subjects.includes(activeSubject)) ?? [];
    const subjectFixed = failedRulesOf(activeSubject).every((ruleId) => proven.has(ruleId));
    return (
      (subjectFixed ? listing.find((candidate) => verifiedPatchOf(candidate) !== undefined) : undefined) ??
      listing.find((candidate) => candidate.patch !== undefined && verifiedPatchOf(candidate) === undefined) ??
      listing[0]
    );
  })();

  const stepMs = replayStepMs(lastStep + 1);
  useEffect(() => {
    if (!playing) return;
    const timer = window.setTimeout(() => {
      if (stepIndex >= lastStep) {
        setPlaying(false);
        return;
      }
      setStep(stepIndex + 1);
      if (stepIndex + 1 >= lastStep) setPlaying(false);
    }, stepMs);
    return () => window.clearTimeout(timer);
  }, [playing, stepIndex, lastStep, stepMs]);

  const coverage = useMemo(() => (result === undefined ? undefined : patchCoverage(result, verifications)), [result, verifications]);
  const activeVerified = verifiedPatchOf(activeCandidate);
  const activeState = activeVerified === undefined ? undefined : verifications.get(activeVerified.patchId);
  /** What a fixed cell shows under its failing example: from the verification that proved it (the latest one). */
  const fixedValueOf = (key: CellKey | undefined): CellScalar | undefined => {
    if (key === undefined) return undefined;
    let found: CellScalar | undefined;
    for (const state of verifications.values()) {
      if (state.status !== "done" || !state.receipt.passed) continue;
      const value = state.fixedValues?.[key];
      if (value !== undefined) found = value;
    }
    if (found !== undefined) return found;
    return activeState?.status === "done" ? activeState.fixedValue : undefined;
  };
  const activeRules = useMemo(() => failedRulesOf(activeSubject), [failedRulesOf, activeSubject]);
  const activeSubjectFixed = activeRules.length > 0 && activeRules.every((ruleId) => proven.has(ruleId));
  const activeFixed = activeSubjectFixed ? { value: fixedValueOf(activeSubject) } : undefined;
  // A failing cell is fixed once a verified fix proved every rule that broke on it.
  const fixedSubjects = useMemo(() => {
    const keys = new Set<CellKey>();
    for (const candidate of result?.candidates ?? []) {
      for (const key of candidate.subjects) {
        const failed = failedRulesOf(key);
        if (failed.length > 0 && failed.every((ruleId) => proven.has(ruleId))) keys.add(key);
      }
    }
    return keys;
  }, [result, failedRulesOf, proven]);

  const highlight: Highlight = useMemo(() => {
    const chain = new Map<CellKey, number>();
    const overlay = new Map<CellKey, string>();
    const states = new Map<CellKey, CellDisplayState>();
    if (focus?.kind === "scan") {
      focus.cells.forEach((key, i) => chain.set(key, i));
      return { chain, overlay, states, muted: intentional.has(focus.id) };
    }
    if (activeFailure === undefined || view === undefined || stale !== undefined) return { chain, overlay, states, muted: false };
    activeFailure.precedents.forEach((key, i) => chain.set(key, i));
    if (activeSubject !== undefined) chain.set(activeSubject, activeFailure.precedents.length);
    // "Show original values": the user's own numbers everywhere; the chain stays outlined in pencil.
    if (showOriginal) return { chain, overlay, states, muted: true };
    const failureForStates = activeExample === undefined ? activeFailure : { ...activeFailure, counterexample: activeExample.assignment };
    const activeInfo: ActiveFailure = {
      failure: failureForStates,
      subjectKey: activeSubject,
      ...(activeVerified === undefined ? (activeCandidate?.patch === undefined ? {} : { patchId: activeCandidate.patch.patchId }) : { patchId: activeVerified.patchId }),
    };
    for (const key of chain.keys()) states.set(key, cellDisplayState(key, activeInfo, verifications, activeRules));
    const atEnd = stepIndex >= lastStep;
    // The replay walks the shrink steps; its last step is the example as the analyst reads it.
    const assignment = atEnd && activeExample !== undefined ? activeExample.assignment : (activeFailure.shrinkTrace[stepIndex]?.assignment ?? activeFailure.counterexample);
    const changed = atEnd && activeExample !== undefined ? new Set(activeExample.changed) : undefined;
    for (const [key, value] of Object.entries(assignment) as [CellKey, number][]) {
      if (changed !== undefined && !changed.has(key)) continue;
      overlay.set(key, formatScalar(value, view.cell(key)?.numFmt));
      states.set(key, "whatIf");
    }
    if (atEnd) {
      const observed = activeExample?.observed ?? activeFailure.observed;
      for (const [key, value] of Object.entries(observed) as [CellKey, CellScalar][]) {
        if (!overlay.has(key)) overlay.set(key, formatScalar(value, view.cell(key)?.numFmt));
      }
    }
    // A verified fix: the subject shows what the fixed formula gives under the test values, not the old error.
    if (activeSubject !== undefined && states.get(activeSubject) === "fixed") {
      const fixedValue = fixedValueOf(activeSubject);
      if (fixedValue !== undefined) overlay.set(activeSubject, formatScalar(fixedValue, view.cell(activeSubject)?.numFmt));
      else overlay.delete(activeSubject);
    }
    return { chain, overlay, states, muted: false };
    // fixedValueOf reads activeState, which is listed.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [focus, intentional, activeFailure, activeExample, activeSubject, activeCandidate, activeVerified, activeState, activeRules, verifications, showOriginal, stepIndex, lastStep, view, stale]);
  const scenarioActive = highlight.states.size > 0;

  // ---------------------------------------------------------------------------
  // Jumping to a cell from an inspector item: sheet, selection, red ink, scroll
  // ---------------------------------------------------------------------------

  const jumpTo = useCallback((key: CellKey) => {
    setActiveSheet(splitKey(key).sheet);
    setSelection({ anchor: key, active: key });
    setTarget(key);
    scrollNonceRef.current += 1;
    setScrollRequest({ key, nonce: scrollNonceRef.current });
  }, []);

  const onScrollHandled = useCallback((nonce: number) => {
    setScrollRequest((prev) => (prev?.nonce === nonce ? undefined : prev));
  }, []);

  /** A click in the grid selects the cell; the red target clears once the analyst moves on. */
  const selectInGrid = useCallback((next: Selection) => {
    setSelection(next);
    setTarget((prev) => (prev === next.active ? prev : undefined));
  }, []);

  const navigate = useCallback(
    (text: string): boolean => {
      if (view === undefined) return false;
      const match = /^(?:'((?:[^']|'')+)'|([^!]+))?!?\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(text.trim());
      if (match === null) return false;
      const rawSheet = match[1] !== undefined ? match[1].replace(/''/g, "'") : match[2];
      const sheet = rawSheet === undefined || rawSheet === "" ? activeSheet : view.sheets.find((s) => s.name.toLowerCase() === rawSheet.toLowerCase())?.name;
      const row = Number(match[4]);
      if (sheet === undefined || row < 1 || row > 1_048_576 || columnIndex(match[3]) >= 16_384) return false;
      jumpTo(`${sheet}!${match[3].toUpperCase()}${row}`);
      return true;
    },
    [view, activeSheet, jumpTo],
  );

  // ---------------------------------------------------------------------------
  // Editing: live recalculation in the worker, undo and redo
  // ---------------------------------------------------------------------------

  /**
   * Edits, Undo, and Redo run one at a time on `editQueue`. Each reads the stacks and the view as the
   * previous one left them (`runEdit`), so pressing Undo twice quickly undoes two steps, and Redo writes
   * what was typed back.
   */
  const applyEdit = useCallback((request: EditRequest) => {
    const client = clientRef.current;
    if (client === null) return;
    editQueue.current = editQueue.current.then(async () => {
      const current = viewRef.current;
      if (current === undefined) return;
      try {
        const outcome = await runEdit(historyRef.current, current, request, (inputs) => client.setCells(inputs));
        historyRef.current = outcome.history;
        setCanUndoRedo({ undo: outcome.history.undo.length > 0, redo: outcome.history.redo.length > 0 });
        if (!outcome.applied) return;
        viewRef.current = outcome.view;
        setWorkbook((prev) => (prev === undefined ? prev : { ...prev, view: outcome.view }));
        setNeedsRebase(true);
        setExportState(undefined);
        setDownloaded(false);
        editSerial.current += 1;
        setEditsSaved(false);
      } catch (error) {
        setNotice({ tone: "error", text: `The edit was not applied: ${describeError(error).message}` });
      }
    });
  }, []);

  const onEdit = useCallback((inputs: readonly CellInput[]) => applyEdit({ kind: "new", inputs }), [applyEdit]);
  const onUndo = useCallback(() => applyEdit({ kind: "undo" }), [applyEdit]);
  const onRedo = useCallback(() => applyEdit({ kind: "redo" }), [applyEdit]);

  /**
   * Re-checks the edited workbook: Trust Ledger, scan, inputs, and suggested rules. Analyst rules
   * stay; a suggested rule keeps its tick when the same rule is suggested again. Returns the rules
   * after the re-check (`undefined` when it failed).
   */
  const rebase = useCallback(async (current: readonly RuleRow[]): Promise<readonly RuleRow[] | undefined> => {
    const client = clientRef.current;
    if (client === null) return undefined;
    setRebasing(true);
    try {
      await editQueue.current;
      const response = await client.rebase();
      // The version carries on, so results from before the edits stay marked out of date.
      const rebased = (viewRef.current ?? new WorkbookView(response.snapshot)).rebased(response.snapshot, response.editCount);
      viewRef.current = rebased;
      // The links come from the file as it was opened, so a re-check keeps them.
      setWorkbook((prev) => ({ view: rebased, scan: response.scan, coverage: response.coverage, ...(prev?.links === undefined ? {} : { links: prev.links }), loadMs: response.elapsedMs }));
      const analyst = current.filter((row) => row.spec.origin === "analyst");
      const enabledByText = new Map(current.filter((row) => row.spec.origin === "inferred").map((row) => [row.spec.text, row.enabled]));
      const inferred = response.rules.map((compiled) => ({ spec: compiled.spec, compiled, enabled: enabledByText.get(compiled.spec.text) ?? true }));
      const next = [...inferred, ...analyst];
      setRules(next);
      setNeedsRebase(false);
      return next;
    } catch (error) {
      setNotice({ tone: "error", text: `The edited workbook could not be re-checked: ${describeError(error).message}` });
      return undefined;
    } finally {
      setRebasing(false);
    }
  }, []);

  /** Diff MVP: compares the workbook in this tab, with its edits, with another file. Nothing in this tab changes. */
  const compareWith = useCallback(async (file: File) => {
    const client = clientRef.current;
    if (client === null) return;
    setComparing({ fileName: file.name });
    try {
      await editQueue.current;
      const bytes = await file.arrayBuffer();
      const { promise } = client.compare(file.name, bytes, (progress) => setComparing({ fileName: file.name, stage: stageOf(progress) }));
      const compared = await promise;
      setComparison((prev) => ({ diff: compared.diff, file, editCount: compared.editCount, swapped: prev?.file === file ? prev.swapped : false }));
    } catch (error) {
      setNotice({ tone: "error", text: `${file.name} could not be compared: ${describeError(error).message}` });
    } finally {
      setComparing(undefined);
    }
  }, []);

  const saveEdits = useCallback(async () => {
    const client = clientRef.current;
    if (client === null) return;
    setSavingEdits(true);
    try {
      await editQueue.current;
      const serial = editSerial.current;
      const exported = await client.exportEdited();
      downloadBytes(exported.bytes, exported.fileName, XLSX_MIME);
      if (editSerial.current === serial) setEditsSaved(true);
      // The badges, scan, and rules on screen still describe the workbook before the edits: the re-check stays due.
      const omitted = omittedSentence(exported.omittedParts, "after");
      setNotice({
        tone: "info",
        text: `Downloaded ${exported.fileName} with your ${formatCount(exported.editCount)} edited ${exported.editCount === 1 ? "cell" : "cells"}. It is not a verified file.${omitted === undefined ? "" : ` ${omitted}`}`,
      });
    } catch (error) {
      setNotice({ tone: "error", text: `The edited copy was not written: ${describeError(error).message}` });
    } finally {
      setSavingEdits(false);
    }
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
    /**
     * Shows a failure. Only a click asks for a tab (`tab`) or a jump to the cell (`jump`); an audit
     * finishing never switches the tab, the sheet, or the scroll position by itself.
     */
    (ruleId: string, options: { readonly done?: FuzzResult; readonly tab?: InspectorTab; readonly jump?: boolean } = {}) => {
      const done = options.done ?? result;
      const outcome = done?.outcomes.find((candidate) => candidate.ruleId === ruleId);
      if (outcome?.kind !== "failed") return;
      const row = rules.find((candidate) => candidate.spec.id === ruleId);
      const subject = row?.compiled.ok === true ? row.compiled.subjectKey : undefined;
      setFocus({ kind: "failure", ruleId });
      setShowOriginal(false);
      if (options.tab !== undefined) setTab(options.tab);
      if (options.jump === true && subject !== undefined) jumpTo(subject);
      const reduce = prefersReducedMotion();
      setStep(reduce ? outcome.failure.shrinkTrace.length - 1 : 0);
      setPlaying(!reduce && outcome.failure.shrinkTrace.length > 1);
    },
    [jumpTo, result, rules],
  );

  const startAudit = useCallback(async (options: { readonly patient?: boolean } = {}) => {
    const client = clientRef.current;
    if (client === null || seed === undefined) return;
    const current = needsRebase ? await rebase(rules) : rules;
    if (current === undefined) return;
    const specs = current.filter((row) => row.enabled && row.compiled.ok).map((row) => row.spec);
    if (specs.length === 0) return;
    const { requestId, promise } = client.fuzz(seed, NUM_RUNS, specs, (progress) => {
      setRun((prev) => (prev?.requestId === progress.requestId ? { ...prev, progress } : prev));
    }, options);
    // Stay where the user is: no tab, sheet, or scroll change on start or on completion. A comparison covers the
    // whole workbook area, so it closes.
    setComparison(undefined);
    setRun({ requestId, startedAt: performance.now(), elapsedMs: 0, cancelling: false });
    setResult(undefined);
    setFocus((prev) => (prev?.kind === "failure" ? undefined : prev));
    setPlaying(false);
    setVerifications(new Map());
    noteCutShort([]);
    setExportState(undefined);
    setNotice(undefined);
    setDownloaded(false);
    try {
      const done = await promise;
      setResult(done);
      const failed = done.outcomes.filter((outcome) => outcome.kind === "failed");
      // Already looking at "What breaks it": show the first failure there, without moving the grid.
      if (failed[0] !== undefined && tabRef.current === "trigger") focusFailure(failed[0].ruleId, { done });
    } catch (error) {
      const { code, message } = describeError(error);
      setAudited(undefined);
      setNotice(code === "CANCELLED" ? { tone: "info", text: "Audit stopped. Nothing was changed." } : { tone: "error", text: `Audit failed: ${message}` });
    } finally {
      setRun(undefined);
    }
  }, [focusFailure, rules, seed, needsRebase, rebase, noteCutShort]);

  // After a rebase the view object changes; the audit snapshot must use the version the audit ran on.
  useEffect(() => {
    if (run === undefined) return;
    setAudited(auditSnapshot(rules, seed, workbook?.view.version ?? 0));
    // Only when an audit starts.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [run?.requestId]);

  const cancelAudit = useCallback(() => {
    if (run === undefined) return;
    clientRef.current?.cancel(run.requestId);
    setRun((prev) => (prev === undefined ? prev : { ...prev, cancelling: true }));
  }, [run]);

  // ---------------------------------------------------------------------------
  // Patch verification and export
  // ---------------------------------------------------------------------------

  /** Resolves to whether the verification finished (with any result), not whether the fix holds. */
  const verifyPatch = useCallback(async (patchId: string, options: { readonly patient?: boolean } = {}): Promise<boolean> => {
    const client = clientRef.current;
    if (client === null) return false;
    const onStage = (progress: StageProgress): void => {
      setVerifications((prev) => {
        const state = prev.get(patchId);
        return state?.status === "running" ? new Map(prev).set(patchId, { ...state, stage: stageOf(progress) }) : prev;
      });
    };
    const { requestId, promise } = client.verify(patchId, onStage, options);
    setVerifications((prev) => new Map(prev).set(patchId, { status: "running", requestId }));
    // A new receipt changes what an export would hold, so an earlier export result no longer applies.
    setExportState(undefined);
    setDownloaded(false);
    try {
      const verified = await promise;
      // A refined fix (a guard for a second cause too) replaces the proposal it was verified for; guards verified
      // first go before it; follow-up fixes for cells this fix left broken join the list after the fixes they need.
      if (verified.refined !== undefined || (verified.followUps ?? []).length > 0 || (verified.prerequisites ?? []).length > 0) {
        const update = (prev: FuzzResult | undefined): FuzzResult | undefined =>
          prev === undefined ? prev : { ...prev, candidates: candidatesAfterVerify(prev.candidates, patchId, verified) };
        resultRef.current = update(resultRef.current);
        setResult(update);
      }
      // Fixes verified earlier whose waiting cells this verification tested take their new receipts and lists.
      setVerifications((prev) => verificationsAfterVerify(prev, patchId, verified));
      noteCutShort(verified.cutShort ?? []);
      return true;
    } catch (error) {
      setVerifications((prev) => new Map(prev).set(patchId, { status: "error", ...describeError(error) }));
      return false;
    }
  }, [noteCutShort]);

  /**
   * Verifies every proposal not verified yet, upstream first (the worker orders candidates so), then every
   * follow-up fix a verification adds, each once, until none is left to try.
   */
  const verifyAll = useCallback(async () => {
    const attempted = new Set<string>();
    for (;;) {
      const states = verificationsRef.current;
      const next = (resultRef.current?.candidates ?? []).find((candidate) => {
        const patch = candidate.patch;
        if (patch === undefined || attempted.has(patch.patchId)) return false;
        const done = [patch, candidate.singlePatch].some((option) => option !== undefined && isVerified(states.get(option.patchId)));
        return !done && states.get(patch.patchId)?.status !== "running";
      });
      if (next?.patch === undefined) return;
      attempted.add(next.patch.patchId);
      await verifyPatch(next.patch.patchId);
    }
  }, [verifyPatch]);

  const cancelVerify = useCallback(
    (patchId: string) => {
      const state = verifications.get(patchId);
      if (state?.status !== "running" || state.requestId === undefined) return;
      clientRef.current?.cancel(state.requestId);
      setVerifications((prev) => new Map(prev).set(patchId, { ...state, cancelling: true }));
    },
    [verifications],
  );

  /**
   * "Keep checking": fixes whose own verification the time limit stopped get the time to finish, then the re-tests
   * it cut off go on where they stopped.
   */
  const keepChecking = useCallback(async () => {
    const client = clientRef.current;
    if (client === null) return;
    const stopped = [...verificationsRef.current].flatMap(([patchId, state]) => (state.status === "error" && state.code === "INTERRUPTED" ? [patchId] : []));
    for (const patchId of stopped) if (!(await verifyPatch(patchId, { patient: true }))) return;
    if (cutShortRef.current.length === 0) return;
    const { requestId, promise } = client.keepChecking((progress) => {
      setChecking((prev) => (prev === undefined ? prev : { ...prev, stage: stageOf(progress) }));
    });
    setChecking({ requestId });
    setExportState(undefined);
    setDownloaded(false);
    try {
      const more = await promise;
      if (more.followUps.length > 0) {
        const update = (prev: FuzzResult | undefined): FuzzResult | undefined =>
          prev === undefined ? prev : { ...prev, candidates: candidatesAfterRecheck(prev.candidates, more.followUps) };
        resultRef.current = update(resultRef.current);
        setResult(update);
      }
      setVerifications((prev) => verificationsAfterRecheck(prev, more.rechecked));
      noteCutShort(more.cutShort);
    } catch (error) {
      setNotice({ tone: "error", text: `Keep checking did not finish: ${describeError(error).message}` });
    } finally {
      setChecking(undefined);
    }
  }, [noteCutShort, verifyPatch]);

  const stopChecking = useCallback(() => {
    if (checking === undefined) return;
    clientRef.current?.cancel(checking.requestId);
    setChecking({ ...checking, cancelling: true });
  }, [checking]);

  const readiness = exportReadiness(coverage, stale);

  /** One file with every verified patch; the worker names it after re-auditing the bytes. */
  const exportVerified = useCallback(async () => {
    const client = clientRef.current;
    const patchIds = coverage?.verifiedPatchIds ?? [];
    if (client === null || patchIds.length === 0 || !readiness.ready) return;
    const { requestId, promise } = client.exportXlsx(patchIds, (progress) => {
      setExportState((prev) => (prev?.status === "running" ? { ...prev, stage: stageOf(progress) } : prev));
    });
    setExportState({ status: "running", requestId });
    const serial = editSerial.current;
    try {
      const exported = await promise;
      downloadBytes(exported.bytes, exported.fileName, XLSX_MIME);
      setDownloaded(true);
      // A fixed copy is written from the edited workbook, so it holds the edits too.
      if (editSerial.current === serial) setEditsSaved(true);
      setExportState({
        status: "done",
        fileName: exported.fileName,
        fullyPatched: exported.fullyPatched,
        byteLength: exported.bytes.byteLength,
        coverage: exported.coverage,
        receipts: exported.receipts,
        omittedParts: exported.omittedParts,
        elapsedMs: exported.elapsedMs,
      });
    } catch (error) {
      setExportState({ status: "error", ...describeError(error) });
    }
  }, [coverage, readiness.ready]);

  const cancelExport = useCallback(() => {
    if (exportState?.status !== "running" || exportState.requestId === undefined) return;
    clientRef.current?.cancel(exportState.requestId);
    setExportState({ ...exportState, cancelling: true });
  }, [exportState]);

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
  // Summary for the tab bar
  // ---------------------------------------------------------------------------

  const open = coverage === undefined ? undefined : coverage.failures - coverage.patched;
  const unsaved = hasUnsavedWork({ editCount: view?.editCount ?? 0, editsSaved, verifiedFixes: coverage?.verifiedPatchIds.length ?? 0, fixesSaved: downloaded });
  const summary: TabSummary = useMemo(() => {
    const phase: TabSummary["phase"] = workerDown !== undefined ? "error" : isLoading ? "loading" : busy ? "busy" : "ready";
    const detail = isLoading
      ? `Opening${loading.stage === undefined ? "" : `: ${loading.stage.stage}`}`
      : view === undefined
        ? entry.fileName
        : `${formatCount(view.nonEmptyCellCount)} cells · ${view.sheets.length} ${view.sheets.length === 1 ? "sheet" : "sheets"}${
            open !== undefined && open > 0 ? ` · ${open} to fix` : ""
          }${(view.editCount ?? 0) > 0 ? ` · ${formatCount(view.editCount)} edited` : ""}`;
    return {
      phase,
      ...(view === undefined ? {} : { cells: view.nonEmptyCellCount }),
      ...(open === undefined || stale !== undefined ? {} : { open }),
      fixed: coverage !== undefined && coverage.failures > 0 && open === 0,
      unsaved,
      detail,
    };
  }, [workerDown, isLoading, busy, loading.stage, view, entry.fileName, open, stale, coverage, unsaved]);
  const summaryRef = useRef(onSummary);
  useEffect(() => {
    summaryRef.current = onSummary;
  });
  useEffect(() => {
    summaryRef.current(entry.id, summary);
  }, [entry.id, summary]);

  // ---------------------------------------------------------------------------
  // Render
  // ---------------------------------------------------------------------------

  if (!active) return null;

  if (view === undefined || workbook === undefined) {
    const stage = loading.stage;
    const percent = stage === undefined || stage.total === 0 ? 4 : Math.round(((stage.done + 0.5) / stage.total) * 100);
    return (
      <div className="flex min-h-0 flex-1 items-center justify-center p-8">
        <div className="nb w-full max-w-md space-y-4 bg-paper p-6" role="status" aria-live="polite">
          <p className="ds-display text-2xl">Opening {entry.fileName}</p>
          <div className="h-4 border-2 border-ink" aria-hidden>
            <div className="h-full bg-lime transition-[width]" style={{ width: `${percent}%` }} />
          </div>
          <p className="text-sm font-semibold">{stage === undefined ? "Reading the file…" : `${stage.stage}…`}</p>
          <p className="text-xs text-pencil">Everything runs in this tab&apos;s own background worker. The file never leaves your computer.</p>
          <button type="button" onClick={() => onClose(entry.id)} className="nb-btn inline-flex h-10 items-center gap-1.5 bg-paper px-4 text-xs hover:bg-lime/40">
            <X size={14} aria-hidden />
            Cancel
          </button>
        </div>
      </div>
    );
  }

  const sheetIndex = Math.max(0, view.sheets.findIndex((candidate) => candidate.name === activeSheet));
  const sheet = view.sheets[sheetIndex];
  const markedSheets = new Set([...highlight.chain.keys()].map((key) => splitKey(key).sheet));
  const selected = selection?.active;

  // Only for an audit that still describes this workbook: a report never mixes two states of it.
  const reportSection =
    result === undefined || stale !== undefined ? null : (
      <ReportSection
        input={{
          view,
          scan: workbook.scan,
          ...(workbook.links === undefined ? {} : { links: workbook.links }),
          intentional,
          rules,
          result,
          verifications,
          cutShort,
          ...(exportState?.status === "done" ? { download: exportState } : {}),
        }}
        unverified={result.candidates.filter((candidate) => candidate.patch !== undefined && verifications.get(candidate.patch.patchId)?.status !== "done").length}
        undownloaded={(coverage?.verifiedPatchIds.length ?? 0) > 0 && exportState?.status !== "done"}
        busyReason={busy ? (busyText ?? "Wait for the current job to finish.") : undefined}
      />
    );

  // The one status line: what is happening, and at most one action. It never switches anything itself.
  const narratorState: NarratorState =
    workerDown !== undefined
      ? { phase: "error", message: `The worker stopped: ${workerDown}. Close this tab and open the file again.` }
      : run !== undefined
        ? { phase: "running", rulesDone: run.progress?.rulesDone ?? 0, ruleCount: run.progress?.ruleCount ?? enabledRules.length, cancelling: run.cancelling }
        : rebasing
          ? { phase: "busy", text: "Re-checking your edited workbook…" }
          : comparing !== undefined
            ? { phase: "busy", text: comparing.stage === undefined ? `Comparing with ${comparing.fileName}…` : `${comparing.stage.stage}…` }
          : checking !== undefined
            ? { phase: "busy", text: "Checking more inputs…" }
            : verifying
              ? { phase: "busy", text: "Verifying the fix…" }
            : exporting
              ? { phase: "busy", text: exportState?.status === "running" && exportState.stage !== undefined ? `${exportState.stage.stage}…` : "Writing the patched workbook and re-checking it…" }
              : notice?.tone === "info"
                ? { phase: "busy", text: notice.text }
                : result !== undefined && verdict !== undefined
                  ? { phase: "audited", verdict, ...(coverage === undefined ? {} : { coverage }), stale: stale ?? false }
                  : {
                      phase: "ready",
                      fileName: view.fileName,
                      formulaCount: view.formulaCount,
                      inputCount: view.inputCount,
                      ruleCount: rules.filter((row) => row.spec.origin === "inferred").length,
                      edits: view.editCount,
                    };
  const narration = narrateState(narratorState);
  const onNarratorAction = (next: InspectorTab) => {
    // "View" opens the first broken rule, the only time a jump happens: the user asked for it.
    const first = result?.outcomes.find((outcome) => outcome.kind === "failed");
    if (next === "trigger" && first !== undefined) focusFailure(first.ruleId, { tab: "trigger", jump: true });
    else setTab(next);
  };

  const scanTotal = workbook.scan.counts.loops + workbook.scan.counts.mergedTraps + workbook.scan.counts.lostLeadingZeros;
  const badges: Partial<Record<InspectorTab, TabBadge>> = {
    scan: { text: formatCount(scanTotal), tone: scanTotal > 0 ? "red" : "plain" },
    rules: { text: formatCount(enabledRules.length), tone: "plain" },
    ...(run !== undefined
      ? { trigger: { text: "…", tone: "lime" } }
      : coverage !== undefined && open !== undefined
        ? {
            trigger:
              coverage.failures > 0 && open === 0
                ? { text: "✓", tone: "lime" }
                : { text: formatCount(open), tone: stale !== undefined ? "plain" : open > 0 ? "red" : "lime" },
          }
        : {}),
    ...(coverage !== undefined && coverage.failures > 0
      ? { patch: { text: `${coverage.patched}/${coverage.failures}`, tone: coverage.verdict === "verified" ? "lime" : "plain" } }
      : {}),
  };
  const notices = prominentNotices(view.warnings);
  const scenario: ScenarioValue | undefined = (() => {
    if (selected === undefined) return undefined;
    const state = highlight.states.get(selected);
    const shown = highlight.overlay.get(selected);
    if (state === undefined || state === "real") return undefined;
    return { state, shown: shown ?? formatScalar(view.cell(selected)?.value, view.cell(selected)?.numFmt) };
  })();

  return (
    <div className="relative flex min-h-0 flex-1 flex-col">
      <Toolbar
        view={view}
        busy={busy}
        busyReason={busyText}
        canAudit={canAudit}
        auditBlocked={auditBlocked}
        running={run !== undefined}
        cancelling={run?.cancelling === true}
        progress={run?.progress}
        needsRecheck={needsRebase}
        savingEdits={savingEdits}
        onOpenAnother={onOpenAnother}
        onCompare={() => compareInputRef.current?.click()}
        comparing={comparing !== undefined}
        onAudit={() => void startAudit()}
        onCancel={cancelAudit}
        onSaveEdits={() => (downloadStep(view.omittedParts) === "confirm" ? setConfirming("edits") : void saveEdits())}
        onUndo={onUndo}
        onRedo={onRedo}
        canUndo={canUndoRedo.undo}
        canRedo={canUndoRedo.redo}
      />
      {notice?.tone === "error" || notice?.tone === "warning" ? (
        <div role="alert" className={`flex items-center gap-2 border-b-2 border-ink px-4 py-1.5 text-sm font-semibold ${notice.tone === "error" ? "bg-red-wash" : "ds-warning border-x-0 border-t-0"}`}>
          <TriangleAlert size={16} aria-hidden />
          <span className="min-w-0 flex-1">{notice.text}</span>
          <button type="button" onClick={() => setNotice(undefined)} aria-label="Dismiss" className="nb-focus p-0.5 hover:bg-lime">
            <X size={14} aria-hidden />
          </button>
        </div>
      ) : null}
      {confirming === "edits" ? (
        <div className="border-b-2 border-ink px-4 py-2">
          <DownloadAnyway
            parts={view.omittedParts}
            what="your edited copy"
            onConfirm={() => {
              setConfirming(undefined);
              void saveEdits();
            }}
            onCancel={() => setConfirming(undefined)}
            busyReason={busy ? (busyText ?? "Wait for the current job to finish.") : undefined}
          />
        </div>
      ) : null}
      {notices.map((text) => (
        // Macros, 1904 dates, pivot tables: shown here, not only inside the collapsed load-warnings list.
        <div key={text} className="ds-warning flex items-center gap-2 border-x-0 border-t-0 px-4 py-1 text-xs font-semibold">
          <TriangleAlert size={14} aria-hidden />
          {text}
        </div>
      ))}
      <input
        ref={compareInputRef}
        type="file"
        accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        className="hidden"
        data-testid="compare-input"
        onChange={(event) => {
          const file = event.target.files?.[0];
          event.target.value = "";
          if (file !== undefined) void compareWith(file);
        }}
      />
      {comparison !== undefined ? (
        <DiffView
          diff={comparison.swapped ? reversedDiff(comparison.diff) : comparison.diff}
          openSide={comparison.swapped ? "after" : "before"}
          editCount={comparison.editCount}
          busy={busy}
          onSwap={() => setComparison((prev) => (prev === undefined ? prev : { ...prev, swapped: !prev.swapped }))}
          onCompareAgain={() => void compareWith(comparison.file)}
          onClose={() => setComparison(undefined)}
          onShowCell={(key) => {
            setComparison(undefined);
            jumpTo(key);
          }}
        />
      ) : (
      <div className="flex min-h-0 flex-1">
        <main className="relative flex min-w-0 flex-[65_1_0%] flex-col">
          <FormulaBar
            view={view}
            selected={selected}
            {...(scenario === undefined ? {} : { scenario })}
            editBlocked={editBlocked}
            onCommit={(key, text) => onEdit([{ key, text }])}
            onNavigate={navigate}
            onDone={() => gridFocusRef.current?.querySelector<HTMLDivElement>("[aria-label^='Sheet ']")?.focus({ preventScroll: true })}
          />
          {scenarioActive || (activeFailure !== undefined && showOriginal) ? (
            <GridLegend showOriginal={showOriginal} fixed={activeFixed !== undefined} onToggle={() => setShowOriginal((prev) => !prev)} />
          ) : null}
          <div ref={gridFocusRef} className="relative min-h-0 flex-1">
            {sheet !== undefined ? (
              <LedgerGrid
                view={view}
                sheetIndex={sheetIndex}
                selection={selection}
                onSelect={selectInGrid}
                highlight={highlight}
                fuzzing={run !== undefined}
                target={target}
                scrollRequest={scrollRequest}
                onScrollHandled={onScrollHandled}
                scrollMemory={scrollMemory}
                widths={widths}
                onResize={(name, col, width) =>
                  setWidths((prev) => {
                    const next = new Map(prev);
                    next.set(name, new Map(prev.get(name) ?? []).set(col, width));
                    return next;
                  })
                }
                editBlocked={editBlocked}
                onEdit={onEdit}
                onUndo={onUndo}
                onRedo={onRedo}
                onNotice={(text) => setNotice({ tone: "warning", text })}
              />
            ) : null}
          </div>
          <SheetTabs sheets={view.sheets.map((s) => s.name)} active={sheet?.name ?? ""} marked={markedSheets} onSelect={setActiveSheet} />
        </main>

        <Inspector active={tab} badges={badges} onSelect={setTab}>
          {tab === "scan" ? (
            <ScanPanel
              view={view}
              scan={workbook.scan}
              links={workbook.links}
              focus={focus}
              intentional={intentional}
              needsRecheck={needsRebase}
              busy={busy}
              busyReason={busyText}
              onRecheck={() => void rebase(rules)}
              onFocus={focusScan}
              onToggleIntentional={toggleIntentional}
              onSelectCell={jumpTo}
            />
          ) : tab === "rules" ? (
            <RulesPanel
              view={view}
              rules={rules}
              result={stale === undefined ? result : undefined}
              coverage={workbook.coverage}
              selected={selected}
              busy={busy}
              busyReason={busyText}
              sentenceOf={ruleSentence}
              focusedRuleId={focus?.kind === "failure" ? focus.ruleId : undefined}
              onAdd={addRule}
              onToggle={toggleRule}
              onRemove={removeRule}
              onFocusFailure={(ruleId) => focusFailure(ruleId, { tab: "trigger", jump: true })}
              onJump={jumpTo}
            />
          ) : tab === "trigger" ? (
            <TriggerPanel
              view={view}
              run={run}
              result={result}
              verdict={verdict}
              stale={stale}
              rules={rules}
              focusedRuleId={focus?.kind === "failure" ? focus.ruleId : undefined}
              failure={activeFailure}
              example={activeExample}
              subjectKey={activeSubject}
              fixed={activeFixed}
              fixedSubjects={fixedSubjects}
              step={stepIndex}
              playing={playing}
              canAudit={canAudit}
              auditBlocked={auditBlocked}
              sentenceOf={ruleSentence}
              onAudit={() => void startAudit()}
              onCancel={cancelAudit}
              onFocusFailure={(ruleId) => focusFailure(ruleId, { jump: true })}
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
              result={stale === undefined ? result : undefined}
              staleText={stale === undefined ? undefined : readiness.ready ? undefined : readiness.reason}
              candidate={activeCandidate}
              verifications={verifications}
              fixedSubjects={fixedSubjects}
              coverage={stale === undefined ? coverage : undefined}
              exportState={exportState}
              readiness={readiness}
              busy={busy}
              busyReason={busyText}
              sentenceOf={ruleSentence}
              onPickSubject={(subjectKey) => {
                const ruleId = result?.outcomes.find((outcome) => {
                  if (outcome.kind !== "failed") return false;
                  const row = rules.find((candidate) => candidate.spec.id === outcome.ruleId);
                  return row?.compiled.ok === true && row.compiled.subjectKey === subjectKey;
                })?.ruleId;
                if (ruleId !== undefined) focusFailure(ruleId, { jump: true });
                else jumpTo(subjectKey);
              }}
              onJump={jumpTo}
              onVerify={(patchId) => void verifyPatch(patchId)}
              onCancelVerify={cancelVerify}
              onVerifyAll={() => void verifyAll()}
              cutShort={cutShort}
              checking={checking}
              onKeepChecking={() => void keepChecking()}
              onStopChecking={stopChecking}
              onKeepAuditing={() => void startAudit({ patient: true })}
              onExport={() => (downloadStep(view.omittedParts) === "confirm" ? setConfirming("export") : void exportVerified())}
              onCancelExport={cancelExport}
              confirmingExport={confirming === "export"}
              onConfirmExport={() => {
                setConfirming(undefined);
                void exportVerified();
              }}
              onDismissConfirm={() => setConfirming(undefined)}
              report={reportSection}
            />
          )}
        </Inspector>
      </div>
      )}
      <StatusBar
        seedText={seedText}
        seedValid={seed !== undefined}
        onSeedText={setSeedText}
        seedLocked={busy}
        lockedReason={busyText}
        sha256={view.sha256}
        narration={narration}
        onAction={onNarratorAction}
      />
      {cascade !== undefined ? <CellCascade key={cascade} /> : null}
    </div>
  );
}
