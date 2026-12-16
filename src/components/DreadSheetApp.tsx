"use client";

/**
 * DreadSheet shell: the start page, and the tab bar of open workbooks. Each
 * workbook tab is a `WorkbookWorkspace` with its own worker (see
 * docs/ARCHITECTURE.md): tabs stay mounted so switching is instant and keeps
 * every tab's state, an inactive tab renders nothing, and closing a tab
 * terminates its worker, which frees that workbook's memory.
 *
 * Files open from Browse files, from Try Demo, or from a drop anywhere in the
 * window; several dropped files open in several tabs.
 */
import { TriangleAlert, X } from "lucide-react";
import { useCallback, useEffect, useRef, useState } from "react";
import { type BatchView, loadBatch } from "./batch/batch-chunk";
import { DEMO_FILE_NAME } from "./demo-workbook";
import Landing from "./landing/Landing";
import { closeTab as closeTabIn, newBlankTab, NO_TABS, openBatchTab, type OpenItem, openTabs, screenFiles, selectTab, type TabsState } from "./tab-state";
import type { InspectorTab, Notice, TabSummary } from "./types";
import WorkbookTabs from "./WorkbookTabs";
import { loadWorkspace, preloadWorkspace, type WorkspaceView } from "./workspace-chunk";

function carriesFiles(event: DragEvent): boolean {
  return event.dataTransfer?.types.includes("Files") === true;
}

export default function DreadSheetApp() {
  const [tabState, setTabState] = useState<TabsState>(NO_TABS);
  const { tabs, activeId } = tabState;
  const [summaries, setSummaries] = useState<Readonly<Record<string, TabSummary>>>({});
  const [notice, setNotice] = useState<Notice>();
  const [dragging, setDragging] = useState(false);
  /** The workbook editor, once its script chunk has loaded (workspace-chunk.ts). In an object, as React calls a bare function passed to a state setter. */
  const [editor, setEditor] = useState<{ readonly View: WorkspaceView }>();
  /** The batch screen, once its script chunk has loaded (batch-chunk.ts). */
  const [batch, setBatch] = useState<{ readonly View: BatchView }>();
  const fileInputRef = useRef<HTMLInputElement>(null);
  /** Where the picked files go: a blank tab to fill, and the inspector tab to open. */
  const pendingRef = useRef<{ into?: string; openTab?: InspectorTab }>({});

  /** Opens workbooks in new tabs; the first one replaces the blank tab `into`, when given. */
  const open = useCallback((items: readonly OpenItem[], into?: string, openTab?: InspectorTab) => {
    const { accepted, refused } = screenFiles(items);
    setNotice(refused.length === 0 ? undefined : { tone: "error", text: refused.join(" ") });
    if (accepted.length === 0) return;
    setTabState((prev) => openTabs(prev, accepted, into, openTab));
  }, []);

  const setActiveId = useCallback((id: string) => setTabState((prev) => selectTab(prev, id)), []);

  const activeTab = tabs.find((tab) => tab.id === activeId);
  const blankTarget = activeTab?.kind === "blank" ? activeTab.id : undefined;

  const openFiles = useCallback(
    (files: readonly File[], into?: string, openTab?: InspectorTab) => {
      const busyTab = activeTab?.kind === "workbook" && summaries[activeTab.id]?.phase === "busy" ? activeTab : undefined;
      open(
        files.map((file) => ({ fileName: file.name, source: { kind: "file", file } })),
        into,
        openTab,
      );
      if (busyTab !== undefined && files.length > 0) {
        setNotice({ tone: "info", text: `Opened ${files.map((file) => file.name).join(", ")} in a new tab. ${busyTab.fileName} keeps working in its own tab.` });
      }
    },
    [open, activeTab, summaries],
  );

  // The demo opens on Logic Rules: its suggested rules are ticked, one press of Start audit away.
  const openDemo = useCallback(() => open([{ fileName: DEMO_FILE_NAME, source: { kind: "demo" } }], blankTarget, "rules"), [open, blankTarget]);

  const pickFiles = useCallback(() => {
    pendingRef.current = blankTarget === undefined ? {} : { into: blankTarget };
    fileInputRef.current?.click();
  }, [blankTarget]);

  const newTab = useCallback(() => setTabState((prev) => newBlankTab(prev)), []);
  const openBatch = useCallback(() => setTabState((prev) => openBatchTab(prev, blankTarget)), [blankTarget]);

  const closeTab = useCallback((id: string) => {
    // The neighbor to the right takes over, as in a browser; the last tab closing shows the start page.
    // Unmounting the tab's WorkbookWorkspace terminates its worker, which frees that workbook's memory.
    setTabState((prev) => closeTabIn(prev, id));
    setSummaries((prev) => {
      if (!(id in prev)) return prev;
      const rest = { ...prev };
      delete rest[id];
      return rest;
    });
  }, []);

  const onFailed = useCallback(
    (id: string, message: string) => {
      closeTab(id);
      setNotice({ tone: "error", text: message });
    },
    [closeTab],
  );

  // The first workbook tab waits for the editor's script chunk, unless a hover or a drag loaded it already.
  const needsEditor = editor === undefined && tabs.some((tab) => tab.kind === "workbook");
  useEffect(() => {
    if (!needsEditor) return;
    let cancelled = false;
    loadWorkspace().then(
      (View) => {
        if (!cancelled) setEditor({ View });
      },
      () => {
        if (cancelled) return;
        // No workbook is open yet, so nothing is lost by going back to the start page.
        setTabState(NO_TABS);
        setNotice({ tone: "error", text: "The workbook editor did not load. Check your connection, then open the file again." });
      },
    );
    return () => {
      cancelled = true;
    };
  }, [needsEditor]);

  // The batch tab waits for its own chunk.
  const needsBatch = batch === undefined && tabs.some((tab) => tab.kind === "batch");
  useEffect(() => {
    if (!needsBatch) return;
    let cancelled = false;
    loadBatch().then(
      (View) => {
        if (!cancelled) setBatch({ View });
      },
      () => {
        if (cancelled) return;
        setTabState((prev) => prev.tabs.filter((tab) => tab.kind === "batch").reduce((state, tab) => closeTabIn(state, tab.id), prev));
        setNotice({ tone: "error", text: "Batch mode did not load. Check your connection, then open it again." });
      },
    );
    return () => {
      cancelled = true;
    };
  }, [needsBatch]);

  const onSummary = useCallback((id: string, summary: TabSummary) => {
    setSummaries((prev) => (prev[id] === summary ? prev : { ...prev, [id]: summary }));
  }, []);

  // Leaving the page with unsaved edits or undownloaded fixes asks first.
  const unsaved = Object.values(summaries).some((summary) => summary.unsaved);
  useEffect(() => {
    if (!unsaved) return;
    const warn = (event: BeforeUnloadEvent) => {
      event.preventDefault();
    };
    window.addEventListener("beforeunload", warn);
    return () => window.removeEventListener("beforeunload", warn);
  }, [unsaved]);

  // Window-level drop guard (P1-5). Listening on the window in the capture phase catches a file
  // dropped anywhere (the grid, a dialog, the page margin) before any element sees it, so the
  // browser never navigates away to the file; the overlay shows while files are over the window.
  const dropRef = useRef<(files: readonly File[]) => void>(() => undefined);
  /** Set while the batch tab is in front: a drop then adds to the batch. */
  const batchDropRef = useRef<((files: readonly File[]) => void) | undefined>(undefined);
  const onBatchDropTarget = useCallback((take: ((files: readonly File[]) => void) | undefined) => {
    batchDropRef.current = take;
  }, []);
  useEffect(() => {
    dropRef.current = (files) => (batchDropRef.current ?? ((dropped: readonly File[]) => openFiles(dropped, blankTarget)))(files);
  }, [openFiles, blankTarget]);
  useEffect(() => {
    // dragenter and dragleave fire for every element crossed; the window is left when they balance.
    let depth = 0;
    const onEnter = (event: DragEvent) => {
      if (!carriesFiles(event)) return;
      depth += 1;
      setDragging(true);
      preloadWorkspace();
    };
    const onOver = (event: DragEvent) => {
      if (!carriesFiles(event)) return;
      event.preventDefault();
      if (event.dataTransfer !== null) event.dataTransfer.dropEffect = "copy";
    };
    const onLeave = (event: DragEvent) => {
      if (!carriesFiles(event)) return;
      depth = Math.max(0, depth - 1);
      if (depth === 0) setDragging(false);
    };
    const onDrop = (event: DragEvent) => {
      if (!carriesFiles(event)) return;
      event.preventDefault();
      depth = 0;
      setDragging(false);
      const files = [...(event.dataTransfer?.files ?? [])];
      if (files.length > 0) dropRef.current(files);
    };
    window.addEventListener("dragenter", onEnter, true);
    window.addEventListener("dragover", onOver, true);
    window.addEventListener("dragleave", onLeave, true);
    window.addEventListener("drop", onDrop, true);
    return () => {
      window.removeEventListener("dragenter", onEnter, true);
      window.removeEventListener("dragover", onOver, true);
      window.removeEventListener("dragleave", onLeave, true);
      window.removeEventListener("drop", onDrop, true);
    };
  }, []);

  const input = (
    <input
      ref={fileInputRef}
      type="file"
      multiple
      accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      className="hidden"
      data-testid="file-input"
      onChange={(event) => {
        const files = [...(event.target.files ?? [])];
        event.target.value = "";
        const { into, openTab } = pendingRef.current;
        pendingRef.current = {};
        if (files.length > 0) openFiles(files, into, openTab);
      }}
    />
  );

  const overlay = dragging ? (
    <div data-testid="drop-overlay" className="pointer-events-none fixed inset-3 z-[60] flex items-center justify-center border-4 border-dashed border-ink bg-lime/60">
      <span className="nb ds-display bg-paper px-6 py-3 text-2xl">{tabs.length === 0 ? "Drop .xlsx to open" : activeTab?.kind === "batch" ? "Drop .xlsx to add to the batch" : "Drop .xlsx to open in a new tab"}</span>
    </div>
  ) : null;

  const banner =
    notice === undefined ? null : (
      <div
        role={notice.tone === "error" ? "alert" : "status"}
        className={`flex items-center gap-2 border-b-2 border-ink px-4 py-1.5 text-sm font-semibold ${notice.tone === "error" ? "bg-red-wash text-red-ink" : "bg-lime/40"}`}
      >
        <TriangleAlert size={16} aria-hidden />
        <span className="min-w-0 flex-1">{notice.text}</span>
        <button type="button" onClick={() => setNotice(undefined)} aria-label="Dismiss" className="nb-focus p-0.5 hover:bg-lime">
          <X size={14} aria-hidden />
        </button>
      </div>
    );

  if (tabs.length === 0) {
    return (
      <div>
        {input}
        <Landing error={notice?.tone === "error" ? notice.text : undefined} embedded={false} onUpload={pickFiles} onDemo={openDemo} onBatch={openBatch} />
        {overlay}
      </div>
    );
  }

  return (
    <div className="flex h-screen min-h-0 flex-col bg-paper text-ink">
      {input}
      <WorkbookTabs tabs={tabs} activeId={activeId} summaries={summaries} onSelect={setActiveId} onClose={closeTab} onNew={newTab} />
      {banner}
      <div className="relative flex min-h-0 flex-1 flex-col">
        {tabs.map((tab) =>
          tab.kind === "workbook" ? (
            editor !== undefined ? (
              <editor.View
                key={tab.id}
                entry={tab}
                active={tab.id === activeId}
                onSummary={onSummary}
                onFailed={onFailed}
                onClose={closeTab}
                onOpenAnother={() => pickFiles()}
              />
            ) : tab.id === activeId ? (
              <p key={tab.id} role="status" className="p-6 text-sm font-semibold">
                Opening {tab.fileName}
              </p>
            ) : null
          ) : tab.kind === "batch" ? (
            batch !== undefined ? (
              <batch.View key={tab.id} id={tab.id} active={tab.id === activeId} onSummary={onSummary} onOpen={openFiles} onDropTarget={onBatchDropTarget} />
            ) : tab.id === activeId ? (
              <p key={tab.id} role="status" className="p-6 text-sm font-semibold">
                Opening Batch mode
              </p>
            ) : null
          ) : tab.id === activeId ? (
            <div key={tab.id} className="min-h-0 flex-1 overflow-y-auto">
              <Landing error={undefined} embedded onUpload={pickFiles} onDemo={openDemo} onBatch={openBatch} />
            </div>
          ) : null,
        )}
      </div>
      {overlay}
    </div>
  );
}
