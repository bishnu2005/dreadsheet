"use client";

/**
 * DreadSheet shell: the start page, and the tab bar of open workbooks. Each
 * workbook tab is a `WorkbookWorkspace` with its own worker (see
 * docs/ARCHITECTURE.md): tabs stay mounted so switching is instant and keeps
 * every tab's state, an inactive tab renders nothing, and closing a tab
 * terminates its worker, which frees that workbook's memory.
 *
 * Files open from the picker, the sample menu, or a drop anywhere on the
 * page; several dropped files open in several tabs.
 */
import { TriangleAlert, X } from "lucide-react";
import { useCallback, useEffect, useRef, useState } from "react";
import Landing from "./landing/Landing";
import { closeTab as closeTabIn, newBlankTab, NO_TABS, type OpenItem, openTabs, screenFiles, selectTab, type TabsState } from "./tab-state";
import type { InspectorTab, Notice, TabSummary } from "./types";
import WorkbookTabs from "./WorkbookTabs";
import WorkbookWorkspace from "./WorkbookWorkspace";

const PREFERRED_SAMPLE = "saas-runway.xlsx";

export default function DreadSheetApp({ fixtures }: { readonly fixtures: readonly string[] }) {
  const [tabState, setTabState] = useState<TabsState>(NO_TABS);
  const { tabs, activeId } = tabState;
  const [summaries, setSummaries] = useState<Readonly<Record<string, TabSummary>>>({});
  const [notice, setNotice] = useState<Notice>();
  const [dragging, setDragging] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);
  /** Where the picked files go: a blank tab to fill, and the inspector tab to open. */
  const pendingRef = useRef<{ into?: string; openTab?: InspectorTab }>({});
  const defaultSample = fixtures.includes(PREFERRED_SAMPLE) ? PREFERRED_SAMPLE : fixtures[0];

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

  const openSample = useCallback((name: string, openTab?: InspectorTab) => open([{ fileName: name, source: { kind: "sample", name } }], blankTarget, openTab), [open, blankTarget]);

  const pickFiles = useCallback(
    (openTab?: InspectorTab) => {
      pendingRef.current = { ...(blankTarget === undefined ? {} : { into: blankTarget }), ...(openTab === undefined ? {} : { openTab }) };
      fileInputRef.current?.click();
    },
    [blankTarget],
  );

  const newTab = useCallback(() => setTabState((prev) => newBlankTab(prev)), []);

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

  const dropProps = {
    onDragOver: (event: React.DragEvent<HTMLDivElement>) => {
      if (!event.dataTransfer.types.includes("Files")) return;
      event.preventDefault();
      setDragging(true);
    },
    onDragLeave: (event: React.DragEvent<HTMLDivElement>) => {
      if (event.relatedTarget === null || !event.currentTarget.contains(event.relatedTarget as Node)) setDragging(false);
    },
    onDrop: (event: React.DragEvent<HTMLDivElement>) => {
      event.preventDefault();
      setDragging(false);
      const files = [...event.dataTransfer.files];
      if (files.length > 0) openFiles(files, blankTarget);
    },
  };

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
      <div {...dropProps}>
        {input}
        <Landing
          fixtures={fixtures}
          defaultSample={defaultSample}
          error={notice?.tone === "error" ? notice.text : undefined}
          dragging={dragging}
          embedded={false}
          onUpload={pickFiles}
          onSample={openSample}
        />
      </div>
    );
  }

  return (
    <div className="flex h-screen min-h-0 flex-col bg-paper text-ink" {...dropProps}>
      {input}
      <WorkbookTabs tabs={tabs} activeId={activeId} summaries={summaries} onSelect={setActiveId} onClose={closeTab} onNew={newTab} />
      {banner}
      <div className="relative flex min-h-0 flex-1 flex-col">
        {tabs.map((tab) =>
          tab.kind === "workbook" ? (
            <WorkbookWorkspace
              key={tab.id}
              entry={tab}
              active={tab.id === activeId}
              onSummary={onSummary}
              onFailed={onFailed}
              onClose={closeTab}
              onOpenAnother={() => pickFiles()}
            />
          ) : tab.id === activeId ? (
            <div key={tab.id} className="min-h-0 flex-1 overflow-y-auto">
              <Landing
                fixtures={fixtures}
                defaultSample={defaultSample}
                error={undefined}
                dragging={false}
                embedded
                onUpload={pickFiles}
                onSample={openSample}
              />
            </div>
          ) : null,
        )}
        {dragging ? (
          <div className="pointer-events-none absolute inset-3 z-50 flex items-center justify-center border-4 border-dashed border-ink bg-lime/60">
            <span className="nb ds-display bg-paper px-6 py-3 text-2xl">Drop .xlsx to open in a new tab</span>
          </div>
        ) : null}
      </div>
    </div>
  );
}
