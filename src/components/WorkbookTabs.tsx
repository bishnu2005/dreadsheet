"use client";

/**
 * The top bar of open workbooks, like a browser's tab strip: one tab per
 * workbook (each in its own worker), a close button on every tab, and "+"
 * for a new tab. Closing a tab with unsaved work asks first, inline.
 * The "Local only" badge lives in each workbook's status bar, not here.
 */
import { Check, FileSpreadsheet, Files, Loader2, Plus, X } from "lucide-react";
import { useState } from "react";
import { formatCount } from "./format";
import type { TabEntry, TabSummary } from "./types";

interface Props {
  readonly tabs: readonly TabEntry[];
  readonly activeId: string | undefined;
  readonly summaries: Readonly<Record<string, TabSummary>>;
  readonly onSelect: (id: string) => void;
  readonly onClose: (id: string) => void;
  readonly onNew: () => void;
}

/** "350k cells" */
function shortCount(cells: number): string {
  if (cells >= 1_000_000) return `${(cells / 1_000_000).toFixed(1)}M cells`;
  if (cells >= 10_000) return `${Math.round(cells / 1_000)}k cells`;
  return `${formatCount(cells)} cells`;
}

export default function WorkbookTabs({ tabs, activeId, summaries, onSelect, onClose, onNew }: Props) {
  const [confirming, setConfirming] = useState<string>();
  const workbooks = tabs.filter((tab) => tab.kind === "workbook").length;
  return (
    <div className="flex h-11 shrink-0 items-stretch border-b-2 border-ink bg-paper">
      <span className="ds-display flex shrink-0 items-center border-r-2 border-ink px-3 text-lg">DreadSheet</span>
      <div role="tablist" aria-label={`Open workbooks: ${workbooks}`} className="flex min-w-0 flex-1 items-stretch overflow-x-auto">
        {tabs.map((tab) => {
          const active = tab.id === activeId;
          const summary = summaries[tab.id];
          const title = tab.kind === "blank" ? "New tab" : tab.kind === "batch" ? "Batch" : tab.fileName;
          const status =
            tab.kind === "blank" ? null : summary?.phase === "loading" || summary?.phase === "busy" ? (
              <Loader2 size={13} className="shrink-0 animate-spin motion-reduce:animate-none" aria-label={summary.phase === "loading" ? "Opening" : "Working"} />
            ) : tab.kind === "batch" ? (
              <Files size={13} className="shrink-0" aria-hidden />
            ) : summary?.fixed === true ? (
              <Check size={13} className="shrink-0 text-cool" aria-label="Every problem fixed" />
            ) : summary?.open !== undefined && summary.open > 0 ? (
              <span className="shrink-0 border border-ink bg-red-ink px-1 text-[10px] leading-4 font-bold text-paper tabular-nums" aria-label={`${summary.open} to fix`}>
                {summary.open}
              </span>
            ) : (
              <FileSpreadsheet size={13} className="shrink-0" aria-hidden />
            );
          return (
            <div
              key={tab.id}
              className={`group relative flex max-w-[16rem] min-w-[9rem] shrink-0 items-stretch border-r-2 border-ink ${active ? "bg-lime" : "hover:bg-lime/30"}`}
            >
              <button
                type="button"
                role="tab"
                aria-selected={active}
                onClick={() => onSelect(tab.id)}
                title={tab.kind === "blank" ? "New tab: open a workbook here" : tab.kind === "batch" ? (summary?.detail ?? "Batch") : `${tab.fileName}\n${summary?.detail ?? ""}`}
                className="nb-focus flex min-w-0 flex-1 items-center gap-1.5 pr-1 pl-2.5 text-left"
              >
                {status}
                <span className="min-w-0 flex-1">
                  <span className="block truncate text-xs leading-tight font-bold">{title}</span>
                  {tab.kind === "workbook" ? (
                    <span className="block truncate text-[10px] leading-tight text-pencil tabular-nums">
                      {summary?.cells !== undefined ? shortCount(summary.cells) : summary?.phase === "loading" ? "opening…" : ""}
                      {summary?.unsaved === true ? " · unsaved" : ""}
                    </span>
                  ) : tab.kind === "batch" ? (
                    <span className="block truncate text-[10px] leading-tight text-pencil tabular-nums">{(summary?.detail ?? "").replace(/^Batch: /, "")}</span>
                  ) : (
                    <span className="block text-[10px] leading-tight text-pencil">open a workbook</span>
                  )}
                </span>
              </button>
              {confirming === tab.id ? (
                <span className="flex shrink-0 items-center gap-1 pr-1.5 text-[10px] font-bold uppercase">
                  <button
                    type="button"
                    onClick={() => {
                      setConfirming(undefined);
                      onClose(tab.id);
                    }}
                    className="nb-focus border-2 border-ink bg-paper px-1 leading-4 hover:bg-red-wash"
                    title={tab.kind === "batch" ? "Stop the batch and close without downloading its reports" : "Close without downloading your edits or fixes"}
                  >
                    Close
                  </button>
                  <button type="button" onClick={() => setConfirming(undefined)} className="nb-focus border-2 border-ink bg-paper px-1 leading-4 hover:bg-lime">
                    Keep
                  </button>
                </span>
              ) : (
                <button
                  type="button"
                  aria-label={`Close ${title}`}
                  title={
                    summary?.unsaved !== true
                      ? "Close this tab and free its memory"
                      : tab.kind === "batch"
                        ? "Close (the batch is running, or its reports are not downloaded yet)"
                        : "Close (your edits or verified fixes are not downloaded yet)"
                  }
                  onClick={() => {
                    if (summary?.unsaved === true) setConfirming(tab.id);
                    else onClose(tab.id);
                  }}
                  className="nb-focus mr-1 flex size-6 shrink-0 items-center justify-center self-center hover:bg-ink hover:text-paper"
                >
                  <X size={13} aria-hidden />
                </button>
              )}
            </div>
          );
        })}
        <button
          type="button"
          onClick={onNew}
          aria-label="New tab"
          title="Open another workbook in a new tab"
          className="nb-focus flex w-11 shrink-0 items-center justify-center hover:bg-lime"
        >
          <Plus size={18} aria-hidden />
        </button>
      </div>
    </div>
  );
}
