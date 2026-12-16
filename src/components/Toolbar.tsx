"use client";

import { Download, FileDiff, FilePlus2, Play, Redo2, Square, Undo2 } from "lucide-react";
import { formatCount } from "./format";
import TrustBadge from "./TrustBadge";
import type { FuzzProgress } from "./types";
import type { WorkbookView } from "./workbook-view";

interface Props {
  readonly view: WorkbookView;
  readonly busy: boolean;
  /** What the disabled buttons are waiting for. */
  readonly busyReason: string | undefined;
  readonly canAudit: boolean;
  /** Why Start audit is disabled, shown next to it; `undefined` when it is enabled. */
  readonly auditBlocked: string | undefined;
  readonly running: boolean;
  readonly cancelling: boolean;
  readonly progress: FuzzProgress | undefined;
  /** Edits not yet reflected in the Trust Ledger and the scan. */
  readonly needsRecheck: boolean;
  readonly savingEdits: boolean;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  readonly onOpenAnother: () => void;
  /** Picks another file to compare this workbook with. */
  readonly onCompare: () => void;
  readonly comparing: boolean;
  readonly onAudit: () => void;
  readonly onCancel: () => void;
  readonly onSaveEdits: () => void;
  readonly onUndo: () => void;
  readonly onRedo: () => void;
}

export default function Toolbar(props: Props) {
  const { view, progress } = props;
  // One visible sentence explains every disabled toolbar button.
  const reason = props.running ? props.busyReason : props.auditBlocked;
  const edits = view.editCount;
  return (
    <header className="flex min-h-12 shrink-0 flex-wrap items-center gap-x-3 gap-y-2 border-b-2 border-ink px-3 py-1.5">
      <div className="flex items-center gap-1.5">
        <button
          type="button"
          onClick={props.onUndo}
          disabled={!props.canUndo || props.busy}
          title={props.busy ? props.busyReason : props.canUndo ? "Undo the last edit (Ctrl+Z)" : "Nothing to undo"}
          aria-label="Undo"
          className="nb-btn inline-flex size-9 items-center justify-center bg-paper hover:bg-lime"
        >
          <Undo2 size={15} aria-hidden />
        </button>
        <button
          type="button"
          onClick={props.onRedo}
          disabled={!props.canRedo || props.busy}
          title={props.busy ? props.busyReason : props.canRedo ? "Redo (Ctrl+Y)" : "Nothing to redo"}
          aria-label="Redo"
          className="nb-btn inline-flex size-9 items-center justify-center bg-paper hover:bg-lime"
        >
          <Redo2 size={15} aria-hidden />
        </button>
        <button
          type="button"
          onClick={props.onOpenAnother}
          title="Open another workbook in a new tab"
          className="nb-btn inline-flex h-9 shrink-0 items-center gap-1.5 bg-paper px-3 text-xs hover:bg-lime"
        >
          <FilePlus2 size={14} aria-hidden />
          Open another
        </button>
        <button
          type="button"
          onClick={props.onCompare}
          disabled={props.busy}
          title={props.busy ? props.busyReason : "Compare this workbook with another version of it: sheets, rows, values, formulas, and names"}
          className="nb-btn inline-flex h-9 shrink-0 items-center gap-1.5 bg-paper px-3 text-xs hover:bg-lime"
        >
          <FileDiff size={14} aria-hidden />
          {props.comparing ? "Comparing…" : "Compare"}
        </button>
        {edits > 0 ? (
          <button
            type="button"
            onClick={props.onSaveEdits}
            disabled={props.busy}
            title={props.busy ? props.busyReason : "Download a copy with your edits. It is not checked; use Patch & Export for a verified file."}
            className="nb-btn inline-flex h-9 shrink-0 items-center gap-1.5 bg-paper px-3 text-xs hover:bg-lime"
          >
            <Download size={14} aria-hidden />
            {props.savingEdits ? "Writing…" : `Download edited copy (${formatCount(edits)})`}
          </button>
        ) : null}
      </div>

      <div className="ml-auto flex flex-wrap items-center gap-x-3 gap-y-2">
        <div className="flex flex-wrap items-center gap-1.5" aria-label="Parity Trust Ledger">
          <TrustBadge label="Verified" count={view.counts.Verified} />
          <TrustBadge label="Divergent" count={view.counts.Divergent} />
          <TrustBadge label="Unsupported" count={view.counts.Unsupported} />
          {view.counts["No oracle"] > 0 ? <TrustBadge label="No oracle" count={view.counts["No oracle"]} /> : null}
          {props.needsRecheck ? (
            <span className="text-[11px] font-semibold text-pencil" title="Counts describe the workbook before your edits. Start audit or Re-check in Structural Scan updates them.">
              before your edits
            </span>
          ) : null}
        </div>
        {reason !== undefined ? (
          <span id="toolbar-reason" className="max-w-[16rem] text-right text-xs leading-tight font-semibold text-pencil">
            {reason}
          </span>
        ) : null}
        {props.running ? (
          <div className="flex items-center gap-2">
            <span className="nb-btn inline-flex h-10 items-center gap-2 bg-lime px-4 text-sm tabular-nums">
              Auditing {progress === undefined ? "" : `${Math.min(progress.rulesDone + 1, progress.ruleCount)}/${progress.ruleCount}`}
            </span>
            <button type="button" onClick={props.onCancel} disabled={props.cancelling} className="nb-btn inline-flex h-10 items-center gap-1.5 bg-paper px-3 text-xs">
              <Square size={12} aria-hidden />
              {props.cancelling ? "Stopping" : "Stop"}
            </button>
          </div>
        ) : (
          <button
            type="button"
            onClick={props.onAudit}
            disabled={!props.canAudit}
            title={props.auditBlocked}
            aria-describedby={props.auditBlocked !== undefined ? "toolbar-reason" : undefined}
            className="nb-btn inline-flex h-10 shrink-0 items-center gap-2 bg-lime px-4 text-sm"
          >
            <Play size={16} aria-hidden />
            Start audit
          </button>
        )}
      </div>
    </header>
  );
}
