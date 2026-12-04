"use client";

import { FileSpreadsheet, Play, Square, Upload } from "lucide-react";
import TrustBadge from "./TrustBadge";
import type { FuzzProgress, WorkbookView } from "./types";

interface Props {
  readonly view: WorkbookView;
  readonly busy: boolean;
  /** What the disabled Upload button is waiting for. */
  readonly busyReason: string | undefined;
  readonly canAudit: boolean;
  /** Why Start audit is disabled, shown next to it; `undefined` when it is enabled. */
  readonly auditBlocked: string | undefined;
  readonly running: boolean;
  readonly cancelling: boolean;
  readonly progress: FuzzProgress | undefined;
  readonly onHome: () => void;
  readonly onUpload: () => void;
  readonly onAudit: () => void;
  readonly onCancel: () => void;
}

export default function Toolbar(props: Props) {
  const { view, progress } = props;
  // One visible sentence explains every disabled toolbar button: Upload (busy) and Start audit (any reason).
  const reason = props.running ? props.busyReason : props.auditBlocked;
  const uploadBlocked = props.busy && props.busyReason !== undefined;
  return (
    <header className="flex min-h-14 shrink-0 flex-wrap items-center gap-x-4 gap-y-2 border-b-2 border-ink px-4 py-2">
      <h1>
        <button type="button" onClick={props.onHome} className="nb-focus ds-display text-xl hover:bg-lime" title="Back to the start page">
          DreadSheet
        </button>
      </h1>

      <div className="flex min-w-0 items-center gap-3 border-l-2 border-ink pl-4">
        <span className="flex min-w-0 items-center gap-1.5">
          <FileSpreadsheet size={16} className="shrink-0" aria-hidden />
          <span className="max-w-[18rem] truncate text-sm font-bold" title={view.fileName}>
            {view.fileName}
          </span>
        </span>
        <button
          type="button"
          onClick={props.onUpload}
          disabled={props.busy}
          title={uploadBlocked ? props.busyReason : undefined}
          aria-describedby={uploadBlocked ? "toolbar-reason" : undefined}
          className="nb-btn inline-flex h-9 shrink-0 items-center gap-1.5 bg-paper px-3 text-xs hover:bg-lime"
        >
          <Upload size={14} aria-hidden />
          Upload new .xlsx
        </button>
      </div>

      <div className="ml-auto flex flex-wrap items-center gap-x-4 gap-y-2">
        <div className="flex flex-wrap items-center gap-2" aria-label="Parity Trust Ledger">
          <TrustBadge label="Verified" count={view.counts.Verified} />
          <TrustBadge label="Divergent" count={view.counts.Divergent} />
          <TrustBadge label="Unsupported" count={view.counts.Unsupported} />
          {view.counts["No oracle"] > 0 ? <TrustBadge label="No oracle" count={view.counts["No oracle"]} /> : null}
        </div>
        {reason !== undefined ? (
          <span id="toolbar-reason" className="max-w-[16rem] text-right text-xs leading-tight font-semibold text-pencil">
            {reason}
          </span>
        ) : null}
        {props.running ? (
          <div className="flex items-center gap-2">
            <span className="nb-btn inline-flex h-11 items-center gap-2 bg-lime px-5 text-sm tabular-nums">
              Auditing {progress === undefined ? "" : `${Math.min(progress.rulesDone + 1, progress.ruleCount)}/${progress.ruleCount}`}
            </span>
            <button
              type="button"
              onClick={props.onCancel}
              disabled={props.cancelling}
              className="nb-btn inline-flex h-11 items-center gap-1.5 bg-paper px-3 text-xs"
            >
              <Square size={12} aria-hidden />
              {props.cancelling ? "Stopping" : "Stop"}
            </button>
          </div>
        ) : (
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={props.onAudit}
              disabled={!props.canAudit}
              title={props.auditBlocked}
              aria-describedby={props.auditBlocked !== undefined ? "toolbar-reason" : undefined}
              className="nb-btn inline-flex h-11 shrink-0 items-center gap-2 bg-lime px-5 text-sm"
            >
              <Play size={16} aria-hidden />
              Start audit
            </button>
          </div>
        )}
      </div>
    </header>
  );
}
