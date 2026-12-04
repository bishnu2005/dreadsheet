"use client";

import { FileSpreadsheet, Play, Square, Upload } from "lucide-react";
import { TRUST_LABELS, type TrustLabel } from "@/core/contracts";
import { formatCount } from "./format";
import type { WorkbookView } from "./types";

interface Props {
  readonly fixtures: readonly string[];
  readonly view: WorkbookView | undefined;
  readonly activeSheet: string;
  readonly onSheet: (sheet: string) => void;
  readonly onUpload: () => void;
  readonly onFixture: (name: string) => void;
  readonly busy: boolean;
  readonly loading: string | undefined;
  readonly canRun: boolean;
  readonly running: boolean;
  readonly cancelling: boolean;
  readonly numRuns: number;
  readonly onRun: () => void;
  readonly onCancel: () => void;
}

const FOCUS = "focus-visible:outline-2 focus-visible:outline-offset-1 focus-visible:outline-ink";

export const TRUST_TAG_CLASS: Readonly<Record<TrustLabel, string>> = {
  Verified: "border-ink",
  Divergent: "border-amber ds-hatch-divergent",
  Unsupported: "border-amber ds-hatch-unsupported",
  "No oracle": "border-pencil border-dashed",
};

const TRUST_HINT: Readonly<Record<TrustLabel, string>> = {
  Verified: "Excel's cached value equals the HyperFormula recomputation.",
  Divergent: "Excel's cached value and the HyperFormula recomputation differ.",
  Unsupported: "The formula uses a construct DreadSheet does not evaluate.",
  "No oracle": "The file stores no cached value to compare against.",
};

export function TrustTag({ label, count }: { readonly label: TrustLabel; readonly count?: number }) {
  return (
    <span
      title={TRUST_HINT[label]}
      className={`inline-flex h-6 shrink-0 items-center gap-1.5 border px-2 text-xs whitespace-nowrap ${TRUST_TAG_CLASS[label]}`}
    >
      <span>{label}</span>
      {count === undefined ? null : <span className="font-semibold tabular-nums">{formatCount(count)}</span>}
    </span>
  );
}

export default function TopBar(props: Props) {
  const { view } = props;
  return (
    <header className="flex min-h-12 flex-wrap items-center gap-x-4 gap-y-2 border-b border-rule px-4 py-2">
      <h1 className="text-lg font-bold tracking-tight" style={{ fontStretch: "87.5%" }}>
        DreadSheet
      </h1>

      <div className="flex min-w-0 items-center gap-2 border-l border-rule pl-4">
        <button
          type="button"
          onClick={props.onUpload}
          disabled={props.busy}
          className={`inline-flex h-8 shrink-0 items-center gap-1.5 bg-ink px-3 text-sm font-semibold text-paper hover:bg-ink/85 disabled:bg-pencil/50 ${FOCUS}`}
        >
          <Upload size={16} aria-hidden />
          Upload .xlsx
        </button>
        {props.fixtures.length > 0 ? (
          <select
            aria-label="Load a bundled fixture"
            value=""
            disabled={props.busy}
            onChange={(event) => {
              if (event.target.value !== "") props.onFixture(event.target.value);
            }}
            className={`h-8 shrink-0 border border-rule bg-paper px-2 text-sm text-pencil disabled:opacity-60 ${FOCUS}`}
          >
            <option value="">Fixtures</option>
            {props.fixtures.map((name) => (
              <option key={name} value={name}>
                {name}
              </option>
            ))}
          </select>
        ) : null}
        {view !== undefined ? (
          <div className="flex min-w-0 items-center gap-2">
            <FileSpreadsheet size={16} className="shrink-0 text-pencil" aria-hidden />
            <span className="max-w-[16rem] truncate text-sm font-semibold" title={view.fileName}>
              {view.fileName}
            </span>
            <select
              aria-label="Sheet"
              value={props.activeSheet}
              onChange={(event) => props.onSheet(event.target.value)}
              className={`h-8 max-w-[10rem] shrink-0 border border-rule bg-paper px-2 text-sm ${FOCUS}`}
            >
              {view.model.sheets.map((sheet) => (
                <option key={sheet.name} value={sheet.name}>
                  {sheet.name}
                </option>
              ))}
            </select>
          </div>
        ) : props.loading !== undefined ? (
          <span className="truncate text-sm text-pencil">Reading {props.loading}</span>
        ) : null}
      </div>

      <div className="ml-auto flex flex-wrap items-center gap-x-4 gap-y-2">
        {view !== undefined ? (
          <div className="flex flex-wrap items-center gap-1.5" aria-label="Parity Trust Ledger">
            {TRUST_LABELS.map((label) => (
              <TrustTag key={label} label={label} count={view.counts[label]} />
            ))}
          </div>
        ) : null}
        {props.running ? (
          <button
            type="button"
            onClick={props.onCancel}
            disabled={props.cancelling}
            className={`inline-flex h-8 shrink-0 items-center gap-1.5 border border-ink px-3 text-sm font-semibold hover:bg-ink/5 disabled:text-pencil ${FOCUS}`}
          >
            <Square size={14} aria-hidden />
            {props.cancelling ? "Stopping" : "Cancel run"}
          </button>
        ) : (
          <button
            type="button"
            onClick={props.onRun}
            disabled={!props.canRun}
            className={`inline-flex h-8 shrink-0 items-center gap-1.5 bg-ink px-3 text-sm font-semibold text-paper hover:bg-ink/85 disabled:bg-pencil/50 ${FOCUS}`}
          >
            <Play size={14} aria-hidden />
            Run {formatCount(props.numRuns)} inputs
          </button>
        )}
      </div>
    </header>
  );
}
