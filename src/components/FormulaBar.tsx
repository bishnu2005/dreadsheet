"use client";

import type { CellKey } from "@/core/contracts";
import { formatPlain, formatScalar, splitKey } from "./format";
import TrustBadge from "./TrustBadge";
import type { WorkbookView } from "./types";

export default function FormulaBar({ view, selected }: { readonly view: WorkbookView; readonly selected: CellKey | undefined }) {
  const cell = selected === undefined ? undefined : view.cells.get(selected);
  const entry = selected === undefined ? undefined : view.trust.get(selected);
  const input = selected === undefined ? undefined : view.inputByKey.get(selected);
  const name = selected === undefined ? undefined : view.names.get(selected);
  const address = selected === undefined ? "" : splitKey(selected).address;
  const content =
    cell === undefined ? "" : cell.formula !== undefined ? `=${cell.formula}` : formatScalar(cell.cached, cell.numFmt);

  return (
    <div className="flex h-10 shrink-0 items-stretch border-b-2 border-ink text-sm">
      <div className="flex w-40 shrink-0 items-center gap-1.5 border-r-2 border-ink px-2 tabular-nums" title={selected}>
        <span className="font-bold">{address}</span>
        {name !== undefined ? <span className="truncate text-pencil">{name}</span> : null}
      </div>
      <div className="flex w-10 shrink-0 items-center justify-center border-r border-grid font-semibold text-pencil italic" aria-hidden>
        fx
      </div>
      <output aria-label="Cell content" className="flex min-w-0 flex-1 items-center truncate px-2 tabular-nums" title={content}>
        {content}
      </output>
      {cell?.readError !== undefined ? <span className="flex shrink-0 items-center px-2 text-xs">Read error: {cell.readError}</span> : null}
      {input !== undefined ? (
        <span className="mr-2 flex shrink-0 items-center self-center border border-dashed border-ink px-1.5 text-xs font-bold">IN</span>
      ) : null}
      {entry !== undefined ? (
        <div className="flex shrink-0 items-center gap-2 border-l border-grid px-2" title={entry.reason}>
          <TrustBadge label={entry.label} />
          <span className="text-xs text-pencil tabular-nums">
            Excel {formatPlain(entry.excelValue)} · Engine {formatPlain(entry.engineValue)}
          </span>
        </div>
      ) : null}
    </div>
  );
}
