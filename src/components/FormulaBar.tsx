"use client";

import type { CellKey } from "@/core/contracts";
import { formatPlain, formatScalar, splitKey } from "./format";
import { TrustTag } from "./TopBar";
import type { WorkbookView } from "./types";

export default function FormulaBar({ view, selected }: { readonly view: WorkbookView | undefined; readonly selected: CellKey | undefined }) {
  const cell = selected === undefined ? undefined : view?.cells.get(selected);
  const entry = selected === undefined ? undefined : view?.trust.get(selected);
  const input = selected === undefined ? undefined : view?.inputByKey.get(selected);
  const name = selected === undefined ? undefined : view?.names.get(selected);
  const address = selected === undefined ? "" : splitKey(selected).address;
  const content =
    cell === undefined
      ? ""
      : cell.formula !== undefined
        ? `=${cell.formula}`
        : formatScalar(cell.cached, cell.numFmt);

  return (
    <div className="flex h-9 shrink-0 items-center gap-0 border-b border-rule text-sm">
      <div
        className="flex h-full w-36 shrink-0 items-center gap-1 border-r border-rule px-2 font-semibold tabular-nums"
        title={selected}
      >
        <span>{address}</span>
        {name !== undefined ? <span className="truncate font-normal text-pencil">{name}</span> : null}
      </div>
      <div className="flex h-full w-9 shrink-0 items-center justify-center border-r border-rule italic text-pencil" aria-hidden>
        fx
      </div>
      <output
        aria-label="Cell content"
        className="min-w-0 flex-1 truncate px-2 tabular-nums"
        title={content}
      >
        {content}
      </output>
      {cell?.readError !== undefined ? (
        <span className="shrink-0 px-2 text-xs text-pencil">Read error: {cell.readError}</span>
      ) : null}
      {input !== undefined ? (
        <span className="mr-2 shrink-0 border border-dashed border-ink px-1.5 text-xs">IN</span>
      ) : null}
      {entry !== undefined ? (
        <div className="flex shrink-0 items-center gap-2 border-l border-rule px-2" title={entry.reason}>
          <TrustTag label={entry.label} />
          <span className="text-xs text-pencil tabular-nums">
            Excel {formatPlain(entry.excelValue)} · Engine {formatPlain(entry.engineValue)}
          </span>
        </div>
      ) : null}
    </div>
  );
}
