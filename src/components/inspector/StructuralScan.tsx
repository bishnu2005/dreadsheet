"use client";

import type { ReactNode } from "react";
import type { CellKey } from "@/core/contracts";
import { expandRange, formatMs } from "../format";
import type { Focus, WorkbookView } from "../types";
import Section from "./Section";

interface Props {
  readonly view: WorkbookView | undefined;
  readonly focus: Focus | undefined;
  readonly intentional: ReadonlySet<string>;
  readonly onFocus: (focus: Focus & { kind: "scan" }) => void;
  readonly onToggleIntentional: (id: string) => void;
  /** Load warnings only move the selection; they are not failures, so they get no red. */
  readonly onSelectCell: (key: CellKey) => void;
}

function refKey(ref: { readonly sheet: string; readonly address: string }): CellKey {
  return `${ref.sheet}!${ref.address}`;
}

const ITEM =
  "block w-full border-l-2 py-1 pr-1 pl-2 text-left text-sm focus-visible:outline-2 focus-visible:-outline-offset-2 focus-visible:outline-ink";

function Group({
  title,
  count,
  children,
}: {
  readonly title: string;
  readonly count: number;
  readonly children: ReactNode;
}) {
  return (
    <details className="border-t border-rule first:border-t-0" open={count > 0}>
      <summary className="flex cursor-pointer items-center gap-2 py-1.5 text-sm select-none">
        <span>{title}</span>
        <span className={`ml-auto tabular-nums ${count > 0 ? "font-semibold text-red-ink" : "text-pencil"}`}>{count}</span>
      </summary>
      {count > 0 ? <ul className="mb-2 space-y-0.5">{children}</ul> : <p className="mb-2 text-xs text-pencil">None found.</p>}
    </details>
  );
}

export default function StructuralScan({ view, focus, intentional, onFocus, onToggleIntentional, onSelectCell }: Props) {
  const scan = view?.scan;
  const activeId = focus?.kind === "scan" ? focus.id : undefined;
  const warnings = view?.model.warnings ?? [];
  return (
    <Section number="01" title="Structural Scan" meta={view === undefined ? "on load" : `on load · ${formatMs(view.loadMs)}`}>
      {scan === undefined ? (
        <p className="text-sm text-pencil">Runs on load: circular loops, merged-cell traps, and lost leading zeros.</p>
      ) : (
        <div>
          <Group title="Circular loops" count={scan.counts.loops}>
            {scan.loops.map((loop) => {
              const muted = intentional.has(loop.id);
              const active = activeId === loop.id;
              return (
                <li key={loop.id} className={muted ? "opacity-60" : undefined}>
                  <button
                    type="button"
                    onClick={() => onFocus({ kind: "scan", id: loop.id, title: loop.chainText, cells: loop.cells.map(refKey) })}
                    className={`${ITEM} ${active ? "border-ink" : "border-transparent"}`}
                  >
                    <span className={muted ? "text-pencil line-through" : "text-red-ink"}>{loop.chainText}</span>
                  </button>
                  <div className="flex items-center gap-3 pb-1 pl-2.5 text-xs">
                    {loop.isPossibleLoop ? (
                      <span
                        className="border border-dashed border-pencil px-1.5 text-pencil"
                        title="A member formula calls IF, IFS, IFERROR, or SWITCH, so the loop may be a guarded iteration."
                      >
                        Possible loop
                      </span>
                    ) : null}
                    <label className="flex cursor-pointer items-center gap-1 text-pencil">
                      <input
                        type="checkbox"
                        checked={muted}
                        onChange={() => onToggleIntentional(loop.id)}
                        className="accent-ink"
                      />
                      Intentional
                    </label>
                    <span className="ml-auto text-pencil tabular-nums">{loop.cells.length} cells</span>
                  </div>
                </li>
              );
            })}
          </Group>

          <Group title="Merged-cell traps" count={scan.counts.mergedTraps}>
            {scan.mergedTraps.map((trap) => (
              <li key={trap.id}>
                <button
                  type="button"
                  title={trap.tip}
                  onClick={() =>
                    onFocus({
                      kind: "scan",
                      id: trap.id,
                      title: `${trap.sheet}!${trap.range}`,
                      cells: expandRange(trap.range).map((address): CellKey => `${trap.sheet}!${address}`),
                    })
                  }
                  className={`${ITEM} ${activeId === trap.id ? "border-ink" : "border-transparent"}`}
                >
                  <span className="text-red-ink">
                    {trap.sheet}!{trap.range}
                  </span>
                  <span className="text-pencil"> · table header row {trap.headerRow}</span>
                  <span className="block text-xs text-pencil">{trap.tip}</span>
                </button>
              </li>
            ))}
          </Group>

          <Group title="Lost leading zeros" count={scan.counts.lostLeadingZeros}>
            {scan.lostLeadingZeros.map((finding) => (
              <li key={finding.id}>
                <button
                  type="button"
                  onClick={() =>
                    onFocus({
                      kind: "scan",
                      id: finding.id,
                      title: `${finding.sheet}!${finding.column}`,
                      cells: finding.affectedCells.map(refKey),
                    })
                  }
                  className={`${ITEM} ${activeId === finding.id ? "border-ink" : "border-transparent"}`}
                >
                  <span className="text-red-ink">
                    {finding.sheet}!{finding.column} “{finding.header}”
                  </span>
                  <span className="text-pencil tabular-nums"> · {finding.affectedCells.length} cells</span>
                  <span className="block text-xs text-pencil">{finding.reason}</span>
                </button>
              </li>
            ))}
          </Group>

          {warnings.length > 0 ? (
            <details className="border-t border-rule">
              <summary className="flex cursor-pointer items-center gap-2 py-1.5 text-sm select-none">
                <span>Load warnings</span>
                <span className="ml-auto text-pencil tabular-nums">{warnings.length}</span>
              </summary>
              <ul className="mb-2 space-y-1 text-xs">
                {warnings.map((warning, i) => (
                  <li key={`${warning.code}-${i}`}>
                    {warning.cell === undefined ? (
                      <p className="pl-2.5 text-pencil">
                        <span className="font-semibold text-ink">{warning.code}</span> {warning.message}
                      </p>
                    ) : (
                      <button
                        type="button"
                        onClick={() => {
                          if (warning.cell !== undefined) onSelectCell(refKey(warning.cell));
                        }}
                        className={`${ITEM} border-transparent text-xs`}
                      >
                        <span className="font-semibold">{warning.code}</span> <span className="text-pencil">{warning.message}</span>
                      </button>
                    )}
                  </li>
                ))}
              </ul>
            </details>
          ) : null}
        </div>
      )}
    </Section>
  );
}
