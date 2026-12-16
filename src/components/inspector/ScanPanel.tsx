"use client";

import { RefreshCw } from "lucide-react";
import type { ReactNode } from "react";
import type { CellKey, InstantScanReport } from "@/core/contracts";
import type { LinkReport } from "@/core/link-finder";
import { expandRange, formatCount } from "../format";
import type { Focus } from "../types";
import type { WorkbookView } from "../workbook-view";
import LinksSection from "./LinksSection";
import { BUTTON_SMALL, HEADING } from "./ui";

interface Props {
  readonly view: WorkbookView;
  readonly scan: InstantScanReport;
  /** Links to other workbooks; `undefined` when they could not be read. */
  readonly links: LinkReport | undefined;
  readonly focus: Focus | undefined;
  readonly intentional: ReadonlySet<string>;
  /** Edits since the scan ran: it describes the workbook before them. */
  readonly needsRecheck: boolean;
  readonly busy: boolean;
  readonly busyReason: string | undefined;
  readonly onRecheck: () => void;
  readonly onFocus: (focus: Focus & { kind: "scan" }) => void;
  readonly onToggleIntentional: (id: string) => void;
  /** Jumps the grid to a load warning's cell and marks it in red ink, as every scan item does. */
  readonly onSelectCell: (key: CellKey) => void;
}

/** Loops longer than this many cells are summarized on one line, with the chain behind a toggle. */
const LONG_LOOP = 8;

/** "181 cells across PnL_60m and Dashboard" */
function loopSummary(cells: readonly { readonly sheet: string }[]): string {
  const sheets = [...new Set(cells.map((cell) => cell.sheet))];
  const list = sheets.length <= 3 ? sheets.join(sheets.length === 2 ? " and " : ", ") : `${sheets.slice(0, 2).join(", ")}, and ${sheets.length - 2} more sheets`;
  return `${formatCount(cells.length)} cells across ${list}`;
}

function refKey(ref: { readonly sheet: string; readonly address: string }): CellKey {
  return `${ref.sheet}!${ref.address}`;
}

function CountTile({ label, count }: { readonly label: string; readonly count: number }) {
  return (
    <div className={`border-2 border-ink px-3 py-2 ${count > 0 ? "bg-red-wash" : "bg-paper"}`}>
      <p className={`ds-display text-2xl leading-none tabular-nums ${count > 0 ? "text-red-ink" : ""}`}>{formatCount(count)}</p>
      <p className="ds-condensed mt-1 text-[10px] font-bold">{label}</p>
    </div>
  );
}

function Group({ title, children }: { readonly title: string; readonly children: ReactNode }) {
  return (
    <section>
      <h3 className={`${HEADING} mb-1.5`}>{title}</h3>
      <ul className="space-y-2">{children}</ul>
    </section>
  );
}

const ITEM = "nb-focus block w-full border-2 border-ink px-3 py-2 text-left text-sm";

/** Text up to and including its first ". " sentence end. */
function firstSentence(text: string): string {
  const end = text.indexOf(". ");
  return end < 0 ? text : text.slice(0, end + 1);
}

export default function ScanPanel({ view, scan, links, focus, intentional, needsRecheck, busy, busyReason, onRecheck, onFocus, onToggleIntentional, onSelectCell }: Props) {
  const activeId = focus?.kind === "scan" ? focus.id : undefined;
  const total = scan.counts.loops + scan.counts.mergedTraps + scan.counts.lostLeadingZeros;
  const warnings = view.warnings;
  const itemClass = (id: string) => `${ITEM} ${activeId === id ? "bg-lime" : "bg-paper hover:bg-lime/30"}`;

  return (
    <div className="space-y-5">
      {needsRecheck ? (
        <div className="ds-warning flex flex-wrap items-center gap-2 px-2 py-1.5 text-xs font-semibold">
          <span className="min-w-0 flex-1">This scan describes the workbook before your edits.</span>
          <button type="button" onClick={onRecheck} disabled={busy} title={busy ? busyReason : "Scan the edited workbook again"} className={BUTTON_SMALL}>
            <RefreshCw size={12} aria-hidden /> Re-check
          </button>
        </div>
      ) : null}
      <div className="grid grid-cols-3 gap-2">
        <CountTile label="Circular loops" count={scan.counts.loops} />
        <CountTile label="Merged cells in tables" count={scan.counts.mergedTraps} />
        <CountTile label="IDs missing zeros" count={scan.counts.lostLeadingZeros} />
      </div>

      {total === 0 ? (
        <p className="text-sm font-semibold">
          No structural issues in {view.sheets.length} {view.sheets.length === 1 ? "sheet" : "sheets"}.
        </p>
      ) : null}

      {scan.loops.length > 0 ? (
        <Group title="Circular loops: each cell feeds back into itself, so Excel only shows the last iteration">
          {scan.loops.map((loop) => {
            const muted = intentional.has(loop.id);
            const long = loop.cells.length > LONG_LOOP;
            return (
              <li key={loop.id} className={muted ? "opacity-50" : undefined}>
                <button
                  type="button"
                  onClick={() => onFocus({ kind: "scan", id: loop.id, title: long ? loopSummary(loop.cells) : loop.chainText, cells: loop.cells.map(refKey) })}
                  className={itemClass(loop.id)}
                >
                  {long ? (
                    <span className={`block font-semibold ${muted ? "text-pencil line-through" : "text-red-ink"}`}>
                      Loop of {loopSummary(loop.cells)}
                      <span className="block text-xs font-normal text-ink">
                        Starts at {loop.labels[0] !== "" ? `${loop.labels[0]} (${refKey(loop.cells[0])})` : refKey(loop.cells[0])}. Click to mark every cell in the grid.
                      </span>
                    </span>
                  ) : (
                    <span className={`block font-semibold ${muted ? "text-pencil line-through" : "text-red-ink"}`}>{loop.chainText}</span>
                  )}
                </button>
                {long ? (
                  <details className="border-x-2 border-ink px-3 py-1 text-xs">
                    <summary className="cursor-pointer font-bold select-none">Show the {formatCount(loop.cells.length)} cells</summary>
                    <ol className="mt-1 max-h-48 list-decimal space-y-0.5 overflow-y-auto pl-5">
                      {loop.cells.map((ref, i) => (
                        <li key={refKey(ref)}>
                          <button type="button" onClick={() => onSelectCell(refKey(ref))} className="nb-focus text-left hover:underline">
                            {loop.labels[i] !== "" ? `${loop.labels[i]} · ` : ""}
                            {refKey(ref)}
                          </button>
                        </li>
                      ))}
                    </ol>
                  </details>
                ) : null}
                <div className="flex items-center gap-2 border-x-2 border-b-2 border-ink px-3 py-1.5 text-xs">
                  {loop.isPossibleLoop ? (
                    <span
                      className="border-2 border-dashed border-ink px-1.5 font-bold uppercase"
                      title="A formula in the loop calls IF, IFS, IFERROR, or SWITCH, so the loop may be deliberate."
                    >
                      May be intentional (uses IF)
                    </span>
                  ) : null}
                  <label className="flex cursor-pointer items-center gap-1.5 font-bold uppercase">
                    <input type="checkbox" checked={muted} onChange={() => onToggleIntentional(loop.id)} className="size-3.5 accent-ink" />
                    Intentional
                  </label>
                  <span className="ml-auto tabular-nums">{loop.cells.length} cells</span>
                </div>
              </li>
            );
          })}
        </Group>
      ) : null}

      {scan.mergedTraps.length > 0 ? (
        <Group title="Merged cells inside tables: sorting, filters, and lookups skip or misread them">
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
                className={itemClass(trap.id)}
              >
                <span className="font-semibold text-red-ink tabular-nums">
                  {trap.sheet}!{trap.range}
                </span>
                <span className="text-pencil"> · in the table under row {trap.headerRow}</span>
                <span className="mt-0.5 block text-xs leading-snug text-ink">{trap.tip}</span>
              </button>
            </li>
          ))}
        </Group>
      ) : null}

      {scan.lostLeadingZeros.length > 0 ? (
        <Group title="IDs that lost leading zeros: lookups between text and number IDs miss">
          {scan.lostLeadingZeros.map((finding) => (
            <li key={finding.id}>
              <button
                type="button"
                title={finding.reason}
                onClick={() =>
                  onFocus({ kind: "scan", id: finding.id, title: `${finding.sheet}!${finding.column}`, cells: finding.affectedCells.map(refKey) })
                }
                className={itemClass(finding.id)}
              >
                <span className="font-semibold text-red-ink">
                  {finding.sheet}!{finding.column} “{finding.header}”
                </span>
                <span className="text-pencil tabular-nums"> · {finding.affectedCells.length} cells</span>
                {/* The evidence, inline: the first sentence of the reason. */}
                <span className="mt-0.5 block text-xs leading-snug text-ink">{firstSentence(finding.reason)}</span>
              </button>
            </li>
          ))}
        </Group>
      ) : null}

      <LinksSection links={links} onSelectCell={onSelectCell} />

      {warnings.length > 0 ? (
        <details>
          <summary className={`${HEADING} cursor-pointer select-none`}>Load warnings · {warnings.length}</summary>
          <ul className="mt-2 space-y-1 text-xs">
            {warnings.map((warning, i) => (
              <li key={`${warning.code}-${i}`}>
                <button
                  type="button"
                  disabled={warning.cell === undefined}
                  title={warning.cell === undefined ? "This warning is about the whole file, not one cell, so there is nothing to show in the grid." : "Show this cell in the grid"}
                  onClick={() => {
                    if (warning.cell !== undefined) onSelectCell(refKey(warning.cell));
                  }}
                  className="nb-focus w-full border-l-2 border-ink py-0.5 pl-2 text-left enabled:hover:bg-lime/30"
                >
                  {warning.message}
                </button>
              </li>
            ))}
          </ul>
        </details>
      ) : null}
    </div>
  );
}
