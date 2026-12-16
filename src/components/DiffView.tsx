"use client";

import { ArrowLeftRight, RefreshCw, X } from "lucide-react";
import { useState } from "react";
import type { CellKey } from "@/core/contracts";
import type { CellEntry, DiffEntry, NameDiff, SheetDiff, TabOrder, WorkbookDiff } from "@/core/workbook-diff";
import { changeCount, contentText, diffSummary, entryKindText, resultText, sheetLabel, sheetStatusText } from "./diff-text";
import { formatCount } from "./format";
import { BUTTON_SMALL, HEADING } from "./inspector/ui";

interface Props {
  readonly diff: WorkbookDiff;
  /** Which side of `diff` is the workbook open in this tab: its cells can be shown in the grid. */
  readonly openSide: "before" | "after";
  /** Cells the analyst had edited when it was compared. */
  readonly editCount: number;
  readonly busy: boolean;
  readonly onSwap: () => void;
  readonly onCompareAgain: () => void;
  readonly onClose: () => void;
  /** Closes the comparison and shows a cell of the open workbook. */
  readonly onShowCell: (key: CellKey) => void;
}

/** Entries listed before "Show more". */
const PAGE = 300;
/** Entries of the list that are not sheets. Excel allows no ":" in a sheet name, so no sheet can be mistaken for one. */
const NAMES = ":names";
const TABS = ":tabs";

function Content({ text, result, tone }: { readonly text: string; readonly result: string | undefined; readonly tone: "before" | "after" }) {
  if (text === "") return <span className="text-pencil">empty</span>;
  return (
    <span className={tone === "before" ? "text-pencil line-through decoration-1" : "bg-lime/40 px-0.5 font-semibold"}>
      <span className="[overflow-wrap:anywhere]">{text}</span>
      {result !== undefined ? <span className="ml-1 font-normal text-pencil no-underline">({result})</span> : null}
    </span>
  );
}

function CellRow({ entry, onShow }: { readonly entry: CellEntry; readonly onShow: (() => void) | undefined }) {
  const where = entry.at.before === entry.at.after ? entry.at.after : `${entry.at.before} → ${entry.at.after}`;
  return (
    <tr className="border-b border-grid align-top" data-kind={entry.kind}>
      <td className="py-1.5 pr-3 pl-3">
        {onShow === undefined ? (
          <span className="font-semibold tabular-nums">{where}</span>
        ) : (
          <button type="button" onClick={onShow} title="Show this cell in the grid" className="nb-focus text-left font-semibold tabular-nums underline decoration-pencil underline-offset-2 hover:bg-lime/30">
            {where}
          </button>
        )}
        <span className="block text-[11px] font-bold text-pencil uppercase">
          {entryKindText(entry)}
          {entry.cells > 1 ? ` · ${formatCount(entry.cells)} cells` : ""}
        </span>
      </td>
      <td className="py-1.5 pr-3">
        <Content text={contentText(entry.before)} result={resultText(entry.before)} tone="before" />
      </td>
      <td className="py-1.5 pr-3">
        <Content text={contentText(entry.after)} result={resultText(entry.after)} tone="after" />
      </td>
    </tr>
  );
}

function BlockRow({ entry, onShow }: { readonly entry: Exclude<DiffEntry, CellEntry>; readonly onShow: (() => void) | undefined }) {
  const added = entry.side === "added";
  const title =
    entry.type === "columns"
      ? `Column ${entry.letters} ${entry.side}`
      : `${entry.from === entry.to ? `Row ${entry.from}` : `Rows ${entry.from} to ${entry.to}`} ${entry.side}`;
  return (
    <tr className="border-b border-grid align-top" data-kind={`${entry.type}-${entry.side}`}>
      <td colSpan={3} className={`py-1.5 pr-3 pl-3 ${added ? "bg-lime/25" : ""}`}>
        <p className="font-semibold">
          {onShow === undefined ? (
            title
          ) : (
            <button type="button" onClick={onShow} title="Show these rows in the grid" className="nb-focus text-left underline decoration-pencil underline-offset-2 hover:bg-lime/30">
              {title}
            </button>
          )}
          <span className="ml-2 text-xs font-normal text-pencil">{entry.cells === 0 ? "blank" : `${formatCount(entry.cells)} ${entry.cells === 1 ? "cell" : "cells"}`}</span>
        </p>
        {entry.type === "rows" && entry.preview.length > 0 ? (
          <ul className={`mt-1 space-y-0.5 text-xs ${added ? "" : "text-pencil line-through decoration-1"}`}>
            {entry.preview.map((row) => (
              <li key={row.row} className="[overflow-wrap:anywhere]">
                {row.cells.map((cell) => `${cell.address} ${contentText(cell)}`).join(" · ")}
              </li>
            ))}
            {entry.to - entry.from + 1 > entry.preview.length && entry.cells > 0 ? <li className="no-underline">…</li> : null}
          </ul>
        ) : null}
      </td>
    </tr>
  );
}

function NameRows({ names }: { readonly names: readonly NameDiff[] }) {
  return (
    <>
      {names.map((name) => (
        <tr key={`${name.name}|${name.sheet ?? ""}`} className="border-b border-grid align-top">
          <td className="py-1.5 pr-3 pl-3">
            <span className="font-semibold break-words">{name.name}</span>
            <span className="block text-[11px] font-bold text-pencil uppercase">
              {name.before === undefined ? "Added" : name.after === undefined ? "Removed" : "Changed"}
              {name.sheet === undefined ? "" : ` · ${name.sheet} only`}
              {name.hidden ? " · Hidden" : ""}
            </span>
          </td>
          <td className="py-1.5 pr-3">
            <Content text={name.before ?? ""} result={undefined} tone="before" />
          </td>
          <td className="py-1.5 pr-3">
            <Content text={name.after ?? ""} result={undefined} tone="after" />
          </td>
        </tr>
      ))}
    </>
  );
}

/** The tabs of both versions side by side, by place; a place with another name in the second version is marked. */
function TabRows({ order }: { readonly order: TabOrder }) {
  return (
    <>
      {Array.from({ length: Math.max(order.before.length, order.after.length) }, (_, i) => {
        const before = order.before[i] ?? "";
        const after = order.after[i] ?? "";
        return (
          <tr key={i} className="border-b border-grid align-top">
            <td className="py-1.5 pr-3 pl-3 font-semibold tabular-nums">Tab {i + 1}</td>
            <td className="py-1.5 pr-3 [overflow-wrap:anywhere]">{before === "" ? <span className="text-pencil">none</span> : before}</td>
            <td className="py-1.5 pr-3 [overflow-wrap:anywhere]">
              {after === "" ? <span className="text-pencil">none</span> : <span className={before === after ? "" : "bg-lime/40 px-0.5 font-semibold"}>{after}</span>}
            </td>
          </tr>
        );
      })}
    </>
  );
}

/**
 * The two-file diff: the workbook in this tab against another file, sheet by sheet. Before on the left, after on the
 * right; what went is struck through, what came is marked. Cells of the open workbook link back to the grid.
 */
export default function DiffView({ diff, openSide, editCount, busy, onSwap, onCompareAgain, onClose, onShowCell }: Props) {
  const firstChanged = diff.sheets.find((sheet) => sheet.status !== "same" || sheet.before !== sheet.after);
  const [chosen, setSelected] = useState<string>(
    firstChanged !== undefined ? sheetLabel(firstChanged) : diff.names.length > 0 ? NAMES : diff.tabOrder !== undefined ? TABS : diff.sheets[0] ? sheetLabel(diff.sheets[0]) : NAMES,
  );
  const [withResults, setWithResults] = useState(false);
  const [shown, setShown] = useState(PAGE);
  // "Compare again" can bring a report without the part that was chosen: the first sheet shows instead.
  const overview = (chosen === NAMES && (diff.names.length > 0 || diff.sheets.length === 0)) || (chosen === TABS && diff.tabOrder !== undefined);
  const sheet: SheetDiff | undefined = overview ? undefined : (diff.sheets.find((candidate) => sheetLabel(candidate) === chosen) ?? diff.sheets[0]);
  const selected = sheet === undefined ? chosen : sheetLabel(sheet);
  const openName = sheet === undefined ? undefined : openSide === "before" ? sheet.before : sheet.after;
  const entries = (sheet?.entries ?? []).filter((entry) => withResults || entry.type !== "cell" || entry.kind !== "result");
  const results = diff.sheets.reduce((total, candidate) => total + candidate.counts.results, 0);

  const showFor = (entry: DiffEntry): (() => void) | undefined => {
    if (openName === undefined) return undefined;
    if (entry.type === "cell") {
      const content = openSide === "before" ? entry.before : entry.after;
      if (content === undefined) return undefined;
      const address = (openSide === "before" ? entry.at.before : entry.at.after).split(":")[0];
      return () => onShowCell(`${openName}!${address}`);
    }
    const ours = openSide === "before" ? "removed" : "added";
    if (entry.type === "rows" && entry.side === ours && entry.cells > 0) return () => onShowCell(`${openName}!A${entry.from}`);
    return undefined;
  };

  const select = (label: string) => {
    setSelected(label);
    setShown(PAGE);
  };

  return (
    <section aria-label="Comparison of two workbooks" className="flex min-h-0 flex-1 flex-col" data-testid="diff-view">
      <header className="flex flex-wrap items-start gap-x-4 gap-y-2 border-b-2 border-ink px-4 py-3">
        <div className="min-w-0 flex-1">
          <h2 className="ds-display text-xl leading-tight">Compare two workbooks</h2>
          <p className="mt-1 text-xs">
            <span className="font-bold uppercase">Before</span> <span className="break-all">{diff.before}</span>
            <span className="mx-2 text-pencil">→</span>
            <span className="font-bold uppercase">After</span> <span className="break-all">{diff.after}</span>
          </p>
          <p className="mt-1.5 text-sm font-semibold" role="status" data-testid="diff-summary">
            {diffSummary(diff)}
          </p>
          <p className="mt-0.5 text-xs text-pencil">
            Formats, charts, and column widths are not compared.
            {editCount > 0 ? ` The open workbook is compared with your ${formatCount(editCount)} ${editCount === 1 ? "edit" : "edits"}.` : ""}
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <button type="button" onClick={onSwap} className={BUTTON_SMALL} title="Read the comparison the other way round">
            <ArrowLeftRight size={12} aria-hidden /> Swap sides
          </button>
          <button type="button" onClick={onCompareAgain} disabled={busy} className={BUTTON_SMALL} title="Compare with the same file again, after your edits">
            <RefreshCw size={12} aria-hidden /> Compare again
          </button>
          <button type="button" onClick={onClose} className={BUTTON_SMALL}>
            <X size={12} aria-hidden /> Back to the workbook
          </button>
        </div>
      </header>

      <div className="flex min-h-0 flex-1">
        <nav aria-label="Sheets" className="w-60 shrink-0 overflow-y-auto border-r-2 border-ink p-3">
          <h3 className={`${HEADING} mb-1.5`}>Sheets</h3>
          <ul className="space-y-1.5">
            {diff.sheets.map((candidate) => {
              const label = sheetLabel(candidate);
              const active = label === selected;
              const quiet = candidate.status === "same" && candidate.before === candidate.after;
              return (
                <li key={`${candidate.before ?? ""}|${candidate.after ?? ""}`}>
                  <button
                    type="button"
                    aria-current={active ? "true" : undefined}
                    onClick={() => select(label)}
                    className={`nb-focus block w-full border-2 border-ink px-2 py-1.5 text-left text-sm ${active ? "bg-lime" : "bg-paper hover:bg-lime/30"}`}
                  >
                    <span className={`block font-semibold break-words ${candidate.status === "removed" ? "line-through" : ""}`}>{label}</span>
                    <span className={`block text-[11px] font-bold uppercase ${quiet ? "text-pencil" : ""}`}>{sheetStatusText(candidate, withResults)}</span>
                  </button>
                </li>
              );
            })}
            {diff.names.length > 0 ? (
              <li>
                <button
                  type="button"
                  aria-current={selected === NAMES ? "true" : undefined}
                  onClick={() => select(NAMES)}
                  className={`nb-focus block w-full border-2 border-ink px-2 py-1.5 text-left text-sm ${selected === NAMES ? "bg-lime" : "bg-paper hover:bg-lime/30"}`}
                >
                  <span className="block font-semibold">Defined names</span>
                  <span className="block text-[11px] font-bold uppercase">{formatCount(diff.names.length)} {diff.names.length === 1 ? "change" : "changes"}</span>
                </button>
              </li>
            ) : null}
            {diff.tabOrder !== undefined ? (
              <li>
                <button
                  type="button"
                  aria-current={selected === TABS ? "true" : undefined}
                  onClick={() => select(TABS)}
                  className={`nb-focus block w-full border-2 border-ink px-2 py-1.5 text-left text-sm ${selected === TABS ? "bg-lime" : "bg-paper hover:bg-lime/30"}`}
                >
                  <span className="block font-semibold">Tab order</span>
                  <span className="block text-[11px] font-bold uppercase">Changed</span>
                </button>
              </li>
            ) : null}
          </ul>
          {results > 0 ? (
            <label className="mt-3 flex cursor-pointer items-start gap-1.5 text-xs font-semibold">
              <input type="checkbox" checked={withResults} onChange={() => setWithResults((prev) => !prev)} className="mt-0.5 size-3.5 shrink-0 accent-ink" />
              Show {formatCount(results)} recalculated {results === 1 ? "result" : "results"} (same formula, another saved value)
            </label>
          ) : null}
        </nav>

        <div className="min-w-0 flex-1 overflow-auto">
          {sheet === undefined && selected !== NAMES && selected !== TABS ? (
            <p className="p-4 text-sm">Neither file has a sheet.</p>
          ) : sheet !== undefined && (sheet.status === "added" || sheet.status === "removed") ? (
            <p className="p-4 text-sm font-semibold">
              {sheet.status === "added" ? `${diff.after} has this sheet and ${diff.before} does not` : `${diff.before} has this sheet and ${diff.after} does not`}: {formatCount(sheet.cells)}{" "}
              {sheet.cells === 1 ? "cell" : "cells"}.
            </p>
          ) : sheet !== undefined && changeCount(sheet, withResults) === 0 ? (
            <p className="p-4 text-sm font-semibold">
              {sheet.before !== sheet.after ? `Renamed from ${sheet.before ?? ""} to ${sheet.after ?? ""}. ` : ""}
              No changes to values, formulas, or rows.
              {sheet.counts.results > 0 && !withResults ? ` ${formatCount(sheet.counts.results)} formulas saved another result.` : ""}
            </p>
          ) : (
            <table className="w-full border-collapse text-sm">
              <thead className="sticky top-0 z-10 bg-paper">
                <tr className="border-b-2 border-ink text-left">
                  <th scope="col" className={`${HEADING} w-44 py-1.5 pr-3 pl-3`}>
                    Where
                  </th>
                  <th scope="col" className={`${HEADING} py-1.5 pr-3`}>
                    Before · {diff.before}
                  </th>
                  <th scope="col" className={`${HEADING} py-1.5 pr-3`}>
                    After · {diff.after}
                  </th>
                </tr>
              </thead>
              <tbody>
                {selected === TABS && diff.tabOrder !== undefined ? (
                  <TabRows order={diff.tabOrder} />
                ) : sheet === undefined ? (
                  <NameRows names={diff.names} />
                ) : (
                  entries.slice(0, shown).map((entry, i) =>
                    entry.type === "cell" ? (
                      <CellRow key={`c-${entry.at.after}-${i}`} entry={entry} onShow={showFor(entry)} />
                    ) : (
                      <BlockRow key={`${entry.type}-${entry.side}-${i}`} entry={entry} onShow={showFor(entry)} />
                    ),
                  )
                )}
              </tbody>
            </table>
          )}
          {sheet !== undefined && entries.length > shown ? (
            <div className="border-t-2 border-ink p-3">
              <button type="button" onClick={() => setShown((prev) => prev + PAGE)} className={BUTTON_SMALL}>
                Show {formatCount(Math.min(PAGE, entries.length - shown))} more of {formatCount(entries.length)}
              </button>
            </div>
          ) : null}
          {sheet !== undefined && sheet.unlisted > 0 ? (
            <p className="p-3 text-xs text-pencil">
              {formatCount(sheet.unlisted)} more changes on this sheet are counted above but not listed.
            </p>
          ) : null}
        </div>
      </div>
    </section>
  );
}
