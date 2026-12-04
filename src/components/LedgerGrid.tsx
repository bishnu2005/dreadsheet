"use client";

/**
 * The workbook grid, windowed: only the rows and columns around the scroll
 * viewport are mounted (about 120 rows for a 35-row viewport), with spacer
 * rows and columns standing in for the rest, so a 100,000-cell sheet keeps a
 * few thousand DOM nodes. Merged ranges that cross the window edge are drawn
 * clipped to the window.
 *
 * Scrolling to a cell (scan item, rule, trigger, patch) is computed from row
 * and column offsets, so it works for cells that are not mounted. The target
 * cell is marked in red ink (`ds-target`).
 */
import { Check, TriangleAlert } from "lucide-react";
import { type CSSProperties, type KeyboardEvent, memo, type MouseEvent, useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import type { CellKey, TrustLabel, WorkbookCell, WorkbookSheet } from "@/core/contracts";
import { type CellDisplayState, trustDisplay } from "./audit-state";
import { columnIndex, columnLetters, formatScalar, isCellError } from "./format";
import type { Highlight, WorkbookView } from "./types";

/** Excel's grid size; a sheet never draws beyond it. */
const MAX_ROWS = 1_048_576;
const MAX_COLS = 16_384;
/** Rows a browser can scroll through reliably at 24 px each (about 14 million px). */
const MAX_DRAWN_ROWS = 600_000;
const MIN_ROWS = 30;
const MIN_COLS = 8;
const ROW_HEADER_WIDTH = 44;
/** Initial guess for one row's height; replaced by the measured height after the first paint. */
const DEFAULT_ROW_HEIGHT = 24;
/** Rows mounted above and below the viewport. */
const OVERSCAN_ROWS = 40;
/** Columns mounted left and right of the viewport. */
const OVERSCAN_COLS = 6;
/** The window moves in steps of this many rows and columns, so small scrolls do not re-render. */
const WINDOW_STEP = 8;

interface BaseCell {
  readonly key: CellKey;
  readonly text: string;
  readonly numeric: boolean;
  readonly formula: boolean;
  readonly error: boolean;
  readonly label?: TrustLabel;
  readonly input: boolean;
  readonly noOracleValue: boolean;
}

interface Merge {
  readonly r1: number;
  readonly c1: number;
  readonly r2: number;
  readonly c2: number;
  /** A1 address of the top-left cell, which holds the merged value. */
  readonly master: string;
}

interface Layout {
  readonly rows: number;
  readonly cols: number;
  readonly usedRows: number;
  readonly usedCols: number;
  readonly widths: readonly number[];
  /** `offsets[c]` = left edge of column c (0-based) from the first data column; `offsets[cols]` = total width. */
  readonly offsets: readonly number[];
  readonly merges: readonly Merge[];
  /** `${row}:${col}` (1-based) of every cell inside a merge -> its merge. */
  readonly mergeAt: ReadonlyMap<string, Merge>;
}

interface Window {
  readonly r0: number;
  readonly r1: number;
  readonly c0: number;
  readonly c1: number;
}

/** A one-shot request to bring a cell into view; `nonce` makes repeated requests for one cell distinct. */
export interface ScrollRequest {
  readonly key: CellKey;
  readonly nonce: number;
}

function parseA1(address: string): { row: number; col: number } | undefined {
  const match = /^([A-Z]{1,3})(\d+)$/.exec(address);
  return match === null ? undefined : { row: Number(match[2]), col: columnIndex(match[1]) + 1 };
}

function prefersReducedMotion(): boolean {
  return typeof window !== "undefined" && window.matchMedia("(prefers-reduced-motion: reduce)").matches;
}

function buildBase(sheet: WorkbookSheet, view: WorkbookView): Map<string, BaseCell> {
  const base = new Map<string, BaseCell>();
  for (const cell of sheet.cells) {
    const key: CellKey = `${sheet.name}!${cell.ref.address}`;
    const entry = view.trust.get(key);
    const useEngine = cell.formula !== undefined && cell.cached === undefined && entry?.engineValue !== undefined;
    const value = useEngine ? entry?.engineValue : cell.cached;
    base.set(cell.ref.address, {
      key,
      text: cell.readError !== undefined ? "#READ" : formatScalar(value, cell.numFmt),
      numeric: typeof value === "number",
      formula: cell.formula !== undefined,
      error: isCellError(value),
      ...(entry === undefined ? {} : { label: entry.label }),
      input: view.inputByKey.has(key),
      noOracleValue: useEngine,
    });
  }
  return base;
}

const STATE_TITLE: Readonly<Record<Exclude<CellDisplayState, "real">, string>> = {
  whatIf: "Test value",
  chain: "Under the test values",
  broken: "Breaks under the test values",
  fixed: "Fixed: under the test values the fixed formula gives",
};

/** Hover text, built only for mounted cells. */
function titleOf(
  view: WorkbookView,
  key: CellKey,
  cell: WorkbookCell | undefined,
  state: CellDisplayState | undefined,
  shown: string | undefined,
  real: string | undefined,
): string {
  const parts: string[] = [key];
  if (state !== undefined && state !== "real" && shown !== undefined) parts.push(`${STATE_TITLE[state]}: ${shown} (your value: ${real ?? ""})`);
  if (cell?.formula !== undefined) parts.push(`=${cell.formula}`);
  const entry = view.trust.get(key);
  if (entry !== undefined && (state === undefined || state === "real")) parts.push(`${trustDisplay(entry.label)}: ${entry.reason}`);
  if (view.inputByKey.has(key)) parts.push("Input: DreadSheet varies this number in tests");
  return parts.join("\n");
}

function buildLayout(sheet: WorkbookSheet, base: ReadonlyMap<string, BaseCell>): Layout {
  let usedRows = 0;
  let usedCols = 0;
  for (const cell of sheet.cells) {
    usedRows = Math.max(usedRows, cell.ref.row);
    usedCols = Math.max(usedCols, cell.ref.col);
  }
  const merges: Merge[] = [];
  for (const text of sheet.merges) {
    const [from, to] = text.replace(/\$/g, "").toUpperCase().split(":");
    const start = parseA1(from ?? "");
    const end = parseA1(to ?? from ?? "");
    if (start === undefined || end === undefined) continue;
    const r1 = Math.min(start.row, end.row);
    const c1 = Math.min(start.col, end.col);
    const r2 = Math.max(start.row, end.row);
    const c2 = Math.max(start.col, end.col);
    usedRows = Math.max(usedRows, r2);
    usedCols = Math.max(usedCols, c2);
    merges.push({ r1, c1, r2, c2, master: `${columnLetters(c1 - 1)}${r1}` });
  }
  const rows = Math.min(MAX_ROWS, MAX_DRAWN_ROWS, Math.max(MIN_ROWS, usedRows + 4));
  const cols = Math.min(MAX_COLS, Math.max(MIN_COLS, usedCols + 2));
  const mergeAt = new Map<string, Merge>();
  for (const merge of merges) {
    if (merge.r1 > rows || merge.c1 > cols) continue;
    for (let row = merge.r1; row <= Math.min(merge.r2, rows); row++) {
      for (let col = merge.c1; col <= Math.min(merge.c2, cols); col++) mergeAt.set(`${row}:${col}`, merge);
    }
  }
  const longest = new Array<number>(cols).fill(0);
  for (const [address, cell] of base) {
    const at = parseA1(address);
    if (at === undefined || at.col > cols) continue;
    const merge = mergeAt.get(`${at.row}:${at.col}`);
    const span = merge === undefined ? 1 : merge.c2 - merge.c1 + 1;
    longest[at.col - 1] = Math.max(longest[at.col - 1], Math.ceil(cell.text.length / span));
  }
  const widths = longest.map((length) => Math.max(72, Math.min(240, Math.round(length * 7.4 + 18))));
  const offsets = [0];
  for (const width of widths) offsets.push(offsets[offsets.length - 1] + width);
  return { rows, cols, usedRows, usedCols, widths, offsets, merges, mergeAt };
}

/** Last index `i` with `offsets[i] <= x` (column under pixel `x`), clamped to `[0, count - 1]`. */
function columnAt(offsets: readonly number[], x: number, count: number): number {
  let lo = 0;
  let hi = count - 1;
  while (lo < hi) {
    const mid = (lo + hi + 1) >>> 1;
    if (offsets[mid] <= x) lo = mid;
    else hi = mid - 1;
  }
  return lo;
}

interface CellProps {
  readonly cellKey: CellKey;
  readonly base: BaseCell | undefined;
  readonly title: string;
  readonly selected: boolean;
  readonly target: boolean;
  readonly chainStep: number;
  readonly muted: boolean;
  readonly overlay: string | undefined;
  readonly state: CellDisplayState | undefined;
  readonly flicker: number;
  readonly rowSpan: number;
  readonly colSpan: number;
}

const GridCell = memo(function GridCell(props: CellProps) {
  const { base, chainStep, overlay, state } = props;
  const inChain = chainStep >= 0;
  const classes = ["relative h-6 overflow-hidden border border-grid px-1.5 text-[13px] leading-6 whitespace-nowrap text-ellipsis"];
  if (base?.numeric === true || (overlay !== undefined && /^-?[\d.,$%€£() ]+$/.test(overlay))) classes.push("text-right tabular-nums");
  if (base?.label === "Unsupported") classes.push("ds-hatch-unsupported");
  else if (base?.label === "Divergent") classes.push("ds-hatch-divergent");
  if (base?.input === true) classes.push("ds-input");
  if (state === "whatIf") classes.push("ds-whatif");
  else if (state === "chain") classes.push("ds-chain");
  else if (state === "broken") classes.push("ds-broken", "ds-bleed");
  else if (state === "fixed") classes.push("ds-fixed");
  // Structural-scan findings mark their cells in red ink; a muted (intentional) finding in pencil.
  else if (inChain) classes.push(props.muted ? "ds-chain-muted" : "ds-bleed");
  else if (props.flicker >= 0) classes.push("ds-flicker");
  if (base?.noOracleValue === true) classes.push("italic text-pencil");
  if (base?.error === true && !inChain) classes.push("font-semibold");
  if (props.selected) classes.push("ds-selected");
  // The red jump marker would make a test value or a fixed cell look broken; those keep their own style.
  if (props.target && state !== "whatIf" && state !== "chain" && state !== "fixed") classes.push("ds-target");
  const style: CSSProperties | undefined = inChain
    ? ({ "--ds-chain-step": chainStep } as CSSProperties)
    : props.flicker >= 0
      ? ({ "--ds-flicker-offset": props.flicker % 6 } as CSSProperties)
      : undefined;
  return (
    <td
      data-key={props.cellKey}
      rowSpan={props.rowSpan > 1 ? props.rowSpan : undefined}
      colSpan={props.colSpan > 1 ? props.colSpan : undefined}
      title={props.title}
      aria-selected={props.selected}
      className={classes.join(" ")}
      style={style}
    >
      {base?.input === true && state !== "whatIf" ? (
        <span className="ds-condensed pointer-events-none absolute top-0 left-0.5 text-[8px] leading-none text-pencil" aria-hidden>
          IN
        </span>
      ) : null}
      {state === "whatIf" ? <span className="ds-state-tag text-pencil">what-if</span> : null}
      {state === "fixed" ? <span className="ds-state-tag">fixed</span> : null}
      {state === "broken" ? <TriangleAlert size={11} className="mr-1 inline-block align-[-1px]" aria-label="Breaks" /> : null}
      {state === "fixed" ? <Check size={11} className="mr-1 inline-block align-[-1px]" aria-label="Fixed" /> : null}
      {overlay ?? base?.text ?? ""}
    </td>
  );
});

interface Props {
  readonly sheet: WorkbookSheet;
  readonly view: WorkbookView;
  readonly selected: CellKey | undefined;
  readonly onSelect: (key: CellKey) => void;
  readonly highlight: Highlight;
  readonly fuzzing: boolean;
  /** The cell the analyst jumped to from an inspector item; drawn in red ink. */
  readonly target: CellKey | undefined;
  /** Scroll this cell into the middle of the viewport, smoothly unless reduced motion is on. */
  readonly scrollRequest: ScrollRequest | undefined;
  readonly onScrollHandled: (nonce: number) => void;
}

export default function LedgerGrid({ sheet, view, selected, onSelect, highlight, fuzzing, target, scrollRequest, onScrollHandled }: Props) {
  const scrollRef = useRef<HTMLDivElement>(null);
  const bodyRef = useRef<HTMLTableSectionElement>(null);
  const base = useMemo(() => buildBase(sheet, view), [sheet, view]);
  const layout = useMemo(() => buildLayout(sheet, base), [sheet, base]);
  const cellsByAddress = useMemo(() => new Map(sheet.cells.map((cell) => [cell.ref.address, cell])), [sheet]);
  const inputOrder = useMemo(() => {
    const order = new Map<string, number>();
    let i = 0;
    for (const cell of sheet.cells) if (view.inputByKey.has(`${sheet.name}!${cell.ref.address}`)) order.set(cell.ref.address, i++);
    return order;
  }, [sheet, view]);

  const [rowHeight, setRowHeight] = useState(DEFAULT_ROW_HEIGHT);
  const [viewport, setViewport] = useState({ top: 0, left: 0, width: 1200, height: 800 });

  const windowFor = useCallback(
    (top: number, left: number, width: number, height: number): Window => {
      // Offsets past the end of this sheet (a scroll position left over from a longer sheet) clamp to its last page.
      const visibleRows = Math.max(1, Math.ceil(height / rowHeight));
      const topRow = Math.min(Math.floor(Math.max(0, top) / rowHeight), Math.max(0, layout.rows - visibleRows));
      const firstRow = topRow - OVERSCAN_ROWS;
      const lastRow = topRow + visibleRows + OVERSCAN_ROWS;
      const r0 = Math.max(1, Math.floor(firstRow / WINDOW_STEP) * WINDOW_STEP + 1);
      const r1 = Math.min(layout.rows, Math.ceil(lastRow / WINDOW_STEP) * WINDOW_STEP);
      const leftCol = columnAt(layout.offsets, Math.max(0, left - ROW_HEADER_WIDTH), layout.cols);
      const rightCol = columnAt(layout.offsets, Math.max(0, left + width - ROW_HEADER_WIDTH), layout.cols);
      const firstCol = leftCol - OVERSCAN_COLS;
      const lastCol = rightCol + 1 + OVERSCAN_COLS;
      const c0 = Math.max(1, Math.floor(firstCol / WINDOW_STEP) * WINDOW_STEP + 1);
      const c1 = Math.min(layout.cols, Math.ceil(lastCol / WINDOW_STEP) * WINDOW_STEP);
      return { r0: Math.min(r0, layout.rows), r1: Math.max(Math.min(r0, layout.rows), r1), c0: Math.min(c0, layout.cols), c1: Math.max(Math.min(c0, layout.cols), c1) };
    },
    [layout, rowHeight],
  );
  const win = windowFor(viewport.top, viewport.left, viewport.width, viewport.height);
  const winKey = `${win.r0}:${win.r1}:${win.c0}:${win.c1}`;

  const measure = useCallback(() => {
    const element = scrollRef.current;
    if (element === null) return;
    setViewport((prev) => {
      const next = { top: element.scrollTop, left: element.scrollLeft, width: element.clientWidth, height: element.clientHeight };
      const before = windowFor(prev.top, prev.left, prev.width, prev.height);
      const after = windowFor(next.top, next.left, next.width, next.height);
      const same = before.r0 === after.r0 && before.r1 === after.r1 && before.c0 === after.c0 && before.c1 === after.c1;
      return same && prev.width === next.width && prev.height === next.height ? prev : next;
    });
  }, [windowFor]);

  useLayoutEffect(() => {
    measure();
    const element = scrollRef.current;
    if (element === null || typeof ResizeObserver === "undefined") return;
    const observer = new ResizeObserver(() => measure());
    observer.observe(element);
    return () => observer.disconnect();
  }, [measure]);

  // Each sheet keeps its own scroll position, as in Excel; a sheet seen for the first time opens at A1.
  // Positions are recorded on every scroll, because by the time a sheet switch commits the browser
  // may already have clamped the old offset to the new sheet's height. A pending jump to a cell
  // scrolls after this (layout effects run before effects).
  const positions = useRef(new Map<string, { top: number; left: number }>());
  const sheetKey = `${view.model.sha256}:${sheet.name}`;
  const currentSheetKey = useRef(sheetKey);
  const measureRef = useRef(measure);
  useLayoutEffect(() => {
    measureRef.current = measure;
  });
  useLayoutEffect(() => {
    currentSheetKey.current = sheetKey;
    const element = scrollRef.current;
    if (element === null) return;
    const saved = positions.current.get(sheetKey) ?? { top: 0, left: 0 };
    element.scrollTo({ top: saved.top, left: saved.left });
    measureRef.current();
  }, [sheetKey]);

  const onScroll = () => {
    const element = scrollRef.current;
    if (element !== null) positions.current.set(currentSheetKey.current, { top: element.scrollTop, left: element.scrollLeft });
    measure();
  };

  // Real row height (borders included), so spacer rows add up to the rows they replace.
  useLayoutEffect(() => {
    const row = bodyRef.current?.querySelector<HTMLTableRowElement>("tr[data-row]");
    const height = row?.getBoundingClientRect().height;
    if (height !== undefined && height > 0 && Math.abs(height - rowHeight) > 0.25) setRowHeight(height);
  }, [winKey, rowHeight]);

  const cellBox = useCallback(
    (key: CellKey): { top: number; left: number; width: number } | undefined => {
      const bang = key.lastIndexOf("!");
      if (key.slice(0, bang) !== sheet.name) return undefined;
      const at = parseA1(key.slice(bang + 1));
      if (at === undefined || at.row > layout.rows || at.col > layout.cols) return undefined;
      return {
        top: (at.row - 1) * rowHeight,
        left: ROW_HEADER_WIDTH + layout.offsets[at.col - 1],
        width: layout.widths[at.col - 1],
      };
    },
    [layout, rowHeight, sheet.name],
  );

  // One-shot scroll to an inspector target: centered, smooth unless reduced motion is on.
  const requestNonce = scrollRequest?.nonce;
  const requestKey = scrollRequest?.key;
  useEffect(() => {
    if (requestNonce === undefined || requestKey === undefined) return;
    const element = scrollRef.current;
    const box = cellBox(requestKey);
    if (element === null || box === undefined) return;
    const header = rowHeight;
    element.scrollTo({
      top: Math.max(0, box.top + header - (element.clientHeight - rowHeight) / 2),
      left: Math.max(0, box.left - (element.clientWidth - box.width) / 2),
      behavior: prefersReducedMotion() ? "auto" : "smooth",
    });
    onScrollHandled(requestNonce);
  }, [requestNonce, requestKey, cellBox, rowHeight, onScrollHandled]);

  /** Keeps the selected cell visible after keyboard moves. */
  const ensureVisible = useCallback(
    (key: CellKey) => {
      const element = scrollRef.current;
      const box = cellBox(key);
      if (element === null || box === undefined) return;
      const top = box.top + rowHeight;
      let nextTop = element.scrollTop;
      if (top < element.scrollTop + rowHeight) nextTop = top - rowHeight;
      else if (top + rowHeight > element.scrollTop + element.clientHeight) nextTop = top + rowHeight - element.clientHeight;
      let nextLeft = element.scrollLeft;
      if (box.left < element.scrollLeft + ROW_HEADER_WIDTH) nextLeft = box.left - ROW_HEADER_WIDTH;
      else if (box.left + box.width > element.scrollLeft + element.clientWidth) nextLeft = box.left + box.width - element.clientWidth;
      if (nextTop !== element.scrollTop || nextLeft !== element.scrollLeft) element.scrollTo({ top: nextTop, left: nextLeft });
    },
    [cellBox, rowHeight],
  );

  const onClick = (event: MouseEvent<HTMLTableSectionElement>) => {
    const cell = (event.target as HTMLElement).closest<HTMLElement>("td[data-key]");
    const key = cell?.dataset.key;
    if (key !== undefined && key.includes("!")) onSelect(key as CellKey);
  };

  const onKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    const moves: Record<string, [number, number]> = {
      ArrowUp: [-1, 0],
      ArrowDown: [1, 0],
      ArrowLeft: [0, -1],
      ArrowRight: [0, 1],
    };
    const move = moves[event.key];
    if (move === undefined || selected === undefined) return;
    const bang = selected.lastIndexOf("!");
    if (selected.slice(0, bang) !== sheet.name) return;
    const at = parseA1(selected.slice(bang + 1));
    if (at === undefined) return;
    event.preventDefault();
    const row = Math.max(1, Math.min(layout.rows, at.row + move[0]));
    const col = Math.max(1, Math.min(layout.cols, at.col + move[1]));
    const next: CellKey = `${sheet.name}!${columnLetters(col - 1)}${row}`;
    onSelect(next);
    ensureVisible(next);
  };

  const rowNumbers: number[] = [];
  for (let row = win.r0; row <= win.r1; row++) rowNumbers.push(row);
  const colIndexes: number[] = [];
  for (let col = win.c0; col <= win.c1; col++) colIndexes.push(col - 1);
  const topPad = (win.r0 - 1) * rowHeight;
  const bottomPad = (layout.rows - win.r1) * rowHeight;
  const leftPad = layout.offsets[win.c0 - 1];
  const rightPad = layout.offsets[layout.cols] - layout.offsets[win.c1];
  const spanAll = colIndexes.length + 1 + (leftPad > 0 ? 1 : 0) + (rightPad > 0 ? 1 : 0);
  const truncated = layout.usedRows > layout.rows || layout.usedCols > layout.cols;
  const bang = selected?.lastIndexOf("!") ?? -1;
  const selectedAt =
    selected !== undefined && selected.slice(0, bang) === sheet.name ? parseA1(selected.slice(bang + 1)) : undefined;

  return (
    <div
      ref={scrollRef}
      tabIndex={0}
      onKeyDown={onKeyDown}
      onScroll={onScroll}
      aria-label={`Sheet ${sheet.name}`}
      className="absolute inset-0 overflow-auto focus-visible:outline-2 focus-visible:-outline-offset-2 focus-visible:outline-ink"
    >
      <table
        className="table-fixed border-collapse select-none"
        style={{ width: ROW_HEADER_WIDTH + layout.offsets[layout.cols] }}
        role="grid"
        aria-readonly
        aria-rowcount={layout.rows + 1}
        aria-colcount={layout.cols + 1}
      >
        <colgroup>
          <col style={{ width: ROW_HEADER_WIDTH }} />
          {leftPad > 0 ? <col style={{ width: leftPad }} /> : null}
          {colIndexes.map((col) => (
            <col key={col} style={{ width: layout.widths[col] }} />
          ))}
          {rightPad > 0 ? <col style={{ width: rightPad }} /> : null}
        </colgroup>
        <thead>
          <tr>
            <th className="sticky top-0 left-0 z-20 h-6 border border-grid bg-paper" aria-label="Corner" />
            {leftPad > 0 ? <th className="sticky top-0 z-10 h-6 bg-paper" aria-hidden /> : null}
            {colIndexes.map((col) => (
              <th
                key={col}
                scope="col"
                aria-colindex={col + 2}
                className={`ds-condensed sticky top-0 z-10 h-6 border border-grid text-[11px] font-semibold ${
                  selectedAt?.col === col + 1 ? "bg-lime text-ink" : "bg-paper text-pencil"
                }`}
              >
                {columnLetters(col)}
              </th>
            ))}
            {rightPad > 0 ? <th className="sticky top-0 z-10 h-6 bg-paper" aria-hidden /> : null}
          </tr>
        </thead>
        <tbody ref={bodyRef} onClick={onClick}>
          {topPad > 0 ? (
            <tr aria-hidden style={{ height: topPad }}>
              <td colSpan={spanAll} className="p-0" />
            </tr>
          ) : null}
          {rowNumbers.map((row) => (
            <tr key={row} data-row={row} aria-rowindex={row + 1}>
              <th
                scope="row"
                className={`ds-condensed sticky left-0 z-10 h-6 border border-grid px-1 text-right text-[11px] font-semibold tabular-nums ${
                  selectedAt?.row === row ? "bg-lime text-ink" : "bg-paper text-pencil"
                }`}
              >
                {row}
              </th>
              {leftPad > 0 ? <td className="p-0" aria-hidden /> : null}
              {colIndexes.map((col) => {
                const merge = layout.mergeAt.get(`${row}:${col + 1}`);
                let rowSpan = 1;
                let colSpan = 1;
                let address = `${columnLetters(col)}${row}`;
                if (merge !== undefined) {
                  // Drawn once, at its top-left corner inside the window, clipped to the window.
                  const anchorRow = Math.max(merge.r1, win.r0);
                  const anchorCol = Math.max(merge.c1, win.c0);
                  if (row !== anchorRow || col + 1 !== anchorCol) return null;
                  rowSpan = Math.min(merge.r2, win.r1) - anchorRow + 1;
                  colSpan = Math.min(merge.c2, win.c1) - anchorCol + 1;
                  address = merge.master;
                }
                const key: CellKey = `${sheet.name}!${address}`;
                const cell = base.get(address);
                const state = highlight.states.get(key);
                const overlay = highlight.overlay.get(key);
                return (
                  <GridCell
                    key={col}
                    cellKey={key}
                    base={cell}
                    title={titleOf(view, key, cellsByAddress.get(address), state, overlay, cell?.text)}
                    selected={key === selected}
                    target={key === target}
                    chainStep={highlight.chain.get(key) ?? -1}
                    muted={highlight.muted}
                    overlay={overlay}
                    state={state}
                    flicker={fuzzing && cell?.input === true ? (inputOrder.get(address) ?? 0) : -1}
                    rowSpan={rowSpan}
                    colSpan={colSpan}
                  />
                );
              })}
              {rightPad > 0 ? <td className="p-0" aria-hidden /> : null}
            </tr>
          ))}
          {bottomPad > 0 ? (
            <tr aria-hidden style={{ height: bottomPad }}>
              <td colSpan={spanAll} className="p-0" />
            </tr>
          ) : null}
        </tbody>
      </table>
      {truncated ? (
        <p className="sticky left-0 px-3 py-2 text-xs text-pencil">
          Showing rows 1 to {layout.rows.toLocaleString("en-US")} and columns A to {columnLetters(layout.cols - 1)} of this sheet.
        </p>
      ) : null}
    </div>
  );
}
