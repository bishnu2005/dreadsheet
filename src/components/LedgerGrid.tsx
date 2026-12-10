"use client";

/**
 * The workbook grid, windowed in both directions: only the rows and columns
 * around the viewport are mounted (about 120 rows by 20 columns), with
 * spacer rows and columns standing in for the rest, so a 500,000-cell sheet
 * keeps the same few thousand DOM nodes as a 50-cell one. Cells are decoded
 * from the compact `WorkbookView` only when mounted.
 *
 * It behaves like Excel's grid: click, shift-click, and drag select; arrows,
 * Tab, Enter, Home/End, Page Up/Down, and Ctrl+arrows move; F2, a double
 * click, or typing edits in place (Enter commits and moves down, Tab right,
 * Escape cancels); Delete clears; Ctrl+C / Ctrl+V copy and paste (formulas
 * shift like Excel's); Ctrl+Z / Ctrl+Y undo and redo; column edges drag to
 * resize and double-click to fit. Each sheet keeps its own scroll position.
 */
import { Check, TriangleAlert } from "lucide-react";
import {
  type ClipboardEvent,
  type CSSProperties,
  type KeyboardEvent,
  memo,
  type MouseEvent as ReactMouseEvent,
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import type { CellKey, TrustLabel } from "@/core/contracts";
import { translateFormula } from "@/core/patch-family";
import type { CellInput } from "@/worker/protocol";
import { type CellDisplayState, trustDisplay } from "./audit-state";
import { columnIndex, columnLetters, formatScalar, isCellError, splitKey } from "./format";
import type { Highlight } from "./types";
import { contentText, sampleTextLengths, type ViewCell, type WorkbookView } from "./workbook-view";

/** Excel's grid size; a sheet never draws beyond it. */
const MAX_ROWS = 1_048_576;
const MAX_COLS = 16_384;
/** Rows a browser can scroll through reliably at 24 px each (about 14 million px). */
const MAX_DRAWN_ROWS = 600_000;
const MIN_ROWS = 40;
const MIN_COLS = 12;
/** Empty rows and columns drawn past the data, room to type into. */
const SPARE_ROWS = 60;
const SPARE_COLS = 6;
const ROW_HEADER_WIDTH = 52;
/** Initial guess for one row's height; replaced by the measured height after the first paint. */
const DEFAULT_ROW_HEIGHT = 24;
/** Rows mounted above and below the viewport. */
const OVERSCAN_ROWS = 40;
/** Columns mounted left and right of the viewport. */
const OVERSCAN_COLS = 6;
/** The window moves in steps of this many rows and columns, so small scrolls do not re-render. */
const WINDOW_STEP = 8;
const MIN_WIDTH = 28;
const MAX_WIDTH = 640;
/** Rows sampled per sheet to fit column widths (the whole sheet would cost a pass over every cell). */
const WIDTH_SAMPLE_ROWS = 2_000;
/** Most cells one paste may write. */
export const MAX_PASTE_CELLS = 20_000;
const CLIPBOARD_TYPE = "application/x-dreadsheet+json";

export interface Selection {
  /** Where a shift-selection started. */
  readonly anchor: CellKey;
  /** The active cell (the formula bar shows it). */
  readonly active: CellKey;
}

/** A one-shot request to bring a cell into view; `nonce` makes repeated requests for one cell distinct. */
export interface ScrollRequest {
  readonly key: CellKey;
  readonly nonce: number;
}

interface Merge {
  readonly r1: number;
  readonly c1: number;
  readonly r2: number;
  readonly c2: number;
  /** A1 address of the top-left cell, which holds the merged value. */
  readonly master: string;
}

interface Window {
  readonly r0: number;
  readonly r1: number;
  readonly c0: number;
  readonly c1: number;
}

function parseA1(address: string): { row: number; col: number } | undefined {
  const match = /^([A-Z]{1,3})(\d+)$/.exec(address);
  return match === null ? undefined : { row: Number(match[2]), col: columnIndex(match[1]) + 1 };
}

function prefersReducedMotion(): boolean {
  return typeof window !== "undefined" && window.matchMedia("(prefers-reduced-motion: reduce)").matches;
}

/** Excel character units to pixels (Calibri 11: 7 px per character plus padding). */
function excelWidth(units: number): number {
  return Math.round(units * 7 + 5);
}

/** The text of a cell as the grid shows it. */
export function shownText(cell: ViewCell | undefined): string {
  if (cell === undefined) return "";
  if (cell.readError) return "#READ";
  return formatScalar(cell.value, cell.numFmt);
}

const STATE_TITLE: Readonly<Record<Exclude<CellDisplayState, "real">, string>> = {
  whatIf: "Test value",
  chain: "Under the test values",
  broken: "Breaks under the test values",
  fixed: "Fixed: under the test values the fixed formula gives",
};

/** Hover text, built only for mounted cells. */
function titleOf(view: WorkbookView, key: CellKey, cell: ViewCell | undefined, state: CellDisplayState | undefined, shown: string | undefined): string {
  const parts: string[] = [key];
  const label = view.labelOf(key);
  if (label !== "") parts[0] = `${key} · ${label}`;
  if (state !== undefined && state !== "real" && shown !== undefined) parts.push(`${STATE_TITLE[state]}: ${shown} (your value: ${shownText(cell)})`);
  if (cell?.formula !== undefined) parts.push(`=${cell.formula}`);
  if (cell?.edited === true) parts.push("You edited this cell.");
  else if (cell?.recalculated === true) parts.push("Recalculated after your edit; Excel has not computed this value.");
  else if (cell?.label !== undefined && (state === undefined || state === "real")) {
    const entry = view.trust(key);
    parts.push(`${trustDisplay(cell.label)}${entry === undefined ? "" : `: ${entry.reason}`}`);
  }
  if (cell?.input === true) parts.push("Input: DreadSheet varies this number in tests");
  return parts.join("\n");
}

interface CellProps {
  readonly cellKey: CellKey;
  readonly text: string;
  readonly numeric: boolean;
  readonly error: boolean;
  readonly label: TrustLabel | undefined;
  readonly input: boolean;
  readonly engineValue: boolean;
  readonly edited: boolean;
  readonly title: string;
  readonly selected: boolean;
  readonly inRange: boolean;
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
  const { chainStep, overlay, state } = props;
  const inChain = chainStep >= 0;
  const classes = ["relative h-6 overflow-hidden border border-grid px-1.5 text-[13px] leading-6 whitespace-nowrap text-ellipsis"];
  if (props.numeric || (overlay !== undefined && /^-?[\d.,$%€£() ]+$/.test(overlay))) classes.push("text-right tabular-nums");
  if (props.label === "Unsupported") classes.push("ds-hatch-unsupported");
  else if (props.label === "Divergent") classes.push("ds-hatch-divergent");
  if (props.input) classes.push("ds-input");
  if (state === "whatIf") classes.push("ds-whatif");
  else if (state === "chain") classes.push("ds-chain");
  else if (state === "broken") classes.push("ds-broken", "ds-bleed");
  else if (state === "fixed") classes.push("ds-fixed");
  // Structural-scan findings mark their cells in red ink; a muted (intentional) finding in pencil.
  else if (inChain) classes.push(props.muted ? "ds-chain-muted" : "ds-bleed");
  else if (props.flicker >= 0) classes.push("ds-flicker");
  if (props.engineValue) classes.push("italic text-pencil");
  if (props.edited) classes.push("ds-edited");
  if (props.error && !inChain) classes.push("font-semibold");
  if (props.inRange && !props.selected) classes.push("ds-range");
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
      {props.input && state !== "whatIf" ? (
        <span className="ds-condensed pointer-events-none absolute top-0 left-0.5 text-[8px] leading-none text-pencil" aria-hidden>
          IN
        </span>
      ) : null}
      {state === "whatIf" ? <span className="ds-state-tag text-pencil">what-if</span> : null}
      {state === "fixed" ? <span className="ds-state-tag">fixed</span> : null}
      {state === "broken" ? <TriangleAlert size={11} className="mr-1 inline-block align-[-1px]" aria-label="Breaks" /> : null}
      {state === "fixed" ? <Check size={11} className="mr-1 inline-block align-[-1px]" aria-label="Fixed" /> : null}
      {overlay ?? props.text}
    </td>
  );
});

/** Copied cells, for a paste inside DreadSheet that shifts formulas like Excel. */
interface ClipboardCells {
  readonly rows: number;
  readonly cols: number;
  /** Row-major; a formula keeps its leading "=". */
  readonly cells: readonly string[];
  readonly origin: { readonly row: number; readonly col: number };
}

interface Props {
  readonly view: WorkbookView;
  readonly sheetIndex: number;
  readonly selection: Selection | undefined;
  readonly onSelect: (selection: Selection) => void;
  readonly highlight: Highlight;
  readonly fuzzing: boolean;
  /** The cell the analyst jumped to from an inspector item; drawn in red ink. */
  readonly target: CellKey | undefined;
  /** Scroll this cell into the middle of the viewport, smoothly unless reduced motion is on. */
  readonly scrollRequest: ScrollRequest | undefined;
  readonly onScrollHandled: (nonce: number) => void;
  /** Scroll positions per sheet name, kept by the workspace so they survive tab switches. */
  readonly scrollMemory: Map<string, { top: number; left: number }>;
  /** Column widths the analyst set, per sheet name, in pixels. */
  readonly widths: ReadonlyMap<string, ReadonlyMap<number, number>>;
  readonly onResize: (sheet: string, col: number, width: number) => void;
  /** Why editing is locked right now; `undefined` when the grid accepts edits. */
  readonly editBlocked: string | undefined;
  readonly onEdit: (inputs: readonly CellInput[]) => void;
  readonly onUndo: () => void;
  readonly onRedo: () => void;
  /** Shown when an edit is refused (locked grid, oversized paste). */
  readonly onNotice: (text: string) => void;
}

export default function LedgerGrid(props: Props) {
  const { view, sheetIndex, selection, onSelect, highlight, fuzzing, target, scrollRequest, onScrollHandled, scrollMemory } = props;
  const sheet = view.sheets[sheetIndex];
  const scrollRef = useRef<HTMLDivElement>(null);
  const bodyRef = useRef<HTMLTableSectionElement>(null);
  const editorRef = useRef<HTMLInputElement>(null);
  const [rowHeight, setRowHeight] = useState(DEFAULT_ROW_HEIGHT);
  const [viewport, setViewport] = useState({ top: 0, left: 0, width: 1200, height: 800 });
  const [editing, setEditing] = useState<{ key: CellKey; text: string } | undefined>();
  // The edit session as of the last keystroke; cleared at once on commit so a blur that follows
  // an Enter does not write the cell twice.
  const session = useRef<{ key: CellKey; text: string } | undefined>(undefined);
  const dragging = useRef(false);

  const extent = useMemo(() => view.extent(sheetIndex), [view, sheetIndex]);
  const merges = useMemo((): Merge[] => {
    const found: Merge[] = [];
    for (const text of sheet.merges) {
      const [from, to] = text.replace(/\$/g, "").toUpperCase().split(":");
      const start = parseA1(from ?? "");
      const end = parseA1(to ?? from ?? "");
      if (start === undefined || end === undefined) continue;
      const r1 = Math.min(start.row, end.row);
      const c1 = Math.min(start.col, end.col);
      found.push({ r1, c1, r2: Math.max(start.row, end.row), c2: Math.max(start.col, end.col), master: `${columnLetters(c1 - 1)}${r1}` });
    }
    return found;
  }, [sheet]);
  const usedRows = Math.max(extent.rows, ...merges.map((merge) => merge.r2));
  const usedCols = Math.max(extent.cols, ...merges.map((merge) => merge.c2));
  const rows = Math.min(MAX_ROWS, MAX_DRAWN_ROWS, Math.max(MIN_ROWS, usedRows + SPARE_ROWS));
  const cols = Math.min(MAX_COLS, Math.max(MIN_COLS, usedCols + SPARE_COLS));

  // Column widths: the analyst's, else the file's, else fitted to a sample of the sheet's text.
  // Fitted once per sheet from its first rows; edits do not refit (the analyst can drag a column).
  const snapshot = view.snapshot;
  const fitted = useMemo(() => {
    const longest = sampleTextLengths(snapshot, sheetIndex, WIDTH_SAMPLE_ROWS, cols);
    return longest.map((length) => Math.max(72, Math.min(240, Math.round(length * 7.4 + 18))));
  }, [snapshot, sheetIndex, cols]);
  const custom = props.widths.get(sheet.name);
  const widths = useMemo(() => {
    const out: number[] = [];
    for (let col = 0; col < cols; col++) {
      const set = custom?.get(col + 1);
      const saved = sheet.widths[col];
      out.push(set ?? (saved !== undefined && saved > 0 ? excelWidth(saved) : fitted[col] ?? 72));
    }
    return out;
  }, [cols, custom, sheet, fitted]);
  const offsets = useMemo(() => {
    const out = [0];
    for (const width of widths) out.push(out[out.length - 1] + width);
    return out;
  }, [widths]);

  const windowFor = useCallback(
    (top: number, left: number, width: number, height: number): Window => {
      // Offsets past the end of this sheet (a scroll position left over from a longer sheet) clamp to its last page.
      const visibleRows = Math.max(1, Math.ceil(height / rowHeight));
      const topRow = Math.min(Math.floor(Math.max(0, top) / rowHeight), Math.max(0, rows - visibleRows));
      const r0 = Math.max(1, Math.floor((topRow - OVERSCAN_ROWS) / WINDOW_STEP) * WINDOW_STEP + 1);
      const r1 = Math.min(rows, Math.ceil((topRow + visibleRows + OVERSCAN_ROWS) / WINDOW_STEP) * WINDOW_STEP);
      const columnAt = (x: number): number => {
        let lo = 0;
        let hi = cols - 1;
        while (lo < hi) {
          const mid = (lo + hi + 1) >>> 1;
          if (offsets[mid] <= x) lo = mid;
          else hi = mid - 1;
        }
        return lo;
      };
      const leftCol = columnAt(Math.max(0, left - ROW_HEADER_WIDTH));
      const rightCol = columnAt(Math.max(0, left + width - ROW_HEADER_WIDTH));
      const c0 = Math.max(1, Math.floor((leftCol - OVERSCAN_COLS) / WINDOW_STEP) * WINDOW_STEP + 1);
      const c1 = Math.min(cols, Math.ceil((rightCol + 1 + OVERSCAN_COLS) / WINDOW_STEP) * WINDOW_STEP);
      return { r0: Math.min(r0, rows), r1: Math.max(Math.min(r0, rows), r1), c0: Math.min(c0, cols), c1: Math.max(Math.min(c0, cols), c1) };
    },
    [rows, cols, offsets, rowHeight],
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
  // Positions are recorded on every scroll, because by the time a sheet switch commits the browser may
  // already have clamped the old offset to the new sheet's height. A pending jump scrolls after this.
  const currentSheet = useRef(sheet.name);
  const measureRef = useRef(measure);
  useLayoutEffect(() => {
    measureRef.current = measure;
  });
  useLayoutEffect(() => {
    currentSheet.current = sheet.name;
    const element = scrollRef.current;
    if (element === null) return;
    const saved = scrollMemory.get(sheet.name) ?? { top: 0, left: 0 };
    element.scrollTo({ top: saved.top, left: saved.left });
    measureRef.current();
  }, [sheet.name, scrollMemory]);

  const onScroll = () => {
    const element = scrollRef.current;
    if (element !== null) scrollMemory.set(currentSheet.current, { top: element.scrollTop, left: element.scrollLeft });
    measure();
  };

  // Real row height (borders included), so spacer rows add up to the rows they replace.
  useLayoutEffect(() => {
    const row = bodyRef.current?.querySelector<HTMLTableRowElement>("tr[data-row]");
    const height = row?.getBoundingClientRect().height;
    if (height !== undefined && height > 0 && Math.abs(height - rowHeight) > 0.25) setRowHeight(height);
  }, [winKey, rowHeight]);

  const position = useCallback(
    (key: CellKey | undefined): { row: number; col: number } | undefined => {
      if (key === undefined) return undefined;
      const { sheet: name, address } = splitKey(key);
      return name === sheet.name ? parseA1(address) : undefined;
    },
    [sheet.name],
  );
  const keyAt = useCallback((row: number, col: number): CellKey => `${sheet.name}!${columnLetters(col - 1)}${row}`, [sheet.name]);
  const mergeOf = useCallback(
    (row: number, col: number): Merge | undefined => merges.find((merge) => row >= merge.r1 && row <= merge.r2 && col >= merge.c1 && col <= merge.c2),
    [merges],
  );

  const cellBox = useCallback(
    (key: CellKey): { top: number; left: number; width: number; height: number } | undefined => {
      const at = position(key);
      if (at === undefined || at.row > rows || at.col > cols) return undefined;
      const merge = mergeOf(at.row, at.col);
      const r1 = merge?.r1 ?? at.row;
      const c1 = merge?.c1 ?? at.col;
      const r2 = merge?.r2 ?? at.row;
      const c2 = Math.min(cols, merge?.c2 ?? at.col);
      return {
        top: (r1 - 1) * rowHeight,
        left: ROW_HEADER_WIDTH + offsets[c1 - 1],
        width: offsets[c2] - offsets[c1 - 1],
        height: (r2 - r1 + 1) * rowHeight,
      };
    },
    [position, rows, cols, mergeOf, offsets, rowHeight],
  );

  // One-shot scroll to an inspector target: centered; smooth only for short distances (deep jumps land at once).
  const requestNonce = scrollRequest?.nonce;
  const requestKey = scrollRequest?.key;
  useEffect(() => {
    if (requestNonce === undefined || requestKey === undefined) return;
    const element = scrollRef.current;
    const box = cellBox(requestKey);
    if (element === null || box === undefined) return;
    const top = Math.max(0, box.top + rowHeight - (element.clientHeight - rowHeight) / 2);
    const left = Math.max(0, box.left - (element.clientWidth - box.width) / 2);
    const far = Math.abs(top - element.scrollTop) > element.clientHeight * 4;
    element.scrollTo({ top, left, behavior: prefersReducedMotion() || far ? "auto" : "smooth" });
    onScrollHandled(requestNonce);
  }, [requestNonce, requestKey, cellBox, rowHeight, onScrollHandled]);

  /** Keeps a cell visible after keyboard moves. */
  const ensureVisible = useCallback(
    (key: CellKey) => {
      const element = scrollRef.current;
      const box = cellBox(key);
      if (element === null || box === undefined) return;
      const top = box.top + rowHeight;
      let nextTop = element.scrollTop;
      if (top < element.scrollTop + rowHeight) nextTop = top - rowHeight;
      else if (top + box.height > element.scrollTop + element.clientHeight) nextTop = top + box.height - element.clientHeight;
      let nextLeft = element.scrollLeft;
      if (box.left < element.scrollLeft + ROW_HEADER_WIDTH) nextLeft = box.left - ROW_HEADER_WIDTH;
      else if (box.left + box.width > element.scrollLeft + element.clientWidth) nextLeft = box.left + box.width - element.clientWidth;
      if (nextTop !== element.scrollTop || nextLeft !== element.scrollLeft) element.scrollTo({ top: Math.max(0, nextTop), left: Math.max(0, nextLeft) });
    },
    [cellBox, rowHeight],
  );

  const activeAt = position(selection?.active);
  const anchorAt = position(selection?.anchor) ?? activeAt;
  const range =
    activeAt === undefined || anchorAt === undefined
      ? undefined
      : {
          r1: Math.min(activeAt.row, anchorAt.row),
          c1: Math.min(activeAt.col, anchorAt.col),
          r2: Math.max(activeAt.row, anchorAt.row),
          c2: Math.max(activeAt.col, anchorAt.col),
        };

  const select = useCallback(
    (key: CellKey, extend: boolean) => {
      const anchor = extend && selection !== undefined && position(selection.anchor) !== undefined ? selection.anchor : key;
      onSelect({ anchor, active: key });
    },
    [onSelect, selection, position],
  );

  // ---------------------------------------------------------------------------
  // Editing
  // ---------------------------------------------------------------------------

  const contentOf = useCallback((key: CellKey): string => contentText(view, key), [view]);

  const startEdit = useCallback(
    (key: CellKey, text?: string) => {
      if (props.editBlocked !== undefined) {
        props.onNotice(`Editing is paused: ${props.editBlocked}`);
        return;
      }
      ensureVisible(key);
      const next = { key, text: text ?? contentOf(key) };
      session.current = next;
      setEditing(next);
    },
    [props, contentOf, ensureVisible],
  );

  useLayoutEffect(() => {
    const editor = editorRef.current;
    if (editing === undefined || editor === null) return;
    editor.focus();
    const end = editor.value.length;
    editor.setSelectionRange(end, end);
    // Focus once per edit session.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editing?.key]);

  const move = useCallback(
    (from: CellKey, rowDelta: number, colDelta: number): CellKey => {
      const at = position(from) ?? { row: 1, col: 1 };
      const row = Math.max(1, Math.min(rows, at.row + rowDelta));
      const col = Math.max(1, Math.min(cols, at.col + colDelta));
      return keyAt(row, col);
    },
    [position, rows, cols, keyAt],
  );

  const commit = useCallback(
    (rowDelta: number, colDelta: number) => {
      const current = session.current;
      if (current === undefined) return;
      session.current = undefined;
      const { key, text } = current;
      setEditing(undefined);
      if (text !== contentOf(key)) props.onEdit([{ key, text }]);
      const next = move(key, rowDelta, colDelta);
      onSelect({ anchor: next, active: next });
      ensureVisible(next);
      scrollRef.current?.focus({ preventScroll: true });
    },
    [contentOf, props, move, onSelect, ensureVisible],
  );

  const cancelEdit = useCallback(() => {
    session.current = undefined;
    setEditing(undefined);
    scrollRef.current?.focus({ preventScroll: true });
  }, []);

  // ---------------------------------------------------------------------------
  // Keyboard
  // ---------------------------------------------------------------------------

  /** Ctrl+arrow: the last filled cell before a gap, or the next filled cell, or the sheet edge. */
  const jump = useCallback(
    (from: CellKey, rowDelta: number, colDelta: number): CellKey => {
      const at = position(from) ?? { row: 1, col: 1 };
      const filled = (row: number, col: number) => view.cellAt(sheetIndex, row, col) !== undefined;
      let row = at.row;
      let col = at.col;
      const inside = (r: number, c: number) => r >= 1 && c >= 1 && r <= Math.max(usedRows, 1) && c <= Math.max(usedCols, 1);
      const startFilled = filled(row, col) && inside(row + rowDelta, col + colDelta) && filled(row + rowDelta, col + colDelta);
      for (let steps = 0; steps < MAX_DRAWN_ROWS; steps++) {
        const nr = row + rowDelta;
        const nc = col + colDelta;
        if (!inside(nr, nc)) break;
        if (startFilled ? !filled(nr, nc) : filled(nr, nc)) {
          if (!startFilled) {
            row = nr;
            col = nc;
          }
          break;
        }
        row = nr;
        col = nc;
      }
      return keyAt(row, col);
    },
    [position, view, sheetIndex, usedRows, usedCols, keyAt],
  );

  const onKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    if (editing !== undefined || selection === undefined) return;
    if (position(selection.active) === undefined) return;
    const ctrl = event.ctrlKey || event.metaKey;
    const page = Math.max(1, Math.floor((scrollRef.current?.clientHeight ?? 600) / rowHeight) - 1);
    const go = (next: CellKey, extend = event.shiftKey) => {
      event.preventDefault();
      select(next, extend);
      ensureVisible(next);
    };
    const arrows: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    const arrow = arrows[event.key];
    if (arrow !== undefined) {
      go(ctrl ? jump(selection.active, arrow[0], arrow[1]) : move(selection.active, arrow[0], arrow[1]));
      return;
    }
    switch (event.key) {
      case "Tab":
        go(move(selection.active, 0, event.shiftKey ? -1 : 1), false);
        return;
      case "Enter":
        if (event.altKey) return;
        go(move(selection.active, event.shiftKey ? -1 : 1, 0), false);
        return;
      case "Home":
        go(ctrl ? keyAt(1, 1) : keyAt(position(selection.active)?.row ?? 1, 1));
        return;
      case "End":
        go(ctrl ? keyAt(Math.max(1, usedRows), Math.max(1, usedCols)) : keyAt(position(selection.active)?.row ?? 1, Math.max(1, usedCols)));
        return;
      case "PageDown":
        go(move(selection.active, page, 0));
        return;
      case "PageUp":
        go(move(selection.active, -page, 0));
        return;
      case "F2":
        event.preventDefault();
        startEdit(selection.active);
        return;
      case "Escape":
        return;
      case "Delete":
      case "Backspace": {
        event.preventDefault();
        if (props.editBlocked !== undefined) {
          props.onNotice(`Editing is paused: ${props.editBlocked}`);
          return;
        }
        if (range === undefined) return;
        const inputs: CellInput[] = [];
        for (let row = range.r1; row <= range.r2; row++) {
          for (let col = range.c1; col <= range.c2; col++) {
            if (view.cellAt(sheetIndex, row, col) !== undefined) inputs.push({ key: keyAt(row, col), text: "" });
          }
        }
        if (inputs.length > MAX_PASTE_CELLS) {
          props.onNotice(`Clearing ${inputs.length.toLocaleString("en-US")} cells at once is more than the ${MAX_PASTE_CELLS.toLocaleString("en-US")}-cell limit.`);
          return;
        }
        if (inputs.length > 0) props.onEdit(inputs);
        return;
      }
    }
    if (ctrl && (event.key === "z" || event.key === "Z")) {
      event.preventDefault();
      if (event.shiftKey) props.onRedo();
      else props.onUndo();
      return;
    }
    if (ctrl && (event.key === "y" || event.key === "Y")) {
      event.preventDefault();
      props.onRedo();
      return;
    }
    if (ctrl && (event.key === "a" || event.key === "A")) {
      event.preventDefault();
      onSelect({ anchor: keyAt(1, 1), active: keyAt(Math.max(1, usedRows), Math.max(1, usedCols)) });
      return;
    }
    // Typing a character starts an edit that replaces the cell, as in Excel.
    if (!ctrl && !event.altKey && event.key.length === 1) {
      event.preventDefault();
      startEdit(selection.active, event.key);
    }
  };

  // ---------------------------------------------------------------------------
  // Mouse
  // ---------------------------------------------------------------------------

  const keyFromEvent = (event: ReactMouseEvent<HTMLElement>): CellKey | undefined => {
    const cell = (event.target as HTMLElement).closest<HTMLElement>("td[data-key]");
    const key = cell?.dataset.key;
    return key !== undefined && key.includes("!") ? (key as CellKey) : undefined;
  };

  const onMouseDown = (event: ReactMouseEvent<HTMLTableSectionElement>) => {
    if (event.button !== 0) return;
    const key = keyFromEvent(event);
    if (key === undefined) return;
    if (editing !== undefined) commit(0, 0);
    select(key, event.shiftKey);
    dragging.current = true;
    scrollRef.current?.focus({ preventScroll: true });
    const stop = () => {
      dragging.current = false;
      window.removeEventListener("mouseup", stop);
    };
    window.addEventListener("mouseup", stop);
  };

  const onMouseOver = (event: ReactMouseEvent<HTMLTableSectionElement>) => {
    if (!dragging.current || selection === undefined) return;
    const key = keyFromEvent(event);
    if (key !== undefined && key !== selection.active) onSelect({ anchor: selection.anchor, active: key });
  };

  const onDoubleClick = (event: ReactMouseEvent<HTMLTableSectionElement>) => {
    const key = keyFromEvent(event);
    if (key !== undefined) startEdit(key);
  };

  // ---------------------------------------------------------------------------
  // Clipboard
  // ---------------------------------------------------------------------------

  const onCopy = (event: ClipboardEvent<HTMLDivElement>) => {
    if (editing !== undefined || range === undefined) return;
    event.preventDefault();
    const lines: string[] = [];
    const cells: string[] = [];
    for (let row = range.r1; row <= range.r2; row++) {
      const line: string[] = [];
      for (let col = range.c1; col <= range.c2; col++) {
        const cell = view.cellAt(sheetIndex, row, col);
        line.push(shownText(cell).replace(/[\t\n]/g, " "));
        cells.push(cell === undefined ? "" : contentOf(keyAt(row, col)));
      }
      lines.push(line.join("\t"));
    }
    event.clipboardData.setData("text/plain", lines.join("\n"));
    const payload: ClipboardCells = { rows: range.r2 - range.r1 + 1, cols: range.c2 - range.c1 + 1, cells, origin: { row: range.r1, col: range.c1 } };
    event.clipboardData.setData(CLIPBOARD_TYPE, JSON.stringify(payload));
  };

  const onPaste = (event: ClipboardEvent<HTMLDivElement>) => {
    if (editing !== undefined || activeAt === undefined) return;
    event.preventDefault();
    if (props.editBlocked !== undefined) {
      props.onNotice(`Editing is paused: ${props.editBlocked}`);
      return;
    }
    const start = range === undefined ? activeAt : { row: range.r1, col: range.c1 };
    const inputs: CellInput[] = [];
    const own = event.clipboardData.getData(CLIPBOARD_TYPE);
    let parsed: ClipboardCells | undefined;
    if (own !== "") {
      try {
        const value: unknown = JSON.parse(own);
        if (typeof value === "object" && value !== null && Array.isArray((value as ClipboardCells).cells)) parsed = value as ClipboardCells;
      } catch {
        parsed = undefined;
      }
    }
    if (parsed !== undefined) {
      const dRow = start.row - parsed.origin.row;
      const dCol = start.col - parsed.origin.col;
      parsed.cells.forEach((text, i) => {
        const row = start.row + Math.floor(i / parsed.cols);
        const col = start.col + (i % parsed.cols);
        if (row > MAX_ROWS || col > MAX_COLS || typeof text !== "string") return;
        const shifted = text.startsWith("=") ? translateFormula(text.slice(1), dRow, dCol) : undefined;
        inputs.push({ key: keyAt(row, col), text: text.startsWith("=") ? (shifted === undefined ? "#REF!" : `=${shifted}`) : text });
      });
    } else {
      const text = event.clipboardData.getData("text/plain").replace(/\r\n?/g, "\n").replace(/\n$/, "");
      if (text === "") return;
      text.split("\n").forEach((line, r) => {
        line.split("\t").forEach((value, c) => {
          const row = start.row + r;
          const col = start.col + c;
          if (row <= MAX_ROWS && col <= MAX_COLS) inputs.push({ key: keyAt(row, col), text: value });
        });
      });
    }
    if (inputs.length > MAX_PASTE_CELLS) {
      props.onNotice(`This paste has ${inputs.length.toLocaleString("en-US")} cells; one paste may write at most ${MAX_PASTE_CELLS.toLocaleString("en-US")}.`);
      return;
    }
    if (inputs.length > 0) props.onEdit(inputs);
  };

  // ---------------------------------------------------------------------------
  // Column resizing
  // ---------------------------------------------------------------------------

  const startResize = (event: ReactMouseEvent<HTMLSpanElement>, col: number) => {
    event.preventDefault();
    event.stopPropagation();
    const startX = event.clientX;
    const startWidth = widths[col - 1];
    const onMove = (move: MouseEvent) => {
      const width = Math.max(MIN_WIDTH, Math.min(MAX_WIDTH, Math.round(startWidth + move.clientX - startX)));
      props.onResize(sheet.name, col, width);
    };
    const onUp = () => {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
    };
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
  };

  const autofit = (col: number) => {
    let longest = 0;
    for (let row = 1; row <= Math.min(usedRows, WIDTH_SAMPLE_ROWS); row++) longest = Math.max(longest, shownText(view.cellAt(sheetIndex, row, col)).length);
    props.onResize(sheet.name, col, Math.max(MIN_WIDTH, Math.min(MAX_WIDTH, Math.round(longest * 7.4 + 18))));
  };

  // ---------------------------------------------------------------------------
  // Render
  // ---------------------------------------------------------------------------

  const rowNumbers: number[] = [];
  for (let row = win.r0; row <= win.r1; row++) rowNumbers.push(row);
  const colIndexes: number[] = [];
  for (let col = win.c0; col <= win.c1; col++) colIndexes.push(col);
  const topPad = (win.r0 - 1) * rowHeight;
  const bottomPad = (rows - win.r1) * rowHeight;
  const leftPad = offsets[win.c0 - 1];
  const rightPad = offsets[cols] - offsets[win.c1];
  const spanAll = colIndexes.length + 1 + (leftPad > 0 ? 1 : 0) + (rightPad > 0 ? 1 : 0);
  const truncated = usedRows > rows || usedCols > cols;
  const visibleMerges = merges.filter((merge) => merge.r2 >= win.r0 && merge.r1 <= win.r1 && merge.c2 >= win.c0 && merge.c1 <= win.c1);
  const mergeIn = (row: number, col: number) => visibleMerges.find((merge) => row >= merge.r1 && row <= merge.r2 && col >= merge.c1 && col <= merge.c2);
  let inputOrder = 0;
  // An edit belongs to the sheet it started on; another sheet shows no editor.
  const activeEdit = editing !== undefined && splitKey(editing.key).sheet === sheet.name ? editing : undefined;
  const editorBox = activeEdit === undefined ? undefined : cellBox(activeEdit.key);

  return (
    <div
      ref={scrollRef}
      tabIndex={0}
      onKeyDown={onKeyDown}
      onScroll={onScroll}
      onCopy={onCopy}
      onPaste={onPaste}
      aria-label={`Sheet ${sheet.name}`}
      className="absolute inset-0 overflow-auto focus-visible:outline-2 focus-visible:-outline-offset-2 focus-visible:outline-ink"
    >
      <div className="relative" style={{ width: ROW_HEADER_WIDTH + offsets[cols] }}>
        <table
          className="table-fixed border-collapse select-none"
          style={{ width: ROW_HEADER_WIDTH + offsets[cols] }}
          role="grid"
          aria-rowcount={rows + 1}
          aria-colcount={cols + 1}
          aria-multiselectable
        >
          <colgroup>
            <col style={{ width: ROW_HEADER_WIDTH }} />
            {leftPad > 0 ? <col style={{ width: leftPad }} /> : null}
            {colIndexes.map((col) => (
              <col key={col} style={{ width: widths[col - 1] }} />
            ))}
            {rightPad > 0 ? <col style={{ width: rightPad }} /> : null}
          </colgroup>
          <thead>
            <tr>
              <th className="sticky top-0 left-0 z-20 h-6 border border-grid bg-paper" aria-label="Corner" />
              {leftPad > 0 ? <th className="sticky top-0 z-10 h-6 bg-paper" aria-hidden /> : null}
              {colIndexes.map((col) => {
                const inSelection = range !== undefined && col >= range.c1 && col <= range.c2;
                return (
                  <th
                    key={col}
                    scope="col"
                    aria-colindex={col + 1}
                    className={`ds-condensed sticky top-0 z-10 h-6 border border-grid text-[11px] font-semibold ${
                      activeAt?.col === col ? "bg-lime text-ink" : inSelection ? "bg-lime/40 text-ink" : "bg-paper text-pencil"
                    }`}
                  >
                    {columnLetters(col - 1)}
                    <span
                      role="separator"
                      aria-orientation="vertical"
                      aria-label={`Resize column ${columnLetters(col - 1)}`}
                      title="Drag to resize; double-click to fit"
                      onMouseDown={(event) => startResize(event, col)}
                      onDoubleClick={() => autofit(col)}
                      className="ds-col-resize absolute top-0 right-0 h-full w-1.5 cursor-col-resize"
                    />
                  </th>
                );
              })}
              {rightPad > 0 ? <th className="sticky top-0 z-10 h-6 bg-paper" aria-hidden /> : null}
            </tr>
          </thead>
          <tbody ref={bodyRef} onMouseDown={onMouseDown} onMouseOver={onMouseOver} onDoubleClick={onDoubleClick}>
            {topPad > 0 ? (
              <tr aria-hidden style={{ height: topPad }}>
                <td colSpan={spanAll} className="p-0" />
              </tr>
            ) : null}
            {rowNumbers.map((row) => {
              const rowSelected = range !== undefined && row >= range.r1 && row <= range.r2;
              return (
                <tr key={row} data-row={row} aria-rowindex={row + 1}>
                  <th
                    scope="row"
                    className={`ds-condensed sticky left-0 z-10 h-6 border border-grid px-1 text-right text-[11px] font-semibold tabular-nums ${
                      activeAt?.row === row ? "bg-lime text-ink" : rowSelected ? "bg-lime/40 text-ink" : "bg-paper text-pencil"
                    }`}
                  >
                    {row}
                  </th>
                  {leftPad > 0 ? <td className="p-0" aria-hidden /> : null}
                  {colIndexes.map((col) => {
                    const merge = mergeIn(row, col);
                    let rowSpan = 1;
                    let colSpan = 1;
                    let cellRow = row;
                    let cellCol = col;
                    if (merge !== undefined) {
                      // Drawn once, at its top-left corner inside the window, clipped to the window.
                      const anchorRow = Math.max(merge.r1, win.r0);
                      const anchorCol = Math.max(merge.c1, win.c0);
                      if (row !== anchorRow || col !== anchorCol) return null;
                      rowSpan = Math.min(merge.r2, win.r1) - anchorRow + 1;
                      colSpan = Math.min(merge.c2, win.c1) - anchorCol + 1;
                      cellRow = merge.r1;
                      cellCol = merge.c1;
                    }
                    const key = keyAt(cellRow, cellCol);
                    const cell = view.cellAt(sheetIndex, cellRow, cellCol);
                    const state = highlight.states.get(key);
                    const overlay = highlight.overlay.get(key);
                    const text = shownText(cell);
                    const flicker = fuzzing && cell?.input === true ? inputOrder++ : -1;
                    const inRange = range !== undefined && row >= range.r1 && row <= range.r2 && col >= range.c1 && col <= range.c2;
                    return (
                      <GridCell
                        key={col}
                        cellKey={key}
                        text={text}
                        numeric={typeof cell?.value === "number"}
                        error={isCellError(cell?.value)}
                        label={cell?.label}
                        input={cell?.input === true}
                        engineValue={cell?.engineValue === true}
                        edited={cell?.edited === true}
                        title={titleOf(view, key, cell, state, overlay)}
                        selected={key === selection?.active}
                        inRange={inRange && (range.r1 !== range.r2 || range.c1 !== range.c2)}
                        target={key === target}
                        chainStep={highlight.chain.get(key) ?? -1}
                        muted={highlight.muted}
                        overlay={overlay}
                        state={state}
                        flicker={flicker}
                        rowSpan={rowSpan}
                        colSpan={colSpan}
                      />
                    );
                  })}
                  {rightPad > 0 ? <td className="p-0" aria-hidden /> : null}
                </tr>
              );
            })}
            {bottomPad > 0 ? (
              <tr aria-hidden style={{ height: bottomPad }}>
                <td colSpan={spanAll} className="p-0" />
              </tr>
            ) : null}
          </tbody>
        </table>
        {activeEdit !== undefined && editorBox !== undefined ? (
          <input
            ref={editorRef}
            aria-label={`Edit ${activeEdit.key}`}
            value={activeEdit.text}
            onChange={(event) => {
              const next = { key: activeEdit.key, text: event.target.value };
              session.current = next;
              setEditing(next);
            }}
            onBlur={() => commit(0, 0)}
            onKeyDown={(event) => {
              if (event.key === "Enter") {
                event.preventDefault();
                commit(event.shiftKey ? -1 : 1, 0);
              } else if (event.key === "Tab") {
                event.preventDefault();
                commit(0, event.shiftKey ? -1 : 1);
              } else if (event.key === "Escape") {
                event.preventDefault();
                cancelEdit();
              }
              event.stopPropagation();
            }}
            className="ds-editor absolute z-30 px-1.5 text-[13px] tabular-nums"
            style={{ top: editorBox.top + rowHeight, left: editorBox.left, width: Math.max(editorBox.width, 120), height: editorBox.height }}
          />
        ) : null}
      </div>
      {truncated ? (
        <p className="sticky left-0 px-3 py-2 text-xs text-pencil">
          Showing rows 1 to {rows.toLocaleString("en-US")} and columns A to {columnLetters(cols - 1)} of this sheet.
        </p>
      ) : null}
    </div>
  );
}
