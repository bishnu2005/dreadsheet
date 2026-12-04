"use client";

import { type CSSProperties, type KeyboardEvent, memo, type MouseEvent, useEffect, useMemo, useRef } from "react";
import type { CellKey, TrustLabel, WorkbookSheet } from "@/core/contracts";
import { columnIndex, columnLetters, formatScalar, isCellError } from "./format";
import type { Highlight, WorkbookView } from "./types";

/** Render bounds; larger sheets show their top-left part with a note. */
const MAX_ROWS = 1000;
const MAX_COLS = 52;
const MIN_ROWS = 30;
const MIN_COLS = 8;

interface BaseCell {
  readonly text: string;
  readonly numeric: boolean;
  readonly formula: boolean;
  readonly error: boolean;
  readonly label?: TrustLabel;
  readonly input: boolean;
  readonly noOracleValue: boolean;
  readonly title: string;
}

interface Span {
  readonly rowSpan: number;
  readonly colSpan: number;
}

interface Layout {
  readonly rows: number;
  readonly cols: number;
  readonly usedRows: number;
  readonly usedCols: number;
  readonly spans: ReadonlyMap<string, Span>;
  readonly covered: ReadonlySet<string>;
  readonly widths: readonly number[];
}

function parseA1(address: string): { row: number; col: number } | undefined {
  const match = /^([A-Z]{1,3})(\d+)$/.exec(address);
  return match === null ? undefined : { row: Number(match[2]), col: columnIndex(match[1]) + 1 };
}

function buildBase(sheet: WorkbookSheet, view: WorkbookView): Map<string, BaseCell> {
  const base = new Map<string, BaseCell>();
  for (const cell of sheet.cells) {
    const key: CellKey = `${sheet.name}!${cell.ref.address}`;
    const entry = view.trust.get(key);
    const useEngine = cell.formula !== undefined && cell.cached === undefined && entry?.engineValue !== undefined;
    const value = useEngine ? entry?.engineValue : cell.cached;
    const parts: string[] = [key];
    if (cell.formula !== undefined) parts.push(`=${cell.formula}`);
    if (entry !== undefined) parts.push(`${entry.label}: ${entry.reason}`);
    if (view.inputByKey.has(key)) parts.push("Fuzz input");
    base.set(cell.ref.address, {
      text: cell.readError !== undefined ? "#READ" : formatScalar(value, cell.numFmt),
      numeric: typeof value === "number",
      formula: cell.formula !== undefined,
      error: isCellError(value),
      ...(entry === undefined ? {} : { label: entry.label }),
      input: view.inputByKey.has(key),
      noOracleValue: useEngine,
      title: parts.join("\n"),
    });
  }
  return base;
}

function buildLayout(sheet: WorkbookSheet, base: ReadonlyMap<string, BaseCell>): Layout {
  let usedRows = 0;
  let usedCols = 0;
  for (const cell of sheet.cells) {
    usedRows = Math.max(usedRows, cell.ref.row);
    usedCols = Math.max(usedCols, cell.ref.col);
  }
  const spans = new Map<string, Span>();
  const covered = new Set<string>();
  for (const merge of sheet.merges) {
    const [from, to] = merge.replace(/\$/g, "").toUpperCase().split(":");
    const start = parseA1(from ?? "");
    const end = parseA1(to ?? from ?? "");
    if (start === undefined || end === undefined) continue;
    usedRows = Math.max(usedRows, end.row);
    usedCols = Math.max(usedCols, end.col);
    const r1 = Math.min(start.row, end.row);
    const c1 = Math.min(start.col, end.col);
    const r2 = Math.min(Math.max(start.row, end.row), MAX_ROWS);
    const c2 = Math.min(Math.max(start.col, end.col), MAX_COLS);
    if (r1 > MAX_ROWS || c1 > MAX_COLS) continue;
    spans.set(`${columnLetters(c1 - 1)}${r1}`, { rowSpan: r2 - r1 + 1, colSpan: c2 - c1 + 1 });
    for (let row = r1; row <= r2; row++) {
      for (let col = c1; col <= c2; col++) if (row !== r1 || col !== c1) covered.add(`${columnLetters(col - 1)}${row}`);
    }
  }
  const rows = Math.min(MAX_ROWS, Math.max(MIN_ROWS, usedRows + 4));
  const cols = Math.min(MAX_COLS, Math.max(MIN_COLS, usedCols + 2));
  const longest = new Array<number>(cols).fill(0);
  for (const [address, cell] of base) {
    const at = parseA1(address);
    if (at === undefined || at.col > cols) continue;
    const span = spans.get(address)?.colSpan ?? 1;
    longest[at.col - 1] = Math.max(longest[at.col - 1], Math.ceil(cell.text.length / span));
  }
  const widths = longest.map((length) => Math.max(72, Math.min(240, Math.round(length * 7.4 + 18))));
  return { rows, cols, usedRows, usedCols, spans, covered, widths };
}

interface CellProps {
  readonly cellKey: CellKey;
  readonly base: BaseCell | undefined;
  readonly selected: boolean;
  readonly chainStep: number;
  readonly muted: boolean;
  readonly overlay: string | undefined;
  readonly flicker: number;
  readonly rowSpan: number;
  readonly colSpan: number;
}

const GridCell = memo(function GridCell(props: CellProps) {
  const { base, chainStep, overlay } = props;
  const inChain = chainStep >= 0;
  const classes = ["relative h-6 overflow-hidden border border-grid px-1.5 text-[13px] leading-6 whitespace-nowrap text-ellipsis"];
  if (base?.numeric === true || (overlay !== undefined && /^-?[\d.,$%€£ ]+$/.test(overlay))) classes.push("text-right tabular-nums");
  if (base?.label === "Unsupported") classes.push("ds-hatch-unsupported");
  else if (base?.label === "Divergent") classes.push("ds-hatch-divergent");
  if (base?.input === true) classes.push("ds-input");
  if (inChain) classes.push(props.muted ? "ds-chain-muted" : "ds-bleed");
  else if (props.flicker >= 0) classes.push("ds-flicker");
  if (base?.noOracleValue === true) classes.push("italic text-pencil");
  if (base?.error === true && !inChain) classes.push("font-semibold");
  if (props.selected) classes.push("ds-selected");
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
      title={base?.title}
      aria-selected={props.selected}
      className={classes.join(" ")}
      style={style}
    >
      {base?.input === true ? (
        <span className="ds-condensed pointer-events-none absolute top-0 left-0.5 text-[8px] leading-none text-pencil" aria-hidden>
          IN
        </span>
      ) : null}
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
}

export default function LedgerGrid({ sheet, view, selected, onSelect, highlight, fuzzing }: Props) {
  const scrollRef = useRef<HTMLDivElement>(null);
  const base = useMemo(() => buildBase(sheet, view), [sheet, view]);
  const layout = useMemo(() => buildLayout(sheet, base), [sheet, base]);
  const inputOrder = useMemo(() => {
    const order = new Map<string, number>();
    let i = 0;
    for (const cell of sheet.cells) if (view.inputByKey.has(`${sheet.name}!${cell.ref.address}`)) order.set(cell.ref.address, i++);
    return order;
  }, [sheet, view]);

  // Keep the selected cell visible when it changes from outside the grid (scan item, failure).
  useEffect(() => {
    if (selected === undefined) return;
    const element = scrollRef.current?.querySelector<HTMLElement>(`[data-key="${CSS.escape(selected)}"]`);
    element?.scrollIntoView({ block: "nearest", inline: "nearest" });
  }, [selected, sheet]);

  const onClick = (event: MouseEvent<HTMLTableSectionElement>) => {
    const target = (event.target as HTMLElement).closest<HTMLElement>("td[data-key]");
    const key = target?.dataset.key;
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
    onSelect(`${sheet.name}!${columnLetters(col - 1)}${row}`);
  };

  const rowNumbers = Array.from({ length: layout.rows }, (_, i) => i + 1);
  const colIndexes = Array.from({ length: layout.cols }, (_, i) => i);
  const truncated = layout.usedRows > layout.rows || layout.usedCols > layout.cols;
  const bang = selected?.lastIndexOf("!") ?? -1;
  const selectedAt =
    selected !== undefined && selected.slice(0, bang) === sheet.name ? parseA1(selected.slice(bang + 1)) : undefined;

  return (
    <div
      ref={scrollRef}
      tabIndex={0}
      onKeyDown={onKeyDown}
      aria-label={`Sheet ${sheet.name}`}
      className="absolute inset-0 overflow-auto focus-visible:outline-2 focus-visible:-outline-offset-2 focus-visible:outline-ink"
    >
      <table className="table-fixed border-collapse select-none" role="grid" aria-readonly>
        <colgroup>
          <col style={{ width: 44 }} />
          {colIndexes.map((col) => (
            <col key={col} style={{ width: layout.widths[col] }} />
          ))}
        </colgroup>
        <thead>
          <tr>
            <th className="sticky top-0 left-0 z-20 h-6 border border-grid bg-paper" aria-label="Corner" />
            {colIndexes.map((col) => (
              <th
                key={col}
                scope="col"
                className={`ds-condensed sticky top-0 z-10 h-6 border border-grid text-[11px] font-semibold ${
                  selectedAt?.col === col + 1 ? "bg-lime text-ink" : "bg-paper text-pencil"
                }`}
              >
                {columnLetters(col)}
              </th>
            ))}
          </tr>
        </thead>
        <tbody onClick={onClick}>
          {rowNumbers.map((row) => (
            <tr key={row}>
              <th
                scope="row"
                className={`ds-condensed sticky left-0 z-10 h-6 border border-grid px-1 text-right text-[11px] font-semibold tabular-nums ${
                  selectedAt?.row === row ? "bg-lime text-ink" : "bg-paper text-pencil"
                }`}
              >
                {row}
              </th>
              {colIndexes.map((col) => {
                const address = `${columnLetters(col)}${row}`;
                if (layout.covered.has(address)) return null;
                const key: CellKey = `${sheet.name}!${address}`;
                const span = layout.spans.get(address);
                const cell = base.get(address);
                return (
                  <GridCell
                    key={address}
                    cellKey={key}
                    base={cell}
                    selected={key === selected}
                    chainStep={highlight.chain.get(key) ?? -1}
                    muted={highlight.muted}
                    overlay={highlight.overlay.get(key)}
                    flicker={fuzzing && cell?.input === true ? (inputOrder.get(address) ?? 0) : -1}
                    rowSpan={span?.rowSpan ?? 1}
                    colSpan={span?.colSpan ?? 1}
                  />
                );
              })}
            </tr>
          ))}
        </tbody>
      </table>
      {truncated ? (
        <p className="sticky left-0 px-3 py-2 text-xs text-pencil">
          Showing rows 1 to {layout.rows} and columns A to {columnLetters(layout.cols - 1)} of this sheet.
        </p>
      ) : null}
    </div>
  );
}
