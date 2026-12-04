"use client";

import { memo } from "react";
import { columnLetters } from "../format";

export const GRID_COLS = 16; // A-P
export const GRID_ROWS = 30;
export const ROW_HEADER_PX = 48;
export const COL_HEADER_PX = 28;

const HEADER = "ds-condensed flex items-center justify-center border-r border-b border-grid text-[11px] font-semibold";

/** Column letters; the hovered column is lime. */
export const ColumnHeaders = memo(function ColumnHeaders({ active }: { readonly active: number | undefined }) {
  return (
    <>
      <div className="border-r border-b border-grid bg-paper" style={{ gridRow: 1, gridColumn: 1 }} aria-hidden />
      {Array.from({ length: GRID_COLS }, (_, col) => (
        <div
          key={col}
          aria-hidden
          className={`${HEADER} ${col === active ? "bg-lime text-ink" : "bg-paper text-pencil"}`}
          style={{ gridRow: 1, gridColumn: col + 2 }}
        >
          {columnLetters(col)}
        </div>
      ))}
    </>
  );
});

/** Row numbers; the hovered row is lime. */
export const RowHeaders = memo(function RowHeaders({ active }: { readonly active: number | undefined }) {
  return (
    <>
      {Array.from({ length: GRID_ROWS }, (_, row) => (
        <div
          key={row}
          aria-hidden
          className={`${HEADER} tabular-nums ${row === active ? "bg-lime text-ink" : "bg-paper text-pencil"}`}
          style={{ gridRow: row + 2, gridColumn: 1 }}
        >
          {row + 1}
        </div>
      ))}
    </>
  );
});

/** The empty cells. Rendered once; hover is tracked through `data-row` / `data-col`. */
export const BodyCells = memo(function BodyCells() {
  const cells = [];
  for (let row = 0; row < GRID_ROWS; row++) {
    for (let col = 0; col < GRID_COLS; col++) {
      cells.push(
        <div
          key={`${row}:${col}`}
          data-row={row}
          data-col={col}
          className="border-r border-b border-grid"
          style={{ gridRow: row + 2, gridColumn: col + 2 }}
        />,
      );
    }
  }
  return <>{cells}</>;
});

export function rangeLabel(c1: number, r1: number, c2: number, r2: number): string {
  const start = `${columnLetters(c1)}${r1 + 1}`;
  const end = `${columnLetters(c2)}${r2 + 1}`;
  return start === end ? start : `${start}:${end}`;
}
