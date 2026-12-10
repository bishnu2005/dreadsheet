import { type CSSProperties, memo } from "react";

const COLS = 16;
const ROWS = 10;
const MAX_DIAGONAL = COLS + ROWS - 2;

/**
 * Landing -> workspace transition, about 450 ms: a sheet of blank cells covers
 * the view, each cell fills lime and clears along the diagonal from A1,
 * revealing the workspace that is already mounted underneath. Pure CSS
 * (`ds-cascade` in globals.css); hidden under prefers-reduced-motion.
 */
const CellCascade = memo(function CellCascade() {
  const tiles = [];
  for (let row = 0; row < ROWS; row++) {
    for (let col = 0; col < COLS; col++) {
      tiles.push(
        <div
          key={`${row}:${col}`}
          className="ds-cascade-tile"
          style={{ "--ds-diag": (row + col) / MAX_DIAGONAL } as CSSProperties}
        />,
      );
    }
  }
  return (
    <div
      aria-hidden
      className="pointer-events-none absolute inset-0 z-50 grid"
      style={{ gridTemplateColumns: `repeat(${COLS}, 1fr)`, gridTemplateRows: `repeat(${ROWS}, 1fr)` }}
    >
      {tiles}
    </div>
  );
});

export default CellCascade;

/** Tile duration (0.24 s) plus the longest diagonal delay (0.21 s), with a small margin. */
export const CASCADE_MS = 480;
