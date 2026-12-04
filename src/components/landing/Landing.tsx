"use client";

import { ArrowRight, ShieldCheck, TriangleAlert, Upload } from "lucide-react";
import { Fragment, type MouseEvent, useRef, useState } from "react";
import { CAPABILITIES, LANDING_STEPS } from "../capabilities";
import type { InspectorTab } from "../types";
import CapabilityButton from "./CapabilityButton";
import {
  BodyCells,
  COL_HEADER_PX,
  ColumnHeaders,
  GRID_COLS,
  GRID_ROWS,
  rangeLabel,
  ROW_HEADER_PX,
  RowHeaders,
} from "./GridBackdrop";
import HowItWorks from "./HowItWorks";
import SampleMenu from "./SampleMenu";

interface Props {
  readonly fixtures: readonly string[];
  readonly defaultSample: string | undefined;
  readonly loading: string | undefined;
  readonly error: string | undefined;
  readonly dragging: boolean;
  /** File name of a workbook that is still open in the worker. */
  readonly resumeName: string | undefined;
  readonly onUpload: (tab?: InspectorTab) => void;
  readonly onSample: (name: string, tab?: InspectorTab) => void;
  readonly onResume: () => void;
}

interface HoverCell {
  readonly row: number;
  readonly col: number;
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

export default function Landing(props: Props) {
  const gridRef = useRef<HTMLDivElement>(null);
  const [hover, setHover] = useState<HoverCell>();
  const [active, setActive] = useState<{ readonly tab: InspectorTab; readonly range: string }>();
  const [pulse, setPulse] = useState(0);
  const busy = props.loading !== undefined;

  const onGridOver = (event: MouseEvent<HTMLDivElement>) => {
    const target = event.target as HTMLElement;
    const row = target.dataset.row;
    const col = target.dataset.col;
    if (row === undefined || col === undefined) return;
    setHover({
      row: Number(row),
      col: Number(col),
      x: target.offsetLeft,
      y: target.offsetTop,
      width: target.offsetWidth,
      height: target.offsetHeight,
    });
  };

  /** The background-grid range a capability button covers, e.g. "C24:E25". */
  const enterCapability = (tab: InspectorTab, element: HTMLElement) => {
    const grid = gridRef.current;
    if (grid === null) return;
    const g = grid.getBoundingClientRect();
    const b = element.getBoundingClientRect();
    const cellWidth = (g.width - ROW_HEADER_PX) / GRID_COLS;
    const cellHeight = (g.height - COL_HEADER_PX) / GRID_ROWS;
    const col = (x: number) => Math.max(0, Math.min(GRID_COLS - 1, Math.floor((x - g.left - ROW_HEADER_PX) / cellWidth)));
    const row = (y: number) => Math.max(0, Math.min(GRID_ROWS - 1, Math.floor((y - g.top - COL_HEADER_PX) / cellHeight)));
    setActive({ tab, range: rangeLabel(col(b.left), row(b.top), col(b.right - 1), row(b.bottom - 1)) });
    setPulse((prev) => prev + 1);
  };

  const activeCapability = CAPABILITIES.find((capability) => capability.tab === active?.tab);
  const nameBox = active?.range ?? (hover === undefined ? "A1" : rangeLabel(hover.col, hover.row, hover.col, hover.row));

  return (
    <div className="flex h-screen min-h-0 flex-col bg-paper">
      <header className="flex h-12 shrink-0 items-center gap-3 border-b-2 border-ink px-4">
        <span className="ds-display text-xl">DreadSheet</span>
      </header>

      <div className="flex h-9 shrink-0 items-stretch border-b-2 border-ink text-sm" aria-hidden>
        <span className="flex w-28 items-center border-r border-grid px-2 font-bold tabular-nums">{nameBox}</span>
        <span className="flex w-9 items-center justify-center border-r border-grid text-pencil italic">fx</span>
        {activeCapability !== undefined ? (
          <span key={pulse} className="ds-fx-pulse flex flex-1 items-center px-2 font-semibold tabular-nums">
            {activeCapability.fx}
          </span>
        ) : (
          <span className="flex flex-1 items-center px-2 text-pencil">Drop an .xlsx file anywhere on this grid</span>
        )}
      </div>

      <div
        ref={gridRef}
        onMouseOver={onGridOver}
        onMouseLeave={() => setHover(undefined)}
        className="relative grid min-h-0 flex-1 overflow-hidden select-none"
        style={{
          gridTemplateColumns: `${ROW_HEADER_PX}px repeat(${GRID_COLS}, minmax(0, 1fr))`,
          gridTemplateRows: `${COL_HEADER_PX}px repeat(${GRID_ROWS}, minmax(0, 1fr))`,
        }}
      >
        <ColumnHeaders active={hover?.col} />
        <RowHeaders active={hover?.row} />
        <BodyCells />
        {hover !== undefined ? (
          <div
            aria-hidden
            className="ds-hover-outline pointer-events-none absolute top-0 left-0 border-2 border-ink bg-lime/35"
            style={{ transform: `translate(${hover.x}px, ${hover.y}px)`, width: hover.width + 1, height: hover.height + 1 }}
          />
        ) : null}

        <div className="pointer-events-none absolute inset-0 flex flex-col items-center justify-center gap-14 p-6 pl-16">
          <section className="nb pointer-events-auto grid w-full max-w-5xl bg-paper md:grid-cols-[1.2fr_1fr]">
            <div className="flex flex-col justify-center gap-5 border-b-2 border-ink p-8 md:border-r-2 md:border-b-0">
              <h1 className="ds-display text-[2.75rem] leading-[0.92] lg:text-[3.5rem]">
                Find where your spreadsheet <span className="bg-lime px-1 shadow-[3px_3px_0_#181a17]">breaks.</span>
              </h1>
              <p className="max-w-[34rem] text-base leading-snug">
                Drop any .xlsx file to catch circular loops, broken tables, and silent formula bugs—100% offline in your
                browser.
              </p>
              <div className="flex flex-wrap items-center gap-4">
                <button
                  type="button"
                  disabled={busy}
                  onClick={() => props.onUpload()}
                  className="nb-btn inline-flex h-12 items-center gap-2 bg-lime px-5 text-sm"
                >
                  <Upload size={16} aria-hidden />
                  {busy ? "Reading…" : "Upload .xlsx"}
                </button>
                <SampleMenu fixtures={props.fixtures} disabled={busy} onPick={(name) => props.onSample(name)} />
              </div>
              {props.loading !== undefined ? (
                <p role="status" className="text-sm font-semibold tabular-nums">
                  Reading {props.loading} in the worker
                </p>
              ) : props.error !== undefined ? (
                <p role="alert" className="flex items-start gap-1.5 text-sm font-semibold">
                  <TriangleAlert size={16} className="mt-0.5 shrink-0" aria-hidden />
                  {props.error}
                </p>
              ) : props.resumeName !== undefined ? (
                <button
                  type="button"
                  onClick={props.onResume}
                  className="nb-focus inline-flex w-fit items-center gap-1 border-b-2 border-ink text-sm font-bold uppercase hover:bg-lime"
                >
                  Back to {props.resumeName}
                  <ArrowRight size={14} aria-hidden />
                </button>
              ) : null}
            </div>
            <HowItWorks />
          </section>

          {/* Three steps in order. Patch & Export comes after a stress test, inside the workspace. */}
          <nav aria-label="How an audit runs" className="pointer-events-auto flex flex-wrap items-center justify-center gap-3">
            {LANDING_STEPS.map((capability, i) => (
              <Fragment key={capability.tab}>
                {i > 0 ? <ArrowRight size={20} className="shrink-0 text-ink" aria-hidden /> : null}
                <CapabilityButton
                  capability={capability}
                  active={active?.tab === capability.tab}
                  range={active?.tab === capability.tab ? active.range : undefined}
                  align={i < LANDING_STEPS.length / 2 ? "left" : "right"}
                  disabled={busy}
                  sampleName={props.defaultSample}
                  onEnter={(element) => enterCapability(capability.tab, element)}
                  onLeave={() => setActive((prev) => (prev?.tab === capability.tab ? undefined : prev))}
                  onOpen={() => props.onUpload(capability.tab)}
                  onSample={() => {
                    if (props.defaultSample !== undefined) props.onSample(props.defaultSample, capability.tab);
                  }}
                />
              </Fragment>
            ))}
          </nav>
        </div>

        {props.dragging ? (
          <div className="pointer-events-none absolute inset-3 z-40 flex items-center justify-center border-4 border-dashed border-ink bg-lime/60">
            <span className="nb ds-display bg-paper px-6 py-3 text-2xl">Drop .xlsx to open</span>
          </div>
        ) : null}
      </div>

      {/* The same status strip as the workspace. */}
      <footer className="flex h-9 shrink-0 items-stretch border-t-2 border-ink text-xs">
        <span className="flex items-center gap-1.5 border-r-2 border-ink bg-lime px-3 font-bold uppercase">
          <ShieldCheck size={14} aria-hidden />
          Local only · No network
        </span>
        <span className="flex min-w-0 items-center px-3 text-pencil">Your workbook is read in this browser tab and never uploaded.</span>
      </footer>
    </div>
  );
}
