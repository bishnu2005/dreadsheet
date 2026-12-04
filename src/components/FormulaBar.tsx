"use client";

import type { CellKey } from "@/core/contracts";
import type { CellDisplayState } from "./audit-state";
import { formatPlain, formatScalar, splitKey } from "./format";
import TrustBadge from "./TrustBadge";
import type { WorkbookView } from "./types";

/** What the grid shows in the selected cell while a failing example is on screen. */
export interface ScenarioValue {
  readonly state: Exclude<CellDisplayState, "real">;
  /** The value shown in the grid (a test value, or a result under the test values). */
  readonly shown: string;
}

const SCENARIO_LABEL: Readonly<Record<ScenarioValue["state"], string>> = {
  whatIf: "Test value",
  chain: "Under the test values",
  broken: "Breaks under the test values",
  fixed: "With the fix, under the test values",
};

interface Props {
  readonly view: WorkbookView;
  readonly selected: CellKey | undefined;
  /** Set while the grid shows the failing example in the selected cell. */
  readonly scenario?: ScenarioValue;
}

export default function FormulaBar({ view, selected, scenario }: Props) {
  const cell = selected === undefined ? undefined : view.cells.get(selected);
  const entry = selected === undefined ? undefined : view.trust.get(selected);
  const input = selected === undefined ? undefined : view.inputByKey.get(selected);
  const name = selected === undefined ? undefined : view.names.get(selected);
  const address = selected === undefined ? "" : splitKey(selected).address;
  const content =
    cell === undefined ? "" : cell.formula !== undefined ? `=${cell.formula}` : formatScalar(cell.cached, cell.numFmt);
  const yours = cell === undefined ? "" : formatScalar(cell.cached ?? entry?.engineValue, cell.numFmt);

  return (
    <div className="flex h-10 shrink-0 items-stretch border-b-2 border-ink text-sm">
      <div className="flex w-40 shrink-0 items-center gap-1.5 border-r-2 border-ink px-2 tabular-nums" title={selected}>
        <span className="font-bold">{address}</span>
        {name !== undefined ? <span className="truncate text-pencil">{name}</span> : null}
      </div>
      <div className="flex w-10 shrink-0 items-center justify-center border-r border-grid font-semibold text-pencil italic" aria-hidden>
        fx
      </div>
      <output aria-label="Cell content" className="flex min-w-0 flex-1 items-center truncate px-2 tabular-nums" title={content}>
        {content}
      </output>
      {cell?.readError !== undefined ? <span className="flex shrink-0 items-center px-2 text-xs">Read error: {cell.readError}</span> : null}
      {input !== undefined && scenario === undefined ? (
        <span
          className="mr-2 flex shrink-0 items-center self-center border border-dashed border-ink px-1.5 text-xs font-bold"
          title="An input: DreadSheet varies this number in tests"
        >
          IN
        </span>
      ) : null}
      {scenario !== undefined ? (
        // A simulated value: say so, and show the user's own value next to it. No trust badge here,
        // because the Trust Ledger compares the values in the file, not test values.
        <div className="flex shrink-0 items-center gap-1.5 border-l border-grid px-2 text-xs tabular-nums">
          <span className={`font-bold ${scenario.state === "broken" ? "text-red-ink" : scenario.state === "fixed" ? "text-cool" : ""}`}>
            {SCENARIO_LABEL[scenario.state]}: {scenario.shown}
          </span>
          <span className="text-pencil">(your value: {yours === "" ? "empty" : yours})</span>
        </div>
      ) : entry !== undefined ? (
        <div className="flex shrink-0 items-center gap-2 border-l border-grid px-2" title={entry.reason}>
          <TrustBadge label={entry.label} />
          <span className="text-xs text-pencil tabular-nums">
            Excel saved {formatPlain(entry.excelValue)} · DreadSheet computes {formatPlain(entry.engineValue)}
          </span>
        </div>
      ) : null}
    </div>
  );
}
