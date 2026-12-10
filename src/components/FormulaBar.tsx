"use client";

import { useRef, useState } from "react";
import type { CellKey } from "@/core/contracts";
import type { CellDisplayState } from "./audit-state";
import { formatPlain, formatScalar, splitKey } from "./format";
import TrustBadge from "./TrustBadge";
import { contentText, type WorkbookView } from "./workbook-view";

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
  /** Why editing is locked; `undefined` when the formula bar accepts edits. */
  readonly editBlocked: string | undefined;
  /** Writes `text` into `key`, Excel's way ("=" starts a formula). */
  readonly onCommit: (key: CellKey, text: string) => void;
  /** Goes to an address typed into the name box (`B5` or `Sheet!B5`). */
  readonly onNavigate: (address: string) => boolean;
  /** Puts focus back on the grid after Enter or Escape. */
  readonly onDone: () => void;
}

export default function FormulaBar({ view, selected, scenario, editBlocked, onCommit, onNavigate, onDone }: Props) {
  const cell = selected === undefined ? undefined : view.cell(selected);
  const entry = selected === undefined ? undefined : view.trust(selected);
  const name = selected === undefined ? undefined : view.names.get(selected);
  const address = selected === undefined ? "" : splitKey(selected).address;
  const content = contentText(view, selected);
  const yours = cell === undefined ? "" : formatScalar(cell.value, cell.numFmt);
  // A draft belongs to the cell and content it was typed over; selecting another cell (or the cell
  // changing underneath) shows the cell's own content again.
  const [edit, setEdit] = useState<{ key: CellKey | undefined; base: string; text: string }>();
  const [nameEdit, setNameEdit] = useState<{ address: string; text: string; error: boolean }>();
  const draft = edit !== undefined && edit.key === selected && edit.base === content ? edit.text : content;
  const name$ = nameEdit !== undefined && nameEdit.address === address ? nameEdit : { address, text: address, error: false };
  const setDraft = (text: string) => setEdit({ key: selected, base: content, text });
  const textCell = typeof cell?.value === "string" && cell.formula === undefined && cell.value.startsWith("=");
  // Enter and Escape hand focus back to the grid, which blurs this input at once, before React has
  // re-rendered: the blur must not commit the draft a second time (Enter) or at all (Escape).
  const leaving = useRef(false);
  const leave = () => {
    leaving.current = true;
    try {
      setEdit(undefined);
      onDone();
    } finally {
      leaving.current = false;
    }
  };

  return (
    <div className="flex h-10 shrink-0 items-stretch border-b-2 border-ink text-sm">
      <div className="flex w-44 shrink-0 items-center gap-1 border-r-2 border-ink px-1" title={selected}>
        <input
          aria-label="Name box: type a cell address and press Enter to go there"
          value={name$.text}
          onChange={(event) => setNameEdit({ address, text: event.target.value, error: false })}
          onKeyDown={(event) => {
            if (event.key === "Enter") {
              event.preventDefault();
              const ok = onNavigate(name$.text.trim());
              setNameEdit(ok ? undefined : { address, text: name$.text, error: true });
              if (ok) onDone();
            } else if (event.key === "Escape") {
              setNameEdit(undefined);
              onDone();
            }
          }}
          aria-invalid={name$.error}
          className={`h-7 w-16 min-w-0 border bg-paper px-1 font-bold tabular-nums focus-visible:bg-lime/30 focus-visible:outline-none ${name$.error ? "border-dashed border-red-ink" : "border-transparent"}`}
        />
        {name !== undefined ? <span className="min-w-0 truncate text-pencil">{name}</span> : null}
      </div>
      <div className="flex w-10 shrink-0 items-center justify-center border-r border-grid font-semibold text-pencil italic" aria-hidden>
        fx
      </div>
      <input
        aria-label="Cell content: edit and press Enter"
        value={draft}
        disabled={selected === undefined}
        readOnly={editBlocked !== undefined}
        title={editBlocked !== undefined ? `Editing is paused: ${editBlocked}` : textCell ? "This cell holds text that starts with “=”; it is not a formula." : content}
        onChange={(event) => setDraft(event.target.value)}
        onKeyDown={(event) => {
          if (selected === undefined) return;
          if (event.key === "Enter") {
            event.preventDefault();
            if (editBlocked === undefined && draft !== content) onCommit(selected, draft);
            leave();
          } else if (event.key === "Escape") {
            event.preventDefault();
            leave();
          }
        }}
        onBlur={() => {
          if (leaving.current) return;
          if (selected !== undefined && editBlocked === undefined && draft !== content) onCommit(selected, draft);
          setEdit(undefined);
        }}
        className="min-w-0 flex-1 bg-transparent px-2 tabular-nums focus-visible:bg-lime/20 focus-visible:outline-none"
      />
      {textCell ? (
        <span className="flex shrink-0 items-center border-l border-grid px-2 text-[11px] font-bold uppercase" title="Text, not a formula: Excel will not run it">
          Text
        </span>
      ) : null}
      {cell?.readError === true ? <span className="flex shrink-0 items-center px-2 text-xs">The file holds a value DreadSheet could not read here.</span> : null}
      {cell?.input === true && scenario === undefined ? (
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
      ) : cell?.edited === true || cell?.recalculated === true ? (
        <div className="flex shrink-0 items-center gap-2 border-l border-grid px-2 text-xs" title={entry?.reason}>
          <span className="border-2 border-dashed border-ink px-1.5 font-bold uppercase">{cell.edited ? "Edited" : "Recalculated"}</span>
          <span className="text-pencil">Excel has not calculated this value yet</span>
        </div>
      ) : entry !== undefined ? (
        <div className="flex shrink-0 items-center gap-2 border-l border-grid px-2" title={entry.reason}>
          <TrustBadge label={entry.label} />
          <span className="hidden text-xs text-pencil tabular-nums xl:inline">
            Excel saved {formatPlain(entry.excelValue)} · DreadSheet computes {formatPlain(entry.engineValue)}
          </span>
        </div>
      ) : null}
    </div>
  );
}
