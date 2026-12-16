/**
 * Undo and redo of grid edits as pure transitions, so the rules are tested
 * against a real worker `Session` without React (tests/unit/edit-history.test.ts).
 *
 * A step is what was typed (`inputs`) and what each of those cells held just
 * before (`previous`). Undo writes `previous` back and moves the step to the
 * redo stack; Redo writes `inputs` again and moves the same step back to the
 * undo stack. A new edit clears the redo stack, as in Excel. A step moves only
 * after the worker applied it, so a failed write leaves both stacks as they were.
 */
import type { CellKey } from "@/core/contracts";
import type { CellChanges, CellInput, EditedCell } from "@/worker/protocol";
import { contentText, type WorkbookView } from "./workbook-view";

/** One undoable edit: what was typed, and what each cell held before. */
export interface EditStep {
  readonly inputs: readonly CellInput[];
  readonly previous: readonly CellInput[];
}

export interface EditHistory {
  /** Oldest first; Undo takes the last one. */
  readonly undo: readonly EditStep[];
  /** Oldest first; Redo takes the last one. */
  readonly redo: readonly EditStep[];
}

/** Undo steps kept; older ones drop off the bottom. */
export const MAX_UNDO = 100;

export const EMPTY_HISTORY: EditHistory = Object.freeze({ undo: [], redo: [] });

export type EditRequest =
  | { readonly kind: "new"; readonly inputs: readonly CellInput[] }
  | { readonly kind: "undo" }
  | { readonly kind: "redo" };

/** What the worker answers to a write: the shape of `CELLS_SET` and of `Session.setCells`. */
export interface CellsSetResult {
  readonly edited: readonly EditedCell[];
  readonly changes: CellChanges;
  readonly editCount: number;
}

export type SetCells = (inputs: readonly CellInput[]) => Promise<CellsSetResult> | CellsSetResult;

export interface EditOutcome {
  readonly history: EditHistory;
  readonly view: WorkbookView;
  /** False when nothing was written: an empty stack, or a new edit that types each cell's own content again. */
  readonly applied: boolean;
}

/** What each cell of `inputs` holds in `view`, as an editor would show it. */
export function previousOf(view: WorkbookView, inputs: readonly CellInput[]): CellInput[] {
  return inputs.map((input): CellInput => ({ key: input.key, text: contentText(view, input.key) }));
}

/** The cells a step writes, for tests and messages. */
export function stepKeys(step: EditStep): CellKey[] {
  return step.inputs.map((input) => input.key);
}

/**
 * Runs one edit request: writes through `setCells`, then returns the new view
 * and history. `view` must be the view after every earlier request, since a
 * step's `previous` is read from it. Throws what `setCells` throws, with the
 * history unchanged.
 */
export async function runEdit(history: EditHistory, view: WorkbookView, request: EditRequest, setCells: SetCells): Promise<EditOutcome> {
  const unchanged: EditOutcome = { history, view, applied: false };
  let step: EditStep | undefined;
  let write: readonly CellInput[];
  if (request.kind === "new") {
    if (request.inputs.length === 0) return unchanged;
    const previous = previousOf(view, request.inputs);
    // Typing a cell's own content again changes nothing: no request and no undo step.
    if (request.inputs.every((input, i) => input.text === previous[i].text)) return unchanged;
    step = { inputs: request.inputs, previous };
    write = request.inputs;
  } else {
    step = (request.kind === "undo" ? history.undo : history.redo).at(-1);
    if (step === undefined) return unchanged;
    // Undo writes back what the cells held; Redo writes what was typed.
    write = request.kind === "undo" ? step.previous : step.inputs;
  }

  const response = await setCells(write);
  const next = view.withChanges(response.edited, response.changes, response.editCount);
  switch (request.kind) {
    case "new":
      return { view: next, applied: true, history: { undo: [...history.undo, step].slice(-MAX_UNDO), redo: [] } };
    case "undo":
      return { view: next, applied: true, history: { undo: history.undo.slice(0, -1), redo: [...history.redo, step] } };
    case "redo":
      return { view: next, applied: true, history: { undo: [...history.undo, step].slice(-MAX_UNDO), redo: history.redo.slice(0, -1) } };
  }
}

/** The modifier and key fields of a keyboard event that `editShortcut` reads. */
export interface ShortcutKeys {
  readonly key: string;
  /** Physical key, e.g. "KeyZ": used when the layout types a non-Latin letter. */
  readonly code?: string;
  readonly ctrlKey: boolean;
  readonly metaKey: boolean;
  readonly shiftKey: boolean;
  readonly altKey: boolean;
}

/**
 * Undo and redo shortcuts, as Excel and the browser read them: Ctrl+Z or
 * Cmd+Z undo; Ctrl+Y, Cmd+Y, Ctrl+Shift+Z, and Cmd+Shift+Z redo. Alt (or
 * AltGr, which browsers report as Ctrl+Alt) is never a shortcut here.
 */
export function editShortcut(event: ShortcutKeys): "undo" | "redo" | undefined {
  if (!(event.ctrlKey || event.metaKey) || event.altKey) return undefined;
  const typed = event.key.toLowerCase();
  const letter = /^[a-z]$/.test(typed) ? typed : event.code === "KeyZ" ? "z" : event.code === "KeyY" ? "y" : undefined;
  if (letter === "z") return event.shiftKey ? "redo" : "undo";
  if (letter === "y" && !event.shiftKey) return "redo";
  return undefined;
}
