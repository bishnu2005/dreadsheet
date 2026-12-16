/**
 * The tab bar of open workbooks as pure state transitions, so its rules are
 * tested without React (tests/unit/workbook-tabs.test.ts): files refused by
 * name, a blank "new tab" page that the next file fills, and closing a tab,
 * after which the tab to its right takes over, as in a browser.
 *
 * Each workbook tab owns its worker; `DreadSheetApp` renders one
 * `WorkbookWorkspace` per entry, and unmounting it terminates that worker.
 */
import { fileNameProblem } from "../core/workbook-signature";
import type { InspectorTab, TabEntry, WorkbookSource } from "./types";

export interface TabsState {
  readonly tabs: readonly TabEntry[];
  readonly activeId: string | undefined;
  /** Ids handed out so far; the next tab gets `tab-<counter + 1>`. */
  readonly counter: number;
}

export const NO_TABS: TabsState = { tabs: [], activeId: undefined, counter: 0 };

export interface OpenItem {
  readonly fileName: string;
  readonly source: WorkbookSource;
}

/** The items DreadSheet reads, and a reason for each it refuses by name (".xlsm": "save a copy as .xlsx"). */
export function screenFiles<T extends { readonly fileName: string }>(items: readonly T[]): { accepted: T[]; refused: string[] } {
  const accepted: T[] = [];
  const refused: string[] = [];
  for (const item of items) {
    const problem = fileNameProblem(item.fileName);
    if (problem === undefined) accepted.push(item);
    // A reason that already starts with the file name is not prefixed with it again.
    else refused.push(problem.startsWith(item.fileName) ? problem : `${item.fileName}: ${problem}`);
  }
  return { accepted, refused };
}

/**
 * `items` in new tabs, each with its own id. The first takes the place of the
 * blank tab `into` when that tab is open, the rest follow it; otherwise they
 * go at the end. The first one becomes the active tab.
 */
export function openTabs(state: TabsState, items: readonly OpenItem[], into?: string, openTab?: InspectorTab): TabsState {
  if (items.length === 0) return state;
  let counter = state.counter;
  const opened: TabEntry[] = items.map((item) => {
    counter += 1;
    return { id: `tab-${counter}`, kind: "workbook", fileName: item.fileName, source: item.source, ...(openTab === undefined ? {} : { openTab }) };
  });
  const index = into === undefined ? -1 : state.tabs.findIndex((tab) => tab.id === into && tab.kind === "blank");
  const tabs = index < 0 ? [...state.tabs, ...opened] : [...state.tabs.slice(0, index), ...opened, ...state.tabs.slice(index + 1)];
  return { tabs, activeId: opened[0].id, counter };
}

/** The blank tab made active: the one already open, else a new one at the end. */
export function newBlankTab(state: TabsState): TabsState {
  const blank = state.tabs.find((tab) => tab.kind === "blank");
  if (blank !== undefined) return { ...state, activeId: blank.id };
  const counter = state.counter + 1;
  const id = `tab-${counter}`;
  return { tabs: [...state.tabs, { id, kind: "blank" }], activeId: id, counter };
}

/** The batch tab made active: the one already open, else a new one in place of the blank tab `into`, or at the end. */
export function openBatchTab(state: TabsState, into?: string): TabsState {
  const batch = state.tabs.find((tab) => tab.kind === "batch");
  if (batch !== undefined) return { ...state, activeId: batch.id };
  const counter = state.counter + 1;
  const opened: TabEntry = { id: `tab-${counter}`, kind: "batch" };
  const index = into === undefined ? -1 : state.tabs.findIndex((tab) => tab.id === into && tab.kind === "blank");
  const tabs = index < 0 ? [...state.tabs, opened] : state.tabs.map((tab, i) => (i === index ? opened : tab));
  return { tabs, activeId: opened.id, counter };
}

/** `id` made active, when that tab is open. */
export function selectTab(state: TabsState, id: string): TabsState {
  return state.tabs.some((tab) => tab.id === id) ? { ...state, activeId: id } : state;
}

/**
 * Without tab `id`. When it was the active tab, the tab to its right takes
 * over, else the new last tab; closing the last tab leaves none (the start page).
 */
export function closeTab(state: TabsState, id: string): TabsState {
  const index = state.tabs.findIndex((tab) => tab.id === id);
  if (index < 0) return state;
  const tabs = state.tabs.filter((tab) => tab.id !== id);
  const activeId = id === state.activeId ? tabs[Math.min(index, tabs.length - 1)]?.id : state.activeId;
  return { ...state, tabs, activeId };
}
