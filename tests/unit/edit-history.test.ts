/**
 * Undo and Redo of grid edits (Phase 0 P0-4): the pure transitions of
 * src/components/edit-history.ts against a real worker `Session` and the
 * `WorkbookView` the grid reads, the keyboard shortcuts the grid maps to them,
 * and the toolbar's Redo button.
 */
import { readFile } from "node:fs/promises";
import path from "node:path";
import { createElement, isValidElement, type ReactElement, type ReactNode } from "react";
import { afterEach, describe, expect, it } from "vitest";
import {
  EMPTY_HISTORY,
  type EditHistory,
  type EditRequest,
  editShortcut,
  MAX_UNDO,
  runEdit,
  type SetCells,
  type ShortcutKeys,
} from "../../src/components/edit-history";
import { hasUnsavedWork } from "../../src/components/audit-state";
import Toolbar from "../../src/components/Toolbar";
import { contentText, WorkbookView } from "../../src/components/workbook-view";
import type { CellKey } from "../../src/core/contracts";
import { Session } from "../../src/worker/session";

const sessions: Session[] = [];
afterEach(() => {
  for (const session of sessions.splice(0)) session.dispose();
});

/** saas-runway: B1 Cash 1,200,000, B2 Revenue 85,000, B3 OpEx 235,000, B4 = OpEx-Revenue, B5 = Cash/MonthlyBurn (8). */
async function runway(): Promise<{ session: Session; view: WorkbookView }> {
  const file = await readFile(path.join(process.cwd(), "fixtures", "saas-runway.xlsx"));
  const bytes = new ArrayBuffer(file.byteLength);
  new Uint8Array(bytes).set(file);
  const session = new Session();
  sessions.push(session);
  const loaded = await session.load("saas-runway.xlsx", bytes);
  return { session, view: new WorkbookView(loaded.snapshot) };
}

/** Applies requests in order, as the workspace's edit queue does, and returns the final view and history. */
class Editor {
  history: EditHistory = EMPTY_HISTORY;
  writes = 0;
  view: WorkbookView;
  private readonly setCells: SetCells;

  constructor(view: WorkbookView, setCells: SetCells) {
    this.view = view;
    this.setCells = setCells;
  }

  async apply(request: EditRequest): Promise<boolean> {
    const outcome = await runEdit(this.history, this.view, request, (inputs) => {
      this.writes++;
      return this.setCells(inputs);
    });
    this.history = outcome.history;
    this.view = outcome.view;
    return outcome.applied;
  }

  edit(cells: Record<CellKey, string>): Promise<boolean> {
    return this.apply({ kind: "new", inputs: Object.entries(cells).map(([key, text]) => ({ key: key as CellKey, text })) });
  }

  undo(): Promise<boolean> {
    return this.apply({ kind: "undo" });
  }

  redo(): Promise<boolean> {
    return this.apply({ kind: "redo" });
  }

  /** "Re-check", and what Start audit does first on an edited workbook. */
  recheck(session: Session): void {
    const { snapshot, editCount } = session.rebase();
    this.view = this.view.rebased(snapshot, editCount);
  }

  value(key: CellKey): unknown {
    return this.view.cell(key)?.value;
  }
}

async function editor(): Promise<{ session: Session; editor: Editor }> {
  const { session, view } = await runway();
  return { session, editor: new Editor(view, (inputs) => session.setCells(inputs)) };
}

describe("edits after a re-check", () => {
  it("still count, until each one is undone", async () => {
    const { session, editor: e } = await editor();
    await e.edit({ "Runway!B3": "385,000" });
    await e.edit({ "Runway!B2": "100,000" });
    const { version } = e.view;
    e.recheck(session);
    // The regression: the count went back to 0, and with it "Download edited copy" and the unsaved warning.
    expect(e.view.editCount).toBe(2);
    expect(e.view.version).toBeGreaterThan(version);
    e.recheck(session);
    expect(e.view.editCount).toBe(2);
    expect((await session.exportEdits()).editCount).toBe(2);

    await e.undo();
    expect(e.view.editCount).toBe(1);
    await e.undo();
    expect(e.view.editCount).toBe(0);
    e.recheck(session);
    expect(e.view.editCount).toBe(0);
  });

  it("Undo shows what the file holds again, not the edit the re-check took in", async () => {
    const { session, editor: e } = await editor();
    await e.edit({ "Runway!B3": "385,000" });
    e.recheck(session);
    expect(e.value("Runway!B5")).toBe(4);

    await e.undo();
    // The regression: the grid kept 385,000 and 4, while the worker had the file's numbers.
    expect(e.value("Runway!B3")).toBe(235_000);
    expect(e.value("Runway!B5")).toBe(8);
    expect(e.view.editedKeys()).toEqual([]);

    await e.redo();
    expect(e.value("Runway!B3")).toBe(385_000);
    expect(e.value("Runway!B5")).toBe(4);
    expect(e.view.editCount).toBe(1);
  });

  it("Undo brings back a formula typed over, and empties a cell that was blank", async () => {
    const { session, editor: e } = await editor();
    const formula = e.view.cell("Runway!B4")?.formula;
    expect(formula).toBeDefined();
    await e.edit({ "Runway!B4": "1000", "Runway!D9": "7" });
    e.recheck(session);
    expect(e.view.cell("Runway!B4")?.formula).toBeUndefined();
    expect(e.value("Runway!D9")).toBe(7);

    await e.undo();
    expect(e.view.cell("Runway!B4")).toMatchObject({ formula, value: 150_000, edited: false });
    expect(e.view.cell("Runway!D9")).toBeUndefined();
    expect(e.value("Runway!B5")).toBe(8);
    expect([...e.view.formulaKeys()]).toContain("Runway!B4");
  });
});

describe("unsaved work", () => {
  const none = { editCount: 0, editsSaved: false, verifiedFixes: 0, fixesSaved: false };

  it("is edits or verified fixes that no downloaded file holds", () => {
    expect(hasUnsavedWork(none)).toBe(false);
    expect(hasUnsavedWork({ ...none, editCount: 1 })).toBe(true);
    expect(hasUnsavedWork({ ...none, editCount: 1, editsSaved: true })).toBe(false);
    expect(hasUnsavedWork({ ...none, verifiedFixes: 1 })).toBe(true);
    expect(hasUnsavedWork({ ...none, verifiedFixes: 1, fixesSaved: true })).toBe(false);
    // An edited copy holds no fix, so the fixes are still unsaved after it.
    expect(hasUnsavedWork({ editCount: 1, editsSaved: true, verifiedFixes: 1, fixesSaved: false })).toBe(true);
  });
});

describe("Undo and Redo of one cell", () => {
  it("Edit, Undo, Redo restores the edited value and its recalculated dependents", async () => {
    const { editor: e } = await editor();
    expect(e.value("Runway!B3")).toBe(235_000);
    expect(e.value("Runway!B5")).toBe(8);

    await e.edit({ "Runway!B3": "385,000" });
    expect(e.value("Runway!B3")).toBe(385_000);
    expect(e.value("Runway!B5")).toBe(4);

    await e.undo();
    expect(e.value("Runway!B3")).toBe(235_000);
    expect(e.value("Runway!B5")).toBe(8);

    expect(await e.redo()).toBe(true);
    // The regression: Redo wrote the value from before the edit, so the edit never came back.
    expect(e.value("Runway!B3")).toBe(385_000);
    expect(e.value("Runway!B5")).toBe(4);
    expect(e.history).toMatchObject({ undo: [{ inputs: [{ key: "Runway!B3", text: "385,000" }] }], redo: [] });
  });

  it("Redo of a formula edit writes the formula again", async () => {
    const { editor: e } = await editor();
    const before = contentText(e.view, "Runway!B4");
    await e.edit({ "Runway!B4": "=B3*2" });
    expect(e.value("Runway!B4")).toBe(470_000);
    await e.undo();
    expect(contentText(e.view, "Runway!B4")).toBe(before);
    expect(e.value("Runway!B4")).toBe(150_000);
    await e.redo();
    expect(contentText(e.view, "Runway!B4")).toBe("=B3*2");
    expect(e.value("Runway!B4")).toBe(470_000);
  });

  it("Undo after Redo takes the edit back out again", async () => {
    const { editor: e } = await editor();
    await e.edit({ "Runway!B3": "385,000" });
    await e.undo();
    await e.redo();
    expect(await e.undo()).toBe(true);
    expect(e.value("Runway!B3")).toBe(235_000);
    expect(e.value("Runway!B5")).toBe(8);
    expect(e.history.undo).toHaveLength(0);
    expect(e.history.redo).toHaveLength(1);
    // And Redo once more.
    await e.redo();
    expect(e.value("Runway!B3")).toBe(385_000);
  });

  it("walks several edits back and forward in order", async () => {
    const { editor: e } = await editor();
    await e.edit({ "Runway!B3": "300000" });
    await e.edit({ "Runway!B3": "400000" });
    await e.edit({ "Runway!B2": "100000" });
    await e.undo();
    await e.undo();
    expect(e.value("Runway!B3")).toBe(300_000);
    expect(e.value("Runway!B2")).toBe(85_000);
    await e.redo();
    expect(e.value("Runway!B3")).toBe(400_000);
    await e.redo();
    expect(e.value("Runway!B2")).toBe(100_000);
    expect(await e.redo()).toBe(false);
    expect(e.history.undo).toHaveLength(3);
  });
});

describe("Undo and Redo of a multi-cell paste", () => {
  it("Paste, Undo, Redo restores every pasted cell", async () => {
    const { editor: e } = await editor();
    await e.edit({ "Runway!B1": "2,400,000", "Runway!B2": "100,000", "Runway!B3": "400,000" });
    expect([e.value("Runway!B1"), e.value("Runway!B2"), e.value("Runway!B3"), e.value("Runway!B5")]).toEqual([2_400_000, 100_000, 400_000, 8]);

    await e.undo();
    expect([e.value("Runway!B1"), e.value("Runway!B2"), e.value("Runway!B3"), e.value("Runway!B5")]).toEqual([1_200_000, 85_000, 235_000, 8]);

    await e.redo();
    expect([e.value("Runway!B1"), e.value("Runway!B2"), e.value("Runway!B3"), e.value("Runway!B5")]).toEqual([2_400_000, 100_000, 400_000, 8]);
    // One paste is one step, in both directions.
    expect(e.history.undo).toHaveLength(1);
    expect(e.history.redo).toHaveLength(0);
  });
});

describe("history rules", () => {
  it("a new edit clears the redo stack", async () => {
    const { editor: e } = await editor();
    await e.edit({ "Runway!B3": "385,000" });
    await e.undo();
    expect(e.history.redo).toHaveLength(1);
    await e.edit({ "Runway!B2": "90,000" });
    expect(e.history.redo).toHaveLength(0);
    expect(await e.redo()).toBe(false);
    // Redo with nothing to redo writes nothing.
    expect(e.value("Runway!B3")).toBe(235_000);
    expect(e.value("Runway!B2")).toBe(90_000);
  });

  it("Undo and Redo on empty stacks write nothing", async () => {
    const { editor: e } = await editor();
    expect(await e.undo()).toBe(false);
    expect(await e.redo()).toBe(false);
    expect(e.writes).toBe(0);
    expect(e.history).toBe(EMPTY_HISTORY);
  });

  it("typing a cell's own content again is not an edit and keeps the redo stack", async () => {
    const { editor: e } = await editor();
    await e.edit({ "Runway!B3": "385,000" });
    await e.undo();
    const writes = e.writes;
    expect(await e.edit({ "Runway!B3": contentText(e.view, "Runway!B3") })).toBe(false);
    expect(e.writes).toBe(writes);
    expect(e.history.redo).toHaveLength(1);
  });

  it("a write the worker refuses leaves both stacks as they were", async () => {
    const { session, editor: e } = await editor();
    await e.edit({ "Runway!B3": "385,000" });
    await e.undo();
    const before = e.history;
    let fail = true;
    const flaky = new Editor(e.view, (inputs) => {
      if (fail) throw new Error("worker crashed");
      return session.setCells(inputs);
    });
    flaky.history = before;
    await expect(flaky.redo()).rejects.toThrow("worker crashed");
    expect(flaky.history).toBe(before);
    expect(flaky.value("Runway!B3")).toBe(235_000);
    fail = false;
    await flaky.redo();
    expect(flaky.value("Runway!B3")).toBe(385_000);
  });

  it(`keeps the last ${MAX_UNDO} steps`, async () => {
    const { editor: e } = await editor();
    for (let i = 1; i <= MAX_UNDO + 5; i++) await e.edit({ "Runway!B2": String(i) });
    expect(e.history.undo).toHaveLength(MAX_UNDO);
    expect(e.history.undo[0].inputs[0].text).toBe("6");
  });
});

describe("keyboard shortcuts", () => {
  const keys = (key: string, mods: Partial<ShortcutKeys> = {}): ShortcutKeys => ({
    key,
    ctrlKey: false,
    metaKey: false,
    shiftKey: false,
    altKey: false,
    ...mods,
  });

  it.each([
    ["Ctrl+Z", keys("z", { ctrlKey: true }), "undo"],
    ["Cmd+Z", keys("z", { metaKey: true }), "undo"],
    ["Ctrl+Shift+Z", keys("Z", { ctrlKey: true, shiftKey: true }), "redo"],
    ["Cmd+Shift+Z", keys("Z", { metaKey: true, shiftKey: true }), "redo"],
    ["Cmd+Shift+Z (lowercase key)", keys("z", { metaKey: true, shiftKey: true }), "redo"],
    ["Ctrl+Y", keys("y", { ctrlKey: true }), "redo"],
    ["Cmd+Y", keys("y", { metaKey: true }), "redo"],
    ["Ctrl+Z on a non-Latin layout", keys("я", { ctrlKey: true, code: "KeyZ" }), "undo"],
    ["Ctrl+Y on a non-Latin layout", keys("н", { ctrlKey: true, code: "KeyY" }), "redo"],
  ] as const)("%s", (_name, event, expected) => {
    expect(editShortcut(event)).toBe(expected);
  });

  it.each([
    ["Z alone", keys("z")],
    ["Shift+Z", keys("Z", { shiftKey: true })],
    ["Ctrl+Alt+Z (AltGr)", keys("z", { ctrlKey: true, altKey: true })],
    ["Ctrl+Shift+Y", keys("Y", { ctrlKey: true, shiftKey: true })],
    ["Ctrl+C", keys("c", { ctrlKey: true })],
  ] as const)("%s is not undo or redo", (_name, event) => {
    expect(editShortcut(event)).toBeUndefined();
  });
});

describe("toolbar Redo button", () => {
  /** Every element of a rendered tree, depth first. */
  function elements(node: ReactNode): ReactElement<Record<string, unknown>>[] {
    if (Array.isArray(node)) return node.flatMap(elements);
    if (!isValidElement<Record<string, unknown>>(node)) return [];
    return [node, ...elements(node.props.children as ReactNode)];
  }

  function toolbar(view: WorkbookView, canUndo: boolean, canRedo: boolean, calls: string[]) {
    const tree = Toolbar({
      view,
      busy: false,
      busyReason: undefined,
      canAudit: true,
      auditBlocked: undefined,
      running: false,
      cancelling: false,
      progress: undefined,
      needsRecheck: false,
      savingEdits: false,
      canUndo,
      canRedo,
      onOpenAnother: () => calls.push("open"),
      onCompare: () => calls.push("compare"),
      comparing: false,
      onAudit: () => calls.push("audit"),
      onCancel: () => calls.push("cancel"),
      onSaveEdits: () => calls.push("save"),
      onUndo: () => calls.push("undo"),
      onRedo: () => calls.push("redo"),
    });
    const button = (label: string) => {
      const found = elements(tree).find((element) => element.props["aria-label"] === label);
      if (found === undefined) throw new Error(`no ${label} button`);
      return found.props as { disabled: boolean; title: string; onClick: () => void };
    };
    return { redo: button("Redo"), undo: button("Undo") };
  }

  it("is enabled after an Undo and runs Redo, which restores the edit", async () => {
    const { editor: e } = await editor();
    await e.edit({ "Runway!B3": "385,000" });
    await e.undo();
    const calls: string[] = [];
    const { redo, undo } = toolbar(e.view, e.history.undo.length > 0, e.history.redo.length > 0, calls);
    expect(redo.disabled).toBe(false);
    expect(undo.disabled).toBe(true);
    redo.onClick();
    expect(calls).toEqual(["redo"]);
    await e.redo();
    expect(e.value("Runway!B3")).toBe(385_000);
  });

  it("is disabled with nothing to redo", async () => {
    const { view } = await runway();
    const { redo } = toolbar(view, false, false, []);
    expect(redo.disabled).toBe(true);
    expect(redo.title).toBe("Nothing to redo");
  });

  it("renders the Redo button's state into the page", async () => {
    const { renderToStaticMarkup } = await import("react-dom/server");
    const { view } = await runway();
    const props = { view, canUndo: false, canRedo: true } as const;
    const html = renderToStaticMarkup(
      createElement(Toolbar, {
        ...props,
        busy: false,
        busyReason: undefined,
        canAudit: true,
        auditBlocked: undefined,
        running: false,
        cancelling: false,
        progress: undefined,
        needsRecheck: false,
        savingEdits: false,
        onOpenAnother: () => undefined,
        onCompare: () => undefined,
        comparing: false,
        onAudit: () => undefined,
        onCancel: () => undefined,
        onSaveEdits: () => undefined,
        onUndo: () => undefined,
        onRedo: () => undefined,
      }),
    );
    expect(html).toMatch(/<button[^>]*title="Redo \(Ctrl\+Y\)"[^>]*aria-label="Redo"/);
    expect(html).not.toMatch(/<button[^>]*disabled=""[^>]*aria-label="Redo"/);
  });
});
