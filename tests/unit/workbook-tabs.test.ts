/**
 * Multi-workbook tabs: the tab bar's transitions (src/components/tab-state.ts),
 * one worker per tab and what closing a tab does to it (src/worker/client.ts),
 * and the isolation of two workbook sessions (src/worker/session.ts).
 */
import { readFile } from "node:fs/promises";
import path from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { DEMO_SEED } from "../../src/core/contracts";
import { closeTab, newBlankTab, NO_TABS, openBatchTab, type OpenItem, openTabs, screenFiles, selectTab, type TabsState } from "../../src/components/tab-state";
import { DreadsheetWorkerClient, WorkerRequestError } from "../../src/worker/client";
import type { WorkerRequestMessage, WorkerResponseMessage } from "../../src/worker/protocol";
import { Session, SessionError } from "../../src/worker/session";

const sample = (name: string): OpenItem => ({ fileName: name, source: { kind: "demo" } });

function ids(state: TabsState): string[] {
  return state.tabs.map((tab) => (tab.kind === "workbook" ? `${tab.id}:${tab.fileName}` : `${tab.id}:${tab.kind}`));
}

describe("tab bar", () => {
  it("opens several workbooks at once, each in its own tab, and activates the first", () => {
    const state = openTabs(NO_TABS, [sample("a.xlsx"), sample("b.xlsx"), sample("c.xlsx")]);
    expect(ids(state)).toEqual(["tab-1:a.xlsx", "tab-2:b.xlsx", "tab-3:c.xlsx"]);
    expect(state.activeId).toBe("tab-1");
    const more = openTabs(state, [sample("d.xlsx")]);
    expect(ids(more).at(-1)).toBe("tab-4:d.xlsx");
    expect(more.activeId).toBe("tab-4");
  });

  it("opens one Batch tab: in place of a blank tab, or at the end, and the same one again later", () => {
    const blank = newBlankTab(openTabs(NO_TABS, [sample("a.xlsx")]));
    const inBlank = openBatchTab(blank, blank.activeId);
    expect(ids(inBlank)).toEqual(["tab-1:a.xlsx", "tab-3:batch"]);
    expect(inBlank.activeId).toBe("tab-3");
    const opened = openTabs(inBlank, [sample("b.xlsx")], "tab-3");
    // A file never takes the batch tab's place.
    expect(ids(opened)).toEqual(["tab-1:a.xlsx", "tab-3:batch", "tab-4:b.xlsx"]);
    const back = openBatchTab(opened);
    expect(ids(back)).toEqual(ids(opened));
    expect(back.activeId).toBe("tab-3");
    expect(ids(openBatchTab(NO_TABS))).toEqual(["tab-1:batch"]);
  });

  it("refuses files by name before reading them, and keeps the rest", () => {
    const { accepted, refused } = screenFiles([sample("model.xlsm"), sample("ok.xlsx"), sample("old.xls"), sample("data.csv"), sample("bin.xlsb")]);
    expect(accepted.map((item) => item.fileName)).toEqual(["ok.xlsx"]);
    expect(refused).toHaveLength(4);
    expect(refused[0]).toMatch(/^model\.xlsm: .*save a copy as \.xlsx/i);
    expect(refused.join(" ")).toMatch(/old\.xls: /);
    expect(refused.join(" ")).toMatch(/data\.csv: /);
  });

  it("refuses any other file type (a drop of a PDF or an image) with one clear sentence", () => {
    const { accepted, refused } = screenFiles([sample("report.pdf"), sample("photo.png")]);
    expect(accepted).toEqual([]);
    expect(refused).toEqual(["report.pdf is not an .xlsx workbook. Only .xlsx files are read.", "photo.png is not an .xlsx workbook. Only .xlsx files are read."]);
  });

  it("fills the blank new-tab page in place, and reuses it instead of adding a second blank", () => {
    let state = openTabs(NO_TABS, [sample("a.xlsx"), sample("b.xlsx")]);
    state = newBlankTab(state);
    expect(ids(state)).toEqual(["tab-1:a.xlsx", "tab-2:b.xlsx", "tab-3:blank"]);
    expect(state.activeId).toBe("tab-3");
    state = selectTab(state, "tab-1");
    state = newBlankTab(state);
    expect(state.tabs.filter((tab) => tab.kind === "blank")).toHaveLength(1);
    expect(state.activeId).toBe("tab-3");
    state = openTabs(state, [sample("c.xlsx"), sample("d.xlsx")], "tab-3");
    expect(ids(state)).toEqual(["tab-1:a.xlsx", "tab-2:b.xlsx", "tab-4:c.xlsx", "tab-5:d.xlsx"]);
    expect(state.activeId).toBe("tab-4");
  });

  it("closing the active tab hands over to its right-hand neighbor, then to the new last tab, then to the start page", () => {
    let state = openTabs(NO_TABS, [sample("a.xlsx"), sample("b.xlsx"), sample("c.xlsx")]);
    state = selectTab(state, "tab-2");
    state = closeTab(state, "tab-2");
    expect(ids(state)).toEqual(["tab-1:a.xlsx", "tab-3:c.xlsx"]);
    expect(state.activeId).toBe("tab-3");
    state = closeTab(state, "tab-3");
    expect(state.activeId).toBe("tab-1");
    state = closeTab(state, "tab-1");
    expect(state.tabs).toEqual([]);
    expect(state.activeId).toBeUndefined();
  });

  it("closing a tab in the background keeps the active tab, and ids are never reused", () => {
    let state = openTabs(NO_TABS, [sample("a.xlsx"), sample("b.xlsx")]);
    state = selectTab(state, "tab-2");
    state = closeTab(state, "tab-1");
    expect(state.activeId).toBe("tab-2");
    state = openTabs(state, [sample("a.xlsx")]);
    expect(ids(state)).toEqual(["tab-2:b.xlsx", "tab-3:a.xlsx"]);
    expect(closeTab(state, "tab-99")).toBe(state);
    expect(selectTab(state, "tab-99")).toBe(state);
  });

  it("passes the inspector tab to open along with the workbook", () => {
    const state = openTabs(NO_TABS, [sample("a.xlsx")], undefined, "rules");
    const [tab] = state.tabs;
    expect(tab.kind === "workbook" && tab.openTab).toBe("rules");
  });
});

/** A stand-in for the browser's Worker: records what the client posts and lets the test answer. */
class StubWorker {
  static created: StubWorker[] = [];
  readonly posted: WorkerRequestMessage[] = [];
  readonly options: unknown;
  terminated = false;
  private readonly listeners = new Map<string, ((event: unknown) => void)[]>();

  constructor(url: URL, options: unknown) {
    this.options = options;
    expect(url.pathname.endsWith("dreadsheet.worker.ts")).toBe(true);
    StubWorker.created.push(this);
  }

  addEventListener(type: string, listener: (event: unknown) => void): void {
    this.listeners.set(type, [...(this.listeners.get(type) ?? []), listener]);
  }

  postMessage(message: WorkerRequestMessage): void {
    if (this.terminated) throw new Error("posted to a terminated worker");
    this.posted.push(message);
  }

  terminate(): void {
    this.terminated = true;
  }

  reply(message: WorkerResponseMessage): void {
    for (const listener of this.listeners.get("message") ?? []) listener({ data: message });
  }

  crash(message: string): void {
    for (const listener of this.listeners.get("error") ?? []) listener({ message });
  }
}

describe("one worker per workbook tab", () => {
  const saved = (globalThis as { Worker?: unknown }).Worker;
  beforeEach(() => {
    StubWorker.created = [];
    (globalThis as { Worker?: unknown }).Worker = StubWorker;
  });
  afterEach(() => {
    (globalThis as { Worker?: unknown }).Worker = saved;
  });

  it("gives every tab its own worker, and answers go only to the client that asked", async () => {
    const first = new DreadsheetWorkerClient(() => undefined);
    const second = new DreadsheetWorkerClient(() => undefined);
    expect(StubWorker.created).toHaveLength(2);
    const [w1, w2] = StubWorker.created;
    const a = first.compile([]);
    const b = second.compile([]);
    expect(w1.posted.map((message) => message.type)).toEqual(["COMPILE_RULES"]);
    expect(w2.posted.map((message) => message.type)).toEqual(["COMPILE_RULES"]);
    // Request ids are per client: the same id in the other worker answers nothing here.
    w2.reply({ type: "RULES_COMPILED", requestId: w2.posted[0].requestId, rules: [] });
    w1.reply({ type: "RULES_COMPILED", requestId: w1.posted[0].requestId, rules: [] });
    await expect(a).resolves.toMatchObject({ type: "RULES_COMPILED" });
    await expect(b).resolves.toMatchObject({ type: "RULES_COMPILED" });
  });

  it("closing a tab terminates its worker, fails what was in flight with CANCELLED, and refuses later requests", async () => {
    const client = new DreadsheetWorkerClient(() => undefined);
    const other = new DreadsheetWorkerClient(() => undefined);
    const [worker, otherWorker] = StubWorker.created;
    const running = client.fuzz(DEMO_SEED, 10_000, [], () => undefined);
    const otherRunning = other.compile([]);
    client.terminate();
    expect(client.terminated).toBe(true);
    expect(worker.terminated).toBe(true);
    const error = await running.promise.catch((reason: unknown) => reason);
    expect(error).toBeInstanceOf(WorkerRequestError);
    expect((error as WorkerRequestError).code).toBe("CANCELLED");
    expect((error as WorkerRequestError).message).toBe("The workbook was closed.");
    // Nothing reaches the terminated worker afterward.
    await expect(client.compile([])).rejects.toMatchObject({ code: "CANCELLED" });
    client.cancel(running.requestId);
    client.terminate();
    expect(worker.posted).toHaveLength(1);
    // The other tab is untouched.
    expect(otherWorker.terminated).toBe(false);
    otherWorker.reply({ type: "RULES_COMPILED", requestId: otherWorker.posted[0].requestId, rules: [] });
    await expect(otherRunning).resolves.toMatchObject({ type: "RULES_COMPILED" });
  });

  it("a crashed worker fails its requests and reports the crash once", async () => {
    const crashes: string[] = [];
    const client = new DreadsheetWorkerClient((message) => crashes.push(message));
    const [worker] = StubWorker.created;
    const pending = client.rebase();
    worker.crash("out of memory");
    await expect(pending).rejects.toMatchObject({ code: "INTERNAL", message: "out of memory" });
    expect(crashes).toEqual(["out of memory"]);
  });

  it("routes progress to the request that asked and rejects an answer of the wrong type", async () => {
    const client = new DreadsheetWorkerClient(() => undefined);
    const [worker] = StubWorker.created;
    const stages: string[] = [];
    const running = client.verify("patch:1", (progress) => stages.push(progress.stage));
    const { requestId } = worker.posted[0];
    worker.reply({ type: "PROGRESS", requestId, stage: "Testing the fix", done: 0, total: 2 });
    worker.reply({ type: "RULES_COMPILED", requestId, rules: [] });
    expect(stages).toEqual(["Testing the fix"]);
    await expect(running.promise).rejects.toMatchObject({ code: "INTERNAL" });
  });
});

describe("workbook sessions are isolated", () => {
  const sessions: Session[] = [];
  afterEach(() => {
    for (const session of sessions.splice(0)) session.dispose();
  });
  async function bytesOf(fileName: string): Promise<ArrayBuffer> {
    const file = await readFile(path.join(process.cwd(), "fixtures", fileName));
    const bytes = new ArrayBuffer(file.byteLength);
    new Uint8Array(bytes).set(file);
    return bytes;
  }

  it("keeps edits, audits, and verified fixes of one workbook out of another, and disposing one leaves the other working", async () => {
    const a = new Session();
    const b = new Session();
    sessions.push(a, b);
    const loadedA = await a.load("saas-runway.xlsx", await bytesOf("saas-runway.xlsx"));
    const loadedB = await b.load("saas-runway.xlsx", await bytesOf("saas-runway.xlsx"));
    // The same file in two tabs: an edit in one recalculates only that tab.
    const edited = a.setCells([{ key: "Runway!B1", text: "999999" }]);
    expect(edited.editCount).toBe(1);
    expect(a.editCount).toBe(1);
    expect(b.editCount).toBe(0);
    const specsB = loadedB.rules.map((rule) => rule.spec);
    const doneB = await b.runFuzz(DEMO_SEED, 2_000, specsB);
    const candidate = doneB.candidates.find((entry) => entry.patch !== undefined);
    expect(candidate?.patch).toBeDefined();
    if (candidate?.patch === undefined) return;
    // A fix proposed in tab B is unknown to tab A.
    await expect(a.verifyProposal(candidate.patch.patchId)).rejects.toMatchObject({ code: "PATCH_NOT_VERIFIED" });
    const verified = await b.verifyProposal(candidate.patch.patchId);
    expect(verified.receipt.passed).toBe(true);
    // Closing tab A releases its engine; tab B keeps its audit and exports its fix.
    a.dispose();
    expect(a.editCount).toBe(0);
    expect(() => a.compile(loadedA.rules.map((rule) => rule.spec))).toThrow(SessionError);
    const exported = await b.exportXlsx([verified.patchId]);
    expect(exported.fileName).toBe("saas-runway.verified.xlsx");
  });
});
