/**
 * Batch mode (Phase 2 item 2) in Node, with the worker session the browser
 * uses behind each client: 20 files on two lanes, results equal to one
 * workbook's own audit, a bad file or a crashed worker that takes only itself
 * down, Stop, and the CSV.
 */
import { createHash } from "node:crypto";
import { beforeAll, describe, expect, it } from "vitest";
import { BATCH_LANES, type BatchClient, type BatchFile, type BatchRowState, MAX_BATCH_FILES, runBatch } from "../../src/components/batch/batch-runner";
import { type BatchRow, reportNames, summaryRows, verdictOf } from "../../src/components/batch/batch-summary";
import { DEMO_SEED } from "../../src/core/contracts";
import { csvBytes, csvText } from "../../src/core/csv";
import { Session } from "../../src/worker/session";
import { bytesOf } from "./support/flow";
import { auditedFile } from "./support/report";

const FIXTURES = ["saas-runway.xlsx", "unit-margin.xlsx", "loan-irr.xlsx", "ugly-edge-cases.xlsx"];
const NOW = "2026-12-16T09:30:00.000Z";

/** Sessions open right now, and the most there ever were. */
interface Gauge {
  open: number;
  most: number;
  made: number;
}

/** A client with the worker's session in this process, answering after a turn of the event loop. */
function sessionClient(gauge: Gauge): BatchClient {
  const session = new Session();
  gauge.made += 1;
  gauge.open += 1;
  gauge.most = Math.max(gauge.most, gauge.open);
  let ended = false;
  const run = <T>(work: () => Promise<T>) => ({
    requestId: "test",
    promise: new Promise<void>((resolve) => setTimeout(resolve, 0)).then(() => {
      if (ended) throw new Error("The workbook was closed.");
      return work();
    }),
  });
  return {
    load: (fileName, bytes) => run(async () => ({ type: "WORKBOOK_LOADED", requestId: "test", ...(await session.load(fileName, bytes)) })),
    fuzz: (seed, numRuns, rules) => run(async () => ({ type: "FUZZ_DONE", requestId: "test", ...(await session.runFuzz(seed, numRuns, rules)) })),
    verify: (patchId) => run(async () => ({ type: "PATCH_VERIFIED", requestId: "test", ...(await session.verifyProposal(patchId)) })),
    terminate: () => {
      if (ended) return;
      ended = true;
      gauge.open -= 1;
      session.dispose();
    },
  };
}

function fixture(name: string, id: string): BatchFile {
  return { id, fileName: name, byteLength: 1, read: () => bytesOf(`fixtures/${name}`) };
}

async function run(files: readonly BatchFile[], change: { readonly createClient?: (onCrash: (message: string) => void, gauge: Gauge) => BatchClient; readonly stopWhen?: (states: ReadonlyMap<string, BatchRowState>) => boolean } = {}) {
  const gauge: Gauge = { open: 0, most: 0, made: 0 };
  const states = new Map<string, BatchRowState>();
  const controller = new AbortController();
  await runBatch(files, {
    createClient: (onCrash) => change.createClient?.(onCrash, gauge) ?? sessionClient(gauge),
    onRow: (id, state) => {
      states.set(id, state);
      if (change.stopWhen?.(states) === true) controller.abort();
    },
    signal: controller.signal,
    numRuns: 300,
    now: () => new Date(NOW),
  });
  return { gauge, states };
}

function reportOf(states: ReadonlyMap<string, BatchRowState>, id: string) {
  const state = states.get(id);
  if (state?.status !== "done") throw new Error(`${id} is ${state?.status}: ${state?.status === "failed" ? state.message : ""}`);
  return state.report;
}

describe("a batch of 20 files", () => {
  const files = Array.from({ length: MAX_BATCH_FILES }, (_, i) => fixture(FIXTURES[i % FIXTURES.length], `row-${i}`));
  let outcome: Awaited<ReturnType<typeof run>>;

  beforeAll(async () => {
    outcome = await run(files);
  }, 120_000);

  it("finishes every file, two at a time, each in a worker of its own that is ended", () => {
    expect(outcome.states.size).toBe(20);
    expect([...outcome.states.values()].map((state) => state.status)).toEqual(Array.from({ length: 20 }, () => "done"));
    expect(outcome.gauge).toEqual({ open: 0, most: BATCH_LANES, made: 20 });
  });

  it("gives every copy of a file the same report, with the file's own SHA-256", async () => {
    for (const [i, name] of FIXTURES.entries()) {
      const first = reportOf(outcome.states, `row-${i}`);
      expect(first.file.sha256).toBe(createHash("sha256").update(new Uint8Array(await bytesOf(`fixtures/${name}`))).digest("hex"));
      for (let j = i + FIXTURES.length; j < files.length; j += FIXTURES.length) {
        const other = reportOf(outcome.states, `row-${j}`);
        expect(other.rules).toEqual(first.rules);
        expect(other.findings).toEqual(first.findings);
        expect(other.receipts.map((receipt) => ({ ...receipt, createdAt: "" }))).toEqual(first.receipts.map((receipt) => ({ ...receipt, createdAt: "" })));
      }
    }
  });
});

describe("a batch next to a workbook's own tab", () => {
  it("finds and fixes what the workbook's own audit finds and fixes", async () => {
    const alone = await auditedFile("saas-runway.xlsx", await bytesOf("fixtures/saas-runway.xlsx"), { download: false, generatedAt: NOW });
    const states = new Map<string, BatchRowState>();
    const gauge: Gauge = { open: 0, most: 0, made: 0 };
    await runBatch([fixture("saas-runway.xlsx", "one")], { createClient: () => sessionClient(gauge), onRow: (id, state) => states.set(id, state), signal: new AbortController().signal, now: () => new Date(NOW) });
    const batch = reportOf(states, "one");
    expect(batch.totals.fixed).toBeGreaterThan(0);
    const timeless = (report: typeof batch) => ({ ...report, receipts: report.receipts.map((receipt) => ({ ...receipt, createdAt: "" })) });
    expect(timeless(batch)).toEqual(timeless(alone.report));
  }, 60_000);
});

describe("a batch with trouble in it", () => {
  const broken: BatchFile = { id: "bad", fileName: "broken.xlsx", byteLength: 4, read: () => Promise.resolve(new Uint8Array([1, 2, 3, 4]).buffer) };
  const unreadable: BatchFile = { id: "gone", fileName: "gone.xlsx", byteLength: 4, read: () => Promise.reject(new Error("The file could not be read. It may have been moved or deleted.")) };

  it("goes on past a file that does not open and one that cannot be read", async () => {
    const { states, gauge } = await run([broken, fixture("unit-margin.xlsx", "a"), unreadable, fixture("loan-irr.xlsx", "b")]);
    expect([...states.entries()].map(([id, state]) => [id, state.status]).sort()).toEqual([["a", "done"], ["b", "done"], ["bad", "failed"], ["gone", "failed"]]);
    expect(states.get("gone")).toEqual({ status: "failed", message: "The file could not be read. It may have been moved or deleted." });
    expect(gauge.open).toBe(0);
  });

  it("fails only the file whose worker crashes, and goes on", async () => {
    const { states, gauge } = await run([fixture("saas-runway.xlsx", "crash"), fixture("unit-margin.xlsx", "a"), fixture("loan-irr.xlsx", "b")], {
      createClient: (onCrash, gauge) => {
        const client = sessionClient(gauge);
        if (gauge.made !== 1) return client;
        return {
          ...client,
          fuzz: () => {
            setTimeout(() => onCrash("out of memory"), 0);
            return { requestId: "test", promise: new Promise(() => undefined) };
          },
        };
      },
    });
    expect(states.get("crash")).toEqual({ status: "failed", message: "out of memory" });
    expect(states.get("a")?.status).toBe("done");
    expect(states.get("b")?.status).toBe("done");
    expect(gauge.open).toBe(0);
  });

  it("opens a workbook with no formulas and says there was nothing to test", async () => {
    const file: BatchFile = { id: "plain", fileName: "07b-zero-formula.xlsx", byteLength: 1, read: () => bytesOf("tests/stress-workbooks/07b-zero-formula.xlsx") };
    const report = reportOf((await run([file])).states, "plain");
    expect(report.totals.rules).toBe(0);
    expect(verdictOf(report)).toEqual({ text: "Nothing to test", tone: "open" });
  });

  it("ends the open workers and leaves the rest alone when stopped", async () => {
    const files = Array.from({ length: 6 }, (_, i) => fixture("saas-runway.xlsx", `row-${i}`));
    const { states, gauge } = await run(files, { stopWhen: (all) => [...all.values()].some((state) => state.status === "done") });
    const kinds = [...states.values()].map((state) => state.status);
    expect(states.size).toBe(6);
    expect(kinds).toContain("done");
    expect(kinds.filter((kind) => kind === "stopped").length).toBeGreaterThanOrEqual(4);
    expect(kinds).not.toContain("running");
    expect(gauge.open).toBe(0);
    expect(gauge.made).toBeLessThanOrEqual(3);
  });
});

describe("the batch summary", () => {
  let rows: BatchRow[];

  beforeAll(async () => {
    const { states } = await run([fixture("saas-runway.xlsx", "one"), fixture("saas-runway.xlsx", "two")]);
    rows = [
      ...["one", "two"].map((id): BatchRow => ({ id, fileName: "Plan, 2026.xlsx", byteLength: 10, state: states.get(id) ?? { status: "waiting" } })),
      { id: "bad", fileName: "=cmd.xlsx", byteLength: 4, state: { status: "failed", message: 'Not a "real" workbook.' } },
      { id: "late", fileName: "late.xlsx", byteLength: 5, state: { status: "waiting" } },
    ];
  });

  it("writes one CSV line per file, with the figures of its report", () => {
    const [header, first, , bad, late] = summaryRows(rows);
    const report = rows[0].state.status === "done" ? rows[0].state.report : undefined;
    const value = (row: readonly (string | number | undefined)[], column: string) => row[header.indexOf(column)];
    expect(value(first, "SHA-256")).toBe(report?.file.sha256);
    expect(value(first, "Rules broken")).toBe(report?.totals.broke);
    expect(value(first, "Broken rules with a verified fix")).toBe(report?.totals.fixed);
    expect(value(first, "Test ID (seed)")).toBe(DEMO_SEED);
    expect(value(bad, "Result")).toBe("Could not be checked");
    expect(value(bad, "Note")).toBe('Not a "real" workbook.');
    expect(value(late, "Result")).toBe("Not run");
    for (const row of summaryRows(rows)) expect(row).toHaveLength(header.length);
  });

  it("quotes commas and quotes, and never lets a file name run as a formula in Excel", () => {
    const lines = csvText(summaryRows(rows)).split("\r\n");
    expect(lines).toHaveLength(6);
    expect(lines[1].startsWith('"Plan, 2026.xlsx",')).toBe(true);
    expect(lines[3].startsWith("'=cmd.xlsx,")).toBe(true);
    expect(lines[3]).toContain('"Not a ""real"" workbook."');
    expect([...csvBytes([["Łódź"]]).slice(0, 3)]).toEqual([0xef, 0xbb, 0xbf]);
    expect(csvText([[1.5, undefined, "a\nb", "-1", " =1+1", "@x"]])).toBe("1.5,,\"a\nb\",'-1,' =1+1,'@x\r\n");
  });

  it("names the reports after their files, and apart when two files share a name", () => {
    expect([...reportNames(rows).values()]).toEqual(["Plan, 2026.audit-report.pdf", "Plan, 2026 (2).audit-report.pdf"]);
  });
});
