/**
 * Shared harness for the Property_Suite (01-engine-core task 11). Test-only.
 *
 * - `PROPERTY_PARAMS`: seed 4242 and at least 100 runs for every property (Req 17.2).
 * - Fixture fuzz jobs for P4, P5, P6, and P8: a fixture from the Fixture_Set, a non-empty
 *   subset of its input cells with generated `FuzzDomain`s, and a non-empty subset of its
 *   rule texts (a Monotonic rule only when its varied input is fuzzed). Every
 *   `FuzzJobConfig` built here uses `timeLimitMs = DETERMINISTIC_TIME_LIMIT_MS` (Req 17.13).
 * - `runJob` and `verifyOrFail` fail the calling property on an interruption (Req 17.14).
 */
import { readFile } from "node:fs/promises";
import path from "node:path";
import { fc } from "@fast-check/vitest";
import { expect } from "vitest";
import {
  type CellRef,
  type CellScalar,
  type FuzzDomain,
  type FuzzJobConfig,
  type FuzzJobSummary,
  type FuzzMode,
  type PatchProposal,
  type VerificationReceipt,
  type WorkbookModel,
} from "../../src/core/contracts";
import { compileRules } from "../../src/core/ears-compiler";
import { DETERMINISTIC_TIME_LIMIT_MS, isFuzzPreError, runFuzzJob } from "../../src/core/fuzz-engine";
import { isPatchVerifyError, verifyPatch } from "../../src/core/patch-verifier";
import { isLoadError, type LoadResult, loadWorkbook } from "../../src/core/workbook-adapter";

/** DEMO_SEED. Every property and every generated `FuzzJobConfig` uses it (Req 17.2, 17.7). */
export const SEED = 4242;

/** Minimum runs per property (Req 17.2). Cheap properties pass a larger `numRuns`. */
export const MIN_RUNS = 100;

export const PROPERTY_PARAMS = { seed: SEED, numRuns: MIN_RUNS } as const;

/** Vitest timeout for one property, in ms. Generous: a run may fuzz a fixture several times. */
export const PROPERTY_TIMEOUT_MS = 300_000;

/** Fixed clock so receipts carry no wall-clock time. */
export const clock = (): string => "1970-01-01T00:00:00.000Z";

// ---------------------------------------------------------------------------
// Scalar_Equality, written from the glossary so the properties do not trust
// `src/core/scalar.ts` to judge its own callers.
// ---------------------------------------------------------------------------

/** Numeric_Tolerance: `|a - b| <= 1e-9 * max(1, |a|, |b|)`. */
export function withinNumericTolerance(a: number, b: number): boolean {
  return Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b));
}

/** Numbers by Numeric_Tolerance, errors by code, strings and booleans strictly, `null` only with `null`. */
export function scalarEqualSpec(a: CellScalar, b: CellScalar): boolean {
  if (a === null || b === null) return a === b;
  if (typeof a === "number" || typeof b === "number") {
    return typeof a === "number" && typeof b === "number" && withinNumericTolerance(a, b);
  }
  if (typeof a === "object" || typeof b === "object") {
    return typeof a === "object" && typeof b === "object" && a.code === b.code;
  }
  return a === b;
}

// ---------------------------------------------------------------------------
// Fixtures
// ---------------------------------------------------------------------------

export const FIXTURE_FILES = ["saas-runway.xlsx", "unit-margin.xlsx", "loan-irr.xlsx", "ugly-edge-cases.xlsx"] as const;

export type FixtureFile = (typeof FIXTURE_FILES)[number];

const FIXTURES_DIR = path.resolve(process.cwd(), "fixtures");

/** A fresh copy of the fixture bytes. */
export async function readFixture(file: FixtureFile): Promise<Uint8Array> {
  return new Uint8Array(await readFile(path.join(FIXTURES_DIR, file)));
}

export async function loadBytes(bytes: Uint8Array, file: string): Promise<LoadResult> {
  const result = await loadWorkbook(bytes, file);
  if (isLoadError(result)) throw new Error(`${file}: ${result.code} ${result.message}`);
  return result;
}

/**
 * One LoadResult per fixture, shared by every run of a test file. Reusing the
 * HF_Instance across runs means residue from one job would show up in the next.
 */
export function fixtureCache(): (file: FixtureFile) => Promise<LoadResult> {
  const cache = new Map<FixtureFile, Promise<LoadResult>>();
  return (file) => {
    let loaded = cache.get(file);
    if (loaded === undefined) {
      loaded = readFixture(file).then((bytes) => loadBytes(bytes, file));
      cache.set(file, loaded);
    }
    return loaded;
  };
}

/** CellRef of a model cell named by a defined name or by `Sheet!A1`. */
export function refOf(model: WorkbookModel, target: string): CellRef {
  const named = model.namedRanges.find((n) => n.name === target);
  const key = named === undefined ? target : named.range.replace(/\$/g, "");
  for (const sheet of model.sheets) {
    for (const cell of sheet.cells) if (`${sheet.name}!${cell.ref.address}` === key) return cell.ref;
  }
  throw new Error(`no model cell ${target}`);
}

// ---------------------------------------------------------------------------
// Generated fuzz jobs over the Fixture_Set
// ---------------------------------------------------------------------------

interface RuleTemplate {
  readonly text: string;
  /** For Monotonic rules: the varied input, which must be one of the job inputs. */
  readonly varies?: string;
}

interface FixtureJobSpec {
  readonly inputs: readonly string[];
  readonly rules: readonly RuleTemplate[];
}

/**
 * Inputs are the value cells each fixture's formulas read. Rules cover all four
 * Rule_Kinds and several EarsPatterns; some hold and some fail (the planted
 * failures and a few deliberately false rules), so both outcomes are exercised.
 */
const FIXTURE_JOBS: Readonly<Record<FixtureFile, FixtureJobSpec>> = {
  "saas-runway.xlsx": {
    inputs: ["Cash", "Revenue", "OpEx"],
    rules: [
      { text: "THE RunwayMonths SHALL have no errors" },
      { text: "THE RunwayMonths SHALL be >= 0" },
      { text: "THE MonthlyBurn SHALL be > 0" },
      { text: "WHEN Revenue < OpEx THE RunwayMonths SHALL be >= 0" },
      { text: "IF OpEx > Revenue THEN THE RunwayMonths SHALL be <= 120" },
      { text: "THE RunwayMonths SHALL be non-decreasing in Cash", varies: "Cash" },
      { text: "THE MonthlyBurn SHALL be non-decreasing in OpEx", varies: "OpEx" },
      { text: "THE MonthlyBurn SHALL be non-decreasing in Revenue", varies: "Revenue" },
    ],
  },
  "unit-margin.xlsx": {
    inputs: ["UnitsSold", "Returns", "Revenue", "COGS"],
    rules: [
      { text: "THE MarginPerNetUnit SHALL have no errors" },
      { text: "THE GrossProfit SHALL be >= 0" },
      { text: "WHILE UnitsSold > Returns THE MarginPerNetUnit SHALL have no errors" },
      { text: "THE GrossProfit SHALL equal the sum of Revenue, COGS" },
      { text: "THE GrossProfit SHALL be non-decreasing in Revenue", varies: "Revenue" },
      { text: "THE GrossProfit SHALL be non-decreasing in COGS", varies: "COGS" },
    ],
  },
  "loan-irr.xlsx": {
    inputs: ["Principal", "AnnualRate", "TermMonths"],
    rules: [
      { text: "THE Payment SHALL have no errors" },
      { text: "WHERE TermMonths > 0 THE Payment SHALL be >= 0" },
      { text: "THE Loan!B5 SHALL have no errors" },
      { text: "THE Payment SHALL be non-decreasing in Principal", varies: "Principal" },
    ],
  },
  "ugly-edge-cases.xlsx": {
    inputs: ["Edge!B3", "Edge!B4", "Edge!B5", "Edge!B6"],
    rules: [
      { text: "THE Edge!D1 SHALL equal the sum of Edge!B3, Edge!B4, Edge!B5, Edge!B6" },
      { text: "THE Edge!D1 SHALL be non-decreasing in Edge!B3", varies: "Edge!B3" },
      { text: "THE Edge!C3 SHALL be >= 0" },
      { text: "WHEN Edge!B3 > Edge!B4 THE Edge!D10 SHALL be > 0" },
      { text: "THE Edge!D10 SHALL be <= 100" },
    ],
  },
};

/** Two bounds drawn from `bound`, sorted, with 0 often included so division by zero is reachable. */
function sortedPair(bound: fc.Arbitrary<number>): fc.Arbitrary<readonly [number, number]> {
  const end = fc.oneof({ arbitrary: fc.constant(0), weight: 1 }, { arbitrary: bound, weight: 3 });
  return fc.tuple(end, end).map(([a, b]) => (a <= b ? [a, b] : [b, a]));
}

/** Valid `FuzzDomain`s of every kind, sized for the fixture models. */
export const fixtureDomainArb: fc.Arbitrary<FuzzDomain> = fc.oneof(
  sortedPair(fc.integer({ min: -100_000_000, max: 100_000_000 })).map(
    ([minCents, maxCents]): FuzzDomain => ({ kind: "cents", minCents, maxCents }),
  ),
  sortedPair(fc.integer({ min: -1000, max: 1000 })).map(([min, max]): FuzzDomain => ({ kind: "integer", min, max })),
  sortedPair(fc.double({ min: -1e6, max: 1e6, noNaN: true })).map(
    ([min, max]): FuzzDomain => ({ kind: "double", min, max }),
  ),
  sortedPair(fc.double({ min: -1, max: 1, noNaN: true })).map(([min, max]): FuzzDomain => ({ kind: "rate", min, max })),
);

export interface FixtureJob {
  readonly file: FixtureFile;
  readonly inputs: readonly { readonly target: string; readonly domain: FuzzDomain }[];
  readonly rules: readonly string[];
  readonly mode: FuzzMode;
  readonly numRuns: number;
}

/** A generated fixture, input/domain, and rule combination (P4 "fixture, rule, and domain combinations"). */
export const fixtureJobArb: fc.Arbitrary<FixtureJob> = fc.constantFrom(...FIXTURE_FILES).chain((file) => {
  const spec = FIXTURE_JOBS[file];
  return fc.subarray([...spec.inputs], { minLength: 1 }).chain((targets) => {
    const rules = spec.rules.filter((rule) => rule.varies === undefined || targets.includes(rule.varies));
    return fc.record({
      file: fc.constant(file),
      inputs: fc.tuple(...targets.map((target) => fixtureDomainArb.map((domain) => ({ target, domain })))),
      rules: fc.subarray(
        rules.map((rule) => rule.text),
        { minLength: 1 },
      ),
      mode: fc.constantFrom<FuzzMode>("demo", "explore"),
      numRuns: fc.integer({ min: 1, max: 100 }),
    });
  });
});

/** The `FuzzJobConfig` for a generated job: seed 4242 and the Deterministic_Time_Limit (Req 17.13). */
export function jobConfig(loaded: LoadResult, job: FixtureJob): FuzzJobConfig {
  const compiled = compileRules(job.rules, loaded.model, loaded.ledger);
  if ("error" in compiled) throw new Error(`${compiled.error.source}: ${compiled.error.message}`);
  return {
    jobId: `prop-${job.file}`,
    mode: job.mode,
    seed: SEED,
    numRuns: job.numRuns,
    timeLimitMs: DETERMINISTIC_TIME_LIMIT_MS,
    inputs: job.inputs.map((input) => ({ ref: refOf(loaded.model, input.target), domain: input.domain })),
    rules: compiled.asts,
  };
}

/** Runs a fuzz job; fails the calling property on a pre-run rejection or an interruption (Req 17.14). */
export function runJob(loaded: LoadResult, config: FuzzJobConfig): FuzzJobSummary {
  expect(config.timeLimitMs).toBe(DETERMINISTIC_TIME_LIMIT_MS);
  const summary = runFuzzJob(loaded.model, loaded.hf, loaded.ledger, config, clock);
  if (isFuzzPreError(summary)) throw new Error(`fuzz job rejected: ${summary.code} ${summary.message}`);
  expect(summary.interrupted, `fuzz job ${config.jobId} was interrupted by the time limit`).toBe(false);
  return summary;
}

/** Verifies a patch; fails the calling property when the verification is interrupted (Req 17.14). */
export async function verifyOrFail(
  model: WorkbookModel,
  patch: PatchProposal,
  config: FuzzJobConfig,
): Promise<VerificationReceipt> {
  expect(config.timeLimitMs).toBe(DETERMINISTIC_TIME_LIMIT_MS);
  const result = await verifyPatch(model, patch, config, clock);
  if (isPatchVerifyError(result)) {
    expect(result.code, `patch verification was interrupted: ${result.message}`).not.toBe("INTERRUPTED");
    throw new Error(`patch verification did not run: ${result.code} ${result.message}`);
  }
  return result;
}
