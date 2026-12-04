/**
 * Property_Suite, fuzz layer (01-engine-core task 11): P4, P5, P6, P7.
 * Run with `npm run test:props`. Seed 4242, at least 100 runs (Req 17.2).
 * Every FuzzJobConfig uses the Deterministic_Time_Limit, and an interrupted
 * call fails its property (Req 17.13, 17.14; see `runJob` in ./support).
 */
import { fc, test } from "@fast-check/vitest";
import { describe, expect } from "vitest";
import type { CellKey, FuzzDomain, FuzzJobConfig } from "../../src/core/contracts";
import { buildArbitrary, isDomainError } from "../../src/core/ears-compiler";
import { isFuzzPreError, isReplayMiss, replayRule } from "../../src/core/fuzz-engine";
import {
  fixtureCache,
  fixtureJobArb,
  jobConfig,
  loadBytes,
  PROPERTY_PARAMS,
  PROPERTY_TIMEOUT_MS,
  readFixture,
  runJob,
  SEED,
} from "./support";

/** One LoadResult per fixture, reused by every run in this file. */
const load = fixtureCache();

function keyOf(ref: { readonly sheet: string; readonly address: string }): CellKey {
  return `${ref.sheet}!${ref.address}`;
}

/** Domain bounds as the values they allow: cents are divided by 100. */
function bounds(domain: FuzzDomain): readonly [number, number] {
  return domain.kind === "cents" ? [domain.minCents / 100, domain.maxCents / 100] : [domain.min, domain.max];
}

/** Shrink_Target: 0 when the domain contains it, otherwise the bound closest to 0. */
function shrinkTarget(domain: FuzzDomain): number {
  const [min, max] = bounds(domain);
  if (min <= 0 && 0 <= max) return 0;
  return min > 0 ? min : max;
}

function targetsOf(config: FuzzJobConfig): ReadonlyMap<CellKey, number> {
  return new Map(config.inputs.map((input) => [keyOf(input.ref), shrinkTarget(input.domain)]));
}

// ---------------------------------------------------------------------------
// P7 generator: valid FuzzDomain values of every kind
// ---------------------------------------------------------------------------

/**
 * Two values from `bound`, ordered so that `min <= max` holds numerically, plus
 * single-value domains and every pairing of signed zeros (`0 <= -0` holds).
 */
function ordered(bound: fc.Arbitrary<number>): fc.Arbitrary<readonly [number, number]> {
  return fc.oneof(
    { weight: 4, arbitrary: fc.tuple(bound, bound).map(([a, b]): readonly [number, number] => (a <= b ? [a, b] : [b, a])) },
    { weight: 1, arbitrary: bound.map((v): readonly [number, number] => [v, v]) },
    { weight: 1, arbitrary: fc.constantFrom<readonly [number, number]>([0, -0], [-0, 0], [-0, -0], [0, 0]) },
  );
}

/** Bounds mix in signed zeros and the extremes, since `-0` handling is part of Requirement 10.4. */
const safeIntegerBound = fc.oneof(
  fc.integer({ min: -1_000_000, max: 1_000_000 }),
  fc.maxSafeInteger(),
  fc.constantFrom(0, -0, Number.MAX_SAFE_INTEGER, Number.MIN_SAFE_INTEGER),
);
const finiteBound = fc.oneof(
  fc.double({ noNaN: true, noDefaultInfinity: true }),
  fc.constantFrom(0, -0, Number.MIN_VALUE, -Number.MIN_VALUE, Number.MAX_VALUE, -Number.MAX_VALUE),
);

/** Every domain Requirement 10.6 accepts: finite bounds, `min <= max`, integer bounds for cents and integer. */
const validDomainArb: fc.Arbitrary<FuzzDomain> = fc.oneof(
  ordered(safeIntegerBound).map(([minCents, maxCents]): FuzzDomain => ({ kind: "cents", minCents, maxCents })),
  ordered(safeIntegerBound).map(([min, max]): FuzzDomain => ({ kind: "integer", min, max })),
  ordered(finiteBound).map(([min, max]): FuzzDomain => ({ kind: "double", min, max })),
  ordered(fc.oneof(fc.double({ min: -1, max: 1, noNaN: true }), finiteBound)).map(
    ([min, max]): FuzzDomain => ({ kind: "rate", min, max }),
  ),
);

/** `value` equals c / 100 for some integer c in [minCents, maxCents]. */
function isCentsValue(value: number, minCents: number, maxCents: number): boolean {
  const near = Math.round(value * 100);
  for (let c = near - 2; c <= near + 2; c++) {
    if (c >= minCents && c <= maxCents && c / 100 === value) return true;
  }
  return false;
}

describe("Property_Suite: fuzz layer", () => {
  // EARS (Req 17.7, 11.2, 11.3, 11.11): FOR ALL generated fixture, rule, and domain combinations, two
  // Fuzz_Engine runs with seed 4242 and timeLimitMs equal to the Deterministic_Time_Limit SHALL return
  // deep-equal FuzzJobSummary values with interrupted: false.
  // Feature: 01-engine-core, Property 4: Seed determinism
  test.prop([fixtureJobArb], PROPERTY_PARAMS)(
    "P4: repeated fuzz jobs with seed 4242 return deep-equal summaries",
    async (job) => {
      const shared = await load(job.file);
      const config = jobConfig(shared, job);
      const first = runJob(shared, config);
      const second = runJob(shared, config);
      // A third run on a freshly loaded instance: earlier runs must leave nothing behind.
      const fresh = await loadBytes(await readFixture(job.file), job.file);
      const third = runJob(fresh, config);
      fresh.hf.destroy();

      expect(first.seed).toBe(SEED);
      expect(second).toStrictEqual(first);
      expect(third).toStrictEqual(first);
    },
    PROPERTY_TIMEOUT_MS,
  );

  // EARS (Req 17.8, 12.5, 12.9): FOR ALL failing rules, replaying with the reported Replay_Token SHALL
  // reproduce a deep-equal counterexample.
  // Feature: 01-engine-core, Property 5: { seed, path } replay
  test.prop([fixtureJobArb], PROPERTY_PARAMS)(
    "P5: replaying a failure's { seed, path } reproduces its counterexample",
    async (job) => {
      const loaded = await load(job.file);
      const config = jobConfig(loaded, job);
      const summary = runJob(loaded, config);
      fc.pre(summary.failures.length > 0);
      for (const failure of summary.failures) {
        const token = { seed: failure.seed, path: failure.path };
        const replayed = replayRule(loaded.model, loaded.hf, loaded.ledger, config, failure.ruleId, token);
        if (isFuzzPreError(replayed)) throw new Error(`replay rejected: ${replayed.code} ${replayed.message}`);
        if (isReplayMiss(replayed)) throw new Error(replayed.message);
        expect(replayed.ruleId).toBe(failure.ruleId);
        expect(replayed.counterexample, `rule ${failure.ruleId} replayed with ${failure.path}`).toStrictEqual(
          failure.counterexample,
        );
      }
    },
    PROPERTY_TIMEOUT_MS,
  );

  // EARS (Req 17.9, 12.2, 12.3, 12.4): FOR ALL Shrink_Spines, depth SHALL increase by 1 per step, every
  // step SHALL have failed: true, the last assignment SHALL equal counterexample, and each input's
  // distance from its Shrink_Target SHALL be non-increasing along the spine.
  // Feature: 01-engine-core, Property 6: Monotonic shrink sanity
  test.prop([fixtureJobArb], PROPERTY_PARAMS)(
    "P6: every Shrink_Spine is well-formed and moves each input toward its Shrink_Target",
    async (job) => {
      const loaded = await load(job.file);
      const config = jobConfig(loaded, job);
      const summary = runJob(loaded, config);
      fc.pre(summary.failures.length > 0);
      const targets = targetsOf(config);
      for (const failure of summary.failures) {
        const spine = failure.shrinkTrace;
        expect(spine.length, `rule ${failure.ruleId} has an empty Shrink_Spine`).toBeGreaterThan(0);
        spine.forEach((step, i) => {
          expect(step.depth, `rule ${failure.ruleId} step ${i} depth`).toBe(i);
          expect(step.failed, `rule ${failure.ruleId} step ${i} failed`).toBe(true);
        });
        expect(spine[spine.length - 1].assignment).toStrictEqual(failure.counterexample);
        expect(failure.numShrinks).toBe(spine.length - 1);
        for (let i = 1; i < spine.length; i++) {
          for (const [key, target] of targets) {
            const before = Math.abs(spine[i - 1].assignment[key] - target);
            const after = Math.abs(spine[i].assignment[key] - target);
            expect(
              after <= before,
              `rule ${failure.ruleId}: ${key} moved away from ${target} at step ${i} ` +
                `(${spine[i - 1].assignment[key]} -> ${spine[i].assignment[key]})`,
            ).toBe(true);
          }
        }
      }
    },
    PROPERTY_TIMEOUT_MS,
  );

  // EARS (Req 17.10, 10.1, 10.2, 10.3, 10.4): FOR ALL valid FuzzDomain values, every generated value SHALL
  // be finite, SHALL lie in the domain bounds, SHALL differ from -0, and for cents domains SHALL equal an
  // integer divided by 100.
  // Feature: 01-engine-core, Property 7: Generator domain soundness
  test.prop([validDomainArb, fc.gen()], { seed: SEED, numRuns: 1000 })(
    "P7: the Arbitrary_Builder only generates finite in-bounds values, never -0, cents on whole cents",
    (domain, g) => {
      const arbitrary = buildArbitrary(domain);
      if (isDomainError(arbitrary)) throw new Error(`valid domain rejected: ${arbitrary.message}`);
      const [min, max] = bounds(domain);
      for (let i = 0; i < 50; i++) {
        const value = g(() => arbitrary);
        const where = `${JSON.stringify(domain)} generated ${Object.is(value, -0) ? "-0" : value}`;
        expect(Number.isFinite(value), `${where}: not finite`).toBe(true);
        expect(Object.is(value, -0), `${where}: -0`).toBe(false);
        expect(value >= min && value <= max, `${where}: outside [${min}, ${max}]`).toBe(true);
        if (domain.kind === "cents") {
          expect(isCentsValue(value, domain.minCents, domain.maxCents), `${where}: not whole cents`).toBe(true);
        }
        if (domain.kind === "integer") expect(Number.isInteger(value), `${where}: not an integer`).toBe(true);
      }
    },
    PROPERTY_TIMEOUT_MS,
  );
});
