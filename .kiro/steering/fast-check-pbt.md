---
inclusion: fileMatch
fileMatchPattern: ["src/core/fuzz*.ts", "src/core/ears*.ts", "tests/**"]
---

# fast-check v4 property-based testing

Installed: `fast-check@^4.10.0` (4.x API) and `@fast-check/vitest`. Do not use
v3 APIs or examples from older docs.

## Pinned v4 APIs

- Failure details: read `details.errorInstance` from `fc.check(...)`.
  `details.error` does not exist in v4.
  Reason: v4 removed the string `error` field.
- Shrink traces: run with `verbose: fc.VerbosityLevel.VeryVerbose`, then walk
  `details.executionSummary` (an `ExecutionTree[]`: `{ status, value,
  children }`) depth-first along failing nodes to build `ShrinkStep[]`.
- Time budget: `interruptAfterTimeLimit: config.timeLimitMs` plus
  `markInterruptAsFailure: false`. Report `interrupted` in `FuzzJobSummary`.
- Replay: keep `details.seed` and `details.counterexamplePath` and pass them
  back as `{ seed, path }` for deterministic replay.
- Use `fc.check` (returns details) in `src/core/`. Use `fc.assert` or
  `test.prop` from `@fast-check/vitest` only in tests.

## Bounded financial arbitraries

- Money: scaled integer cents, `fc.integer({ min, max })`, divided by 100 at
  the boundary. Reason: avoids float drift masking real formula bugs.
- Doubles: `fc.double({ min, max, noNaN: true, noDefaultInfinity: true })`.
- Normalize `-0` to `0` before writing to HyperFormula or comparing.
  Reason: `Object.is(-0, 0)` is false and creates phantom divergences.
- Always set explicit `min`/`max` from `FuzzDomain`; never unbounded.
- Include boundary values in domains (0, min, max) so division by zero and
  sign flips are reachable.

## Determinism

- Demo mode and CI use fixed seed `4242` (`DEMO_SEED` in contracts).
- Tests pass `{ seed: 4242 }` unless the test is about seed handling.
- Never use `Math.random()` or `Date.now()` inside properties.

## Property test rules

- Files: `tests/properties/<area>.prop.test.ts`.
- Never weaken, skip (`.skip`, `.todo`), lower `numRuns`, or delete a property
  to make it pass. The PreToolUse hook blocks edits to `tests/properties/`.
  Reason: a failing property is a found bug.
- Each property states its EARS requirement in a comment above it.
