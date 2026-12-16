/**
 * How fuzz runs are bounded (Requirement 11.13, amended in Phase 0 P1-1).
 *
 * - `"wallClock"` (the default; the browser UI and the worker): each fast-check
 *   run stops at its `timeLimitMs` (`fc.interruptAfterTimeLimit`), and the
 *   worker sizes the plan of a slow rule from the measured cost of a pilot.
 *   The analyst never waits longer than the budget.
 * - `"runCount"` (tests and CI): no run is interrupted by time; every run makes
 *   exactly its planned `numRuns`, and the worker sizes plans from a nominal
 *   cost computed from the work a test makes the engine do, never from a
 *   stopwatch. Results are then the same on a busy CI runner and a quiet
 *   laptop. `tests/setup/run-budget.ts` selects it for every Vitest project.
 *
 * Pure module state with no I/O; the core boundary holds. It does not import
 * fast-check: callers pass their own `fc.interruptAfterTimeLimit`, so a test
 * that mocks fast-check sees every plugin, even though the setup file loads
 * this module first.
 */

export type RunBudget = "wallClock" | "runCount";

let current: RunBudget = "wallClock";

/** The budget fuzz runs use now. */
export function runBudget(): RunBudget {
  return current;
}

/** Selects the budget for every later run and returns the previous one. */
export function setRunBudget(next: RunBudget): RunBudget {
  const previous = current;
  current = next;
  return previous;
}

/**
 * Runs the synchronous `body` under `budget` and puts the previous budget back
 * afterward, also when `body` throws. An async caller sets and restores the
 * budget around its own `await` instead.
 */
export function withRunBudget<T>(budget: RunBudget, body: () => T): T {
  const previous = setRunBudget(budget);
  try {
    return body();
  } finally {
    setRunBudget(previous);
  }
}

/**
 * The fast-check plugins that bound one `fc.check` by `timeLimitMs`: the
 * time-limit plugin (`fc.interruptAfterTimeLimit`, passed in) under
 * `"wallClock"`, none under `"runCount"` (the run count bounds the check).
 * `failOnInterrupt` stays at its default `false`.
 */
export function timeLimitPlugins<P>(timeLimitMs: number, interruptAfterTimeLimit: (timeLimitMs: number) => P): P[] {
  return current === "wallClock" ? [interruptAfterTimeLimit(timeLimitMs)] : [];
}
