/**
 * Every Vitest project runs fuzz checks under the run-count budget
 * (Requirement 11.13, amended in Phase 0 P1-1): fast-check runs are bounded
 * by `numRuns` alone and the worker sizes plans from a nominal cost, so a
 * busy machine cannot change a result. The browser UI keeps the wall-clock
 * budget. Tests of the time-limit mechanics select `"wallClock"` themselves
 * and put the run-count budget back afterward.
 */
import { setRunBudget } from "../../src/core/run-budget";

setRunBudget("runCount");
