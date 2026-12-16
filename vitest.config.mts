import { fileURLToPath } from "node:url";
import { defineConfig } from "vitest/config";

/**
 * Suites that drive whole workbooks through the worker session get lanes of
 * their own with explicit timeouts. Every file still runs in parallel with
 * the others: fuzz runs are bounded by run count, not wall-clock time
 * (Requirement 11.13), so CPU contention changes how long a heavy file takes,
 * never its result. (A lane with `fileParallelism: false` would be moved by
 * Vitest into a sequential phase after every other file, one file at a time,
 * which took the suite from about 340 s to about 500 s with the same results.)
 *
 * The one exception is tests/properties/ (locked): each property there fails when it runs past
 * DETERMINISTIC_TIME_LIMIT_MS of wall-clock time. That project runs first, in a sequence group of its
 * own, so it never shares the CPU with the whole-workbook lanes; the others start when it is done.
 *
 * The `scale` project (the 350,087-cell 06 flow, about 330 s on its own) is left out of `npm test`
 * (`--project=!scale`) and runs with `npm run test:scale`, in a CI job of its own.
 */
const HEAVY = ["tests/unit/chained-fixes.test.ts", "tests/unit/worker-session.test.ts", "tests/unit/demo-workbook.test.ts", "tests/unit/sign-off-report.test.ts"];
const STRESS = ["tests/unit/stress-workbooks.test.ts"];
const SCALE = ["tests/unit/stress-06-mega-scale.test.ts"];

export default defineConfig({
  // The same `@/*` -> `src/*` mapping as tsconfig.json, so UI modules (workbook-view, landing) load in tests.
  resolve: { alias: { "@": fileURLToPath(new URL("./src", import.meta.url)) } },
  test: {
    environment: "node",
    // Fuzz runs are bounded by run count, not wall-clock time, in every project (Requirement 11.13).
    setupFiles: ["./tests/setup/run-budget.ts"],
    projects: [
      {
        extends: true,
        test: { name: "properties", include: ["tests/properties/**/*.test.ts"], sequence: { groupOrder: 0 } },
      },
      {
        extends: true,
        test: {
          name: "unit",
          include: ["tests/unit/**/*.test.ts"],
          exclude: [...HEAVY, ...STRESS, ...SCALE],
          testTimeout: 30_000,
          sequence: { groupOrder: 1 },
        },
      },
      {
        extends: true,
        test: { name: "heavy", include: HEAVY, testTimeout: 120_000, hookTimeout: 60_000, sequence: { groupOrder: 1 } },
      },
      {
        extends: true,
        test: { name: "stress", include: STRESS, testTimeout: 300_000, hookTimeout: 60_000, sequence: { groupOrder: 1 } },
      },
      {
        extends: true,
        test: { name: "scale", include: SCALE, testTimeout: 1_200_000, hookTimeout: 60_000, sequence: { groupOrder: 1 } },
      },
    ],
  },
});
