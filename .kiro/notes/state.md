# DreadSheet session state

Updated after every task (tech.md rule 4). Read by the PreCompact hook.

## Last updated

2026-12-03, spec `01-engine-core` task 1 (contracts 1.1.0).

## Spec 01-engine-core progress

- Task 1 done: `src/core/contracts.ts` now has `CONTRACTS_VERSION = "1.1.0"` and two
  additive `EarsPredicate` variants, `monotonic { subject, input }` and
  `conservation_sum { subject, operands }`. All 1.0.0 variants and other types
  unchanged. No existing code consumes `EarsPredicate`, so no other file changed.
  Verified: `npm run typecheck`, `npm test` (17/17), `npm run lint`, all exit 0.
- Note: `.kiro/steering/structure.md` "Current Verified State" still says 1.0.0
  (foundation checkpoint); refresh it at the next steering update.
- Next: task 2 (boundary helpers `scalar.ts`, `sha256.ts`, `clock.ts`, `hf-parity.ts`).

## Foundation session (earlier)

## Verified (commands run, all exit 0)

- `npm run typecheck` (tsc --noEmit, strict)
- `npm test` (Vitest: 17 fixture tests in `tests/unit/fixtures.test.ts`)
- `npm run test:hooks` (34 synthetic hook events, exit codes as expected)
- `npm run lint`
- `npm run build` (`next build --webpack`, static export to `out/`, routes `/` and `/_not-found`)
- `npm run fixtures` (writes 4 fixtures and round-trip checks formulas + cached results)

## Toolchain

- npm 11.19 (pnpm not installed), Node 26.10
- next 16.5.0 (webpack), react 19.3.1, typescript 5, tailwindcss 4.3.5 via @tailwindcss/postcss
- exceljs 4.4.0 (exact), hyperformula 3.5.0, fast-check 4.11.0 (range ^4.10.0), lucide-react 1.87
- dev: vitest 5.1.2, @fast-check/vitest 0.6.1, tsx 4.23, jszip 3.10 (reads xl/workbook.xml in tests)

## Decisions

- Removed scaffold `cacheComponents`/`partialPrefetching` and `turbopack` config: Next 16.5 docs say they are unsupported with `output: 'export'`.
- Root layout uses an explicit props type instead of the generated `LayoutProps` global, so `tsc --noEmit` works without `next typegen`.
- Removed `start` script (`next start` does not serve static exports).
- `.gitignore` ends with `!.kiro/` and `!.kiro/**`.
- Hook matchers use category tags `write` and `shell`, one hook entry per matcher.
- HyperFormula 3.5 has no `INDIRECT`; `PMT`, `IRR`, `NPV`, `COUNTIF`, `DATE` exist.
- HF returns 0.3 for `0.1+0.2`; ledger tolerance `1e-9` relative keeps it `Verified`.

## Not done / blocked

- `.kiro/settings/mcp.json` and `.kiroignore`: agent write tools are denied by permission policy for these paths. Human must create them (content in the foundation session summary).
- `tools/run-dreadsheet.ts` does not exist yet, so `npm run stub` fails until it is written.
- `tests/properties/` has only `.gitkeep`, so `npm run test:props` exits 1 ("No test files found") until the first property suite lands.
- ExcelJS has not been bundled into a client/worker chunk yet; the webpack `resolve.fallback` is configured but unexercised.
- Hook trigger names `PostTaskExec` and `PreCompact` come from Kiro docs; confirm they fire in the IDE Agent Hooks panel.
- README.md is still the create-next-app default.

## Next

1. Spec `01-engine-core`: `src/core/workbook*.ts` (ExcelJS reader with limits), `src/core/ledger*.ts` (Trust Ledger), first property suite.
2. `src/worker/` entry that bundles ExcelJS + HyperFormula; confirm webpack build.
