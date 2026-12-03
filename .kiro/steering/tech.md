---
inclusion: always
---

# DreadSheet: tech

## Stack

- Next.js 16.5 App Router, `output: 'export'`, static files in `out/`.
- TypeScript strict mode. Tailwind CSS v4 via `@tailwindcss/postcss`.
- `exceljs@4.4.0` (pinned), `hyperformula@^3.5.0`, `fast-check@^4.10.0`,
  `lucide-react`. Tests: `vitest`, `@fast-check/vitest`. Scripts: `tsx`.
- Package manager: **npm** (pnpm is not installed). Never mix lockfiles.

## Build rules

- Webpack only. Scripts use `next dev --webpack` and `next build --webpack`.
  Never use Turbopack or add a `turbopack` key to `next.config.ts`.
  Reason: Turbopack breaks ExcelJS bundling and Web Worker chunks.
- Keep `resolve.fallback = { fs: false, path: false, child_process: false }`.
  Reason: ExcelJS references Node built-ins that do not exist in the browser.
- Do not enable `cacheComponents` or `partialPrefetching`.
  Reason: Next.js 16.5 does not support them with static export.
- No server features: no Route Handlers, Server Actions, rewrites, headers,
  proxy, or `next/image` optimization.

## Code rules

- No `any`. Use `unknown` and narrow. ESLint enforces `no-explicit-any`.
  Reason: workbook data is untrusted input; types are the first validator.
- `src/core/contracts.ts` is frozen. Changing a shape requires bumping
  `CONTRACTS_VERSION` and updating all producers and consumers together.
- Formula strings are stored without a leading `=`.

## Licensing

- The project is GPL-3.0 (root `LICENSE`) because HyperFormula is used under
  `licenseKey: 'gpl-v3'`. Never replace or edit `LICENSE`.
- New dependencies must be GPL-3.0 compatible (MIT, BSD, Apache-2.0, ISC ok).
  Reason: an incompatible dependency makes the build undistributable.

## Commits

Conventional commits tagged with the spec task ID:
`feat(core): add trust ledger comparator [01-engine-core 2.1]`.
Types: feat, fix, test, docs, chore, refactor, perf, build.

## Hard agent rules

1. Edit files only with Kiro write tools (`fs_write`, `str_replace`). Never
   write files with shell heredocs, `sed -i`, `tee`, or `>` redirects.
   Reason: hooks inspect write-tool calls; shell writes bypass them.
2. Never weaken, skip, delete, or edit anything in `tests/properties/` to make
   a check pass. Fix the code instead. Unlocking requires the human to create
   `.kiro/notes/UNLOCK_PROPERTIES`.
   Reason: property tests are the spec; editing them hides the bug.
3. Never start persistent dev servers, `next start`, `vitest` watch mode, or
   file watchers in agent shells. Use `npm run build`, `npm test`.
   Reason: orphaned processes hang the agent shell.
4. Update `.kiro/notes/state.md` after every task: what changed, what was
   verified, what is next.
   Reason: state.md is the checkpoint restored after context compaction.

## Commands

`npm run typecheck`, `npm test`, `npm run test:props`, `npm run build`,
`npm run lint`, `npm run fixtures`, `npm run stub`.
