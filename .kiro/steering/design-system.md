---
inclusion: fileMatch
fileMatchPattern: ["src/app/**/*.tsx", "src/components/**/*.tsx", "src/styles/**"]
---

# Design system: "In the red"

A neo-brutalist accountant's ledger: paper background, 2px ink borders, hard
offset shadows, 1px gridlines inside sheets. One aesthetic only; no themes, no
dark mode.

## Tokens (Tailwind theme in `src/app/globals.css`)

| Token | Hex | Use |
| --- | --- | --- |
| `paper` | `#EEF1E8` | Page and grid background |
| `grid` | `#D4D9CC` | Gridlines inside sheets |
| `ink` | `#181A17` | Text, borders, primary controls |
| `pencil` | `#5E655A` | Secondary text, labels, disabled |
| `lime` | `#B7E479` | Selection, active tabs, primary actions |
| `red-ink` | `#B0141E` | Failures ONLY |
| `red-wash` | `#FCEBEC` | Background of failing cells and failure notes |
| `amber` | `#B86B00` | Hatching for `Divergent` and `Unsupported`, warning badges |
| `cool` | `#1D5D78` | Fixed and verified state |
| `cool-wash` | `#E2EEF3` | Background of fixed cells and verified notes |

Shadows: `--shadow-brutal` (`4px 4px 0 ink`) on tiles and buttons (`.nb`,
`.nb-btn`); a pressed button shows `--shadow-brutal-sm` (`2px 2px 0 ink`) and
a disabled one none.

- `red-ink` and `red-wash` mark failing cells, failing rules, and
  counterexamples. Never buttons, links, focus rings, headings, or decoration.
  Reason: red must always mean "this broke".
- `amber` is diagonal hatching or an amber border on hatching, never a solid fill.
- `cool` means "fixed and verified" and nothing else.

## Grid cell states

Four states while a failure is on screen, with a legend above the grid and a
"Show original values" toggle that puts the user's own numbers back:

| Class | Meaning | Look |
| --- | --- | --- |
| `ds-whatif` | A test value DreadSheet wrote | Dashed pencil outline, pencil tint, italic; never red |
| `ds-chain` | A cell between the inputs and the failing cell | Light pencil tint, pencil underline |
| `ds-broken` | The cell that breaks the rule | `red-wash` fill, 2px `red-ink` inset border |
| `ds-fixed` | That cell once its fix is verified | `cool-wash` fill, 2px `cool` inset border |

Hatching marks `Divergent` and `Unsupported` cells at all times; a dashed ink
outline marks input cells.

## Type

- `Archivo` only, loaded via `next/font/google` with the `wdth` axis.
- Column headers and labels: condensed width (`font-stretch` 75%, `.ds-condensed`), uppercase.
- Numeric cells: `tabular-nums`, right-aligned.
- Banned fonts: Inter, Arial, Helvetica, Space Grotesk, system-ui stacks.

## Layout

- A tab bar of open workbooks runs across the top; each tab is one workbook.
- In a workbook tab the grid takes the width the inspector leaves; the
  inspector is 35% of the window, 360 to 500 px.
- `/` shows a start page when no workbook is open, and inside a "New tab"
  (Phase 1A redesign): one continuous sheet of grid paper with no dividers;
  the wordmark alone in the top bar; a two-line headline; a dashed drop zone
  with Browse files and one Try Demo button; one privacy line; then five
  feature sections that alternate text-left and demo-left. A file dropped
  anywhere in the window opens. The user asked for this page; it replaces the
  earlier "no landing page" rule. Opening a workbook goes straight to its grid.
- `/pricing`, `/terms`, `/privacy`, and `/refund` use the same grid paper,
  wordmark, and footer, with content on paper tiles (`nb`).
- Panels are separated by ruled lines and ink borders.

## Banned

Gradients, purple, neon, glassmorphism, blur, soft (blurred) drop shadows,
rounded "pill" buttons, emoji, sparkle or magic icons. Shadows are hard ink
offsets only.
Reason: the tool should look like an audit working paper.

## Motion

- In the tool: fuzz flicker on input cells while an audit runs, red bleed along
  the precedent chain to the failing cell, the shrink replay of `ShrinkStep[]`
  to the minimal counterexample, a short cascade when a workbook opens,
  0.14 s pop-ins for the selection reticle and tooltips, and spinners on busy tabs.
- On the start page: looping illustrations of each feature (6 s).
- Every animation has a static end state under
  `@media (prefers-reduced-motion: reduce)` (see the end of `globals.css`).
  No other transitions.

## Copy

- Plain verbs: "Upload .xlsx", "Start audit", "Verify all", "Download verified .xlsx".
- No exclamation marks, no jokes in status text, no "magic" language.
- A disabled control says why, next to it or in its title.
- Numbers keep the workbook's formatting.

## Icons

`lucide-react`, stroke style, `ink` or `pencil` color, 16px in grids.
