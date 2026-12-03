---
inclusion: fileMatch
fileMatchPattern: ["src/app/**/*.tsx", "src/components/**/*.tsx", "src/styles/**"]
---

# Design system: "In the red"

A green-ruled accountant's ledger. One aesthetic only; no themes, no dark mode.

## Tokens (Tailwind theme in `src/app/globals.css`)

| Token | Hex | Use |
| --- | --- | --- |
| `paper` | `#EEF1E8` | Page and grid background |
| `rule` | `#B9CBB4` | Ledger rules, grid lines, borders |
| `ink` | `#1C1F1A` | Text, primary controls |
| `pencil` | `#5E655A` | Secondary text, labels, disabled |
| `red-ink` | `#B0141E` | Failures ONLY |
| `amber` | `#A8730F` | Hatching for `Divergent` and `Unsupported` |

- `red-ink` marks failing cells, failing rules, and counterexamples. Never
  buttons, links, focus rings, headings, or decoration.
  Reason: red must always mean "this broke".
- `amber` is used as diagonal hatching, not solid fills.

## Type

- `Archivo` only, loaded via `next/font/google` with the `wdth` axis.
- Column headers: condensed width (`font-stretch` ~75%), uppercase.
- Numeric cells: `tabular-nums`, right-aligned.
- Banned fonts: Inter, Arial, Helvetica, Space Grotesk, system-ui stacks.

## Layout

- The workbook grid takes at least 65% of viewport width.
- No landing page, hero, or marketing copy. `/` opens straight to the tool.
- Panels are separated by ruled lines, not boxes.

## Banned

Gradients, purple, neon, glassmorphism, blur, card grids, drop shadows,
rounded "pill" buttons, emoji, sparkle or magic icons.
Reason: the tool should look like an audit working paper.

## Motion (exactly 3 animations)

1. Fuzz flicker: input cells flicker while fuzzing runs.
2. Red bleed: red ink spreads along the precedent chain to the failing cell.
3. Shrink replay: steps through `ShrinkStep[]` to the minimal counterexample.

Every animation has a static fallback under
`@media (prefers-reduced-motion: reduce)`. No other transitions.

## Copy

- Plain verbs: "Load workbook", "Run fuzz", "Export patched file".
- No exclamation marks, no jokes in status text, no "magic" language.
- Numbers keep the workbook's formatting.

## Icons

`lucide-react`, stroke style, `ink` or `pencil` color, 16px in grids.
