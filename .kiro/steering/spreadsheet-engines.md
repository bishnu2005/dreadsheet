---
inclusion: fileMatch
fileMatchPattern: ["src/core/workbook*.ts", "src/core/xlsx*.ts", "src/core/patch*.ts"]
---

# Spreadsheet engines: ExcelJS + HyperFormula

## HyperFormula Excel-parity config

Use exactly this config for every instance:

```ts
const HF_CONFIG = {
  licenseKey: 'gpl-v3',
  useArrayArithmetic: true,
  ignoreWhiteSpace: 'any',
  evaluateNullToZero: true,
  leapYear1900: true,
  nullDate: { year: 1899, month: 12, day: 31 },
  caseSensitive: false,
  accentSensitive: true,
  useWildcards: true,
  matchWholeCell: true,
  undoLimit: 0,
} as const;
```

After building, add named expressions `TRUE` (`=TRUE()`) and `FALSE`
(`=FALSE()`). Reason: HyperFormula does not parse bare `TRUE`/`FALSE` like Excel.

## HyperFormula rules

- NEVER call `getCellValue()` (or any getter) inside `hf.batch()`.
  Reason: values are stale or throw until the batch ends. Read after it returns.
- One HyperFormula instance per loaded workbook, owned by the worker.
- Fuzz writes go through `hf.batch()` + `setCellContents`, then read outside.
- `INDIRECT`, `OFFSET`, and the rest of `UNSUPPORTED_FUNCTIONS` in
  `contracts.ts` are labeled `Unsupported` before evaluation. HyperFormula
  3.5 has no `INDIRECT` at all.

## ExcelJS reading

- Wrap each cell read (`cell.value`, `cell.formula`, `cell.result`) in its own
  `try/catch`. On failure, record `readError` and a `CELL_READ_FAILED`
  warning and keep going. Reason: one malformed cell must not abort the audit.
- Shared formula children expose `{ sharedFormula: 'C3' }`; translate from the
  master and keep `formulaKind`.
- ExcelJS does not read `calcPr` back; inspect `xl/workbook.xml` if needed.

## ExcelJS writing (patch export)

- Formulas WITHOUT leading `=`, comma separators:
  `cell.value = { formula: 'IF(B4=0,0,Cash/MonthlyBurn)', result: 8 }`.
- Always populate cached `result` with the HyperFormula value.
  Reason: viewers that do not recalc show the cached value.
- Set `workbook.calcProperties.fullCalcOnLoad = true` before `writeBuffer()`.
  Reason: Excel then recalculates instead of trusting our cache.
- Never write CSV (see product.md non-goals).

## Upload limits (reject before parsing)

Max 5 MB, max 20 sheets, max 10,000 non-empty cells (`UPLOAD_LIMITS`). Return
`FILE_TOO_LARGE`, `TOO_MANY_SHEETS`, or `TOO_MANY_CELLS`.
Reason: the worker must stay responsive on a laptop.

## Trust Ledger labels (exactly 4)

| Label | Condition |
| --- | --- |
| `Verified` | Cached value equals the engine value (numbers within tolerance). |
| `Divergent` | Both values exist and differ. |
| `Unsupported` | Formula uses a function DreadSheet or HyperFormula cannot evaluate. |
| `No oracle` | File has no cached value to compare against. |

Numeric tolerance: `|a - b| <= 1e-9 * max(1, |a|, |b|)`. Errors match on code.
HyperFormula smart rounding returns `0.3` for `0.1+0.2`; that is `Verified`.
