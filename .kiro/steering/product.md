---
inclusion: always
---

# DreadSheet: product

DreadSheet is a 100% client-side forensic fuzzer for real Excel `.xlsx`
workbooks. Built for Kiroween 2026, Frankenstein track: it stitches ExcelJS
(file I/O), HyperFormula (formula engine, GPLv3), and fast-check (property-based
testing) into one browser tool.

## Thesis

1. **Zero-migration auditing.** The analyst drops in the workbook they already
   use. No import wizard, no rewrite into another tool, no upload to a server.
   Reason: FP&A teams will not rebuild a model to have it audited.
2. **Excel-parity Trust Ledger.** Every formula cell gets exactly one label by
   comparing Excel's cached value with a HyperFormula recomputation:
   `Verified`, `Divergent`, `Unsupported`, `No oracle`.
   Reason: a fuzz result means nothing if the engine disagrees with Excel.
3. **Fuzz against plain-language rules.** The analyst writes EARS rules
   ("WHEN MonthlyBurn > 0 THE RunwayMonths SHALL be >= 0"). fast-check
   searches input space, shrinks failures, and replays the shrink path.
4. **Verified `.xlsx` patch export.** A proposed formula fix is re-fuzzed with
   the same seed before export. The exported workbook carries a verification
   receipt. Unverified patches are never exported.
   Reason: a patch that was not re-checked is a guess.

## Persona

**Priya, FP&A analyst.** Owns runway, unit-economics, and loan models in Excel.
Fluent in formulas, not in code. Needs to know which cells can break, under
which inputs, and a fix she can open in Excel tomorrow. Works with
confidential numbers, so nothing may leave the browser.

## Core flow

Load `.xlsx` -> Trust Ledger -> write EARS rules -> fuzz -> inspect shrunk
counterexample -> accept patch -> re-verify -> export patched `.xlsx`.

## Explicit non-goals

Deferred items and their rationale live in #[[file:v2_deferred.md]].

- No backend, no server routes, no database. Static export only.
  Reason: confidential workbooks must never leave the device.
- No authentication or accounts.
- No runtime LLM calls and no API keys shipped to the browser.
  Reason: zero data egress and zero secrets in a static bundle.
- No full spreadsheet editor. Edits happen only through patch proposals.
- No CSV export of a workbook. ExcelJS CSV code path is affected by CVE-2026-78209.
  (Batch mode's summary of results is written by `src/core/csv.ts`.)
- No VBA/macros, pivot tables, or `INDIRECT` evaluation. These cells are
  labeled `Unsupported`, never guessed.

## Known gaps

See `KNOWN_LIMITATIONS.md` before promising parity on any function.
