# Deferred to v2 (not in the Kiroween 2026 build)

Each item is out of scope on purpose. Do not build these without a new spec.

| Item | Why deferred |
| --- | --- |
| Backend, server routes, database | Confidential workbooks must never leave the browser. The app is a static export. |
| Authentication, accounts, sharing | Nothing is stored server-side, so there is nothing to protect with a login. |
| Runtime LLM calls / API keys | Zero data egress and no secrets in a static bundle. Patch proposals are rule-based. |
| Full spreadsheet editor: formatting, inserting or deleting rows and columns, moving ranges, charts | DreadSheet audits workbooks. v1 edits values and formulas only, with live recalculation and undo; a fix still reaches the file only as a verified patch. |
| CSV import/export | The ExcelJS CSV code path is affected by CVE-2026-78209. Only `.xlsx` is read and written. (Batch mode's summary CSV is a list of results, written by `src/core/csv.ts`, not a workbook export.) |
| VBA / macros (`.xlsm`) | Cannot be evaluated safely or faithfully in the browser. `.xlsm` files are refused by name ("save a copy as .xlsx"); a macro project inside an `.xlsx` gets a visible banner and is never run. |
| Pivot tables, `GETPIVOTDATA`, data model, cube functions | No HyperFormula support; labeled `Unsupported`. |
| `INDIRECT`, `OFFSET`, other volatile reference builders | Dependency graph cannot be known statically; labeled `Unsupported`. |
| External workbook links | Referenced files are not available client-side. |
| `.xls` (BIFF), `.ods`, `.numbers` | ExcelJS reads `.xlsx` only. |
| 1904 date system | Fixed 1900 system for parity config; 1904 workbooks get a `DATE_1904` warning. |
| Workbooks above 50 MB / 50 sheets / 500,000 non-empty cells | Worker must stay responsive on a laptop (a 350,087-cell workbook audits in about 7 s and verifies in about 20 s). |
| Dynamic-array spill parity (`#SPILL!` geometry) | HyperFormula array arithmetic differs from Excel spill rules in edge cases. |
| Saved projects, sessions that survive a reload | No persistence layer in v1. Several workbooks can be open at once, one tab and one worker each, but leaving the page ends them. |
| Localized function names and `;` separators | v1 assumes English function names and comma separators. |
