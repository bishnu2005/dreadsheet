# Regression workbooks

Workbooks from bug reports, kept byte for byte, each with the load result it must give. Never regenerate or edit them.

| File | Bytes | SHA-256 |
| --- | ---: | --- |
| `05-global-budget-85k.partially-patched.xlsx` | 756,321 | `a7c8957becb31d8237ec23a11a99dbac58d2df001cefb5cbe16f1807655529d4` |

## 05-global-budget-85k.partially-patched.xlsx

**Where it came from:** DreadSheet exported it on 2026-12-05 as `.partially-patched.xlsx` from the run-2 audit
workbook `05-global-budget-85k.xlsx`. That workbook was generated with a fixed seed outside this repository, in
`dreadsheet-audits/repo-audits/run-2-heavy-workbooks/workbooks/`. The export guarded 9 FX divisions with
`IF(FX_Rates!$C$n=0,0,...)`: `APAC!N2:N3`, `EMEA!N2:N3`, `AMER!N2`, and `Consolidated_HQ!B2:B5`.

**Why it is kept:** it was reported as "This file is not a valid .xlsx workbook. Its workbook part could not be
read." The one cause found that gives this message is a page without `crypto.subtle`: the static export opened
over plain http from an address other than `localhost`. There the SHA-256 step threw, and the loader blamed the
file. How the app was opened in the report is not confirmed.

**What loading it must give:**

- the sheets `APAC`, `EMEA`, `AMER`, `LATAM`, `FX_Rates`, and `Consolidated_HQ`, in that order
- 84,858 non-empty cells and 4,686 formulas
- no warnings
- every formula labeled `Verified`
- the same model, SHA-256 included, with and without Web Crypto

**Checked by:** `tests/unit/workbook-census.test.ts`, describe "the Regression_Workbook".

## Adding a file

1. Copy the reported file here unchanged.
2. Add a row to the table above and a section with its expected load result.
3. Add a case in `tests/unit/` that loads it and checks that result.
