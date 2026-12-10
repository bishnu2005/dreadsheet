# Requirements Document

## Introduction

This spec covers three fixes on branch `feat/production-hardening`, done in this order:

1. **Phase 1, the loader fix (critical).** Valid `.xlsx` workbooks are refused with "This file is not a valid .xlsx workbook. Its workbook part could not be read."
2. **Phase 2, the start page cleanup.** The header links show cut-off words, the hero headline takes five lines, and the hero repeats the header links and stacks three badges.
3. **Phase 3, verification and commits.** The full check, then one commit per phase.

The reported file, `05-global-budget-85k.partially-patched.xlsx`, is a DreadSheet export with 6 sheets and 84,858 non-empty cells. It opens in Node with both ExcelJS builds. The message appears when `crypto.subtle` is missing, as it is on a browser page that is not a secure context (for example the static export opened at `http://0.0.0.0:8000` or at a LAN address). Computing the workbook's SHA-256 then throws, and `loadWorkbook` reports every failure after parsing as an unreadable workbook part.

The loader also finds package parts only under fixed lower-case paths. A package whose workbook part is named `xl/Workbook.xml`, sits under `XL/`, or is stored elsewhere and named in `_rels/.rels` is refused as "a zip archive, not a valid Excel .xlsx workbook". A worksheet stored as `xl/worksheets/Sheet1.xml` is dropped without a warning.

The Phase 1 code changes are already in the working tree, uncommitted, from the investigation. The tasks check them against this spec, add the missing tests, and finish them. Phase 1 ends with a full `npm test` run and a stop for the user's go-ahead. Phase 3 ends with the two commits and stops.

Out of scope: browser and E2E runs (the user ruled them out for this pass), changes to the `01-engine-core` spec, changes to `src/core/contracts.ts` (`CONTRACTS_VERSION` stays `1.5.0`), and everything listed in `v2_deferred.md`.

## Glossary

- **Workbook_Adapter**: `loadWorkbook` in `src/core/workbook-adapter.ts`. Turns `.xlsx` bytes into a `WorkbookModel`, an HF_Instance, and a Trust Ledger, or returns a `LoadError`.
- **Workbook_Census**: `src/core/workbook-census.ts`. Opens the zip package with jszip before ExcelJS parses it, finds its parts, and counts worksheets and non-empty cells for the upload limits.
- **Xlsx_Exporter**: `src/core/xlsx-exporter.ts`. Writes verified patches, or the analyst's edits, into the original workbook bytes.
- **Digest_Function**: `sha256Hex` in `src/core/sha256.ts`. Gives the hex SHA-256 used for `WorkbookModel.sha256`, `sourceSha256`, and `patchedSha256`.
- **Load_Message**: One entry of `LOAD_MESSAGES` in `src/core/workbook-signature.ts`: the plain-English text shown for a refused file.
- **Insecure_Page**: A browser page that is not a secure context, such as a page served over plain http from an address other than `localhost`. On such a page `crypto.subtle` is undefined.
- **Excel_Part_Names**: The zip entry names Excel and ExcelJS write: `_rels/.rels`, `xl/workbook.xml`, `xl/_rels/workbook.xml.rels`, `xl/worksheets/sheetN.xml`, `xl/sharedStrings.xml`, `xl/styles.xml`, `xl/theme/theme1.xml`, `docProps/core.xml`, and `docProps/app.xml`.
- **Name_Variant_Package**: A valid package whose zip entry names differ from Excel_Part_Names only by a leading "/" or by letter case.
- **Relocated_Package**: A valid package whose `_rels/.rels` names a SpreadsheetML workbook part at a path other than `xl/workbook.xml` (through its officeDocument relationship), and whose worksheets and other parts sit at paths named by relationships.
- **Regression_Workbook**: `tests/regression-workbooks/05-global-budget-85k.partially-patched.xlsx`, byte-for-byte the reported file (756,321 bytes, SHA-256 `a7c8957becb31d8237ec23a11a99dbac58d2df001cefb5cbe16f1807655529d4`).
- **Start_Page**: `src/components/landing/Landing.tsx`: the page at `/` when no workbook is open, and the page inside a New tab.
- **Header_Nav**: The links in the Start_Page's sticky header (the `nav` labelled "Features"), shown only when the Start_Page fills the window.
- **Hero**: The first section of the Start_Page: headline, subtitle, Upload button, sample menu, badges, and the "How it works" illustration.
- **Badge_Row**: The list labelled "Privacy" in the Hero.
- **Feature_Section**: One of the five Start_Page sections `01` to `05` below the Hero, each with an explanation and a demo.
- **Verification_Chain**: `npm run typecheck && npm run lint && npm test && npm run test:props && npm run test:hooks && npm run build`.
- **State_Log**: `.kiro/notes/state.md`.
- **Implementer**: Whoever carries out this spec's tasks.

## Requirements

### Requirement 1: Valid workbooks open (Phase 1)

**User Story:** As Priya, an FP&A analyst, I want every valid `.xlsx` workbook to open, including a file DreadSheet exported for me, whichever tool wrote it, so that I can audit it again.

#### Acceptance Criteria

1. WHEN a workbook written by ExcelJS 4.4 is loaded, THE Workbook_Adapter SHALL return a `LoadResult`.
2. WHEN the Regression_Workbook is loaded, THE Workbook_Adapter SHALL return a `LoadResult` with the sheets `APAC`, `EMEA`, `AMER`, `LATAM`, `FX_Rates`, and `Consolidated_HQ` in that order, 84,858 non-empty cells, 4,686 formulas, no warnings, and every formula labeled `Verified`.
3. WHEN a Name_Variant_Package is loaded, THE Workbook_Adapter SHALL return the same sheets, cells, cached values, formulas, defined names, and Trust Ledger labels as for the same package with Excel_Part_Names.
4. WHEN a Relocated_Package is loaded, THE Workbook_Adapter SHALL load the workbook part that `_rels/.rels` names, with every worksheet, shared string, style, and defined name its relationships reach, and SHALL return the same sheets, cells, cached values, formulas, defined names, and Trust Ledger labels as for the same workbook with Excel_Part_Names.
5. IF `_rels/.rels` is missing, or its officeDocument relationship names no SpreadsheetML workbook part, THEN THE Workbook_Adapter SHALL use `xl/workbook.xml`, matched without regard to letter case or a leading "/".
6. WHEN a package is loaded under criteria 1 to 5, THE Workbook_Census SHALL count the same worksheets and non-empty cells that ExcelJS loads from it, also when the workbook and relationship XML quote attribute values with single quotes.
7. WHEN a package already uses Excel_Part_Names and ExcelJS 4.4 finds every part its worksheets link to, THE Workbook_Adapter SHALL give ExcelJS a private copy of the original bytes without rewriting the package.
8. WHEN a worksheet links to comments, a VML drawing, a table, or a drawing under a part name or target that ExcelJS 4.4 does not look up, such as an absolute target, THE Workbook_Adapter SHALL load the workbook with those parts and return the same sheets, cells, cached values, formulas, defined names, and Trust Ledger labels as for the same workbook with Excel's names.

### Requirement 2: Loading without Web Crypto (Phase 1)

**User Story:** As Priya, I want DreadSheet to work the same when it is opened from a plain http address, so that a workbook never fails to open because of how the page was served.

#### Acceptance Criteria

1. THE Digest_Function SHALL return the FIPS 180-4 SHA-256 digest of its input as 64 lowercase hex characters.
2. WHILE `crypto.subtle` is unavailable, THE Digest_Function SHALL compute the same digest in JavaScript without throwing.
3. WHILE `crypto.subtle` is unavailable, THE Workbook_Adapter SHALL load the Regression_Workbook into the same model, `sha256` included, as when `crypto.subtle` is available.
4. THE Digest_Function SHALL leave its input bytes unchanged.

### Requirement 3: Files that are not workbooks are still refused (Phase 1)

**User Story:** As Priya, I want a file that is not an `.xlsx` workbook to be refused with the same plain message as before, so that I know what the file is and what to do with it.

#### Acceptance Criteria

1. IF the file name ends in `.xlsm`, THEN THE Workbook_Adapter SHALL return `PARSE_FAILED` with the `xlsm` Load_Message.
2. IF the file is empty (0 bytes), THEN THE Workbook_Adapter SHALL return `PARSE_FAILED` with the `empty` Load_Message.
3. IF the file is a zip with no entries, THEN THE Workbook_Adapter SHALL return `PARSE_FAILED` with the `zipNotWorkbook` Load_Message.
4. IF the file is a zip that holds a Word document, a PowerPoint presentation, or an Excel Binary Workbook and no SpreadsheetML workbook part, THEN THE Workbook_Adapter SHALL return `PARSE_FAILED` with the `docx`, `pptx`, or `xlsb` Load_Message, whatever the letter case of its entry names and with or without a leading "/".
5. IF the file is OLE2 (Compound File Binary), THEN THE Workbook_Adapter SHALL return `PARSE_FAILED` with the `encrypted` Load_Message for a password-encrypted package, the `xlsLegacy` Load_Message for an Excel 97-2003 workbook, and the `ole2` Load_Message otherwise.
6. IF the file is neither a zip nor OLE2, THEN THE Workbook_Adapter SHALL return `PARSE_FAILED` with the `text` Load_Message when its first 4 KB read as text, and the `notXlsx` Load_Message otherwise.
7. IF jszip cannot open the zip, as with a truncated file, THEN THE Workbook_Adapter SHALL return `PARSE_FAILED` with the `damagedZip` Load_Message.
8. IF a zip's `_rels/.rels` names a part that is not a SpreadsheetML workbook and the zip has no `xl/workbook.xml` in any letter case, THEN THE Workbook_Adapter SHALL return the Load_Message of criteria 3 and 4 for what the zip holds.
9. THE Workbook_Adapter SHALL return the messages of criteria 1 to 8 with no zip-library or runtime text, and every file in `tests/stress-workbooks/08-hostile-and-security-suite/` SHALL keep its expected message.

### Requirement 4: Load errors name the right cause (Phase 1)

**User Story:** As Priya, I want a load error to say whether my file or DreadSheet failed, so that I never throw away a good file because DreadSheet called it invalid.

#### Acceptance Criteria

1. IF ExcelJS cannot parse the package, THEN THE Workbook_Adapter SHALL return `PARSE_FAILED` with the `unreadableWorkbook` Load_Message.
2. IF reading the workbook that ExcelJS parsed throws (its worksheets, cells, properties, or defined names), THEN THE Workbook_Adapter SHALL return `PARSE_FAILED` with the `unreadableWorkbook` Load_Message.
3. IF HyperFormula rejects the parsed model, THEN THE Workbook_Adapter SHALL return `ENGINE_FAILED` with HyperFormula's reason, as before.
4. IF any other step after reading the parsed workbook fails, such as computing the SHA-256, THEN THE Workbook_Adapter SHALL return `INTERNAL` with a message that says DreadSheet could not finish checking the workbook and gives the reason, and SHALL NOT return a Load_Message.
5. THE Workbook_Adapter SHALL return every load error as a value and never throw.

### Requirement 5: Exported copies keep every sheet (Phase 1)

**User Story:** As Priya, I want the fixed or edited copy of such a workbook to keep every sheet, so that the file I download is complete.

#### Acceptance Criteria

1. WHEN the Xlsx_Exporter writes patches or edits into a Name_Variant_Package or a Relocated_Package, THE Xlsx_Exporter SHALL find its parts the way the Workbook_Adapter does and SHALL write every worksheet.
2. WHEN the written bytes are loaded, THE Workbook_Adapter SHALL return the written changes, with every other cell, defined name, and sheet name unchanged.
3. WHILE `crypto.subtle` is unavailable, THE Xlsx_Exporter SHALL write the same bytes and receipts as when it is available.

### Requirement 6: Regression tests for the loader (Phase 1)

**User Story:** As the maintainer, I want unit tests that pin this fix, so that a valid workbook is never again refused as invalid.

#### Acceptance Criteria

1. THE unit tests in `tests/unit/` SHALL load an ExcelJS-written workbook that holds a note and a table, and the same workbook with a leading "/" on every entry, with upper-case and mixed-case folder and part names, as a Relocated_Package, with single-quoted attribute values, and with its comments and table named by absolute targets, and SHALL compare each result with the one from the ExcelJS-written bytes.
2. THE unit tests SHALL load the Regression_Workbook with and without `crypto.subtle` and check Requirement 1 criterion 2 and Requirement 2 criterion 3.
3. THE unit tests SHALL check every refusal in Requirement 3, including zips with a leading "/" or upper-case entry names that hold no workbook part.
4. THE unit tests SHALL check that a rejected SHA-256 digest returns `INTERNAL`, and that a worksheet part with malformed XML returns `PARSE_FAILED` with the `unreadableWorkbook` Load_Message.
5. THE unit tests SHALL check the Digest_Function, without `crypto.subtle`, against the FIPS 180-4 test vectors and against Node's SHA-256 for every input length from 0 to 199 bytes and for a 1 MB input.
6. THE unit tests SHALL check Requirement 5 by saving an edited copy of a Name_Variant_Package and of a Relocated_Package, with and without `crypto.subtle`, and loading each copy again.
7. THE Regression_Workbook SHALL be stored in `tests/regression-workbooks/` next to an `INDEX.md` that says where the file came from and what loading it must give, and the folder map in `.kiro/steering/structure.md` SHALL list that folder.
8. WHEN Phase 1 is done, `npm test` SHALL pass with every test file green.

### Requirement 7: Header links (Phase 2)

**User Story:** As Priya, I want the header links to read as plain section names, so that I can jump to a feature without decoding cut-off labels.

#### Acceptance Criteria

1. THE Header_Nav SHALL show five links, in Feature_Section order, labelled `Scan`, `Parity`, `Stress Test`, `Auto-Patch`, and `Scale`, with no section numbers, shown in upper case by the header style.
2. WHEN a Header_Nav link is activated, THE Start_Page SHALL scroll to its Feature_Section, as before.
3. WHILE the Start_Page is shown inside a New tab, THE Start_Page SHALL show no Header_Nav, as before.

### Requirement 8: Hero headline (Phase 2)

**User Story:** As Priya, I want a short headline, so that the page gets to the point and the Upload button sits higher on the screen.

#### Acceptance Criteria

1. THE Hero headline SHALL read "Find where your spreadsheet breaks." and nothing more, shown in upper case by the display style.
2. THE Hero headline SHALL take at most three lines at viewport widths of 1024, 1280, and 1440 px.
3. THE Hero subtitle SHALL keep its current detail and add the point the headline drops: that DreadSheet fixes every copy of the formula.

### Requirement 9: Hero badges and jump links (Phase 2)

**User Story:** As Priya, I want one compact row of facts and no repeated links in the hero, so that it reads at a glance.

#### Acceptance Criteria

1. THE Hero SHALL hold no feature-jump links, leaving the Header_Nav as the way to reach a Feature_Section.
2. THE Badge_Row SHALL hold exactly two badges, in this order: "Local only · No network" and "Up to 500,000 cells / 50 MB", with both numbers taken from `MAX_CELLS` and `MAX_FILE_BYTES` in `src/core/contracts.ts`.
3. THE Badge_Row SHALL fit on one line at viewport widths of 1024, 1280, and 1440 px.
4. THE Start_Page SHALL show "Local only · No network" exactly once.
5. THE Start_Page footer SHALL keep the line "Your workbooks are read in this browser and never uploaded."

### Requirement 10: The rest of the start page stays (Phase 2)

**User Story:** As Priya, I want the feature tour below the hero to stay as it is, so that the cleanup changes only what was cluttered.

#### Acceptance Criteria

1. THE Start_Page SHALL keep its five Feature_Sections, `01` to `05`, alternating text-left and demo-left, with their titles, text, demos, and buttons unchanged.
2. THE Hero SHALL keep the Upload button, the sample menu, the drop hint, the load-error alert, and the "How it works" illustration unchanged.
3. THE unit tests in `tests/unit/landing.test.ts` SHALL check the Header_Nav labels and link targets, the headline text, the absence of feature-jump links, the Badge_Row text, and criteria 1 and 2 of this requirement on the rendered Start_Page.

### Requirement 11: Verification and commits (Phase 3)

**User Story:** As the maintainer, I want the branch checked end to end and committed as one commit per fix, so that each fix can be reviewed and reverted on its own.

#### Acceptance Criteria

1. WHEN Phase 1 is done, THE Implementer SHALL stop and report to the user, and SHALL start Phase 2 only after the user's go-ahead.
2. WHEN Phase 2 is done, THE Implementer SHALL run the Verification_Chain, and every step SHALL exit 0.
3. THE Implementer SHALL leave every file under `tests/properties/` unchanged.
4. THE Implementer SHALL make exactly two commits on `feat/production-hardening`: the first with Phase 1 (the loader, digest, and exporter changes, their tests, the Regression_Workbook and its `INDEX.md`, the `structure.md` folder map, and this spec), and the second with Phase 2 (the Start_Page and its test) and the State_Log, which by then describes both phases. Each message SHALL follow the format in `.kiro/steering/tech.md`.
5. THE Implementer SHALL keep `.kiro/hook-audit.log` out of both commits, leave `main` at `b2d0532`, and push nothing.
6. WHEN both commits exist, THE Implementer SHALL print `git log -n 4 --oneline` and `git status --short`, and stop.
7. WHEN both commits exist, the working tree SHALL hold no change besides `.kiro/hook-audit.log` and the task tracker's own updates to this spec's task files.
8. THE Implementer SHALL update the State_Log after each phase with what changed, what was verified, and what is next.

## Decisions

1. **New spec instead of updating `01-engine-core`.** Chosen by the user, with requirements first.
2. **Spec documents written from the shell.** This session has no file-writing tool, so the user approved a one-time exception to tech.md rule 1 for this spec folder only. Code and test changes still go through Kiro write tools.
3. **No browser runs.** The line-count criteria (Requirement 8 criterion 2 and Requirement 9 criterion 3) are checked by working out the text width against the hero column at each viewport width, not in a browser.
4. **The reported workbook is stored as it is.** DreadSheet's own export wrote it from a workbook generated outside this repository, so it is kept byte-for-byte rather than regenerated.
5. **Links ExcelJS does not find (added after approval).** Task 1.1 found that ExcelJS 4.4 throws, with the reported message, when a worksheet's comments, VML drawing, tables, or drawing are not under the names it looks up. Criterion 1.8, the narrower criterion 1.7, and the note and table in criterion 6.1 were added for this. The user reviews them at the Phase 1 checkpoint.
