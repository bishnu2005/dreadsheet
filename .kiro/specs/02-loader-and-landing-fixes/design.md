# Design Document

## Overview

This spec has three phases. Phase 1 fixes the loader in `src/core/`. Valid workbooks open whatever their part names, and on a page without Web Crypto, and a load error blames the file only when the file is at fault. Phase 2 cleans up the start page in `src/components/landing/Landing.tsx`. Phase 3 runs the Verification_Chain and makes two commits.

Most of Phase 1 is already in the working tree, uncommitted: `workbook-census.ts`, `workbook-adapter.ts`, `sha256.ts`, and `xlsx-exporter.ts`, plus `tests/unit/sha256.test.ts`, `tests/unit/support/web-crypto.ts`, and the Regression_Workbook. This design describes those changes, the two adapter changes task 1.1 made, and the tests still to write.

### Root cause

Three separate faults lead to these refusals.

1. **No Web Crypto on the page.** Browsers define `crypto.subtle` only in a secure context. The static export opened at `http://0.0.0.0:8000` or at a LAN address has none, so `sha256Hex` threw "Web Crypto (crypto.subtle) is not available in this runtime." `loadWorkbook` computes the digest after ExcelJS has parsed the file, inside a catch that turned every error except `EngineBuildError` into the `unreadableWorkbook` Load_Message. Hiding `crypto.subtle` in Node reproduces the reported message on the Regression_Workbook. With `crypto.subtle` present, the file loads in about 0.3 s with both ExcelJS builds (`excel.js`, which Node uses, and `dist/exceljs.min.js`, which the browser bundle uses), and so does every other DreadSheet export in the user's Downloads folder. This is the only cause found that reproduces the message. How the app was opened in the report is not confirmed.
2. **Fixed part names.** The census read `xl/workbook.xml` and `xl/_rels/workbook.xml.rels` by exact name, apart from a leading "/". ExcelJS 4.4 picks parts by exact, case-sensitive name (the `switch (entryName)` in `lib/xlsx/xlsx.js`) and skips any part it does not recognize without an error. So a package with `xl/Workbook.xml` or an `XL/` folder was refused as "a zip archive, not a valid Excel .xlsx workbook". A package whose `_rels/.rels` names another workbook part was refused the same way. A worksheet stored as `xl/worksheets/Sheet1.xml` was left out of the model without a warning.
3. **Links ExcelJS does not find (found in task 1.1).** While ExcelJS loads a worksheet, it looks up the worksheet's comments, VML drawing, tables, and drawing by the exact target text of the worksheet's relationships, and throws when one was not loaded under the name it expects. That throw gives the reported message as well. It happens in a renamed package that holds a note or a table, and in a package whose comments or tables are named by absolute targets, as openpyxl writes them, even when every other part uses Excel_Part_Names.

The reported file uses Excel_Part_Names and has no notes, tables, or drawings, so faults 2 and 3 did not affect it.

### Research summary

- ExcelJS 4.4 load (`lib/xlsx/xlsx.js`, `load`): strips one leading "/" from each entry name, then matches exact names (`_rels/.rels`, `xl/workbook.xml`, `xl/_rels/workbook.xml.rels`, `xl/sharedStrings.xml`, `xl/styles.xml`, `docProps/app.xml`, `docProps/core.xml`) and unanchored, case-sensitive patterns (`xl/worksheets/sheetN.xml`, its `.rels`, `xl/theme/NAME.xml`, drawings, comments, tables, media).
- ExcelJS 4.4 sheet resolution (`lib/xlsx/xform/book/workbook-xform.js`, `reconcile`): a sheet's part is `xl/` plus its relationship target with leading spaces or `/xl/` removed. A sheet whose part is not among the loaded worksheets is dropped. This is how chart sheets are skipped.
- ExcelJS 4.4 worksheet links (`lib/xlsx/xform/sheet/worksheet-xform.js`, `reconcile`, which runs inside `load`): for relationships whose `Type` is exactly ExcelJS's, a worksheet's comments, its VML drawing (when it has comments), its tables, and its drawing are looked up by the raw `Target` text. The keys are `../commentsN.xml` (for `xl/commentsN.xml`), `../drawings/vmlDrawingN.vml`, `../tables/tableN.xml`, and the drawing's file name taken from the target. A lookup that finds nothing throws a TypeError.
- Open Packaging Conventions (ECMA-376 Part 2): part names compare without regard to case. The package's main part is the target of the officeDocument relationship in `_rels/.rels`. A relationship target is relative to its source part's folder unless it starts with "/".
- Web Crypto: `crypto.subtle` exists only in secure contexts (https, and `localhost` over http).

## Architecture

### Load pipeline after the fix

1. Name and byte triage (`workbook-signature.ts`), unchanged.
2. `openPackage` (Workbook_Census) indexes the zip entries, finds the workbook part through `_rels/.rels`, lists the worksheets through the workbook's relationships, and works out whether ExcelJS can read the package as it is (`excelJsPlan`).
3. Upload limits from the census, unchanged.
4. `excelJsBytes` gives ExcelJS either a private copy of the original bytes, when `excelJsPlan` is undefined, or a stored zip with the parts renamed to Excel_Part_Names and the relationship targets rewritten.
5. ExcelJS parses those bytes. A throw gives `PARSE_FAILED` with `unreadableWorkbook`.
6. Read boundary: the worksheets, cells, properties, and defined names are read inside one try. A throw gives `PARSE_FAILED` with `unreadableWorkbook`. A single bad cell is still a `CELL_READ_FAILED` warning, as before.
7. SHA-256 of the input bytes (`sha256Hex`, Web Crypto or JavaScript). This step moves before the HF_Instance is built.
8. HF_Instance (`buildEvaluatedInstance`). A throw gives `ENGINE_FAILED`.
9. Scanner warnings and the Trust Ledger. A throw in step 7 or 9 gives `INTERNAL`; after step 8, the HF_Instance is destroyed first.

### Why ExcelJS gets a renamed copy

`exceljs` is pinned at 4.4.0 and must not be patched inside `node_modules`. A renamed copy stays inside `src/core/` and costs nothing for packages that Excel or ExcelJS wrote: `excelJsPlan` is undefined, and ExcelJS gets the same bytes as before. The census and ExcelJS also keep reading the same parts, so the census counts match what ExcelJS loads.

## Components and Interfaces

### workbook-census.ts (Requirements 1, 3, 5)

- `attribute(attributes, name)` reads a value in double or single quotes (Requirement 1.6).
- `PartIndex` lists the zip entries by name without a leading "/". `find(name)` matches the exact name first, then without regard to case. `entry(name)` returns the jszip object, and `text(name)` reads a part as a string.
- `relationships(xml)` reads each relationship's `Id`, `Type`, and `Target`, and whether its `TargetMode` is `External`. `isType(relationship, suffix)` matches the end of `Type`, so the transitional and strict namespaces both work, and an external relationship never matches.
- `resolveTarget(source, target)` resolves a target the OPC way: against the source part's folder, or from the package root when it starts with "/", with "." and ".." handled.
- `findWorkbook` takes the first officeDocument target of `_rels/.rels` whose root element has the local name `workbook`. Without one it takes `xl/workbook.xml` in any case (Requirement 1.5). `rootElement` skips the XML declaration, comments, and a DOCTYPE without a backtracking regex.
- `openPackage(bytes)` returns a `PackageIndex` with the new field `excelJsPlan`.
  - Without a workbook part: `hasWorkbookPart: false`, `worksheetParts: []`, and `kind` from the lower-cased entry names (`xl/workbook.bin`, `word/document.xml`, `ppt/presentation.xml`), as before (Requirement 3).
  - With one: a sheet counts when its relationship exists, is internal, names a part of the package, and is either a worksheet relationship or a part with ExcelJS's worksheet name. A repeated `sheetId` keeps the first sheet, as before.
  - `vba` and `pivot` now match `vbaProject.bin` and a `pivotTables/` folder in any folder and any case.
- `excelJsPlan(...)` (async) lists the renames to Excel_Part_Names, or is undefined when ExcelJS reads the package as it is: nothing needs a new name, ExcelJS's own resolution of every worksheet target reaches that worksheet's part, and ExcelJS finds every part a worksheet links to (Requirement 1.7). It renames these parts:
  - `_rels/.rels`, the workbook part, and the workbook's `.rels` part.
  - Each worksheet with its `.rels` part. A worksheet keeps its `sheetN` number when its name has one, else it gets the next number no part uses (`numberedNames`).
  - The shared strings, styles, theme, and document properties reached through relationships.
  - The comments, VML drawings, tables, and drawings the worksheets link to (`SHEET_LINKS`), numbered the same way, and each drawing's `.rels` part.
- To tell whether ExcelJS finds every linked part, `excelJsPlan` reads each worksheet's `.rels` part on every load (a few hundred bytes each) and checks each comments, VML drawing, table, and drawing relationship the way ExcelJS 4.4 looks it up (see Research summary). One lookup that would fail is enough for a plan, even when every other part uses Excel_Part_Names (Requirement 1.8).
- `excelJsBytes(index, bytes)` returns `bytes.slice()` when there is no plan. With a plan it builds a new zip:
  - Every part goes under its new name. A renamed part wins over another part with that name in any case.
  - In every `.rels` part, each internal `Target` is rewritten relative to the new folder.
  - The zip is stored, not deflated. The census has already capped the cell count, so the parts stay small (tens of MB at most), and ExcelJS inflates every part anyway.
- `excelJsBytesOf(bytes)` opens the package and calls `excelJsBytes`, for the exporter.

Other parts keep their names: images, printer settings, custom XML, and the rest. ExcelJS skips any it does not recognize on load, so an export of a renamed package leaves them out, like the other parts ExcelJS does not round-trip (`KNOWN_LIMITATIONS.md`). Before this fix the same export lost whole worksheets.

### workbook-adapter.ts (Requirements 1, 2, 4)

Already changed:

- ExcelJS parses `await excelJsBytes(pkg, view)` instead of a raw copy.
- `modelFromWorkbook` reads the worksheets, the cells, `properties.date1904`, and the defined names inside one try, which rethrows any error as `WorkbookReadError`.
- `loadWorkbook` maps errors to codes:
  - `WorkbookReadError` gives `PARSE_FAILED` with `unreadableWorkbook`.
  - `EngineBuildError` gives `ENGINE_FAILED`.
  - Any other error gives `INTERNAL` with the message `DreadSheet read ${fileName} but could not finish checking it: ${reason}`.

Done in task 1.1:

- Compute `sha256` right after the read boundary, before `buildEvaluatedInstance`, so a digest failure does not build an HF_Instance.
- Wrap the steps after `buildEvaluatedInstance` (warnings, model, `buildLedger`) so the HF_Instance is destroyed before an error leaves `modelFromWorkbook`. Without this, every `INTERNAL` load error leaks one HyperFormula instance.
- Update the module comment (pipeline steps 0 to 6) to the order above.

### sha256.ts (Requirement 2)

`sha256Hex` copies its input. It uses `crypto.subtle.digest` when `globalThis.crypto?.subtle` exists, and a FIPS 180-4 implementation in plain JavaScript otherwise: round constants, a 64-byte compression function over `Uint32Array`s, and padding with the 64-bit big-endian bit length, about 60 lines. It does not fall back when Web Crypto exists but rejects; that rejection reaches the adapter as `INTERNAL` (Requirement 4.4). The JavaScript path's speed has not been measured. Task 1 times it on the Regression_Workbook and on a 50 MB buffer and records the numbers in the State_Log.

### xlsx-exporter.ts (Requirement 5)

`writeWorkbook` loads `await excelJsBytesOf(copyBytes(originalBytes))` instead of the raw copy, so ExcelJS sees the same parts the adapter loaded. ExcelJS then writes Excel_Part_Names, so the exported file opens without any renaming. `sourceSha256` and `patchedSha256` come from `sha256Hex`, so the receipts are the same with or without Web Crypto.

### Landing.tsx (Requirements 7 to 10)

- `Feature` gets `readonly nav: string`, set to `Scan`, `Parity`, `Stress Test`, `Auto-Patch`, and `Scale` on the five entries. The header shows `feature.nav` with `whitespace-nowrap` and keeps the `#feature-${feature.id}` links.
- The `h1` text becomes "Find where your spreadsheet breaks." "breaks" keeps its lime highlight span, and the sizes stay `text-[2.6rem]` and `lg:text-[3.6rem]`.
- Line check for Requirement 8.2, worked out from the layout because the user ruled out browser runs:
  - The hero text column is the `1.15fr` part of `max-w-6xl`, after padding and the gap. That is about 573 px wide at 1280 and 1440 px, and about 505 px at 1024 px.
  - At 57.6 px (the `lg` size), the condensed 850-weight capitals average about 0.53 em per letter, 0.6 em in the worst case.
  - "FIND WHERE YOUR" is about 423 px wide (475 px worst case) and "SPREADSHEET" about 336 px (380 px), so both fit on a line at every width.
  - The headline takes 2 lines at 1280 and 1440 px when "SPREADSHEET BREAKS." (about 555 px) fits, and 3 lines otherwise, never more. At 1024 px it takes 3.
- The subtitle becomes "Open the .xlsx you already use. DreadSheet checks every formula against Excel, stress-tests the rules your model must keep, fixes every copy of a broken formula, and hands back the fixed file only after it proves the fix."
- The Badge_Row is one `ul` (`flex flex-wrap items-center gap-2`) with two `li` items, each with `whitespace-nowrap`:
  - The lime "Local only · No network" badge with the shield icon.
  - `Up to {formatCount(MAX_CELLS)} cells / {MAX_FILE_BYTES / (1024 * 1024)} MB`.
- The "Nothing is uploaded" badge and its `Lock` icon import go. The footer still says workbooks are never uploaded.
- Badge width check for Requirement 9.3: about 210 px plus 225 px plus an 8 px gap, so about 445 px. That fits the 505 px column at 1024 px; `flex-wrap` only matters below the `md` breakpoint.
- The "Jump to a feature" `nav` is removed. The hero grid keeps its `py-12 lg:py-16` padding.
- Nothing else in the file changes.

### tests/regression-workbooks/ and structure.md (Requirement 6.7)

- `tests/regression-workbooks/INDEX.md` has one row per file, giving its name, size in bytes, and SHA-256. It also says:
  - Where the file came from: DreadSheet exported it on 2026-12-05 from the run-2 audit workbook `05-global-budget-85k.xlsx`, which was generated with a fixed seed outside this repository.
  - Why it is kept: it was reported as "not a valid .xlsx workbook".
  - What loading it must give.
- The folder map in `.kiro/steering/structure.md` gets a row for `tests/regression-workbooks/`: "Workbooks from bug reports, kept byte-for-byte, each with its expected load result in `INDEX.md`. Never regenerate or edit."

## Data Models

- `PackageIndex` (internal to `workbook-census.ts`, not part of `contracts.ts`) adds `excelJsPlan: ExcelJsPlan | undefined`. `hasWorkbookPart`, `vba`, and `pivot` keep their meaning, with the wider matching described above.
- `ExcelJsPlan` is `{ renames: ReadonlyMap<string, string> }`, from each stored name (without a leading "/") to its Excel_Part_Name.
- `Feature` in `Landing.tsx` adds `nav`.
- `src/core/contracts.ts` does not change. `INTERNAL` is already a `WorkerErrorCode`, and `CONTRACTS_VERSION` stays `1.5.0`.

## Correctness Properties

These are numbered within this spec and are not the P1 to P9 suite. They are checked in `tests/unit/` with `fc.assert` and seed 4242. No file under `tests/properties/` changes.

### Property 1: Part names do not change the model

For every renaming of an ExcelJS-written test workbook's entries that adds a leading "/" or changes letter case, loading gives the same sheets, cells, cached values, formulas, defined names, counts, warnings, and Trust Ledger labels as the original bytes. 25 runs.

**Validates: Requirements 1.3, 1.6**

### Property 2: Part names do not change a refusal

For every such renaming of the `.docx`, `.pptx`, and `.xlsb`-shaped zips, loading returns the same Load_Message. 50 runs.

**Validates: Requirements 3.4**

### Property 3: The two digests agree

For every byte array of up to 4 KB, `sha256Hex` without `crypto.subtle` equals Node's `createHash("sha256")`. 200 runs.

**Validates: Requirements 2.1, 2.2**

## Error Handling

| Failure | Code | Message |
| --- | --- | --- |
| `.xlsm` name, empty file, OLE2, not a zip, damaged zip, no workbook part | `PARSE_FAILED` | The Load_Messages, as before |
| Over a limit | `FILE_TOO_LARGE`, `TOO_MANY_SHEETS`, `TOO_MANY_CELLS` | As before |
| ExcelJS cannot parse, or reading what it parsed throws | `PARSE_FAILED` | `unreadableWorkbook` |
| HyperFormula rejects the model | `ENGINE_FAILED` | HyperFormula's reason |
| Anything else after the read (digest, scanner warnings, Trust Ledger) | `INTERNAL` | `DreadSheet read ${fileName} but could not finish checking it: ${reason}` |

The UI shows each of these as "`${fileName}` did not open: `${message}`" (`WorkbookWorkspace.tsx`), unchanged.

## Testing Strategy

### New: tests/unit/workbook-census.test.ts

- One ExcelJS test workbook holds text (shared strings), a number format (styles), a formula on each of two sheets with a cross-sheet reference, a defined name, a merged range, a note, a table, and an image. A helper rewrites entry names and XML text.
- Variants, each compared with the original (Requirement 6.1):
  - a leading "/" on every entry
  - an `XL/` folder with lower-case targets
  - mixed-case part names with matching targets
  - the workbook part moved to `xl/book.xml` and named in `_rels/.rels`
  - the whole `xl/` folder moved to `spreadsheet/`, with `main.xml` and `page1.xml`
  - single-quoted attributes
  - the comments, their VML, and the table named by absolute targets, with the comments and VML under openpyxl's names (`xl/comments/comment1.xml`, `xl/drawings/commentsDrawing1.vml`) and every other part under its Excel name (Requirement 1.8)

  Each variant's census count must equal its `nonEmptyCellCount` (Requirement 1.6). For the original, `openPackage(...).excelJsPlan` must be undefined, and for the openpyxl-style variant it must be defined (Requirement 1.7).
- Property 1 and Property 2.
- The Regression_Workbook (Requirements 1.2, 2.3, and 6.2): the expected sheets and counts, no warnings, 4,686 `Verified` labels, and SHA-256 `a7c8957b...29d4`. Without Web Crypto it must give the same model, and `Session.load` must succeed, since that is the path the browser worker takes.
- Refusals with variants (Requirement 6.3): a `.docx` with a leading "/" and upper-case names, an upper-case `.pptx`, an `.xlsb` as `XL/Workbook.bin`, an empty zip, and a zip whose `_rels/.rels` names `word/document.xml`. The other refusals stay covered by `hostile-files.test.ts`, `workbook-adapter.test.ts`, and the hostile suite in `stress-workbooks.test.ts`.
- Error attribution (Requirement 6.4): an unclosed worksheet XML gives `PARSE_FAILED` with `unreadableWorkbook`. A `crypto.subtle.digest` that rejects once gives `INTERNAL`, with the file name and the reason in the message and no Load_Message.
- Export (Requirement 6.6): `exportEdited` on the mixed-case variant and on the relocated variant, with and without Web Crypto. Both runs must give the same bytes. On reload, every sheet must be present, the edited cell changed, and every other cell and defined name unchanged.

### Written: tests/unit/sha256.test.ts

It covers the FIPS 180-4 test vectors with and without Web Crypto, and agreement with Node's SHA-256 for lengths 0 to 199 and for 1,000, 4,096, 65,536, and 1 MB plus 3 bytes. It also checks that an `ArrayBuffer` and a view hash alike and stay unchanged (Requirement 6.5). Property 3 still needs to be added.

### Changed: tests/unit/xlsx-exporter.test.ts

New case: a verified patch on `saas-runway.xlsx`, exported with and without Web Crypto, must give the same bytes and the same receipts (Requirement 5.3).

### Changed: tests/unit/landing.test.ts

- The badge text check becomes "Up to 500,000 cells / 50 MB".
- New checks:
  - the Header_Nav labels and their targets
  - the `h1` text
  - the hero subtitle mentions fixing every copy of a broken formula
  - no `#feature-` link and no "Jump to a feature" inside the hero
  - exactly two Badge_Row items
  - the footer line
  - the Upload button, "Load sample .xlsx", the drop hint, and the "How it works" figure still render
  - the five section titles render
- The existing cases stay.

### Commands

Phase 1 ends with `npm test` over every file. Phase 2 runs `npx vitest run tests/unit/landing.test.ts`, and Phase 3 runs the Verification_Chain. No browser or E2E runs.

## Phase 3: Commits

1. Commit 1, `fix(core): open valid .xlsx files with any part names and without Web Crypto`, tagged with Phase 1's task number. It holds the four `src/core/` modules, `tests/unit/workbook-census.test.ts`, `tests/unit/sha256.test.ts`, `tests/unit/support/web-crypto.ts`, the new case in `tests/unit/xlsx-exporter.test.ts`, `tests/regression-workbooks/`, `.kiro/steering/structure.md`, and this spec folder.
2. Commit 2, `fix(ui): plain header links, a shorter headline, and one badge row on the start page`, tagged with Phase 2's task number. It holds `Landing.tsx`, `tests/unit/landing.test.ts`, and `.kiro/notes/state.md`.

Files are staged by name, never with `git add -A` or `git add .`. `.kiro/hook-audit.log` stays untracked, `main` stays at `b2d0532`, and nothing is pushed. After the commits, the Implementer prints `git log -n 4 --oneline` and `git status --short`. The task tracker marks the last task done after the commits, so this spec's `tasks.md` and `tasks.meta.json` can show as modified (Requirement 11.7).

## Decisions (for review)

1. **The `INTERNAL` message gives the reason.** That helps in a bug report, but it can contain runtime text, unlike the Load_Messages.
2. **The renamed copy is stored, not deflated.** This trades memory for speed, and only for packages that need renaming.
3. **Images keep their names.** A renamed package's comments, tables, and drawings are renamed with its worksheets, so they load and are exported. Its images keep their names, so an export of such a package leaves them out.
