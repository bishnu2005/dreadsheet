# DreadSheet

Find where your spreadsheet breaks, and fix every copy of the formula.

![DreadSheet: find where your spreadsheet breaks](src/app/opengraph-image.png)

DreadSheet opens the `.xlsx` you already use, works out what its formulas are supposed to do, and tests
them with thousands of input values looking for the ones that break them: a division by zero three months
out, a margin that turns negative, a ratio that divides by an empty cell. When it finds a break it shows
the smallest input that causes it, proposes a guard, proves the guard holds, and writes it into every copy
of the formula.

It runs in your browser. Your workbook is never uploaded.

**Try it:** <https://dreadsheet.vercel.app> (press Try Demo to open a sample workbook with three planted
bugs).

## What it does

1. **Structural scan.** Circular references, merged cells inside tables, ID columns that lost their
   leading zeros, and links to other workbooks, hidden names included.
2. **Trust labels.** Each formula is recalculated and compared with the value Excel saved. It is marked
   Verified, Divergent, or Unsupported, so you know which results to rely on.
3. **Stress test.** Plain-language rules ("Runway months must stay a number") are tested with seeded
   random inputs. A failure is cut down to the smallest input that still breaks the rule, and the same
   seed gives the same result again.
4. **Fix and verify.** A guard goes into every copy of the formula. Before you can download, the fix is
   tested again, and your current numbers are checked to be unchanged. The downloaded file is then opened
   and audited once more.
5. **Compare.** Two versions of a workbook side by side, with inserted rows and renamed sheets followed,
   so only real changes are listed.

Auditing, fixing, comparing, and downloading are free, with no account. **DreadSheet Pro** adds an
**Audit Sign-Off Report** (a PDF with the file's SHA-256, the rules and findings, the formulas before and
after, the receipts, and a block to sign) and **Batch mode** (up to 20 workbooks in one run, with a
summary table, a CSV, and a report for each file).

What it does not get right, or does not try to, is in [KNOWN_LIMITATIONS.md](KNOWN_LIMITATIONS.md).

## Privacy

- The site is static files. There is no server of ours to send a workbook to, no account, no analytics,
  and no cookies.
- Each workbook is read in a Web Worker inside your own browser tab. Closing the tab removes it.
- Every page is sent with a Content-Security-Policy that contains `connect-src 'none'`. The browser then
  refuses background connections from the page's code, to any address.
- A Pro licence key is checked on your computer against a public key built into the app. It is stored in
  your browser only if you tick "Remember this key in this browser".
- Checkout, once it opens, is an ordinary link to Paddle's own page. No payment script runs on a
  DreadSheet page.

### Check that yourself

1. Open DreadSheet, press `F12`, and choose the **Network** tab.
2. Open a workbook, run an audit, verify the fixes, and download the result. The list shows only
   DreadSheet's own files arriving. An upload would be a `POST` or `PUT` with a payload; there is none.
3. Read the header: `curl -sI https://dreadsheet.vercel.app` (on Windows, `curl.exe`) and look for
   `content-security-policy`.
4. Open a workbook, then turn off your connection. The audit, the fixes, and the download still work.

The [Verify it yourself](https://dreadsheet.vercel.app/verify) page has the same steps in more detail. In
the source, [`vercel.json`](vercel.json) sets the header and
[`tests/unit/privacy-claims.test.ts`](tests/unit/privacy-claims.test.ts) fails if code that
could open a connection, an analytics package, or a third-party address is added to `src/`.

## How it is built

Next.js (static export, webpack), TypeScript, and Tailwind for the page.
[ExcelJS](https://github.com/exceljs/exceljs) reads and writes the workbook,
[HyperFormula](https://github.com/handsontable/hyperformula) calculates it, and
[fast-check](https://github.com/dubzzz/fast-check) generates the test inputs and shrinks the failures.
[pdf-lib](https://github.com/Hopding/pdf-lib) writes the report. The engine in `src/core/` is plain
TypeScript with no browser or Node dependency. See [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md), and
[docs/ROADMAP.md](docs/ROADMAP.md) for what comes next.

## Run it on your own computer

You need Node.js 24 and npm.

```bash
git clone https://github.com/bishnu2005/dreadsheet.git
cd dreadsheet
npm ci
npm run dev
```

Open <http://localhost:3000>. To run the real build with the production headers:

```bash
npm run build
node scripts/serve-out.mjs
```

Checks:

| Command | What it checks |
| --- | --- |
| `npm run typecheck` | Types |
| `npm run lint` | ESLint, with the rules that keep `src/core/` pure |
| `npm test` | Unit, workbook, and property tests |
| `npm run test:props` | The property tests alone |
| `npm run test:scale` | The 350,000-cell workbook, end to end (several minutes) |
| `npm run test:hooks` | The repository's own guard scripts |

## Licence

[GPL-3.0](LICENSE). You may use, study, change, and share DreadSheet under its terms, Pro features
included. A Pro licence key pays for the report, Batch mode, and email support, and keeps the rest free.
