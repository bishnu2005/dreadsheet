/**
 * Generates the golden .xlsx fixtures in `fixtures/` from `tools/fixtures-spec.ts`,
 * then reads each file back and fails if any formula or cached value drifted.
 *
 * Usage: npm run fixtures
 */
import { mkdir, writeFile } from "node:fs/promises";
import path from "node:path";
import * as ExcelJS from "exceljs";
import JSZip from "jszip";
import { FIXTURE_SPECS, type FixtureCellSpec, type FixtureResult, type FixtureSpec } from "./fixtures-spec";

const FIXTURES_DIR = path.resolve(process.cwd(), "fixtures");
const FIXED_DATE = new Date("2026-10-31T00:00:00.000Z");
/**
 * Date written on every zip entry, the same value `src/core/xlsx-exporter.ts`
 * uses. ExcelJS lets JSZip date entries with the current time, so without this
 * every regeneration changes the bytes. JSZip writes the date from its UTC
 * fields, so the bytes do not depend on the local timezone either.
 */
const FIXED_PACKAGE_DATE_MS = Date.UTC(1980, 0, 1);

/** Rewrites the package with every zip entry dated FIXED_PACKAGE_DATE_MS; compressed data is reused. */
async function withFixedEntryDates(written: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(written);
  for (const entry of Object.values(zip.files)) entry.date = new Date(FIXED_PACKAGE_DATE_MS);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

function buildWorkbook(spec: FixtureSpec): ExcelJS.Workbook {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "DreadSheet fixtures";
  workbook.created = FIXED_DATE;
  workbook.modified = FIXED_DATE;
  workbook.calcProperties.fullCalcOnLoad = true;

  for (const sheetSpec of spec.sheets) {
    const sheet = workbook.addWorksheet(sheetSpec.name);
    for (const cell of sheetSpec.cells) {
      const target = sheet.getCell(cell.address);
      if (cell.formula !== undefined) {
        if (cell.formula.startsWith("=")) {
          throw new Error(`${spec.fileName} ${sheetSpec.name}!${cell.address}: formula must not start with "="`);
        }
        target.value =
          cell.result === undefined ? { formula: cell.formula } : { formula: cell.formula, result: cell.result };
      } else if (cell.value !== undefined) {
        target.value = cell.value;
      }
    }
    for (const shared of sheetSpec.sharedFormulas ?? []) {
      sheet.fillFormula(shared.range, shared.formula, [...shared.results]);
    }
    for (const merge of sheetSpec.merges ?? []) {
      sheet.mergeCells(merge);
    }
  }

  for (const named of spec.definedNames) {
    workbook.definedNames.add(named.range, named.name);
  }
  return workbook;
}

function sameResult(expected: FixtureResult | undefined, actual: unknown): boolean {
  if (expected === undefined) return actual === undefined || actual === null;
  if (typeof expected === "object") {
    return typeof actual === "object" && actual !== null && "error" in actual && actual.error === expected.error;
  }
  return Object.is(expected, actual);
}

function describeMismatch(file: string, sheet: string, cell: FixtureCellSpec, detail: string): string {
  return `${file} ${sheet}!${cell.address}: ${detail}`;
}

async function verifyRoundTrip(spec: FixtureSpec, bytes: Buffer): Promise<string[]> {
  const problems: string[] = [];
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes as unknown as ArrayBuffer);

  if (workbook.worksheets.length !== spec.sheets.length) {
    problems.push(`${spec.fileName}: expected ${spec.sheets.length} sheets, got ${workbook.worksheets.length}`);
  }

  for (const sheetSpec of spec.sheets) {
    const sheet = workbook.getWorksheet(sheetSpec.name);
    if (!sheet) {
      problems.push(`${spec.fileName}: missing sheet "${sheetSpec.name}"`);
      continue;
    }
    for (const cell of sheetSpec.cells) {
      const read = sheet.getCell(cell.address);
      if (cell.formula !== undefined) {
        if (read.formula !== cell.formula) {
          problems.push(describeMismatch(spec.fileName, sheetSpec.name, cell, `formula "${read.formula}"`));
        }
        if (!sameResult(cell.result, read.result)) {
          problems.push(describeMismatch(spec.fileName, sheetSpec.name, cell, `result ${JSON.stringify(read.result)}`));
        }
      } else if (cell.value !== undefined && read.value !== cell.value) {
        problems.push(describeMismatch(spec.fileName, sheetSpec.name, cell, `value ${JSON.stringify(read.value)}`));
      }
    }
  }
  return problems;
}

async function main(): Promise<void> {
  await mkdir(FIXTURES_DIR, { recursive: true });
  const problems: string[] = [];

  for (const spec of FIXTURE_SPECS) {
    const workbook = buildWorkbook(spec);
    const written = new Uint8Array(await workbook.xlsx.writeBuffer());
    const bytes = Buffer.from(await withFixedEntryDates(written));
    const outPath = path.join(FIXTURES_DIR, spec.fileName);
    await writeFile(outPath, bytes);
    problems.push(...(await verifyRoundTrip(spec, bytes)));
    console.log(`wrote ${path.relative(process.cwd(), outPath)} (${bytes.byteLength} bytes)`);
  }

  if (problems.length > 0) {
    console.error(`Round-trip check failed:\n${problems.join("\n")}`);
    process.exitCode = 1;
    return;
  }
  console.log(`verified ${FIXTURE_SPECS.length} fixtures`);
}

main().catch((error: unknown) => {
  console.error(error);
  process.exitCode = 1;
});
