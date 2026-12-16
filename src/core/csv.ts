/**
 * A small CSV writer for DreadSheet's own tables (the Batch summary). It never
 * reads or writes a workbook's cells: workbook CSV import and export stay out
 * of scope (v2_deferred.md), and ExcelJS's CSV code path is not used.
 */

export type CsvValue = string | number | undefined;

/**
 * One field. Text a spreadsheet would run as a formula (a file named
 * `=cmd|…`) gets a leading apostrophe, so opening the CSV never runs it.
 */
function field(value: CsvValue): string {
  if (value === undefined) return "";
  if (typeof value === "number") return String(value);
  const safe = /^[\s\ufeff]*[=+\-@＝＋－＠]|^[\t\r\n]/.test(value) ? `'${value}` : value;
  return /[",\r\n]/.test(safe) ? `"${safe.replace(/"/g, '""')}"` : safe;
}

/** Rows as RFC 4180 text: comma separated, CRLF line ends. */
export function csvText(rows: readonly (readonly CsvValue[])[]): string {
  return rows.map((row) => `${row.map(field).join(",")}\r\n`).join("");
}

/** The same text as UTF-8 bytes with a byte order mark, which Excel needs to read names such as "Łódź" right. */
export function csvBytes(rows: readonly (readonly CsvValue[])[]): Uint8Array {
  return new TextEncoder().encode(`\ufeff${csvText(rows)}`);
}
