/** Saves bytes made in this page as a file: a link to an in-memory blob, so nothing leaves the computer. */

export const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
export const PDF_MIME = "application/pdf";
export const CSV_MIME = "text/csv;charset=utf-8";
export const ZIP_MIME = "application/zip";

/** Long enough for the browser to have read the blob. */
const KEEP_URL_MS = 30_000;

export function downloadBytes(bytes: ArrayBuffer | Uint8Array, fileName: string, mime: string): void {
  const part = bytes instanceof Uint8Array ? new Uint8Array(bytes) : bytes;
  const url = URL.createObjectURL(new Blob([part], { type: mime }));
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = fileName;
  anchor.rel = "noopener";
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), KEEP_URL_MS);
}
