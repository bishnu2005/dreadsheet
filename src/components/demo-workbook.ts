/**
 * The Try Demo workbook (demo/saas-operating-model.xlsx, written by
 * tools/generate-demo-workbook.ts). Webpack inlines it as a base64 `data:` URL
 * in a chunk of its own, loaded by the dynamic `import()` below only when
 * someone points at or presses Try Demo. Loading a chunk runs a script, never
 * `fetch`, so the page keeps working under `connect-src 'none'`.
 */

export const DEMO_FILE_NAME = "saas-operating-model.xlsx";

function demoChunk(): Promise<{ readonly default: string }> {
  return import("../../demo/saas-operating-model.xlsx");
}

/** Starts loading the demo chunk ahead of a click (on hover or focus of the button). */
export function preloadDemo(): void {
  demoChunk().catch(() => undefined);
}

/** The bytes of a base64 `data:` URL, decoded in place (no `fetch`, which the CSP blocks). */
export function bytesFromDataUrl(dataUrl: string): ArrayBuffer {
  const comma = dataUrl.indexOf(",");
  if (!dataUrl.startsWith("data:") || comma < 0 || !dataUrl.slice(0, comma).endsWith(";base64")) {
    throw new Error("the demo workbook is not a base64 data URL");
  }
  const binary = atob(dataUrl.slice(comma + 1));
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes.buffer;
}

export async function demoWorkbookBytes(): Promise<ArrayBuffer> {
  const { default: dataUrl } = await demoChunk();
  return bytesFromDataUrl(dataUrl);
}
