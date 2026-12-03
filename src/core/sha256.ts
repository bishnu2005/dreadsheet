/**
 * Hex SHA-256 over workbook bytes via Web Crypto (`crypto.subtle`), which
 * exists in Web Workers, browsers, and Node 20+. No Node-only import.
 */

/**
 * Returns the lowercase hex SHA-256 of `bytes`. Hashes a private copy, so the
 * caller's buffer is never handed to another API and stays unchanged.
 */
export async function sha256Hex(bytes: Uint8Array | ArrayBuffer): Promise<string> {
  const subtle = globalThis.crypto?.subtle;
  if (subtle === undefined) {
    throw new Error("Web Crypto (crypto.subtle) is not available in this runtime.");
  }
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(ArrayBuffer.isView(bytes) ? bytes : new Uint8Array(bytes));
  const digest = await subtle.digest("SHA-256", copy);
  let hex = "";
  for (const byte of new Uint8Array(digest)) hex += byte.toString(16).padStart(2, "0");
  return hex;
}
