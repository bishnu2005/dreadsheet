/**
 * Runs code with `globalThis.crypto` as a browser page that is not a secure
 * context has it (for example the static export opened at
 * `http://0.0.0.0:8000` or a LAN IP): `getRandomValues`, and no `subtle`.
 * Not a test file itself.
 */
export async function withoutWebCrypto<T>(run: () => Promise<T>): Promise<T> {
  const descriptor = Object.getOwnPropertyDescriptor(globalThis, "crypto");
  const real = globalThis.crypto;
  Object.defineProperty(globalThis, "crypto", { configurable: true, value: { getRandomValues: real.getRandomValues.bind(real) } });
  try {
    if (globalThis.crypto.subtle !== undefined) throw new Error("crypto.subtle is still visible");
    return await run();
  } finally {
    if (descriptor === undefined) Reflect.deleteProperty(globalThis, "crypto");
    else Object.defineProperty(globalThis, "crypto", descriptor);
  }
}
