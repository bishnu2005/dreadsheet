/**
 * sha256Hex gives the same digest with Web Crypto and without it (a browser
 * page that is not a secure context, where loading used to fail).
 */
import { createHash } from "node:crypto";
import * as fc from "fast-check";
import { describe, expect, it } from "vitest";
import { sha256Hex } from "../../src/core/sha256";
import { withoutWebCrypto } from "./support/web-crypto";

function nodeSha256(bytes: Uint8Array): string {
  return createHash("sha256").update(bytes).digest("hex");
}

/** Deterministic bytes (no Math.random). */
function bytesOfLength(length: number, seed = 1): Uint8Array {
  const bytes = new Uint8Array(length);
  let state = seed;
  for (let i = 0; i < length; i++) {
    state = (Math.imul(state, 1103515245) + 12345) >>> 0;
    bytes[i] = state >>> 24;
  }
  return bytes;
}

describe("sha256Hex", () => {
  it.each([
    ["", "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855"],
    ["abc", "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad"],
    ["abcdbcdecdefdefgefghfghighijhijkijkljklmklmnlmnomnopnopq", "248d6a61d20638b8e5c026930c3e6039a33ce45964ff2167f6ecedd419db06c1"],
  ])("gives the FIPS 180-4 digest of %j with and without Web Crypto", async (text, digest) => {
    const bytes = new TextEncoder().encode(text);
    expect(await sha256Hex(bytes)).toBe(digest);
    expect(await withoutWebCrypto(() => sha256Hex(bytes))).toBe(digest);
  });

  it("matches Node's SHA-256 without Web Crypto at every padding boundary and on 1 MB", async () => {
    const lengths = [...Array.from({ length: 200 }, (_, i) => i), 1_000, 4_096, 65_536, 1_048_576 + 3];
    await withoutWebCrypto(async () => {
      for (const length of lengths) {
        const bytes = bytesOfLength(length, length + 1);
        expect(await sha256Hex(bytes), `${length} bytes`).toBe(nodeSha256(bytes));
      }
    });
  });

  it("hashes an ArrayBuffer and a Uint8Array view the same way without Web Crypto, and leaves them unchanged", async () => {
    const backing = bytesOfLength(300, 7);
    const view = backing.subarray(10, 250);
    const before = backing.slice();
    const expected = nodeSha256(view);
    await withoutWebCrypto(async () => {
      expect(await sha256Hex(view)).toBe(expected);
      expect(await sha256Hex(view.slice().buffer)).toBe(expected);
    });
    expect(backing).toEqual(before);
  });

  // Feature: 02-loader-and-landing-fixes, Property 3: The two digests agree.
  // Requirement 2.1: THE Digest_Function SHALL return the FIPS 180-4 SHA-256 digest of its input as 64 lowercase hex
  // characters.
  // Requirement 2.2: WHILE crypto.subtle is unavailable, THE Digest_Function SHALL compute the same digest in JavaScript
  // without throwing.
  // `size: "max"` spreads the lengths over 0 to 4,096 bytes. Without it, fast-check 4 keeps every array at 10 bytes or
  // fewer, inside one 64-byte block.
  it("Property 3: without Web Crypto, every byte array up to 4 KB gets Node's SHA-256", async () => {
    await withoutWebCrypto(() =>
      fc.assert(
        fc.asyncProperty(fc.uint8Array({ maxLength: 4096, size: "max" }), async (bytes) => {
          expect(await sha256Hex(bytes)).toBe(nodeSha256(bytes));
        }),
        { seed: 4242, numRuns: 200 },
      ),
    );
  });
});
