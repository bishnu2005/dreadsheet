/**
 * Phase 2 item 3: offline licence keys. The plain-JavaScript Ed25519 and
 * SHA-512 in src/core/ed25519.ts against the RFC 8032 vectors and Node's own
 * crypto, the key format, and the issuing script. Every key pair here is made
 * for the test: no licence that works in the real app is ever committed.
 */
import { createHash, createPrivateKey, randomBytes, sign } from "node:crypto";
import { mkdtempSync, readdirSync, readFileSync, rmSync, statSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { sha512, verifyEd25519 } from "../../src/core/ed25519";
import { checkLicence, fromBase64Url, isIsoDate, type LicencePayload, toBase64Url } from "../../src/core/licence";
import { LICENCE_PUBLIC_KEYS } from "../../src/core/licence-public-keys";
import { addTime, issueLicence, newSigningKey, nextId, publicKeyText } from "../../tools/licence";

const ROOT = path.resolve(__dirname, "../..");
const hex = (text: string) => new Uint8Array(Buffer.from(text, "hex"));

describe("SHA-512", () => {
  it("matches Node for every length around the block boundaries and a long message", () => {
    for (const length of [0, 1, 3, 55, 56, 63, 64, 110, 111, 112, 113, 119, 120, 127, 128, 129, 239, 240, 241, 255, 256, 5000]) {
      const message = new Uint8Array(randomBytes(length));
      expect(Buffer.from(sha512(message)).toString("hex")).toBe(createHash("sha512").update(message).digest("hex"));
    }
  });
});

/** RFC 8032, section 7.1: public key, message, signature. */
const VECTORS: readonly (readonly [string, string, string])[] = [
  [
    "d75a980182b10ab7d54bfed3c964073a0ee172f3daa62325af021a68f707511a",
    "",
    "e5564300c360ac729086e2cc806e828a84877f1eb8e5d974d873e065224901555fb8821590a33bacc61e39701cf9b46bd25bf5f0595bbe24655141438e7a100b",
  ],
  [
    "3d4017c3e843895a92b70aa74d1b7ebc9c982ccf2ec4968cc0cd55f12af4660c",
    "72",
    "92a009a9f0d4cab8720e820b5f642540a2b27b5416503f8fb3762223ebdb69da085ac1e43e15996e458f3613d0f11d8c387b2eaeb4302aeeb00d291612bb0c00",
  ],
  [
    "fc51cd8e6218a1a38da47ed00230f0580816ed13ba3303ac5deb911548908025",
    "af82",
    "6291d657deec24024827e69c3abe01a30ce548a284743a445e3680d7db5ac3ac18ff9b538d16f290ae67f760984dc6594a7c15e9716ed28dc027beceea1ec40a",
  ],
];

describe("Ed25519 verification", () => {
  it("accepts the RFC 8032 vectors", () => {
    for (const [publicKey, message, signature] of VECTORS) expect(verifyEd25519(hex(signature), hex(message), hex(publicKey))).toBe(true);
  });

  it("agrees with Node on signatures over messages of many lengths, and refuses any changed bit", () => {
    for (let i = 0; i < 25; i++) {
      const pem = newSigningKey();
      const publicKey = fromBase64Url(publicKeyText(pem)) ?? new Uint8Array();
      const message = new Uint8Array(randomBytes(i * 13));
      const signature = new Uint8Array(sign(null, message, createPrivateKey(pem)));
      expect(verifyEd25519(signature, message, publicKey)).toBe(true);
      const flip = (bytes: Uint8Array, bit: number) => {
        const copy = bytes.slice();
        copy[bit >> 3] ^= 1 << (bit & 7);
        return copy;
      };
      expect(verifyEd25519(flip(signature, (i * 37) % 512), message, publicKey)).toBe(false);
      expect(verifyEd25519(signature, message, flip(publicKey, (i * 11) % 256))).toBe(false);
      if (message.length > 0) expect(verifyEd25519(signature, flip(message, (i * 7) % (message.length * 8)), publicKey)).toBe(false);
    }
  });

  it("refuses the second form of a signature (S + L) and malformed input, without throwing", () => {
    const [publicKey, message, signature] = VECTORS[0];
    const order = (BigInt(1) << BigInt(252)) + BigInt("27742317777372353535851937790883648493");
    const bytes = hex(signature);
    let s = BigInt(`0x${Buffer.from(bytes.slice(32)).reverse().toString("hex")}`) + order;
    const shifted = bytes.slice();
    for (let i = 32; i < 64; i++) {
      shifted[i] = Number(s & BigInt(255));
      s >>= BigInt(8);
    }
    expect(verifyEd25519(shifted, hex(message), hex(publicKey))).toBe(false);
    expect(verifyEd25519(bytes.slice(0, 63), hex(message), hex(publicKey))).toBe(false);
    expect(verifyEd25519(bytes, hex(message), hex(publicKey).slice(0, 31))).toBe(false);
    expect(verifyEd25519(new Uint8Array(64).fill(255), hex(message), hex(publicKey))).toBe(false);
    expect(verifyEd25519(new Uint8Array(64), hex(message), new Uint8Array(32).fill(255))).toBe(false);
  });
});

describe("licence keys", () => {
  const pem = newSigningKey();
  const keys = [publicKeyText(pem)];
  const founding: LicencePayload = { id: "F-001", plan: "founding", name: "Zoë Łukasz 山田", issued: "2026-12-16" };
  const key = issueLicence(founding, pem);

  it("round-trips base64url and refuses a second spelling of the same bytes", () => {
    for (let length = 0; length < 40; length++) {
      const bytes = new Uint8Array(randomBytes(length));
      expect(toBase64Url(bytes)).toBe(Buffer.from(bytes).toString("base64url"));
      expect(fromBase64Url(toBase64Url(bytes))).toEqual(bytes);
    }
    for (const wrong of ["A", "AB", "A=", "AA==", "A+/A", "a b"]) expect(fromBase64Url(wrong), wrong).toBeUndefined();
  });

  it("accepts a key issued by the script, names in any script included", () => {
    expect(checkLicence(key, keys, "2026-12-16")).toEqual({ ok: true, licence: founding });
  });

  it("ignores the spaces and line breaks an email puts into a pasted key", () => {
    const wrapped = `  ${key.slice(0, 30)}\r\n${key.slice(30, 90)}\n ${key.slice(90)} \n`;
    expect(checkLicence(wrapped, keys, "2026-12-16").ok).toBe(true);
  });

  it("works with no Web Crypto at all, as on a page opened over plain http", () => {
    vi.stubGlobal("crypto", undefined);
    try {
      expect(checkLicence(key, keys, "2026-12-16").ok).toBe(true);
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it("refuses a changed payload, a changed or missing signature, another signer, and text that is no key", () => {
    const [prefix, , signature] = key.split(".");
    const forged = toBase64Url(new TextEncoder().encode(JSON.stringify({ ...founding, name: "Someone else" })));
    const problem = (text: string, accepted: readonly string[] = keys) => {
      const checked = checkLicence(text, accepted, "2026-12-16");
      return checked.ok ? "ok" : checked.problem;
    };
    expect(problem(`${prefix}.${forged}.${signature}`)).toBe("signature");
    expect(problem(key.slice(0, -1))).toBe("signature");
    expect(problem(`${key.slice(0, key.lastIndexOf("."))}.`)).toBe("signature");
    expect(problem(issueLicence(founding, newSigningKey()))).toBe("signature");
    expect(problem(key, [])).toBe("signature");
    for (const text of ["", "hello", "F-001", key.replace("DREAD1", "DREAD2"), key.slice(0, key.lastIndexOf("."))]) expect(problem(text), text).toBe("format");
  });

  it("stops a yearly key the day after its last day, and never a lifetime key", () => {
    const yearly = issueLicence({ id: "Y-001", plan: "yearly", name: "Priya", issued: "2026-12-16", expires: "2027-12-30" }, pem);
    expect(checkLicence(yearly, keys, "2027-12-30").ok).toBe(true);
    expect(checkLicence(yearly, keys, "2027-12-31")).toEqual({ ok: false, problem: "expired", message: "This key worked until 30 December 2027. Renew Pro to get a new one." });
    expect(checkLicence(key, keys, "2099-01-01").ok).toBe(true);
  });

  it("issues only well-formed licences and numbers them per plan", () => {
    const wrong: readonly Partial<Record<keyof LicencePayload, string>>[] = [{ id: " " }, { name: "" }, { name: "two\nlines" }, { issued: "2026-02-30" }, { expires: "soon" }, { plan: "team" }];
    for (const change of wrong) expect(() => issueLicence({ ...founding, ...change } as LicencePayload, pem), JSON.stringify(change)).toThrow(/A licence needs/);
    expect(nextId("founding", [])).toBe("F-001");
    expect(nextId("founding", ["F-001", "F-009", "L-050", "order 77"])).toBe("F-010");
    expect(addTime("2026-12-16", 1, 14)).toBe("2027-12-30");
    expect(addTime("2028-02-29", 1, 0)).toBe("2029-03-01");
    expect([isIsoDate("2028-02-29"), isIsoDate("2027-02-29"), isIsoDate("2027-2-9")]).toEqual([true, false, false]);
  });
});

describe("the signing key stays out of the site and the repository", () => {
  const files = (dir: string): string[] =>
    readdirSync(dir).flatMap((name) => {
      const full = path.join(dir, name);
      return statSync(full).isDirectory() ? files(full) : [full];
    });

  it("ships well-formed public keys only", () => {
    expect(LICENCE_PUBLIC_KEYS.length).toBeGreaterThan(0);
    for (const text of LICENCE_PUBLIC_KEYS) expect(fromBase64Url(text)).toHaveLength(32);
  });

  it("has no source file that imports the issuing script or Node's crypto, or holds a private key", () => {
    const hits = files(path.join(ROOT, "src")).filter((file) => /(?:from|import\()\s*["'](?:[^"']*\/tools\/|(?:node:)?crypto["'])|PRIVATE KEY/.test(readFileSync(file, "utf8")));
    expect(hits).toEqual([]);
  });

  it("commits no licence that the real app accepts", () => {
    const texts = [...files(path.join(ROOT, "tests", "unit")), ...files(path.join(ROOT, "docs")), ...files(path.join(ROOT, "src")), ...files(path.join(ROOT, "tools")), path.join(ROOT, "README.md")]
      .filter((file) => /\.(?:ts|tsx|md|mjs|json|txt)$/.test(file))
      .map((file) => readFileSync(file, "utf8"));
    const found = texts.flatMap((text) => text.match(/DREAD1\.[A-Za-z0-9_-]{20,}\.[A-Za-z0-9_-]{80,}/g) ?? []);
    expect(found).toEqual([]);
  });
});

describe("the issuing script", () => {
  const folders: string[] = [];
  afterEach(() => {
    for (const folder of folders.splice(0)) rmSync(folder, { recursive: true, force: true });
  });

  it("makes a key once, refuses to replace it, and refuses a folder inside the repository", async () => {
    const { execFileSync } = await import("node:child_process");
    const dir = mkdtempSync(path.join(tmpdir(), "dreadsheet-licence-"));
    folders.push(dir);
    const run = (...args: string[]) => {
      try {
        return { code: 0, text: execFileSync(process.execPath, [path.join(ROOT, "node_modules/tsx/dist/cli.mjs"), path.join(ROOT, "tools/licence.ts"), ...args], { encoding: "utf8", stdio: "pipe" }) };
      } catch (error) {
        const failed = error as { status: number; stderr: string };
        return { code: failed.status, text: failed.stderr };
      }
    };
    const first = run("keygen", "--dir", dir);
    expect(first.code).toBe(0);
    expect(first.text).not.toContain("PRIVATE KEY");
    const pem = readFileSync(path.join(dir, "licence-signing-key.pem"), "utf8");
    expect(first.text).toContain(`Public key: ${publicKeyText(pem)}`);
    expect(run("keygen", "--dir", dir)).toMatchObject({ code: 1, text: expect.stringContaining("already exists") });
    expect(readFileSync(path.join(dir, "licence-signing-key.pem"), "utf8")).toBe(pem);
    expect(run("keygen", "--dir", path.join(ROOT, "keys"))).toMatchObject({ code: 1, text: expect.stringContaining("inside the repository") });
    // A key whose public half the app does not know would only disappoint the buyer.
    expect(run("issue", "--dir", dir, "--plan", "founding", "--name", "Test")).toMatchObject({ code: 1, text: expect.stringContaining("not in src/core/licence-public-keys.ts") });
  }, 60_000);
});
