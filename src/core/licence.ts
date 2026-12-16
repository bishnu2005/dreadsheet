/**
 * DreadSheet Pro licence keys (Phase 2): a short text the buyer pastes, signed
 * with Ed25519 and checked on their own computer with no connection.
 *
 *   DREAD1.<payload>.<signature>
 *
 * Both parts are base64url without padding. The payload is JSON
 * (`LicencePayload`); the signature covers the text before the last dot.
 * Keys are issued by hand with tools/licence.ts, which is never part of the
 * site. DreadSheet is free software, so this is an honour system: the check
 * stops typing mistakes and made-up keys, not someone who changes the code.
 *
 * Pure: the date is passed in, and nothing is stored or sent.
 */
import { verifyEd25519 } from "./ed25519";

export const LICENCE_PREFIX = "DREAD1";

export type LicencePlan = "founding" | "lifetime" | "yearly";

export const LICENCE_PLANS: readonly LicencePlan[] = Object.freeze(["founding", "lifetime", "yearly"]);

export interface LicencePayload {
  /** The seller's number for this licence, e.g. "F-001". */
  readonly id: string;
  readonly plan: LicencePlan;
  /** Who the licence is for, as printed in the app. */
  readonly name: string;
  /** ISO dates (YYYY-MM-DD). */
  readonly issued: string;
  /** The last day the key works; absent for lifetime plans. */
  readonly expires?: string;
}

export type LicenceProblem = "format" | "signature" | "expired";

export type LicenceCheck =
  | { readonly ok: true; readonly licence: LicencePayload }
  | { readonly ok: false; readonly problem: LicenceProblem; readonly message: string };

const ALPHABET = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_";

export function toBase64Url(bytes: Uint8Array): string {
  let out = "";
  for (let i = 0; i < bytes.length; i += 3) {
    const left = bytes.length - i;
    const group = (bytes[i] << 16) | ((bytes[i + 1] ?? 0) << 8) | (bytes[i + 2] ?? 0);
    out += ALPHABET[group >> 18] + ALPHABET[(group >> 12) & 63];
    if (left > 1) out += ALPHABET[(group >> 6) & 63];
    if (left > 2) out += ALPHABET[group & 63];
  }
  return out;
}

/** The bytes of base64url text, or undefined when it is not the one way to write them. */
export function fromBase64Url(text: string): Uint8Array | undefined {
  if (text.length % 4 === 1 || !/^[A-Za-z0-9_-]*$/.test(text)) return undefined;
  const bytes = new Uint8Array(Math.floor((text.length * 3) / 4));
  let group = 0;
  let bits = 0;
  let at = 0;
  for (const ch of text) {
    group = ((group << 6) | ALPHABET.indexOf(ch)) & 0xffffff;
    bits += 6;
    if (bits < 8) continue;
    bits -= 8;
    bytes[at++] = (group >> bits) & 255;
  }
  return toBase64Url(bytes) === text ? bytes : undefined;
}

/** A real calendar date written YYYY-MM-DD. */
export function isIsoDate(text: string): boolean {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(text)) return false;
  const date = new Date(`${text}T00:00:00Z`);
  return !Number.isNaN(date.getTime()) && date.toISOString().slice(0, 10) === text;
}

function isLine(value: unknown): value is string {
  return typeof value === "string" && value.trim() !== "" && value.length <= 200 && !/[\u0000-\u001f\u007f]/.test(value);
}

/** The payload when `value` has the right shape, else undefined. */
export function asLicencePayload(value: unknown): LicencePayload | undefined {
  if (typeof value !== "object" || value === null) return undefined;
  const { id, plan, name, issued, expires } = value as Record<string, unknown>;
  const knownPlan = LICENCE_PLANS.find((known) => known === plan);
  if (!isLine(id) || !isLine(name) || knownPlan === undefined) return undefined;
  if (typeof issued !== "string" || !isIsoDate(issued)) return undefined;
  if (expires !== undefined && (typeof expires !== "string" || !isIsoDate(expires))) return undefined;
  return { id, plan: knownPlan, name, issued, ...(expires === undefined ? {} : { expires }) };
}

/** The text a key's signature covers. */
export function licenceText(payload: LicencePayload): string {
  return `${LICENCE_PREFIX}.${toBase64Url(new TextEncoder().encode(JSON.stringify(payload)))}`;
}

const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];

/** "16 December 2026". */
export function dateText(iso: string): string {
  const [year, month, day] = iso.split("-").map(Number);
  return `${day} ${MONTHS[month - 1]} ${year}`;
}

const NOT_A_KEY = `This is not a DreadSheet licence key. A key starts with ${LICENCE_PREFIX} and has two dots in it.`;
const BAD_SIGNATURE = "This key does not check out. Copy the whole key from your email, from the first letter to the last, and paste it again.";

function payloadOf(part: string): LicencePayload | undefined {
  const bytes = fromBase64Url(part);
  if (bytes === undefined) return undefined;
  try {
    return asLicencePayload(JSON.parse(new TextDecoder("utf-8", { fatal: true }).decode(bytes)));
  } catch {
    return undefined;
  }
}

/**
 * Checks a pasted key against the public keys DreadSheet accepts (base64url,
 * 32 bytes each) on the day `today` (YYYY-MM-DD). Spaces and line breaks an
 * email put into the key are ignored.
 */
export function checkLicence(pasted: string, publicKeys: readonly string[], today: string): LicenceCheck {
  const key = pasted.replace(/\s+/g, "");
  const parts = key.split(".");
  if (parts.length !== 3 || parts[0] !== LICENCE_PREFIX) return { ok: false, problem: "format", message: NOT_A_KEY };
  const signature = fromBase64Url(parts[2]);
  const signed = new TextEncoder().encode(`${parts[0]}.${parts[1]}`);
  const genuine =
    signature !== undefined &&
    publicKeys.some((text) => {
      const publicKey = fromBase64Url(text);
      return publicKey !== undefined && verifyEd25519(signature, signed, publicKey);
    });
  // The payload is read only once its signature holds.
  const licence = genuine ? payloadOf(parts[1]) : undefined;
  if (licence === undefined) return { ok: false, problem: "signature", message: BAD_SIGNATURE };
  if (licence.expires !== undefined && today > licence.expires) {
    return { ok: false, problem: "expired", message: `This key worked until ${dateText(licence.expires)}. Renew Pro to get a new one.` };
  }
  return { ok: true, licence };
}
