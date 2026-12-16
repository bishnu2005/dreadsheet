/**
 * The licence key unlocked in this page (Phase 2 item 3). Checked on this
 * computer against the public keys in the build: nothing is sent anywhere and
 * the check works with no connection. The key is kept in memory; it is saved
 * in this browser only when the analyst ticks "Remember this key".
 *
 * Shared by the PDF report and Batch mode. The start page does not load it.
 */
import { useSyncExternalStore } from "react";
import { checkLicence, dateText, type LicenceCheck, type LicencePayload } from "@/core/licence";
import { LICENCE_PUBLIC_KEYS } from "@/core/licence-public-keys";

/** The one thing DreadSheet can store on the device, and only on request (see /privacy). */
export const LICENCE_STORAGE_KEY = "dreadsheet.licence";

let unlocked: LicencePayload | undefined;
let restored = false;
const listeners = new Set<() => void>();

function set(next: LicencePayload | undefined): void {
  unlocked = next;
  for (const listener of listeners) listener();
}

/** Browser storage, or undefined where the browser blocks it (a private window, a strict setting). */
function storage(): Storage | undefined {
  try {
    return typeof window === "undefined" ? undefined : window.localStorage;
  } catch {
    return undefined;
  }
}

function check(text: string): LicenceCheck {
  return checkLicence(text, LICENCE_PUBLIC_KEYS, new Date().toISOString().slice(0, 10));
}

/**
 * Unlocks Pro with `text` when it is a genuine, current key. `remembered`
 * says whether the browser kept it, when `remember` asked for that.
 */
export function unlock(text: string, remember: boolean): LicenceCheck & { readonly remembered: boolean } {
  const result = check(text);
  let remembered = false;
  if (result.ok) {
    if (remember) {
      try {
        storage()?.setItem(LICENCE_STORAGE_KEY, text.replace(/\s+/g, ""));
        remembered = storage()?.getItem(LICENCE_STORAGE_KEY) !== null && storage() !== undefined;
      } catch {
        remembered = false;
      }
    }
    set(result.licence);
  }
  return { ...result, remembered };
}

/** Locks Pro again and removes the remembered key from this browser. */
export function forgetLicence(): void {
  try {
    storage()?.removeItem(LICENCE_STORAGE_KEY);
  } catch {
    // Storage is blocked, so nothing was saved either.
  }
  set(undefined);
}

/** A remembered key, checked again: an expired one does not unlock. Runs once. */
function restore(): void {
  if (restored) return;
  restored = true;
  try {
    const saved = storage()?.getItem(LICENCE_STORAGE_KEY) ?? null;
    const result = saved === null ? undefined : check(saved);
    if (result?.ok === true) unlocked = result.licence;
  } catch {
    // Storage is blocked: the key has to be pasted again.
  }
}

function subscribe(listener: () => void): () => void {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

function snapshot(): LicencePayload | undefined {
  restore();
  return unlocked;
}

/** The unlocked licence, or undefined while Pro is locked. */
export function useLicence(): LicencePayload | undefined {
  return useSyncExternalStore(subscribe, snapshot, () => undefined);
}

/** "Priya Shah, licence F-001", as printed on a report. */
export function licensedTo(licence: LicencePayload): string {
  return `${licence.name}, licence ${licence.id}`;
}

/** "Founding lifetime licence for Priya Shah" or "Yearly licence for Priya Shah, until 30 December 2027". */
export function licenceLine(licence: LicencePayload): string {
  const plan = { founding: "Founding lifetime licence", lifetime: "Lifetime licence", yearly: "Yearly licence" }[licence.plan];
  return `${plan} for ${licence.name}${licence.expires === undefined ? "" : `, until ${dateText(licence.expires)}`}`;
}
