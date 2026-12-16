"use client";

import { Check, KeyRound } from "lucide-react";
import { useId, useState } from "react";
import { BUTTON_PRIMARY, BUTTON_SMALL } from "../inspector/ui";
import { forgetLicence, licenceLine, unlock, useLicence } from "./licence-store";

/**
 * Where a Pro feature asks for a licence key. Shows nothing but the form: what
 * the feature does is said beside it. `/pricing` opens in a new tab, because a
 * workbook or a batch is open in this one.
 */
export function LicenceForm({ feature }: { readonly feature: string }) {
  const id = useId();
  const [text, setText] = useState("");
  const [remember, setRemember] = useState(false);
  const [problem, setProblem] = useState<string>();
  return (
    <form
      data-testid="licence-form"
      className="space-y-2 border-2 border-ink bg-paper p-2.5 text-xs"
      onSubmit={(event) => {
        event.preventDefault();
        if (text.trim() === "") {
          setProblem("Paste your licence key first.");
          return;
        }
        const result = unlock(text, remember);
        setProblem(result.ok ? undefined : result.message);
      }}
    >
      <p className="font-semibold text-ink">
        {feature}{" "}
        <a href="/pricing" target="_blank" rel="noopener" className="nb-focus underline">
          See the prices
        </a>{" "}
        (opens a new tab).
      </p>
      <label htmlFor={`${id}-key`} className="ds-condensed block text-[11px] font-bold text-pencil">
        Licence key
      </label>
      <textarea
        id={`${id}-key`}
        value={text}
        rows={3}
        spellCheck={false}
        autoComplete="off"
        autoCapitalize="off"
        placeholder="DREAD1…"
        aria-invalid={problem !== undefined}
        aria-describedby={problem === undefined ? `${id}-local` : `${id}-problem`}
        onChange={(event) => {
          setText(event.target.value);
          setProblem(undefined);
        }}
        className="block w-full min-w-0 resize-y border-2 border-ink bg-paper px-1.5 py-1 text-xs font-semibold break-all focus-visible:bg-lime/30 focus-visible:outline-none"
      />
      {problem === undefined ? null : (
        <p id={`${id}-problem`} role="alert" className="font-bold text-red-ink">
          {problem}
        </p>
      )}
      <label className="flex items-start gap-2 font-semibold text-ink">
        <input type="checkbox" checked={remember} onChange={(event) => setRemember(event.target.checked)} className="nb-focus mt-0.5 size-4 shrink-0 accent-ink" />
        Remember this key in this browser
      </label>
      <div className="flex flex-wrap items-center gap-3">
        <button type="submit" className={BUTTON_PRIMARY}>
          <KeyRound size={14} aria-hidden />
          Unlock Pro
        </button>
        <p id={`${id}-local`} className="min-w-0 flex-1 text-pencil">
          Your key is checked on this computer and is not sent anywhere.
        </p>
      </div>
    </form>
  );
}

/** One line naming the licence in use, with a way to remove it. Nothing while Pro is locked. */
export function LicenceStatus() {
  const licence = useLicence();
  if (licence === undefined) return null;
  return (
    <p data-testid="licence-status" className="flex flex-wrap items-center gap-2 text-xs text-pencil">
      <Check size={14} aria-hidden />
      <span className="min-w-0">Pro: {licenceLine(licence)}</span>
      <button type="button" onClick={forgetLicence} className={BUTTON_SMALL} title="Locks Pro and removes the key from this browser">
        Remove key
      </button>
    </p>
  );
}
