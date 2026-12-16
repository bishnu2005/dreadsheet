"use client";

import { ArrowRight, Hash, ShieldCheck } from "lucide-react";
import type { Narration } from "./audit-state";
import type { InspectorTab } from "./types";

interface Props {
  readonly seedText: string;
  readonly seedValid: boolean;
  readonly seedLocked: boolean;
  /** Why the test ID field is locked, shown under it. */
  readonly lockedReason: string | undefined;
  readonly onSeedText: (text: string) => void;
  readonly sha256: string | undefined;
  /** The one status line. Its action never runs by itself. */
  readonly narration: Narration;
  readonly onAction: (tab: InspectorTab) => void;
}

export default function StatusBar({ seedText, seedValid, seedLocked, lockedReason, onSeedText, sha256, narration, onAction }: Props) {
  return (
    <footer className="relative flex h-9 shrink-0 items-stretch border-t-2 border-ink text-xs">
      <span
        className="flex shrink-0 items-center gap-1.5 border-r-2 border-ink bg-lime px-3 font-bold uppercase"
        title="Your files never leave this browser: no uploads, no accounts, no analytics. Check it yourself in DevTools → Network."
      >
        <ShieldCheck size={14} aria-hidden />
        Local only · No uploads
      </span>
      <div role="status" aria-live="polite" className="flex min-w-0 flex-1 items-center gap-2 px-3">
        <span className="min-w-0 truncate font-semibold" title={narration.text}>
          {narration.text}
        </span>
        {narration.action !== undefined ? (
          <button
            type="button"
            onClick={() => {
              if (narration.action !== undefined) onAction(narration.action.tab);
            }}
            className="nb-focus inline-flex shrink-0 items-center gap-1 border-2 border-ink bg-paper px-1.5 py-0.5 text-[11px] font-bold uppercase hover:bg-lime"
          >
            {narration.action.label}
            <ArrowRight size={12} aria-hidden />
          </button>
        ) : null}
      </div>
      <details className="group relative flex shrink-0 border-l border-grid">
        <summary className="nb-focus flex h-full cursor-pointer list-none items-center gap-1.5 px-3 font-semibold select-none hover:bg-lime/40">
          <Hash size={14} aria-hidden />
          Technical details
          {seedValid ? null : <span className="font-bold">· test ID needs a whole number</span>}
        </summary>
        <div className="nb absolute right-0 bottom-full z-40 mb-1 w-80 space-y-2 bg-paper p-3">
          <label className="flex items-center justify-between gap-2 font-semibold">
            <span title="The fast-check seed. The same test ID replays the same tests.">Test ID (seed)</span>
            <input
              value={seedText}
              onChange={(event) => onSeedText(event.target.value)}
              disabled={seedLocked}
              inputMode="numeric"
              aria-invalid={!seedValid}
              aria-label="Test ID (fast-check seed)"
              aria-describedby={seedLocked && lockedReason !== undefined ? "seed-locked" : undefined}
              className={`h-6 w-28 border-2 bg-paper px-1 font-semibold tabular-nums focus-visible:bg-lime focus-visible:outline-none disabled:text-pencil ${
                seedValid ? "border-ink" : "border-dashed border-ink"
              }`}
            />
          </label>
          {seedValid ? null : <p className="font-semibold">Enter a whole number, for example 4242.</p>}
          {seedLocked && lockedReason !== undefined ? (
            <p id="seed-locked" className="font-semibold text-pencil">
              Locked while a task runs. {lockedReason}
            </p>
          ) : null}
          <p className="flex items-start justify-between gap-2">
            <span className="font-semibold" title="SHA-256 of the file as uploaded">
              File fingerprint
            </span>
            <span className="text-right break-all text-pencil tabular-nums">{sha256 ?? "none"}</span>
          </p>
        </div>
      </details>
    </footer>
  );
}
