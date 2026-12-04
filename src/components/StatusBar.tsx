"use client";

import { Hash, ShieldCheck } from "lucide-react";

interface Props {
  readonly seedText: string;
  readonly seedValid: boolean;
  readonly seedLocked: boolean;
  readonly onSeedText: (text: string) => void;
  readonly sha256: string | undefined;
  readonly status: string;
}

export default function StatusBar({ seedText, seedValid, seedLocked, onSeedText, sha256, status }: Props) {
  return (
    <footer className="flex h-9 shrink-0 items-stretch border-t-2 border-ink text-xs">
      <span className="flex items-center gap-1.5 border-r-2 border-ink bg-lime px-3 font-bold uppercase">
        <ShieldCheck size={14} aria-hidden />
        Local only · No network
      </span>
      <label className="flex items-center gap-1.5 border-r border-grid px-3 font-semibold">
        Seed:
        <input
          value={seedText}
          onChange={(event) => onSeedText(event.target.value)}
          disabled={seedLocked}
          inputMode="numeric"
          aria-invalid={!seedValid}
          aria-label="fast-check seed"
          className={`h-6 w-24 border-2 bg-paper px-1 font-semibold tabular-nums focus-visible:bg-lime focus-visible:outline-none disabled:text-pencil ${
            seedValid ? "border-ink" : "border-dashed border-ink"
          }`}
        />
        {seedValid ? null : <span>integer required</span>}
      </label>
      <span className="flex min-w-0 items-center gap-1.5 border-r border-grid px-3" title={sha256}>
        <Hash size={14} aria-hidden />
        SHA-256
        <span className="font-semibold tabular-nums">{sha256 === undefined ? "none" : `${sha256.slice(0, 12)}…${sha256.slice(-6)}`}</span>
      </span>
      <span role="status" className="ml-auto flex min-w-0 items-center truncate px-3 text-pencil" title={status}>
        {status}
      </span>
    </footer>
  );
}
