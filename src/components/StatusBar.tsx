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
    <footer className="flex h-8 shrink-0 items-center gap-0 border-t border-rule text-xs text-pencil">
      <span className="flex h-full items-center gap-1.5 border-r border-rule px-3 text-ink">
        <ShieldCheck size={14} aria-hidden />
        Local only · No network
      </span>
      <span className="flex h-full items-center border-r border-rule px-3">Engine: QuickCheck-XLSX</span>
      <label className="flex h-full items-center gap-1.5 border-r border-rule px-3">
        Seed:
        <input
          value={seedText}
          onChange={(event) => onSeedText(event.target.value)}
          disabled={seedLocked}
          inputMode="numeric"
          aria-invalid={!seedValid}
          aria-label="fast-check seed"
          className={`h-5 w-24 border bg-paper px-1 text-ink tabular-nums focus-visible:outline-2 focus-visible:outline-ink disabled:text-pencil ${
            seedValid ? "border-rule" : "border-ink border-dashed"
          }`}
        />
        {seedValid ? null : <span className="text-ink">integer required</span>}
      </label>
      <span className="flex h-full min-w-0 items-center gap-1.5 border-r border-rule px-3" title={sha256 ?? "No workbook loaded"}>
        <Hash size={14} aria-hidden />
        SHA-256: <span className="text-ink tabular-nums">{sha256 === undefined ? "none" : `${sha256.slice(0, 12)}…${sha256.slice(-6)}`}</span>
      </span>
      <span role="status" className="ml-auto min-w-0 truncate px-3" title={status}>
        {status}
      </span>
    </footer>
  );
}
