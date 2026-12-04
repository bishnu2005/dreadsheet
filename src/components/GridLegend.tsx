"use client";

import { Check, TriangleAlert } from "lucide-react";

interface Props {
  /** The grid shows the user's own values instead of the test values. */
  readonly showOriginal: boolean;
  /** The broken output has a verified fix. */
  readonly fixed: boolean;
  readonly onToggle: () => void;
}

const SWATCH = "inline-flex h-5 min-w-9 items-center justify-center px-1 text-[10px] font-bold";

/**
 * Always-visible key above the grid while a failing example or a fix is on screen, so a test
 * value is never mistaken for the user's data, with the switch back to the original values.
 */
export default function GridLegend({ showOriginal, fixed, onToggle }: Props) {
  return (
    <div className="flex shrink-0 flex-wrap items-center gap-x-4 gap-y-1 border-b border-grid px-3 py-1 text-[11px] font-semibold">
      {showOriginal ? (
        <span>Showing your original values. The cells on the failing path are outlined in pencil.</span>
      ) : (
        <>
          <span className="flex items-center gap-1.5">
            <span className={`${SWATCH} border border-grid`}>123</span>
            Your data
          </span>
          <span className="flex items-center gap-1.5">
            <span className={`${SWATCH} ds-whatif`}>0</span>
            Test value (not your data)
          </span>
          <span className="flex items-center gap-1.5">
            <span className={`${SWATCH} ds-chain`}>…</span>
            Affected by the test
          </span>
          <span className="flex items-center gap-1.5">
            <span className={`${SWATCH} ds-broken`}>
              <TriangleAlert size={10} aria-hidden />
            </span>
            Breaks
          </span>
          {fixed ? (
            <span className="flex items-center gap-1.5">
              <span className={`${SWATCH} ds-fixed`}>
                <Check size={10} aria-hidden />
              </span>
              Fixed and verified
            </span>
          ) : null}
        </>
      )}
      <label className="ml-auto flex cursor-pointer items-center gap-1.5 font-bold uppercase">
        <input type="checkbox" checked={showOriginal} onChange={onToggle} className="size-3.5 accent-ink" />
        Show original values
      </label>
    </div>
  );
}
