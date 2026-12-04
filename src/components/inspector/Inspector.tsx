"use client";

import type { ReactNode } from "react";
import { CAPABILITIES } from "../capabilities";
import type { InspectorTab } from "../types";

export interface TabBadge {
  readonly text: string;
  readonly tone: "plain" | "red" | "lime";
}

interface Props {
  readonly active: InspectorTab;
  readonly badges: Readonly<Partial<Record<InspectorTab, TabBadge>>>;
  readonly onSelect: (tab: InspectorTab) => void;
  readonly children: ReactNode;
}

const BADGE_TONE: Readonly<Record<TabBadge["tone"], string>> = {
  plain: "bg-paper",
  red: "bg-red-ink text-paper",
  lime: "bg-lime",
};

/** Four button tabs, each with a `?` tooltip, and the active panel. */
export default function Inspector({ active, badges, onSelect, children }: Props) {
  return (
    <aside aria-label="Inspector" className="flex w-[35%] min-w-[360px] max-w-[500px] flex-col border-l-2 border-ink">
      <div role="tablist" aria-label="Checks" className="grid shrink-0 grid-cols-2 gap-x-4 gap-y-4 border-b-2 border-ink p-4 pr-5">
        {CAPABILITIES.map((capability) => {
          const selected = capability.tab === active;
          const badge = badges[capability.tab];
          return (
            <div key={capability.tab} className="relative">
              <button
                type="button"
                role="tab"
                id={`tab-${capability.tab}`}
                aria-selected={selected}
                aria-controls="inspector-panel"
                onClick={() => onSelect(capability.tab)}
                className={`nb-btn flex min-h-11 w-full items-center gap-1.5 py-1 pr-2 pl-3 text-left text-[11px] leading-tight ${
                  selected ? "bg-lime" : "bg-paper hover:bg-lime/40"
                }`}
              >
                <span className="tabular-nums">{capability.number}</span>
                {/* Wraps to two lines on narrow screens instead of being cut off (1024 px wide). */}
                <span className="min-w-0 break-words">{capability.tabLabel}</span>
                {badge !== undefined ? (
                  <span className={`ml-auto shrink-0 border-2 border-ink px-1 text-[11px] leading-4 tabular-nums ${BADGE_TONE[badge.tone]}`}>
                    {badge.text}
                  </span>
                ) : null}
              </button>
              <span className="group/q absolute -top-2.5 -right-2.5 z-20">
                <button
                  type="button"
                  aria-label={`What does ${capability.tabLabel} do?`}
                  aria-describedby={`tip-${capability.tab}`}
                  className="flex size-5 items-center justify-center border-2 border-ink bg-paper text-[11px] leading-none font-bold hover:bg-lime focus-visible:bg-lime focus-visible:outline-none"
                >
                  ?
                </button>
                <span
                  role="tooltip"
                  id={`tip-${capability.tab}`}
                  className="nb ds-tip absolute top-7 right-0 z-30 hidden w-64 bg-paper p-3 text-xs leading-snug font-semibold group-focus-within/q:block group-hover/q:block"
                >
                  {capability.tabTip}
                </span>
              </span>
            </div>
          );
        })}
      </div>
      <div role="tabpanel" id="inspector-panel" aria-labelledby={`tab-${active}`} className="min-h-0 flex-1 overflow-y-auto p-4">
        {children}
      </div>
    </aside>
  );
}
