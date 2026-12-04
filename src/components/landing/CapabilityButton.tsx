"use client";

import { ArrowRight } from "lucide-react";
import { type FocusEvent, useId, useRef } from "react";
import type { Capability } from "../capabilities";

interface Props {
  readonly capability: Capability;
  /** Hovered or focused: shows the reticle and the tooltip card. */
  readonly active: boolean;
  /** Background-grid range under the button, e.g. "C24:E25". */
  readonly range: string | undefined;
  readonly align: "left" | "right";
  readonly disabled: boolean;
  readonly sampleName: string | undefined;
  readonly onEnter: (element: HTMLElement) => void;
  readonly onLeave: () => void;
  readonly onOpen: () => void;
  readonly onSample: () => void;
}

export default function CapabilityButton(props: Props) {
  const { capability, active } = props;
  const buttonRef = useRef<HTMLButtonElement>(null);
  const wrapperRef = useRef<HTMLDivElement>(null);
  const tipId = useId();

  const enter = () => {
    if (buttonRef.current !== null) props.onEnter(buttonRef.current);
  };
  const blur = (event: FocusEvent<HTMLDivElement>) => {
    if (!wrapperRef.current?.contains(event.relatedTarget as Node | null)) props.onLeave();
  };

  return (
    <div
      ref={wrapperRef}
      className="relative"
      onMouseEnter={enter}
      onMouseLeave={props.onLeave}
      onFocus={enter}
      onBlur={blur}
      onKeyDown={(event) => {
        if (event.key === "Escape") props.onLeave();
      }}
    >
      {active ? (
        <div className="ds-reticle pointer-events-none absolute -inset-2 z-0 border-[3px] border-lime outline-2 outline-ink" aria-hidden>
          <span className="absolute -top-7 -left-[5px] border-2 border-ink bg-lime px-1.5 text-[11px] leading-4 font-bold tabular-nums">
            {props.range ?? capability.number}
          </span>
          <span className="absolute -right-[7px] -bottom-[7px] size-3 border-2 border-ink bg-lime" />
        </div>
      ) : null}

      <button
        ref={buttonRef}
        type="button"
        disabled={props.disabled}
        onClick={props.onOpen}
        aria-describedby={active ? tipId : undefined}
        className={`nb-btn relative z-10 flex min-h-16 w-60 flex-col items-start justify-center gap-0.5 px-4 py-2 text-left text-sm ${active ? "bg-lime" : "bg-paper"}`}
      >
        <span className="flex items-center gap-2">
          <span className="tabular-nums">{capability.number}</span>
          <span aria-hidden>·</span>
          <span>{capability.title}</span>
        </span>
        <span className="text-[11px] leading-snug font-semibold tracking-normal normal-case">{capability.summary}</span>
      </button>

      {active ? (
        // Not role="tooltip": the card holds a button. The padding bridges the gap so hover survives the move up.
        <div
          id={tipId}
          className={`ds-tip absolute bottom-full z-20 w-80 pb-11 ${props.align === "left" ? "-left-2" : "-right-2"}`}
        >
          <div className="nb bg-paper p-4">
            <p className="ds-display text-sm">
              {capability.number} · {capability.title}
            </p>
            <p className="mt-1.5 text-sm leading-snug">{capability.tip}</p>
            {props.sampleName !== undefined ? (
              <button
                type="button"
                disabled={props.disabled}
                onClick={props.onSample}
                className="nb-focus mt-3 inline-flex items-center gap-1 border-b-2 border-ink text-xs font-bold uppercase hover:bg-lime disabled:opacity-50"
              >
                Or open the sample {props.sampleName}
                <ArrowRight size={14} aria-hidden />
              </button>
            ) : null}
          </div>
        </div>
      ) : null}
    </div>
  );
}
