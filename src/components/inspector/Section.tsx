import type { ReactNode } from "react";

interface Props {
  readonly number: string;
  readonly title: string;
  /** Short right-aligned note, e.g. a count or a timing. */
  readonly meta?: ReactNode;
  readonly children: ReactNode;
}

export default function Section({ number, title, meta, children }: Props) {
  return (
    <section className="border-b border-rule px-4 py-3" aria-label={title}>
      <header className="mb-2 flex items-baseline gap-2">
        <span className="ds-condensed text-xs font-semibold text-pencil tabular-nums">{number}</span>
        <h2 className="ds-condensed text-sm font-bold">{title}</h2>
        {meta === undefined ? null : <span className="ml-auto text-xs text-pencil tabular-nums">{meta}</span>}
      </header>
      {children}
    </section>
  );
}

export const BUTTON_PRIMARY =
  "inline-flex h-8 items-center gap-1.5 bg-ink px-3 text-sm font-semibold text-paper hover:bg-ink/85 disabled:bg-pencil/50 focus-visible:outline-2 focus-visible:outline-offset-1 focus-visible:outline-ink";

export const BUTTON_SECONDARY =
  "inline-flex h-7 items-center gap-1 border border-ink px-2 text-xs font-semibold hover:bg-ink/5 disabled:border-pencil/50 disabled:text-pencil focus-visible:outline-2 focus-visible:outline-offset-1 focus-visible:outline-ink";

export const FIELD =
  "h-7 min-w-0 border border-rule bg-paper px-1.5 text-sm text-ink focus-visible:outline-2 focus-visible:outline-offset-0 focus-visible:outline-ink";
