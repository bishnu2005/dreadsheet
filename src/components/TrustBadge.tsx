import type { TrustLabel } from "@/core/contracts";
import { trustDisplay } from "./audit-state";
import { formatCount } from "./format";

const BADGE_CLASS: Readonly<Record<TrustLabel, string>> = {
  Verified: "bg-paper",
  Divergent: "ds-hatch-divergent",
  Unsupported: "ds-hatch-unsupported",
  "No oracle": "border-dashed",
};

/** One plain sentence per label, shown on hover and read by screen readers. */
export const TRUST_HINT: Readonly<Record<TrustLabel, string>> = {
  Verified: "Matches Excel: DreadSheet's recalculation equals the value Excel saved in the file.",
  Divergent: "Differs from Excel: DreadSheet's recalculation and the value Excel saved disagree. Check this cell in Excel.",
  Unsupported:
    "Can't check: the formula uses something DreadSheet does not evaluate (such as INDIRECT, OFFSET, or a function its engine lacks), or reads a cell that does.",
  "No oracle": "No Excel value: the file has no saved value to compare DreadSheet's recalculation with.",
};

export default function TrustBadge({ label, count }: { readonly label: TrustLabel; readonly count?: number }) {
  return (
    <span
      title={TRUST_HINT[label]}
      className={`inline-flex h-7 shrink-0 items-center gap-1.5 border-2 border-ink px-2 text-xs font-bold whitespace-nowrap uppercase ${BADGE_CLASS[label]}`}
    >
      <span>{trustDisplay(label)}</span>
      {count === undefined ? null : <span className="tabular-nums">{formatCount(count)}</span>}
      <span className="sr-only">{TRUST_HINT[label]}</span>
    </span>
  );
}
