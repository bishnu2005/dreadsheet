import type { TrustLabel } from "@/core/contracts";
import { formatCount } from "./format";

const BADGE_CLASS: Readonly<Record<TrustLabel, string>> = {
  Verified: "bg-paper",
  Divergent: "ds-hatch-divergent",
  Unsupported: "ds-hatch-unsupported",
  "No oracle": "border-dashed",
};

const HINT: Readonly<Record<TrustLabel, string>> = {
  Verified: "Excel's cached value equals the HyperFormula recomputation.",
  Divergent: "Excel's cached value and the HyperFormula recomputation differ.",
  Unsupported: "The formula uses a construct DreadSheet does not evaluate.",
  "No oracle": "The file stores no cached value to compare against.",
};

export default function TrustBadge({ label, count }: { readonly label: TrustLabel; readonly count?: number }) {
  return (
    <span
      title={HINT[label]}
      className={`inline-flex h-7 shrink-0 items-center gap-1.5 border-2 border-ink px-2 text-xs font-bold whitespace-nowrap uppercase ${BADGE_CLASS[label]}`}
    >
      <span>{label}</span>
      {count === undefined ? null : <span className="tabular-nums">{formatCount(count)}</span>}
    </span>
  );
}
