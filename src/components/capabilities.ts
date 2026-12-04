import type { InspectorTab } from "./types";

export interface Capability {
  readonly tab: InspectorTab;
  readonly number: string;
  /** Landing button label. */
  readonly title: string;
  /** Inspector tab label. */
  readonly tabLabel: string;
  /** Landing tooltip: what the check does, 1-2 sentences. */
  readonly tip: string;
  /** Inspector `?` tooltip, one sentence. */
  readonly tabTip: string;
  /** Formula-style label shown in the landing fx bar on hover. A label, not a function. */
  readonly fx: string;
}

export const CAPABILITIES: readonly Capability[] = [
  {
    tab: "scan",
    number: "01",
    title: "Structural Scan",
    tabLabel: "Structural Scan",
    tip: "Finds circular references, merged cells that break sorting and lookups, and ID columns that lost their leading zeros. It runs the moment the file opens.",
    tabTip: "Circular loops, merged cells inside tables, and IDs that lost leading zeros, found on load.",
    fx: "=SCAN(loops, merged cells, leading zeros)",
  },
  {
    tab: "rules",
    number: "02",
    title: "Logic Rules",
    tabLabel: "Logic Rules",
    tip: "Rules in plain words, such as “Runway never shows an error”. DreadSheet proposes rules from your formulas and you can add your own.",
    tabTip: "What each output must keep doing. Start audit tries to break these rules.",
    fx: '=RULE("Runway never shows an error")',
  },
  {
    tab: "trigger",
    number: "03",
    title: "Stress Test",
    tabLabel: "Minimal Trigger",
    tip: "Tries up to 10,000 input combinations against every rule, then shrinks a failure to the smallest numbers that still break the sheet.",
    tabTip: "The smallest input values that break a rule, shrunk step by step.",
    fx: "=FUZZ(10000 inputs per rule)",
  },
  {
    tab: "patch",
    number: "04",
    title: "Patch & Export",
    tabLabel: "Patch & Export",
    tip: "Proposes a guarded formula, re-runs the same test to prove the fix holds, and only then lets you download the patched .xlsx.",
    tabTip: "A guarded formula, re-verified with the same seed before you can download it.",
    fx: "=IF(Burn=0, 0, Cash/Burn)",
  },
];

export function capabilityOf(tab: InspectorTab): Capability {
  return CAPABILITIES.find((capability) => capability.tab === tab) ?? CAPABILITIES[0];
}
