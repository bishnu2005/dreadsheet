import type { InspectorTab } from "./types";

export interface Capability {
  readonly tab: InspectorTab;
  readonly number: string;
  /** Landing button label. */
  readonly title: string;
  /** One line under the landing label: what the step does. */
  readonly summary: string;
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
    summary: "Loops, merged cells, and lost leading zeros, on open.",
    tabLabel: "Structural Scan",
    tip: "Finds circular references, merged cells that break sorting and lookups, and ID columns that lost their leading zeros. It runs the moment the file opens.",
    tabTip: "Circular loops, merged cells inside tables, and IDs that lost leading zeros, found when the file opens.",
    fx: "=SCAN(loops, merged cells, leading zeros)",
  },
  {
    tab: "rules",
    number: "02",
    title: "Logic Rules",
    summary: "Plain-word rules each output must keep.",
    tabLabel: "Logic Rules",
    tip: "Rules in plain words, such as “Runway never shows an error”. DreadSheet suggests rules from your formulas and you can add your own.",
    tabTip: "What each output must keep doing. Start audit tries to break these rules.",
    fx: '=RULE("Runway never shows an error")',
  },
  {
    tab: "trigger",
    number: "03",
    title: "Stress Test",
    summary: "Up to 10,000 test inputs per rule, smallest break shown.",
    tabLabel: "What breaks it",
    tip: "Tries up to 10,000 test inputs against every rule, then narrows a failure down to the smallest example that still breaks the sheet.",
    tabTip: "The smallest test values that break a rule, with your own values alongside.",
    fx: "=STRESS(10000 test inputs per rule)",
  },
  {
    tab: "patch",
    number: "04",
    title: "Patch & Export",
    summary: "A fixed formula, re-checked before you download it.",
    tabLabel: "Patch & Export",
    tip: "Proposes a fixed formula, re-runs the same tests to prove the fix holds, and only then lets you download the patched .xlsx.",
    tabTip: "A fixed formula, re-checked with the same test ID before you can download it.",
    fx: "=IF(Burn=0, 0, Cash/Burn)",
  },
];

/** The steps the landing page shows. Patch & Export happens only after a stress test, inside the workspace. */
export const LANDING_STEPS: readonly Capability[] = CAPABILITIES.filter((capability) => capability.tab !== "patch");

export function capabilityOf(tab: InspectorTab): Capability {
  return CAPABILITIES.find((capability) => capability.tab === tab) ?? CAPABILITIES[0];
}
