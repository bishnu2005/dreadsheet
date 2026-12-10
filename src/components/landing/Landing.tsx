"use client";

/**
 * The start page: a hero with the two ways in (your own file, or a sample),
 * then one section per feature, explanation and demo side by side,
 * alternating sides (text left on odd sections, demo left on even ones) and
 * stacking on narrow screens. Shown full-page before any workbook is open,
 * and inside a "New tab" next to open workbooks. Drag a file anywhere.
 */
import { ArrowRight, Lock, ShieldCheck, TriangleAlert, Upload } from "lucide-react";
import type { ReactNode } from "react";
import { MAX_CELLS, MAX_FILE_BYTES } from "@/core/contracts";
import { formatCount } from "../format";
import type { InspectorTab } from "../types";
import { ParityDemo, PatchDemo, ScanDemo, StressDemo, TabsDemo } from "./demos";
import HowItWorks from "./HowItWorks";
import SampleMenu from "./SampleMenu";

interface Props {
  readonly fixtures: readonly string[];
  readonly defaultSample: string | undefined;
  readonly error: string | undefined;
  readonly dragging: boolean;
  /** Inside a "New tab" of the tab bar, rather than as the whole page. */
  readonly embedded: boolean;
  readonly onUpload: (tab?: InspectorTab) => void;
  readonly onSample: (name: string, tab?: InspectorTab) => void;
}

export interface Feature {
  readonly id: string;
  readonly number: string;
  readonly title: string;
  readonly headline: string;
  readonly what: string;
  readonly how: string;
  readonly use: readonly string[];
  /** The inspector tab the sample opens on. */
  readonly tab?: InspectorTab;
  readonly demo: ReactNode;
}

export const FEATURES: readonly Feature[] = [
  {
    id: "scan",
    number: "01",
    title: "Instant Structural Scan",
    headline: "Loops, merged traps, and lost zeros, the moment the file opens.",
    what: "Flags circular references, merged cells inside data tables (they break sorting, filters, and lookups), and ID columns where Excel turned “00418” into 418.",
    how: "DreadSheet reads the formula graph and the table layout of every sheet in your browser. Count columns such as “Number of Customers” are left alone, and tables are followed past blank spacer rows.",
    use: ["Open a workbook.", "Open Structural Scan in the right panel.", "Click a finding to jump to its cells; tick “Intentional” for a deliberate loop."],
    tab: "scan",
    demo: <ScanDemo />,
  },
  {
    id: "parity",
    number: "02",
    title: "Excel Parity & Trust Ledger",
    headline: "Know which numbers DreadSheet can vouch for.",
    what: "Every formula gets one label: Matches Excel, Differs from Excel, Can't check, or No Excel value, by comparing the value Excel saved with DreadSheet's own recalculation.",
    how: "HyperFormula recomputes every formula with Excel's rules. INDIRECT, OFFSET, add-in functions, and every cell that reads one are labeled “Can't check” instead of guessed; a stale saved value shows as “Differs”.",
    use: ["Read the counts in the toolbar.", "Select a cell: the formula bar shows Excel's value next to DreadSheet's.", "Hover a hatched cell for the reason."],
    tab: "scan",
    demo: <ParityDemo />,
  },
  {
    id: "stress",
    number: "03",
    title: "Logic Rules & Seeded Stress Testing",
    headline: "Write the rule in plain words. DreadSheet tries to break it.",
    what: "Rules such as “Runway never shows an error” or “Take-home never drops when gross pay rises”. DreadSheet suggests rules from your formulas, and you can add your own.",
    how: "fast-check tries up to 10,000 input combinations per rule from a fixed test ID, so the same audit gives the same result. A failure is narrowed to the smallest example, with your own value next to every test value.",
    use: ["Open Logic Rules; tick the suggested rules or build one.", "Press Start audit; you stay where you are.", "Press View: the grid shows the failing example, clearly marked as test values."],
    tab: "rules",
    demo: <StressDemo />,
  },
  {
    id: "patch",
    number: "04",
    title: "Targeted Auto-Patching & Verified Export",
    headline: "One fix for every copy of the formula, proven before you download it.",
    what: "Proposes an explicit guard such as IF(Burn=0,0,Cash/Burn) and writes it into every copy of the formula in the column, so row 2,000 is fixed as well as row 5.",
    how: "Before anything downloads, the failing example is replayed, 10,000 new tests run, your current values are checked unchanged, and the written file is opened again and re-audited. Only then is it named .verified.xlsx; otherwise it says exactly what is still unfixed.",
    use: ["After an audit, open Patch & Export.", "Press Verify all.", "Press Download verified .xlsx and open it in Excel."],
    tab: "patch",
    demo: <PatchDemo />,
  },
  {
    id: "scale",
    number: "05",
    title: "Multi-Tab Heavy-Scale Local Engine",
    headline: "Several large workbooks at once, edited like Excel, all on your computer.",
    what: `Each workbook opens in its own tab, up to ${formatCount(MAX_CELLS)} filled cells and ${MAX_FILE_BYTES / (1024 * 1024)} MB per file. Type into cells, paste, undo: values recalculate as you go, and old results are marked out of date.`,
    how: "Each tab has its own background worker with its own formula engine, and the grid draws only the cells on screen. Closing a tab ends its worker and frees its memory at once. Nothing is uploaded: zero network requests after the page loads.",
    use: ["Press + to open another workbook.", "Switch tabs freely: each keeps its sheet, scroll, selection, rules, and results.", "Press × to close a tab and free its memory."],
    demo: <TabsDemo />,
  },
];

function FeatureSection({ feature, index, onSample, onUpload, sample }: { readonly feature: Feature; readonly index: number; readonly sample: string | undefined; readonly onSample: (name: string, tab?: InspectorTab) => void; readonly onUpload: (tab?: InspectorTab) => void }) {
  // Odd sections (01, 03, 05): explanation left, demo right. Even sections: demo left.
  const textLeft = index % 2 === 0;
  return (
    <section
      id={`feature-${feature.id}`}
      data-feature-section={feature.number}
      data-layout={textLeft ? "text-left" : "demo-left"}
      aria-labelledby={`feature-${feature.id}-title`}
      className="border-b-2 border-ink"
    >
      <div className="mx-auto grid max-w-6xl items-center gap-8 px-6 py-14 md:grid-cols-2 md:gap-12 lg:py-20">
        <div className={textLeft ? "md:order-1" : "md:order-2"} data-part="text">
          <p className="ds-condensed text-xs font-bold text-pencil">
            {feature.number} · {feature.title}
          </p>
          <h2 id={`feature-${feature.id}-title`} className="ds-display mt-2 text-3xl leading-[0.95] lg:text-4xl">
            {feature.headline}
          </h2>
          <dl className="mt-5 space-y-3 text-[15px] leading-snug">
            <div>
              <dt className="ds-condensed text-[11px] font-bold">What it does</dt>
              <dd>{feature.what}</dd>
            </div>
            <div>
              <dt className="ds-condensed text-[11px] font-bold">How it works</dt>
              <dd>{feature.how}</dd>
            </div>
            <div>
              <dt className="ds-condensed text-[11px] font-bold">How to use it</dt>
              <dd>
                <ol className="mt-1 list-decimal space-y-0.5 pl-5">
                  {feature.use.map((step) => (
                    <li key={step}>{step}</li>
                  ))}
                </ol>
              </dd>
            </div>
          </dl>
          <div className="mt-5 flex flex-wrap gap-3">
            {sample !== undefined && feature.tab !== undefined ? (
              <button type="button" onClick={() => onSample(sample, feature.tab)} className="nb-btn inline-flex h-10 items-center gap-1.5 bg-paper px-4 text-xs hover:bg-lime">
                Try it on {sample}
                <ArrowRight size={14} aria-hidden />
              </button>
            ) : (
              <button type="button" onClick={() => onUpload()} className="nb-btn inline-flex h-10 items-center gap-1.5 bg-paper px-4 text-xs hover:bg-lime">
                Open your workbooks
                <ArrowRight size={14} aria-hidden />
              </button>
            )}
          </div>
        </div>
        <div className={textLeft ? "md:order-2" : "md:order-1"} data-part="demo">
          {feature.demo}
        </div>
      </div>
    </section>
  );
}

export default function Landing(props: Props) {
  const sample = props.defaultSample;
  return (
    <div className={`relative bg-paper ${props.embedded ? "" : "min-h-screen"}`}>
      {props.embedded ? null : (
        <header className="sticky top-0 z-30 flex h-12 items-center gap-4 border-b-2 border-ink bg-paper px-4">
          <span className="ds-display text-xl">DreadSheet</span>
          <nav aria-label="Features" className="hidden items-center gap-1 text-[11px] font-bold uppercase md:flex">
            {FEATURES.map((feature) => (
              <a key={feature.id} href={`#feature-${feature.id}`} className="nb-focus px-2 py-1 hover:bg-lime">
                {feature.number} {feature.title.split(" ")[0]}
              </a>
            ))}
          </nav>
        </header>
      )}

      <section aria-labelledby="hero-title" className="ds-grid-paper border-b-2 border-ink">
        <div className="mx-auto grid max-w-6xl items-center gap-8 px-6 py-12 md:grid-cols-[1.15fr_1fr] lg:py-16">
          <div className="space-y-5">
            <h1 id="hero-title" className="ds-display text-[2.6rem] leading-[0.92] lg:text-[3.6rem]">
              Find where your spreadsheet <span className="bg-lime px-1 shadow-[3px_3px_0_#181a17]">breaks</span>, and fix every copy of the formula.
            </h1>
            <p className="max-w-[36rem] text-lg leading-snug">
              Open the .xlsx you already use. DreadSheet checks every formula against Excel, stress-tests the rules your model must keep, and hands back
              a fixed file only after it proves the fix.
            </p>
            <div className="flex flex-wrap items-center gap-4">
              <button type="button" onClick={() => props.onUpload()} className="nb-btn inline-flex h-12 items-center gap-2 bg-lime px-5 text-sm">
                <Upload size={16} aria-hidden />
                Upload .xlsx
              </button>
              <SampleMenu fixtures={props.fixtures} disabled={false} onPick={(name) => props.onSample(name)} />
            </div>
            <p className="text-sm text-pencil">Or drop one or more .xlsx files anywhere on this page. Each opens in its own tab.</p>
            {props.error !== undefined ? (
              <p role="alert" className="flex items-start gap-1.5 border-2 border-red-ink bg-red-wash px-3 py-2 text-sm font-semibold text-red-ink">
                <TriangleAlert size={16} className="mt-0.5 shrink-0" aria-hidden />
                {props.error}
              </p>
            ) : null}
            <ul aria-label="Privacy" className="flex flex-wrap gap-2 text-[11px] font-bold uppercase">
              <li className="inline-flex items-center gap-1.5 border-2 border-ink bg-lime px-2 py-1">
                <ShieldCheck size={13} aria-hidden /> Local only · No network
              </li>
              <li className="inline-flex items-center gap-1.5 border-2 border-ink bg-paper px-2 py-1">
                <Lock size={13} aria-hidden /> Nothing is uploaded
              </li>
              <li className="inline-flex items-center gap-1.5 border-2 border-ink bg-paper px-2 py-1">
                Up to {formatCount(MAX_CELLS)} cells · {MAX_FILE_BYTES / (1024 * 1024)} MB per file
              </li>
            </ul>
          </div>
          <div className="nb bg-paper">
            <HowItWorks />
          </div>
        </div>
        <nav aria-label="Jump to a feature" className="mx-auto flex max-w-6xl flex-wrap gap-2 px-6 pb-8">
          {FEATURES.map((feature) => (
            <a key={feature.id} href={`#feature-${feature.id}`} className="nb-focus border-2 border-ink bg-paper px-2 py-1 text-[11px] font-bold uppercase hover:bg-lime">
              {feature.number} · {feature.title}
            </a>
          ))}
        </nav>
      </section>

      {FEATURES.map((feature, index) => (
        <FeatureSection key={feature.id} feature={feature} index={index} sample={sample} onSample={props.onSample} onUpload={props.onUpload} />
      ))}

      <footer className="mx-auto flex max-w-6xl flex-wrap items-center justify-between gap-3 px-6 py-8 text-xs text-pencil">
        <span className="inline-flex items-center gap-1.5 font-bold text-ink uppercase">
          <ShieldCheck size={14} aria-hidden /> Your workbooks are read in this browser and never uploaded.
        </span>
        <span>Built from ExcelJS (files), HyperFormula (formulas), and fast-check (stress tests). GPL-3.0.</span>
      </footer>

      {props.dragging ? (
        <div className="pointer-events-none fixed inset-3 z-50 flex items-center justify-center border-4 border-dashed border-ink bg-lime/60">
          <span className="nb ds-display bg-paper px-6 py-3 text-2xl">Drop .xlsx to open</span>
        </div>
      ) : null}
    </div>
  );
}
