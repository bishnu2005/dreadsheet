"use client";

/**
 * The start page (Phase 1A redesign). One continuous sheet of grid paper from
 * the top bar to the footer (P2-2): the wordmark alone on top (P2-1); a
 * two-line headline, a dashed drop zone with Browse files and Try Demo, and
 * one privacy line (P1-5, P2-3, P2-5); then one section per feature,
 * explanation and demo side by side, alternating sides and stacking on narrow
 * screens. Shown full-page before any workbook is open, and inside a "New
 * tab" next to open workbooks. A file dropped anywhere opens (the drop guard
 * and the full-window overlay live in DreadSheetApp).
 */
import { ArrowRight, Files, FolderOpen, ShieldCheck, TriangleAlert, Upload } from "lucide-react";
import { type ReactNode, useRef } from "react";
import { MAX_CELLS, MAX_FILE_BYTES } from "@/core/contracts";
import { prewarmWorker } from "@/worker/client";
import { preloadDemo } from "../demo-workbook";
import { formatCount } from "../format";
import { SiteFooter, SiteHeader } from "../site/SiteChrome";
import { preloadWorkspace } from "../workspace-chunk";
import { ParityDemo, PatchDemo, ScanDemo, StressDemo, TabsDemo } from "./demos";
import HowItWorks from "./HowItWorks";
import { useReveal } from "./use-reveal";

interface Props {
  readonly error: string | undefined;
  /** Inside a "New tab" of the tab bar, rather than as the whole page. */
  readonly embedded: boolean;
  readonly onUpload: () => void;
  readonly onDemo: () => void;
  /** Opens Batch mode (Pro). */
  readonly onBatch: () => void;
}

export interface Feature {
  readonly id: string;
  readonly number: string;
  readonly title: string;
  readonly headline: string;
  readonly what: string;
  readonly how: string;
  readonly use: readonly string[];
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
    demo: <PatchDemo />,
  },
  {
    id: "scale",
    number: "05",
    title: "Multi-Tab Heavy-Scale Local Engine",
    headline: "Several large workbooks at once, edited like Excel, all on your computer.",
    what: `Each workbook opens in its own tab, up to ${formatCount(MAX_CELLS)} filled cells and ${MAX_FILE_BYTES / (1024 * 1024)} MB per file. Type into cells, paste, undo: values recalculate as you go, and old results are marked out of date.`,
    how: "Each tab has its own background worker with its own formula engine, and the grid draws only the cells on screen. Closing a tab ends its worker and frees its memory at once. Every workbook is read in this browser and never uploaded.",
    use: ["Press + to open another workbook.", "Switch tabs freely: each keeps its sheet, scroll, selection, rules, and results.", "Press × to close a tab and free its memory."],
    demo: <TabsDemo />,
  },
];

/** On the way to Browse files (hover or focus): load the workbook editor and start a worker, so a picked file opens at once. */
function warmFiles(): void {
  preloadWorkspace();
  prewarmWorker();
}

/** On the way to Try Demo: the same, and the demo chunk. */
function warmDemo(): void {
  preloadDemo();
  warmFiles();
}

function FeatureSection({ feature, index }: { readonly feature: Feature; readonly index: number }) {
  // Odd sections (01, 03, 05): explanation left, demo right. Even sections: demo left.
  const textLeft = index % 2 === 0;
  return (
    <section
      id={`feature-${feature.id}`}
      data-feature-section={feature.number}
      data-layout={textLeft ? "text-left" : "demo-left"}
      data-reveal="shown"
      data-loops
      aria-labelledby={`feature-${feature.id}-title`}
    >
      <div className="mx-auto grid max-w-6xl grid-cols-1 items-center gap-8 px-6 py-12 md:grid-cols-2 md:gap-12 lg:py-16">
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
        </div>
        <div className={textLeft ? "md:order-2" : "md:order-1"} data-part="demo">
          {feature.demo}
        </div>
      </div>
    </section>
  );
}

export default function Landing(props: Props) {
  const rootRef = useRef<HTMLDivElement>(null);
  useReveal(rootRef);
  return (
    <div ref={rootRef} data-testid="landing" className={`ds-grid-paper relative ${props.embedded ? "min-h-full" : "min-h-screen"}`}>
      {props.embedded ? null : <SiteHeader home />}

      {/* The page's one main landmark: in a new tab too, where no workbook (and so no other main) is on screen. */}
      <main>
        <section aria-labelledby="hero-title" className={`mx-auto max-w-6xl px-6 pb-12 lg:pb-16 ${props.embedded ? "pt-10" : "pt-4 lg:pt-8"}`}>
          <h1 id="hero-title" className="ds-display text-[2.3rem] leading-[0.95] sm:text-[3rem] lg:text-[3.5rem]">
            <span className="block">
              Find where your spreadsheet <span className="bg-lime px-1 shadow-[3px_3px_0_#181a17]">breaks</span>.
            </span>
            <span className="block">Fix every copy of the formula.</span>
          </h1>
          <p className="mt-4 max-w-[40rem] text-lg leading-snug">
            Open the .xlsx you already use. DreadSheet stress-tests its formulas and hands back a fixed file only after it proves the fix.
          </p>

          <div className="mt-8 grid gap-8 md:grid-cols-[1.1fr_1fr]">
            <div className="flex flex-col gap-4">
              <div data-testid="drop-zone" className="flex flex-1 flex-col justify-center gap-5 border-[3px] border-dashed border-ink bg-paper p-6 sm:p-8">
                <Upload size={30} strokeWidth={2.25} aria-hidden />
                <div>
                  <p className="ds-display text-2xl leading-none sm:text-3xl">Drop .xlsx files here</p>
                  <p className="mt-2 text-sm text-pencil">
                    Or anywhere on this page. Each file opens in its own tab. Up to {formatCount(MAX_CELLS)} cells and {MAX_FILE_BYTES / (1024 * 1024)} MB per file.
                  </p>
                </div>
                <div className="flex flex-wrap items-center gap-3">
                  <button
                    type="button"
                    onClick={() => props.onUpload()}
                    onPointerEnter={warmFiles}
                    onFocus={warmFiles}
                    className="nb-btn inline-flex h-12 items-center gap-2 bg-lime px-5 text-sm"
                  >
                    <FolderOpen size={16} aria-hidden />
                    Browse files
                  </button>
                  <button
                    type="button"
                    onClick={() => props.onDemo()}
                    onPointerEnter={warmDemo}
                    onFocus={warmDemo}
                    data-testid="try-demo"
                    className="nb-btn inline-flex h-12 items-center gap-2 bg-paper px-5 text-sm hover:bg-lime"
                  >
                    Try Demo
                    <ArrowRight size={16} aria-hidden />
                  </button>
                </div>
                <p className="text-xs text-pencil">Try Demo opens a SaaS operating model with 3 planted bugs, one of them copied down 1,600 rows.</p>
                <button type="button" onClick={() => props.onBatch()} data-testid="open-batch" className="nb-focus flex items-center gap-1.5 self-start text-left text-sm font-semibold underline underline-offset-2">
                  <Files size={15} className="shrink-0" aria-hidden />
                  Audit up to 20 workbooks at once (Pro)
                </button>
                {props.error !== undefined ? (
                  <p role="alert" className="flex items-start gap-1.5 border-2 border-red-ink bg-red-wash px-3 py-2 text-sm font-semibold text-red-ink">
                    <TriangleAlert size={16} className="mt-0.5 shrink-0" aria-hidden />
                    {props.error}
                  </p>
                ) : null}
              </div>
              {/* Backed by the Content-Security-Policy in vercel.json (connect-src 'none', form-action 'none') and tests/unit/privacy-claims.test.ts. */}
              <p className="flex items-start gap-2 text-sm font-semibold">
                <ShieldCheck size={16} className="mt-0.5 shrink-0" aria-hidden />
                <span>
                  Your files never leave this browser: no uploads, no accounts, no analytics. Check it yourself: open DevTools → Network, then open a workbook.{" "}
                  {/* A new tab from inside the app: leaving the page would close the open workbooks. */}
                  <a href="/verify" {...(props.embedded ? { target: "_blank", rel: "noopener" } : {})} className="nb-focus underline underline-offset-2">
                    See how
                  </a>
                </span>
              </p>
            </div>
            <div className="nb bg-paper" data-loops>
              <HowItWorks />
            </div>
          </div>
        </section>

        {FEATURES.map((feature, index) => (
          <FeatureSection key={feature.id} feature={feature} index={index} />
        ))}
      </main>

      {/* Inside a new tab, links that leave the page would close the open workbooks. */}
      {props.embedded ? null : <SiteFooter />}
    </div>
  );
}
