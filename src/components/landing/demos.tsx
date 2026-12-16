/**
 * The five landing-page demos, one per feature. Illustrations, labeled as
 * such: pure CSS loops (globals.css, `lp-*`), never engine output, with a
 * static end state under prefers-reduced-motion. Each figure has a text
 * summary for screen readers; the drawn cells are hidden from them.
 */
import { Check, Download, FileSpreadsheet, ShieldCheck, TriangleAlert, X } from "lucide-react";
import type { CSSProperties, ReactNode } from "react";

function Frame({ title, summary, children }: { readonly title: string; readonly summary: string; readonly children: ReactNode }) {
  return (
    <figure className="nb w-full bg-paper" aria-label={`${title}, illustration`}>
      <figcaption className="flex items-center justify-between border-b-2 border-ink px-3 py-1.5">
        <span className="ds-condensed text-[11px] font-bold">{title}</span>
        <span className="ds-condensed text-[10px] text-pencil">Illustration</span>
        <span className="sr-only">{summary}</span>
      </figcaption>
      <div aria-hidden className="p-3 text-sm tabular-nums">
        {children}
      </div>
    </figure>
  );
}

const delay = (i: number): CSSProperties => ({ "--lp-i": i } as CSSProperties);

const CELL = "flex h-7 items-center border-r border-b border-grid px-1.5 text-[12px] whitespace-nowrap";

/** 01: a loop, a merged cell inside a table, and an ID column that lost its zeros, then the findings. */
export function ScanDemo() {
  return (
    <Frame
      title="Structural scan of loan-model.xlsx"
      summary="A three-cell circular loop, a merged cell inside a table, and an ID column mixing 00418 with 419 are found when the file opens."
    >
      <div className="grid grid-cols-[1.4rem_4.4rem_4.6rem_4.6rem_1fr] border-t border-l border-grid">
        {["", "A", "B", "C", "D"].map((head) => (
          <span key={head} className={`${CELL} ds-condensed justify-center bg-paper text-[10px] text-pencil`}>
            {head}
          </span>
        ))}
        <span className={`${CELL} justify-center text-[10px] text-pencil`}>1</span>
        <span className={`${CELL} font-bold`}>ID</span>
        <span className={`${CELL} font-bold`}>Region</span>
        <span className={`${CELL} font-bold`}>Interest</span>
        <span className={`${CELL} font-bold`}>Balance</span>

        <span className={`${CELL} justify-center text-[10px] text-pencil`}>2</span>
        <span className={`${CELL} lp-flag lp-zeros justify-end`} style={delay(2)}>
          &quot;00418&quot;
        </span>
        <span className={`${CELL} lp-flag lp-merge row-span-2 h-14 items-center`} style={delay(1)}>
          North
        </span>
        <span className={`${CELL} lp-flag lp-loop justify-end`} style={delay(0)}>
          =D3*5%
        </span>
        <span className={`${CELL} justify-end`}>12,000</span>

        <span className={`${CELL} justify-center text-[10px] text-pencil`}>3</span>
        <span className={`${CELL} lp-flag lp-zeros justify-end`} style={delay(2)}>
          419
        </span>
        <span className={`${CELL} lp-flag lp-loop justify-end`} style={delay(0)}>
          =C2+D2
        </span>
        <span className={`${CELL} lp-flag lp-loop justify-end`} style={delay(0)}>
          =C3-500
        </span>
      </div>
      <ul className="mt-3 space-y-1.5 text-[12px]">
        <li className="lp-step flex items-center gap-2 border-2 border-red-ink bg-red-wash px-2 py-1 font-semibold text-red-ink" style={delay(0)}>
          <TriangleAlert size={13} /> Circular loop: C2 → C3 → D3 → back to C2
        </li>
        <li className="lp-step flex items-center gap-2 border-2 border-red-ink bg-red-wash px-2 py-1 font-semibold text-red-ink" style={delay(1)}>
          <TriangleAlert size={13} /> Merged cell B2:B3 inside a table: sort and lookups skip it
        </li>
        <li className="lp-step flex items-center gap-2 border-2 border-red-ink bg-red-wash px-2 py-1 font-semibold text-red-ink" style={delay(2)}>
          <TriangleAlert size={13} /> “ID” mixes text 00418 with number 419: lookups miss
        </li>
      </ul>
    </Frame>
  );
}

const LEDGER_ROWS = [
  { formula: "=SUM(B2:B4)", excel: "1,200", engine: "1,200", label: "Matches Excel", tone: "bg-paper" },
  { formula: "=B7*1.1", excel: "540", engine: "594", label: "Differs from Excel", tone: "ds-hatch-divergent" },
  { formula: '=INDIRECT("B"&A1)', excel: "88", engine: "not run", label: "Can't check", tone: "ds-hatch-unsupported" },
  { formula: "=B2/12", excel: "none saved", engine: "100", label: "No Excel value", tone: "border-dashed" },
] as const;

/** 02: Excel's saved value next to DreadSheet's, and the label each formula gets. */
export function ParityDemo() {
  return (
    <Frame
      title="Trust Ledger"
      summary="Each formula is labeled by comparing Excel's saved value with DreadSheet's recalculation: matches, differs, can't check (INDIRECT), or no Excel value."
    >
      <div className="grid grid-cols-[1fr_auto_auto_auto] items-center gap-x-3 gap-y-1.5 text-[12px]">
        <span className="ds-condensed text-[10px] text-pencil">Formula</span>
        <span className="ds-condensed text-right text-[10px] text-pencil">Excel saved</span>
        <span className="ds-condensed text-right text-[10px] text-pencil">DreadSheet</span>
        <span className="ds-condensed text-[10px] text-pencil">Label</span>
        {LEDGER_ROWS.map((row, i) => (
          <span key={row.formula} className="contents">
            <span className="truncate font-semibold">{row.formula}</span>
            <span className="text-right">{row.excel}</span>
            <span className="lp-count text-right font-semibold" style={delay(i)}>
              {row.engine}
            </span>
            <span className={`lp-stamp inline-flex h-6 items-center border-2 border-ink px-1.5 text-[10px] font-bold uppercase ${row.tone}`} style={delay(i)}>
              {row.label}
            </span>
          </span>
        ))}
      </div>
      <p className="mt-3 border-t border-grid pt-2 text-[11px] text-pencil">Cells that read an INDIRECT or OFFSET cell are “Can&apos;t check” too, never a silent match.</p>
    </Frame>
  );
}

/** 03: a plain-word rule, flickering test inputs, the break, and the smallest example. */
export function StressDemo() {
  return (
    <Frame
      title="Stress test: 10,000 tries per rule"
      summary="The rule Runway never shows an error is tested with many burn values; at burn 0 runway shows DIV/0, and the smallest example keeps every other input at your value."
    >
      <p className="mb-2 inline-flex items-center gap-1.5 border-2 border-ink bg-lime px-2 py-0.5 text-[12px] font-bold">Rule: “Runway never shows an error”</p>
      <div className="grid grid-cols-[6rem_1fr] border-t border-l border-grid text-[12px]">
        <span className={CELL}>Cash</span>
        <span className={`${CELL} justify-end`}>1,200,000</span>
        <span className={CELL}>Monthly burn</span>
        <span className={`${CELL} relative justify-end`}>
          <span className="lp-tries absolute inset-0 flex items-center justify-end px-1.5 italic">
            <span className="lp-try" style={delay(0)}>
              150,000
            </span>
            <span className="lp-try" style={delay(1)}>
              73,410
            </span>
            <span className="lp-try" style={delay(2)}>
              2,118
            </span>
            <span className="lp-try lp-try-last" style={delay(3)}>
              0
            </span>
          </span>
        </span>
        <span className={`${CELL} font-bold`}>Runway</span>
        <span className={`${CELL} lp-break relative justify-end font-bold`}>
          <span className="lp-runway-ok">8</span>
          <span className="lp-runway-bad absolute inset-0 flex items-center justify-end px-1.5 text-red-ink">#DIV/0!</span>
        </span>
      </div>
      <p className="lp-result mt-2 text-[12px] font-semibold">
        Smallest example: Monthly burn <b>0</b> <span className="text-pencil">(yours: 150,000)</span>; cash keeps your value.
      </p>
      <p className="mt-1.5 border-2 border-red-ink bg-red-wash px-2 py-1 text-[11px] font-bold text-red-ink">
        “Take-home never drops”: gross 49,999 → 50,001 · take-home 39,999.20 → 35,000.70 (−4,998.50)
      </p>
    </Frame>
  );
}

/** 04: the guard, written into every copy, proven, then the verified download. */
export function PatchDemo() {
  return (
    <Frame
      title="Fix every copy, prove it, download"
      summary="The formula =J5/H5 becomes =IF(H5=0,0,J5/H5) in all 3,000 rows; the failing example, 10,000 new tests, and your current values are checked before payroll.verified.xlsx downloads."
    >
      <div className="grid grid-cols-2 border-2 border-ink text-[12px]">
        <div className="border-r-2 border-ink">
          <p className="ds-condensed border-b-2 border-ink bg-red-wash px-2 py-1 text-[10px] font-bold text-red-ink">Original · N5</p>
          <p className="px-2 py-1.5">=J5/H5</p>
        </div>
        <div>
          <p className="ds-condensed border-b-2 border-ink bg-lime px-2 py-1 text-[10px] font-bold">Fixed formula</p>
          <p className="px-2 py-1.5 font-semibold">
            =<mark className="bg-lime">IF(H5=0,0,</mark>J5/H5<mark className="bg-lime">)</mark>
          </p>
        </div>
      </div>
      <p className="mt-2 flex items-center justify-between border-2 border-cool bg-cool-wash px-2 py-1 text-[12px] font-bold text-cool">
        <span>Written into every copy in column N</span>
        <span className="lp-copies tabular-nums">3,000 of 3,000</span>
      </p>
      <ul className="mt-2 space-y-1 text-[12px]">
        {["The failing example now gives 0", "10,000 new tests pass, plus sampled copies", "Your current numbers are unchanged", "The written file re-opened and re-audited"].map((text, i) => (
          <li key={text} className="lp-step flex items-center gap-2" style={delay(i)}>
            <span className="flex size-4 items-center justify-center border-2 border-cool bg-cool text-paper">
              <Check size={10} />
            </span>
            {text}
          </li>
        ))}
      </ul>
      <p className="lp-step mt-2 inline-flex items-center gap-1.5 border-2 border-ink bg-lime px-2 py-1 text-[12px] font-bold" style={delay(4)}>
        <Download size={13} /> payroll.verified.xlsx
      </p>
    </Frame>
  );
}

const DEMO_TABS = [
  { name: "runway.xlsx", cells: "14 cells", memory: 8 },
  { name: "payroll.xlsx", cells: "45k cells", memory: 34 },
  { name: "budget-350k.xlsx", cells: "350k cells", memory: 58 },
] as const;

/** 05: three workbook tabs, each with its own worker; closing one frees its memory; no workbook leaves the browser. */
export function TabsDemo() {
  return (
    <Frame
      title="Several workbooks, one browser tab"
      summary="Three workbooks are open in their own tabs, up to 350,000 cells; closing a tab frees its memory, and none of the files leaves this browser."
    >
      <div className="flex border-2 border-ink text-[11px]">
        {DEMO_TABS.map((tab, i) => (
          <span
            key={tab.name}
            className={`flex min-w-0 flex-1 items-center gap-1 border-r-2 border-ink px-1.5 py-1 last:border-r-0 ${i === 1 ? "bg-lime" : ""} ${i === 2 ? "lp-closing" : ""}`}
          >
            <FileSpreadsheet size={11} className="shrink-0" />
            <span className="min-w-0 flex-1">
              <span className="block truncate font-bold">{tab.name}</span>
              <span className="block text-pencil">{tab.cells}</span>
            </span>
            <X size={11} className="shrink-0" />
          </span>
        ))}
      </div>
      <div className="mt-3 space-y-1.5 text-[11px]">
        {DEMO_TABS.map((tab, i) => (
          <div key={tab.name} className={`flex items-center gap-2 ${i === 2 ? "lp-closing" : ""}`}>
            <span className="w-28 shrink-0 truncate font-semibold">{tab.name}</span>
            <span className="h-3 flex-1 border border-ink">
              <span className={`block h-full ${i === 2 ? "lp-memory bg-amber/60" : "bg-pencil/40"}`} style={{ width: `${tab.memory}%` }} />
            </span>
            <span className="w-16 shrink-0 text-right text-pencil">own worker</span>
          </div>
        ))}
      </div>
      <div className="mt-3 grid grid-cols-2 gap-2 text-[11px]">
        <p className="flex items-center gap-1.5 border-2 border-ink px-2 py-1 font-bold">
          <ShieldCheck size={12} /> Files uploaded: none
        </p>
        <p className="border-2 border-ink px-2 py-1 font-bold">Grid draws ~2,000 cells, whatever the sheet size</p>
      </div>
    </Frame>
  );
}
