/**
 * "How it works" diagram. An illustration only, labeled as such: it is not
 * engine output and never reads a workbook. Pure CSS phases (globals.css).
 *
 * P1 as loaded: Burn 150,000, Runway = 1,200,000 / 150,000 = 8
 * P2 an input is fuzzed: Burn 73,410, Runway 16.35
 * P3 a fuzzed 0 breaks it: Runway #DIV/0!
 * P4 the guarded formula holds: Runway 0
 */
import type { ReactNode } from "react";

function Stack({ children }: { readonly children: ReactNode }) {
  return <span className="relative block h-full w-full">{children}</span>;
}

function Layer({ phase, className = "", children }: { readonly phase: string; readonly className?: string; readonly children: ReactNode }) {
  return <span className={`absolute inset-0 flex items-center justify-end px-2 ${phase} ${className}`}>{children}</span>;
}

const CELL = "h-8 border-r border-b border-grid";

export default function HowItWorks() {
  return (
    <figure className="flex h-full flex-col justify-center gap-3 p-6" aria-label="How it works, illustration">
      <figcaption className="flex items-baseline justify-between">
        <span className="ds-display text-base">How it works</span>
        <span className="ds-condensed text-[10px] text-pencil">Illustration</span>
        <span className="sr-only">
          An input is fuzzed down to 0, the runway formula divides by zero, and the guarded formula returns 0 instead.
        </span>
      </figcaption>

      <div className="nb bg-paper text-sm tabular-nums" aria-hidden>
        <div className="flex h-8 items-stretch border-b-2 border-ink">
          <span className="flex w-12 items-center justify-center border-r border-grid font-semibold">B3</span>
          <span className="flex w-8 items-center justify-center border-r border-grid text-pencil italic">fx</span>
          <span className="relative flex-1">
            <span className="hiw-p1-3 absolute inset-0 flex items-center px-2">=Cash/Burn</span>
            <span className="hiw-p4 absolute inset-0 flex items-center bg-lime px-2 font-semibold">=IF(Burn=0,0,Cash/Burn)</span>
          </span>
        </div>
        <div className="grid grid-cols-[2rem_1fr_1fr]">
          <span className={`${CELL} ds-condensed bg-paper`} />
          <span className={`${CELL} ds-condensed flex items-center justify-center text-[11px] text-pencil`}>A</span>
          <span className={`${CELL} ds-condensed flex items-center justify-center text-[11px] text-pencil`}>B</span>

          <span className={`${CELL} flex items-center justify-center text-[11px] text-pencil`}>1</span>
          <span className={`${CELL} flex items-center px-2`}>Cash</span>
          <span className={`${CELL} flex items-center justify-end px-2`}>1,200,000</span>

          <span className={`${CELL} flex items-center justify-center text-[11px] text-pencil`}>2</span>
          <span className={`${CELL} flex items-center px-2`}>Burn</span>
          <span className={`${CELL} hiw-fuzz relative outline-1 -outline-offset-4 outline-ink outline-dashed`}>
            <span className="ds-condensed absolute top-0.5 left-1 text-[8px] leading-none text-pencil">IN</span>
            <Stack>
              <Layer phase="hiw-p1">150,000</Layer>
              <Layer phase="hiw-p2">73,410</Layer>
              <Layer phase="hiw-p3-4">0</Layer>
            </Stack>
          </span>

          <span className={`${CELL} flex items-center justify-center text-[11px] text-pencil`}>3</span>
          <span className={`${CELL} flex items-center px-2 font-semibold`}>Runway</span>
          <span className={`${CELL} hiw-break font-semibold`}>
            <Stack>
              <Layer phase="hiw-p1">8</Layer>
              <Layer phase="hiw-p2">16.35</Layer>
              <Layer phase="hiw-p3" className="text-red-ink">
                #DIV/0!
              </Layer>
              <Layer phase="hiw-p4">0</Layer>
            </Stack>
          </span>
        </div>
      </div>

      <ol className="grid grid-cols-3 gap-2 text-[11px]" aria-hidden>
        <li className="hiw-cap-fuzz ds-condensed border-2 border-ink px-2 py-1 font-bold">1 Fuzz inputs</li>
        <li className="hiw-cap-break ds-condensed border-2 border-ink px-2 py-1 font-bold">2 Find the break</li>
        <li className="hiw-cap-guard ds-condensed border-2 border-ink px-2 py-1 font-bold">3 Guard the fix</li>
      </ol>
    </figure>
  );
}
