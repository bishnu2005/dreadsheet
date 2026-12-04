"use client";

import { ArrowDown, ChevronLeft, ChevronRight, Pause, Play, Square } from "lucide-react";
import type { CellKey, FuzzFailureReport } from "@/core/contracts";
import { formatCount, formatMs, formatScalar } from "../format";
import { cellTitle, describeRule } from "../labels";
import type { FuzzResult, RuleRow, RunState, WorkbookView } from "../types";
import { BUTTON_PRIMARY, BUTTON_SECONDARY, BUTTON_SMALL, HEADING } from "./ui";

interface Props {
  readonly view: WorkbookView;
  readonly run: RunState | undefined;
  readonly result: FuzzResult | undefined;
  readonly rules: readonly RuleRow[];
  readonly focusedRuleId: string | undefined;
  readonly failure: FuzzFailureReport | undefined;
  readonly subjectKey: CellKey | undefined;
  readonly step: number;
  readonly playing: boolean;
  readonly canAudit: boolean;
  readonly onAudit: () => void;
  readonly onCancel: () => void;
  readonly onFocusFailure: (ruleId: string) => void;
  /** Scrolls the grid to a cell and marks it in red ink. */
  readonly onJump: (key: CellKey) => void;
  readonly onStep: (step: number) => void;
  readonly onPlay: () => void;
  readonly onPause: () => void;
}

/** Up to this many shrink steps get one button each; longer paths get previous / next. */
const MAX_STEP_BUTTONS = 8;

function Progress({ run, onCancel }: { readonly run: RunState; readonly onCancel: () => void }) {
  const progress = run.progress;
  const ruleCount = progress?.ruleCount ?? 0;
  const rulesDone = progress?.rulesDone ?? 0;
  const percent = ruleCount === 0 ? 0 : Math.round((rulesDone / ruleCount) * 100);
  return (
    <div className="nb space-y-3 bg-paper p-4" role="status" aria-live="polite">
      <p className="ds-display text-lg">Auditing</p>
      <div className="h-4 border-2 border-ink">
        <div className="h-full bg-lime" style={{ width: `${percent}%` }} />
      </div>
      <dl className="grid grid-cols-3 gap-2 text-center tabular-nums">
        <div>
          <dt className={HEADING}>Rules</dt>
          <dd className="text-lg font-bold">
            {rulesDone}/{ruleCount}
          </dd>
        </div>
        <div>
          <dt className={HEADING}>Runs</dt>
          <dd className="text-lg font-bold">{formatCount(progress?.runsCompleted ?? 0)}</dd>
        </div>
        <div>
          <dt className={HEADING}>Time</dt>
          <dd className="text-lg font-bold">{formatMs(run.elapsedMs)}</dd>
        </div>
      </dl>
      <button type="button" onClick={onCancel} disabled={run.cancelling} className={BUTTON_SECONDARY}>
        <Square size={12} aria-hidden />
        {run.cancelling ? "Stopping" : "Stop"}
      </button>
    </div>
  );
}

export default function TriggerPanel(props: Props) {
  const { view, run, result, failure } = props;
  if (run !== undefined) return <Progress run={run} onCancel={props.onCancel} />;
  if (result === undefined) {
    return (
      <div className="space-y-3">
        <p className="text-sm font-semibold">Not audited yet.</p>
        <button type="button" onClick={props.onAudit} disabled={!props.canAudit} className={BUTTON_PRIMARY}>
          <Play size={14} aria-hidden />
          Start audit
        </button>
      </div>
    );
  }
  const failed = result.outcomes.filter((outcome) => outcome.kind === "failed");
  const meta = `${formatCount(result.summary.runsCompleted)} runs · seed ${result.summary.seed} · ${formatMs(result.elapsedMs)}`;
  if (failed.length === 0) {
    return (
      <div className="space-y-2">
        <div className="nb bg-lime p-4">
          <p className="ds-display text-2xl">No break found</p>
          <p className="mt-1 text-xs font-semibold tabular-nums">{meta}</p>
        </div>
        {result.summary.interrupted ? <p className="text-xs font-semibold">A rule hit the time limit, so it is not a pass.</p> : null}
      </div>
    );
  }

  const ruleById = new Map(props.rules.map((row) => [row.spec.id, row]));
  return (
    <div className="space-y-4">
      <p className="text-xs text-pencil tabular-nums">{meta}</p>
      {failed.length > 1 ? (
        <div className="flex flex-wrap gap-2" role="group" aria-label="Broken rules">
          {failed.map((outcome) => {
            const active = outcome.ruleId === props.focusedRuleId;
            const row = ruleById.get(outcome.ruleId);
            return (
              <button
                key={outcome.ruleId}
                type="button"
                aria-pressed={active}
                onClick={() => props.onFocusFailure(outcome.ruleId)}
                title={row?.compiled.ok === true ? describeRule(view, row.compiled.ast) : undefined}
                className={`nb-focus border-2 px-2 py-1 text-xs font-bold ${active ? "border-red-ink bg-red-ink text-paper" : "border-ink bg-paper text-red-ink hover:bg-red-wash"}`}
              >
                {outcome.ruleId} breaks
              </button>
            );
          })}
        </div>
      ) : null}
      {failure !== undefined ? <Replay {...props} failure={failure} /> : null}
    </div>
  );
}

function Replay(props: Props & { readonly failure: FuzzFailureReport }) {
  const { view, failure, step, subjectKey } = props;
  const trace = failure.shrinkTrace;
  const last = trace.length - 1;
  const current = trace[step] ?? trace[last];
  const previous = step > 0 ? trace[step - 1]?.assignment : undefined;
  const keys = Object.keys(current?.assignment ?? failure.counterexample) as CellKey[];
  const label = (i: number) => (i === last ? "Minimal trigger" : `Step ${i + 1}`);
  const row = props.rules.find((candidate) => candidate.spec.id === failure.ruleId);
  const atMinimum = step >= last;

  return (
    <div className="space-y-4">
      {row?.compiled.ok === true ? (
        <p className="flex items-start gap-2 text-sm font-bold">
          <span className="shrink-0 border-2 border-red-ink bg-red-ink px-1.5 text-[11px] leading-5 text-paper uppercase">{failure.ruleId} breaks</span>
          <span className="text-red-ink">{describeRule(view, row.compiled.ast)}</span>
        </p>
      ) : null}

      <div className="space-y-2">
        <div className="flex flex-wrap items-center gap-1.5">
          {trace.length <= MAX_STEP_BUTTONS ? (
            trace.map((_, i) => (
              <span key={i} className="flex items-center gap-1.5">
                <button
                  type="button"
                  aria-pressed={i === step}
                  onClick={() => props.onStep(i)}
                  className={`nb-focus border-2 border-ink px-2 py-1 text-[11px] font-bold uppercase ${
                    i === step ? (i === last ? "bg-red-ink text-paper" : "bg-lime") : "bg-paper hover:bg-lime/40"
                  }`}
                >
                  {label(i)}
                </button>
                {i < last ? <span aria-hidden>→</span> : null}
              </span>
            ))
          ) : (
            <>
              <button type="button" onClick={() => props.onStep(step - 1)} disabled={step === 0} aria-label="Previous step" className={BUTTON_SMALL}>
                <ChevronLeft size={14} aria-hidden />
              </button>
              <span className="border-2 border-ink bg-lime px-2 py-1 text-[11px] font-bold uppercase tabular-nums">
                {atMinimum ? "Minimal trigger" : `Step ${step + 1} of ${trace.length}`}
              </span>
              <button type="button" onClick={() => props.onStep(step + 1)} disabled={atMinimum} aria-label="Next step" className={BUTTON_SMALL}>
                <ChevronRight size={14} aria-hidden />
              </button>
              <button type="button" onClick={() => props.onStep(last)} disabled={atMinimum} className={BUTTON_SMALL}>
                Minimal trigger
              </button>
            </>
          )}
          {last > 0 ? (
            <button
              type="button"
              onClick={props.playing ? props.onPause : props.onPlay}
              aria-label={props.playing ? "Pause replay" : "Replay the shrink"}
              className={`${BUTTON_SMALL} ds-motion-only ml-auto`}
            >
              {props.playing ? <Pause size={12} aria-hidden /> : <Play size={12} aria-hidden />}
              {props.playing ? "Pause" : "Replay"}
            </button>
          ) : null}
        </div>
      </div>

      <section className={`border-2 ${atMinimum ? "border-red-ink" : "border-ink"}`}>
        <h3 className={`ds-condensed px-3 py-1.5 text-[11px] font-bold ${atMinimum ? "bg-red-ink text-paper" : "bg-lime"}`}>
          {atMinimum ? "Smallest inputs that break the sheet" : `${label(step)} · still breaks`}
        </h3>
        <table className="w-full border-collapse text-sm tabular-nums">
          <tbody>
            {keys.map((key) => {
              const value = current?.assignment[key];
              const changed = previous !== undefined && previous[key] !== value;
              return (
                <tr key={key} className="border-t border-grid">
                  <td className="px-3 py-1">
                    <button type="button" onClick={() => props.onJump(key)} title={`Show ${key} in the grid`} className="nb-focus text-left hover:underline">
                      {cellTitle(view, key)}
                    </button>
                  </td>
                  <td className={`px-3 py-1 text-right ${atMinimum ? "font-bold text-red-ink" : changed ? "font-bold" : ""}`}>
                    {value === undefined ? "" : formatScalar(value, view.cells.get(key)?.numFmt)}
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </section>

      {atMinimum ? (
        <section>
          <h3 className={`${HEADING} mb-1.5`}>Root cause</h3>
          <ol className="text-sm tabular-nums">
            {[...failure.precedents, ...(subjectKey === undefined ? [] : [subjectKey])].map((key, i, chain) => (
              <li key={key}>
                <div className={`flex gap-2 ${i === chain.length - 1 ? "font-bold" : ""}`}>
                  <button
                    type="button"
                    onClick={() => props.onJump(key)}
                    title={`Show ${key} in the grid`}
                    className="nb-focus min-w-0 flex-1 truncate text-left hover:underline"
                  >
                    {cellTitle(view, key)}
                  </button>
                  <span className="text-red-ink">{key in failure.observed ? formatScalar(failure.observed[key], view.cells.get(key)?.numFmt) : ""}</span>
                </div>
                {i < chain.length - 1 ? <ArrowDown size={12} className="text-pencil" aria-hidden /> : null}
              </li>
            ))}
          </ol>
          <p className="mt-2 text-[11px] text-pencil tabular-nums">
            Found at run {formatCount(failure.numRuns)} · {failure.numShrinks} {failure.numShrinks === 1 ? "shrink" : "shrinks"} · replay
            seed {failure.seed}, path {failure.path}
          </p>
        </section>
      ) : null}
    </div>
  );
}
