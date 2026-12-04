"use client";

import { ChevronLeft, ChevronRight, ChevronsLeft, ChevronsRight, Pause, Play, Square } from "lucide-react";
import type { CellKey, FuzzFailureReport } from "@/core/contracts";
import { formatCount, formatMs, formatScalar, splitKey } from "../format";
import type { FuzzResult, RuleRow, RunState, WorkbookView } from "../types";
import Section, { BUTTON_SECONDARY } from "./Section";

interface Props {
  readonly view: WorkbookView | undefined;
  readonly run: RunState | undefined;
  readonly result: FuzzResult | undefined;
  readonly rules: readonly RuleRow[];
  readonly focusedRuleId: string | undefined;
  readonly failure: FuzzFailureReport | undefined;
  readonly step: number;
  readonly playing: boolean;
  readonly onFocusFailure: (ruleId: string) => void;
  readonly onStep: (step: number) => void;
  readonly onPlay: () => void;
  readonly onPause: () => void;
  readonly onCancel: () => void;
}

const ICON_BUTTON =
  "inline-flex size-7 items-center justify-center border border-rule hover:border-ink disabled:text-pencil/60 disabled:hover:border-rule focus-visible:outline-2 focus-visible:outline-ink";

export function inputName(view: WorkbookView, key: CellKey): string {
  const label = view.inputByKey.get(key)?.label ?? view.names.get(key) ?? "";
  const { address } = splitKey(key);
  return label === "" ? key : `${label} ${address}`;
}

function Progress({ run, onCancel }: { readonly run: RunState; readonly onCancel: () => void }) {
  const progress = run.progress;
  const planned = progress?.numRuns ?? 0;
  const done = progress?.runsCompleted ?? 0;
  const ruleCount = progress?.ruleCount ?? 0;
  const rulesDone = progress?.rulesDone ?? 0;
  const fraction = ruleCount === 0 ? 0 : rulesDone / ruleCount;
  return (
    <div className="space-y-2">
      <div
        className="h-2 border border-ink"
        role="progressbar"
        aria-valuemin={0}
        aria-valuemax={ruleCount}
        aria-valuenow={rulesDone}
        aria-label="Rules fuzzed"
      >
        <div className="h-full bg-ink" style={{ width: `${Math.round(fraction * 100)}%` }} />
      </div>
      <div className="flex items-baseline gap-2 text-sm tabular-nums">
        <span className="font-semibold">{formatCount(done)}</span>
        <span className="text-pencil">of {formatCount(planned)} runs</span>
        <span className="ml-auto text-xs text-pencil">{formatMs(run.elapsedMs)}</span>
      </div>
      <div className="flex items-center gap-2 text-xs text-pencil">
        <span>
          {progress === undefined
            ? "Starting the worker job"
            : progress.nextRuleId === undefined
              ? `All ${ruleCount} rules fuzzed; proposing patches`
              : `Rule ${rulesDone + 1} of ${ruleCount}: ${progress.nextRuleId}`}
        </span>
        <button type="button" onClick={onCancel} disabled={run.cancelling} className={`${BUTTON_SECONDARY} ml-auto`}>
          <Square size={12} aria-hidden />
          {run.cancelling ? "Stopping" : "Cancel"}
        </button>
      </div>
      <p className="text-xs text-pencil">
        Progress advances per rule: each rule is one fast-check run of up to 10,000 inputs with its own time limit.
      </p>
    </div>
  );
}

export default function ShrinkStepper(props: Props) {
  const { view, run, result, failure, step } = props;
  const failedOutcomes = result?.outcomes.filter((outcome) => outcome.kind === "failed") ?? [];
  const meta =
    result === undefined
      ? undefined
      : `${formatCount(result.summary.runsCompleted)} runs · ${formatMs(result.elapsedMs)} · seed ${result.summary.seed}`;

  return (
    <Section number="03" title="Shrink Stepper" meta={run === undefined ? meta : "running"}>
      {run !== undefined ? (
        <Progress run={run} onCancel={props.onCancel} />
      ) : result === undefined || view === undefined ? (
        <p className="text-sm text-pencil">
          Run 10,000 inputs per rule. Each failure is shrunk by fast-check; step through the path here.
        </p>
      ) : (
        <>
          {failedOutcomes.length === 0 ? (
            <p className="text-sm">
              No counterexample in {formatCount(result.summary.runsCompleted)} runs over{" "}
              {result.outcomes.filter((outcome) => outcome.kind === "passed").length} passing rules.
              {result.summary.interrupted ? (
                <span className="text-pencil"> The {formatCount(result.timeLimitMs)} ms limit interrupted at least one rule.</span>
              ) : null}
            </p>
          ) : (
            <div className="mb-2 flex flex-wrap gap-1.5" role="tablist" aria-label="Failing rules">
              {failedOutcomes.map((outcome) => {
                const active = outcome.ruleId === props.focusedRuleId;
                return (
                  <button
                    key={outcome.ruleId}
                    type="button"
                    role="tab"
                    aria-selected={active}
                    onClick={() => props.onFocusFailure(outcome.ruleId)}
                    className={`h-7 border px-2 text-xs font-semibold text-red-ink focus-visible:outline-2 focus-visible:outline-ink ${
                      active ? "border-red-ink bg-red-wash" : "border-rule hover:border-ink"
                    }`}
                  >
                    {outcome.ruleId} failed
                  </button>
                );
              })}
            </div>
          )}

          {failure !== undefined ? (
            <Stepper
              view={view}
              failure={failure}
              step={step}
              playing={props.playing}
              onStep={props.onStep}
              onPlay={props.onPlay}
              onPause={props.onPause}
            />
          ) : null}
        </>
      )}
    </Section>
  );
}

function Stepper({
  view,
  failure,
  step,
  playing,
  onStep,
  onPlay,
  onPause,
}: {
  readonly view: WorkbookView;
  readonly failure: FuzzFailureReport;
  readonly step: number;
  readonly playing: boolean;
  readonly onStep: (step: number) => void;
  readonly onPlay: () => void;
  readonly onPause: () => void;
}) {
  const trace = failure.shrinkTrace;
  const last = trace.length - 1;
  const keys = Object.keys(trace[0]?.assignment ?? failure.counterexample) as CellKey[];
  return (
    <div>
      <div className="mb-1.5 flex items-center gap-1">
        <button type="button" className={ICON_BUTTON} onClick={() => onStep(0)} disabled={step === 0} aria-label="First step">
          <ChevronsLeft size={16} aria-hidden />
        </button>
        <button type="button" className={ICON_BUTTON} onClick={() => onStep(step - 1)} disabled={step === 0} aria-label="Previous step">
          <ChevronLeft size={16} aria-hidden />
        </button>
        <button
          type="button"
          className={`${ICON_BUTTON} ds-motion-only`}
          onClick={playing ? onPause : onPlay}
          disabled={last === 0}
          aria-label={playing ? "Pause replay" : "Replay shrink path"}
        >
          {playing ? <Pause size={16} aria-hidden /> : <Play size={16} aria-hidden />}
        </button>
        <button type="button" className={ICON_BUTTON} onClick={() => onStep(step + 1)} disabled={step >= last} aria-label="Next step">
          <ChevronRight size={16} aria-hidden />
        </button>
        <button type="button" className={ICON_BUTTON} onClick={() => onStep(last)} disabled={step >= last} aria-label="Last step">
          <ChevronsRight size={16} aria-hidden />
        </button>
        <span className="ml-auto text-xs text-pencil tabular-nums">
          Step {step} of {last} · {failure.numShrinks} {failure.numShrinks === 1 ? "shrink" : "shrinks"}
        </span>
      </div>
      <div className="max-h-56 overflow-auto border-y border-rule">
        <table className="w-full table-fixed border-collapse text-xs tabular-nums">
          <thead>
            <tr className="text-left text-pencil">
              <th className="ds-condensed sticky top-0 w-10 bg-paper py-1 font-semibold">Step</th>
              {keys.map((key) => (
                <th key={key} className="ds-condensed sticky top-0 truncate bg-paper py-1 pr-2 text-right font-semibold" title={key}>
                  {inputName(view, key)}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {trace.map((shrink, i) => {
              const previous = i > 0 ? trace[i - 1].assignment : undefined;
              const current = i === step;
              return (
                <tr
                  key={shrink.depth}
                  onClick={() => onStep(i)}
                  aria-current={current ? "step" : undefined}
                  className={`cursor-pointer border-t border-grid ${current ? "bg-red-wash text-red-ink" : "hover:bg-ink/5"}`}
                >
                  <td className="py-0.5">
                    {shrink.depth}
                    {i === last ? <span className="ml-1 text-[10px] font-semibold">min</span> : null}
                  </td>
                  {keys.map((key) => {
                    const value = shrink.assignment[key];
                    const changed = previous !== undefined && previous[key] !== value;
                    return (
                      <td key={key} className={`truncate py-0.5 pr-2 text-right ${changed ? "font-semibold" : ""}`}>
                        {value === undefined ? "" : formatScalar(value, view.cells.get(key)?.numFmt)}
                      </td>
                    );
                  })}
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      <p className="mt-1 text-xs text-pencil">
        {trace.every((shrink) => shrink.failed) ? "Every step still fails the rule. " : ""}
        Step 0 is the first counterexample fast-check found; the last is the minimal one.
      </p>
    </div>
  );
}
