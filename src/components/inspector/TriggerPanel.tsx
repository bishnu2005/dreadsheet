"use client";

import { ArrowDown, Check, ChevronLeft, ChevronRight, Pause, Play, Square, TriangleAlert } from "lucide-react";
import type { CellKey, CellScalar, FuzzFailureReport } from "@/core/contracts";
import type { FailureExample } from "@/worker/protocol";
import { type AuditVerdict, nameRules, type StaleReason, staleText } from "../audit-state";
import { formatCount, formatMonotonicDrop, formatMs, formatScalar } from "../format";
import { cellName, cellTitle, describeRule } from "../labels";
import type { FuzzResult, RuleRow, RunState } from "../types";
import type { WorkbookView } from "../workbook-view";
import { BUTTON_PRIMARY, BUTTON_SECONDARY, BUTTON_SMALL, HEADING } from "./ui";

interface Props {
  readonly view: WorkbookView;
  readonly run: RunState | undefined;
  readonly result: FuzzResult | undefined;
  readonly verdict: AuditVerdict | undefined;
  /** Why the results no longer describe the workbook (rules, test ID, or edits changed). */
  readonly stale: StaleReason | undefined;
  readonly rules: readonly RuleRow[];
  readonly focusedRuleId: string | undefined;
  readonly failure: FuzzFailureReport | undefined;
  /** The failing example with every input that does not matter back at your value. */
  readonly example: FailureExample | undefined;
  readonly subjectKey: CellKey | undefined;
  /** Set when the focused failure's cell has a verified fix; `value` is what the fix gives under the test values. */
  readonly fixed: { readonly value: CellScalar | undefined } | undefined;
  /** Subjects whose fix is verified, for the list of broken rules. */
  readonly fixedSubjects: ReadonlySet<CellKey>;
  readonly step: number;
  readonly playing: boolean;
  readonly canAudit: boolean;
  readonly auditBlocked: string | undefined;
  /** A rule's plain sentence, for engine text that names a rule by id. */
  readonly sentenceOf: (ruleId: string) => string | undefined;
  readonly onAudit: () => void;
  readonly onCancel: () => void;
  readonly onFocusFailure: (ruleId: string) => void;
  /** Scrolls the grid to a cell and marks it. */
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
    <div className="nb space-y-3 bg-paper p-4">
      <p className="ds-display text-lg">Auditing</p>
      <div className="h-4 border-2 border-ink" aria-hidden>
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
          <dt className={HEADING}>Tests</dt>
          <dd className="text-lg font-bold">{formatCount(progress?.runsCompleted ?? 0)}</dd>
        </div>
        <div>
          <dt className={HEADING}>Time</dt>
          <dd className="text-lg font-bold">{formatMs(run.elapsedMs)}</dd>
        </div>
      </dl>
      <button type="button" onClick={onCancel} disabled={run.cancelling} className={BUTTON_SECONDARY}>
        <Square size={12} aria-hidden />
        {run.cancelling ? "Stopping after this rule" : "Stop"}
      </button>
      <p className="text-xs text-pencil">Stop takes effect between rules (at most a few seconds), so the current rule finishes first.</p>
    </div>
  );
}

/** Rules that did not finish, with the reason for each. */
function Unchecked({ view, result, rules, sentenceOf }: Pick<Props, "view" | "rules" | "sentenceOf"> & { readonly result: FuzzResult }) {
  const rows = result.outcomes.filter((outcome) => outcome.kind === "skipped" || outcome.kind === "rejected" || outcome.kind === "interrupted");
  if (rows.length === 0) return null;
  const ruleById = new Map(rules.map((row) => [row.spec.id, row]));
  return (
    <ul className="space-y-1.5 text-xs">
      {rows.map((outcome) => {
        const row = ruleById.get(outcome.ruleId);
        const sentence = row?.compiled.ok === true ? describeRule(view, row.compiled.ast) : (row?.spec.text ?? outcome.ruleId);
        const why =
          outcome.kind === "interrupted"
            ? `Timed out after ${formatCount(outcome.runsCompleted)} tests, too few to count, so it is not a pass.`
            : nameRules(outcome.message, sentenceOf);
        return (
          <li key={outcome.ruleId} className="border-l-2 border-amber pl-2">
            <span className="font-bold">{sentence}</span> <span className="text-pencil">{why}</span>
          </li>
        );
      })}
    </ul>
  );
}

export default function TriggerPanel(props: Props) {
  const { view, run, result, failure, verdict } = props;
  if (run !== undefined) return <Progress run={run} onCancel={props.onCancel} />;
  if (result === undefined || verdict === undefined) {
    return (
      <div className="space-y-3">
        <p className="text-sm font-semibold">Not audited yet. Start audit tries up to 10,000 test inputs per rule.</p>
        <button
          type="button"
          onClick={props.onAudit}
          disabled={!props.canAudit}
          aria-describedby={props.auditBlocked !== undefined ? "trigger-blocked" : undefined}
          className={BUTTON_PRIMARY}
        >
          <Play size={14} aria-hidden />
          Start audit
        </button>
        {props.auditBlocked !== undefined ? (
          <p id="trigger-blocked" className="text-xs font-semibold text-pencil">
            {props.auditBlocked}.
          </p>
        ) : null}
      </div>
    );
  }

  const stale =
    props.stale !== undefined ? (
      <p className="ds-warning px-2 py-1.5 text-xs font-semibold" role="alert">
        These results are out of date. {staleText(props.stale)}
      </p>
    ) : null;
  const meta = `${formatCount(result.summary.runsCompleted)} tests · ${formatMs(result.elapsedMs)}`;

  if (verdict.kind === "nothing") {
    return (
      <div className="space-y-2">
        {stale}
        <div className="nb bg-paper p-4">
          <p className="ds-display text-2xl">Nothing to test</p>
          <p className="mt-1 text-xs font-semibold">No rule ran. Add a rule in Logic Rules, or tick one that is off.</p>
        </div>
      </div>
    );
  }
  if (verdict.kind === "clean") {
    return (
      <div className="space-y-2">
        {stale}
        <div className="nb bg-lime p-4">
          <p className="ds-display text-2xl">No break found</p>
          <p className="mt-1 text-xs font-semibold tabular-nums">
            {formatCount(verdict.total)} {verdict.total === 1 ? "rule" : "rules"} held · {meta}
          </p>
          {verdict.reduced > 0 ? (
            <p className="mt-1 text-xs font-semibold">
              {formatCount(verdict.reduced)} {verdict.reduced === 1 ? "rule" : "rules"} ran fewer tests than planned because each test is slow on this
              workbook; the Logic Rules list shows how many.
            </p>
          ) : null}
        </div>
        <ParityNotes result={result} />
      </div>
    );
  }
  if (verdict.kind === "unchecked") {
    return (
      <div className="space-y-3">
        {stale}
        <div className="ds-warning p-4">
          <p className="ds-display text-2xl">{verdict.text}</p>
          <p className="mt-1 text-xs font-semibold">
            {verdict.passed > 0 ? `${formatCount(verdict.passed)} held. ` : ""}A rule that did not finish is not a pass.
          </p>
        </div>
        <Unchecked view={view} result={result} rules={props.rules} sentenceOf={props.sentenceOf} />
      </div>
    );
  }

  const failed = result.outcomes.filter((outcome) => outcome.kind === "failed");
  const ruleById = new Map(props.rules.map((row) => [row.spec.id, row]));
  return (
    <div className="space-y-4">
      {stale}
      <p className="text-xs text-pencil tabular-nums">
        {verdict.text} · {meta}
      </p>
      {failed.length > 1 || failure === undefined ? (
        <div className="flex flex-wrap gap-2" role="group" aria-label="Broken rules">
          {failed.map((outcome) => {
            const active = outcome.ruleId === props.focusedRuleId;
            const row = ruleById.get(outcome.ruleId);
            const subject = row?.compiled.ok === true ? row.compiled.subjectKey : undefined;
            const fixed = subject !== undefined && props.fixedSubjects.has(subject);
            return (
              <button
                key={outcome.ruleId}
                type="button"
                aria-pressed={active}
                onClick={() => props.onFocusFailure(outcome.ruleId)}
                title={row?.compiled.ok === true ? describeRule(view, row.compiled.ast) : undefined}
                className={`nb-focus inline-flex items-center gap-1 border-2 px-2 py-1 text-xs font-bold ${
                  fixed
                    ? `border-cool ${active ? "bg-cool text-paper" : "bg-cool-wash text-cool"}`
                    : active
                      ? "border-red-ink bg-red-ink text-paper"
                      : "border-ink bg-paper text-red-ink hover:bg-red-wash"
                }`}
              >
                {fixed ? <Check size={12} aria-hidden /> : null}
                {subject === undefined ? outcome.ruleId : cellTitle(view, subject)}
              </button>
            );
          })}
        </div>
      ) : null}
      {failure !== undefined ? (
        <Replay {...props} failure={failure} />
      ) : (
        <p className="text-sm font-semibold">Pick a broken cell above to see the smallest example that breaks it.</p>
      )}
      {verdict.unchecked > 0 ? (
        <section className="space-y-1.5">
          <h3 className={HEADING}>Couldn&apos;t check</h3>
          <Unchecked view={view} result={result} rules={props.rules} sentenceOf={props.sentenceOf} />
        </section>
      ) : null}
    </div>
  );
}

function ParityNotes({ result, ruleId }: { readonly result: FuzzResult; readonly ruleId?: string }) {
  const warnings = result.parityWarnings.filter((warning) => ruleId === undefined || warning.ruleIds.includes(ruleId));
  if (warnings.length === 0) return null;
  return (
    <ul className="space-y-1">
      {warnings.map((warning) => (
        <li key={warning.cell} className="ds-warning flex items-start gap-1.5 px-2 py-1.5 text-xs font-semibold">
          <TriangleAlert size={14} className="mt-px shrink-0" aria-hidden />
          {warning.message}
        </li>
      ))}
    </ul>
  );
}

function Replay(props: Props & { readonly failure: FuzzFailureReport }) {
  const { view, failure, step, subjectKey, fixed, example } = props;
  const trace = failure.shrinkTrace;
  const last = trace.length - 1;
  const current = trace[step] ?? trace[last];
  const previous = step > 0 ? trace[step - 1]?.assignment : undefined;
  const atMinimum = step >= last;
  // At the end, the readable example: only the inputs that cause the break differ from your values.
  const shownAssignment = atMinimum && example !== undefined ? example.assignment : (current?.assignment ?? failure.counterexample);
  const allKeys = Object.keys(shownAssignment) as CellKey[];
  const keys = atMinimum && example !== undefined ? example.changed : allKeys;
  const kept = allKeys.length - keys.length;
  const row = props.rules.find((candidate) => candidate.spec.id === failure.ruleId);
  const label = (i: number) => (i === last ? "Smallest example" : `Step ${i + 1}`);
  const pair = example?.monotonicPair ?? failure.monotonicPair;
  const observed = atMinimum && example !== undefined ? example.observed : failure.observed;
  const yours = (key: CellKey): string => {
    const cell = view.cell(key);
    return cell === undefined ? "" : formatScalar(cell.value, cell.numFmt);
  };

  return (
    <div className="space-y-4">
      {row?.compiled.ok === true ? (
        <p className="flex items-start gap-2 text-sm font-bold">
          {fixed !== undefined ? (
            <span className="inline-flex shrink-0 items-center gap-1 border-2 border-cool bg-cool px-1.5 text-[11px] leading-5 text-paper uppercase">
              <Check size={12} aria-hidden /> Fixed
            </span>
          ) : (
            <span className="shrink-0 border-2 border-red-ink bg-red-ink px-1.5 text-[11px] leading-5 text-paper uppercase">Breaks</span>
          )}
          <span className={fixed !== undefined ? "text-cool" : "text-red-ink"}>{describeRule(view, row.compiled.ast)}</span>
        </p>
      ) : null}

      {fixed !== undefined && subjectKey !== undefined ? (
        <p className="border-2 border-cool bg-cool-wash px-3 py-2 text-xs font-semibold text-cool">
          The fixed formula is verified.
          {fixed.value !== undefined
            ? ` With these test values ${cellTitle(view, subjectKey)} now gives ${formatScalar(fixed.value, view.cell(subjectKey)?.numFmt)}`
            : ` With these test values ${cellTitle(view, subjectKey)} no longer breaks`}
          ; your current value ({yours(subjectKey) || "empty"}) is unchanged.
        </p>
      ) : null}

      {pair !== undefined ? (
        <p className="border-2 border-red-ink bg-red-wash px-3 py-2 text-xs font-bold text-red-ink tabular-nums">
          {formatMonotonicDrop(pair, {
            inputLabel: cellName(view, pair.input) || pair.input,
            outputLabel: pair.subject === undefined ? "Output" : cellName(view, pair.subject) || pair.subject,
            inputFormat: view.cell(pair.input)?.numFmt,
            outputFormat: pair.subject === undefined ? undefined : view.cell(pair.subject)?.numFmt,
          })}
        </p>
      ) : null}

      <div className="flex flex-wrap items-center gap-1.5">
        {trace.length <= MAX_STEP_BUTTONS ? (
          trace.map((_, i) => (
            <span key={i} className="flex items-center gap-1.5">
              <button
                type="button"
                aria-pressed={i === step}
                onClick={() => props.onStep(i)}
                className={`nb-focus border-2 border-ink px-2 py-1 text-[11px] font-bold uppercase ${
                  i === step ? (i === last ? "bg-ink text-paper" : "bg-lime") : "bg-paper hover:bg-lime/40"
                }`}
              >
                {label(i)}
              </button>
              {i < last ? <span aria-hidden>→</span> : null}
            </span>
          ))
        ) : (
          <>
            <button
              type="button"
              onClick={() => props.onStep(step - 1)}
              disabled={step === 0}
              aria-label="Previous step"
              title={step === 0 ? "Already at the first step" : "Previous step"}
              className={BUTTON_SMALL}
            >
              <ChevronLeft size={14} aria-hidden />
            </button>
            <span className="border-2 border-ink bg-lime px-2 py-1 text-[11px] font-bold uppercase tabular-nums">
              {atMinimum ? "Smallest example" : `Step ${step + 1} of ${trace.length}`}
            </span>
            <button
              type="button"
              onClick={() => props.onStep(step + 1)}
              disabled={atMinimum}
              aria-label="Next step"
              title={atMinimum ? "Already at the smallest example" : "Next step"}
              className={BUTTON_SMALL}
            >
              <ChevronRight size={14} aria-hidden />
            </button>
            {atMinimum ? null : (
              <button type="button" onClick={() => props.onStep(last)} className={BUTTON_SMALL}>
                Skip to the end
              </button>
            )}
          </>
        )}
        {last > 0 ? (
          <button
            type="button"
            onClick={props.playing ? props.onPause : props.onPlay}
            aria-label={props.playing ? "Pause replay" : "Replay how the example got smaller"}
            className={`${BUTTON_SMALL} ds-motion-only ml-auto`}
          >
            {props.playing ? <Pause size={12} aria-hidden /> : <Play size={12} aria-hidden />}
            {props.playing ? "Pause" : "Replay"}
          </button>
        ) : null}
      </div>

      <section className={`border-2 ${atMinimum ? "border-ink" : "border-grid"}`}>
        <h3 className="ds-condensed bg-paper px-3 py-1.5 text-[11px] font-bold">
          {atMinimum ? "Smallest breaking example: test values" : `${label(step)} · still breaks`}
        </h3>
        <table className="w-full border-collapse text-sm tabular-nums">
          <thead>
            <tr className="text-[11px] text-pencil">
              <th scope="col" className="px-3 py-0.5 text-left font-semibold">
                Input
              </th>
              <th scope="col" className="px-3 py-0.5 text-right font-semibold">
                Test value
              </th>
              <th scope="col" className="px-3 py-0.5 text-right font-semibold">
                Your value
              </th>
            </tr>
          </thead>
          <tbody>
            {keys.map((key) => {
              const value = shownAssignment[key];
              const changed = previous !== undefined && !atMinimum && previous[key] !== value;
              return (
                <tr key={key} className="border-t border-grid">
                  <td className="px-3 py-1">
                    <button type="button" onClick={() => props.onJump(key)} title={`Show ${key} in the grid`} className="nb-focus text-left hover:underline">
                      {cellTitle(view, key)}
                    </button>
                  </td>
                  <td className={`px-3 py-1 text-right italic ${changed ? "font-bold" : ""}`}>
                    {value === undefined ? "" : formatScalar(value, view.cell(key)?.numFmt)}
                  </td>
                  <td className="px-3 py-1 text-right text-pencil">{yours(key)}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
        {atMinimum && example !== undefined && kept > 0 ? (
          <p className="border-t border-grid px-3 py-1 text-[11px] text-pencil">
            The other {formatCount(kept)} {kept === 1 ? "input keeps" : "inputs keep"} your values: changing only {keys.length === 1 ? "this one" : "these"} is
            enough to break it.
          </p>
        ) : null}
      </section>

      {atMinimum ? (
        <section>
          <h3 className={`${HEADING} mb-1.5`}>How the break travels</h3>
          <ol className="text-sm tabular-nums">
            {[...failure.precedents, ...(subjectKey === undefined ? [] : [subjectKey])].map((key, i, chain) => {
              const isSubject = i === chain.length - 1;
              return (
                <li key={key}>
                  <div className={`flex gap-2 ${isSubject ? "font-bold" : ""}`}>
                    <button
                      type="button"
                      onClick={() => props.onJump(key)}
                      title={`Show ${key} in the grid`}
                      className="nb-focus min-w-0 flex-1 truncate text-left hover:underline"
                    >
                      {cellTitle(view, key)}
                    </button>
                    <span className={isSubject ? (fixed !== undefined ? "text-cool line-through" : "text-red-ink") : "text-pencil"}>
                      {key in observed ? formatScalar(observed[key], view.cell(key)?.numFmt) : ""}
                    </span>
                  </div>
                  {i < chain.length - 1 ? <ArrowDown size={12} className="text-pencil" aria-hidden /> : null}
                </li>
              );
            })}
          </ol>
          <p className="mt-2 text-[11px] text-pencil tabular-nums">Found after {formatCount(failure.numRuns)} tries.</p>
          <details className="mt-1 text-[11px] text-pencil">
            <summary className="cursor-pointer font-semibold select-none">Technical details</summary>
            <p className="mt-1 tabular-nums">
              Seed {failure.seed} · replay path {failure.path} · narrowed in {failure.numShrinks} {failure.numShrinks === 1 ? "step" : "steps"}
              {props.result?.outcomes.some((outcome) => outcome.ruleId === failure.ruleId && outcome.kind === "failed" && outcome.shrinkInterrupted)
                ? " · narrowing stopped at the time limit, so a smaller example may exist"
                : ""}
              · rule {failure.ruleId}
            </p>
          </details>
        </section>
      ) : null}

      {props.result !== undefined ? <ParityNotes result={props.result} ruleId={failure.ruleId} /> : null}
    </div>
  );
}
