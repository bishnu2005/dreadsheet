"use client";

import { Check, Plus, X } from "lucide-react";
import { useMemo, useState } from "react";
import type { CellKey } from "@/core/contracts";
import type { CompiledRule, RuleCoverage, RuleOutcome } from "@/worker/protocol";
import { cellOperand, expandRange, formatCount, splitKey } from "../format";
import { heldReducedText, nameRules } from "../audit-state";
import { cellTitle, describeRule } from "../labels";
import type { FuzzResult, RuleRow } from "../types";
import type { WorkbookView } from "../workbook-view";
import CellPicker from "./CellPicker";
import { BUTTON_PRIMARY, BUTTON_SMALL, FIELD, HEADING } from "./ui";

interface Props {
  readonly view: WorkbookView;
  readonly rules: readonly RuleRow[];
  readonly result: FuzzResult | undefined;
  /** How many formulas that can fail the suggested rules cover. */
  readonly coverage: RuleCoverage;
  readonly selected: CellKey | undefined;
  readonly busy: boolean;
  /** What the locked rule controls are waiting for. */
  readonly busyReason: string | undefined;
  /** A rule's plain sentence, for engine text that names a rule by id. */
  readonly sentenceOf: (ruleId: string) => string | undefined;
  readonly focusedRuleId: string | undefined;
  readonly onAdd: (text: string) => Promise<CompiledRule | undefined>;
  readonly onToggle: (id: string) => void;
  readonly onRemove: (id: string) => void;
  readonly onFocusFailure: (ruleId: string) => void;
  /** Scrolls the grid to a rule's cell and marks it in red ink. */
  readonly onJump: (key: CellKey) => void;
}

function Status({ outcome, onOpen }: { readonly outcome: RuleOutcome | undefined; readonly onOpen: () => void }) {
  const base = "shrink-0 border-2 border-ink px-1.5 text-[11px] leading-5 font-bold uppercase";
  if (outcome === undefined) return null;
  switch (outcome.kind) {
    case "passed":
      return (
        <span
          className={`${base} inline-flex items-center gap-1 bg-paper`}
          title={
            outcome.planned === undefined ? `${formatCount(outcome.runsCompleted)} tests` : heldReducedText(outcome.runsCompleted, outcome.planned, outcome.costMs)
          }
        >
          <Check size={12} aria-hidden /> Holds
        </span>
      );
    case "failed":
      return (
        <button type="button" onClick={onOpen} className={`${base} nb-focus bg-red-ink text-paper hover:bg-ink`}>
          Breaks
        </button>
      );
    case "interrupted":
      return (
        <span className={`${base} border-dashed`} title={`Stopped by the time limit after ${formatCount(outcome.runsCompleted)} tests`}>
          Timed out
        </span>
      );
    case "rejected":
    case "skipped":
      return (
        <span className={`${base} border-dashed text-pencil`} title={outcome.message}>
          Not tested
        </span>
      );
  }
}

/** Why a rule did not finish, shown under it rather than only in a tooltip. */
function reasonOf(outcome: RuleOutcome | undefined, sentenceOf: (ruleId: string) => string | undefined): string | undefined {
  if (outcome === undefined) return undefined;
  if (outcome.kind === "interrupted") {
    return `Timed out after ${formatCount(outcome.runsCompleted)} tests: too few to count, so it is not a pass. Large ranges make each test slow.`;
  }
  if (outcome.kind === "passed" && outcome.planned !== undefined) return heldReducedText(outcome.runsCompleted, outcome.planned, outcome.costMs);
  if (outcome.kind === "rejected" || outcome.kind === "skipped") return nameRules(outcome.message, sentenceOf);
  return undefined;
}

export default function RulesPanel(props: Props) {
  const { view, rules, result } = props;
  return (
    <div className="space-y-5">
      <section>
        <h3 className={`${HEADING} mb-1.5`}>Active rules · {rules.filter((row) => row.enabled).length}</h3>
        {props.busy && props.busyReason !== undefined && rules.length > 0 ? (
          <p id="rules-locked" className="mb-1.5 text-xs font-semibold text-pencil">
            Rules can&apos;t be switched or removed right now. {props.busyReason}
          </p>
        ) : null}
        {rules.length === 0 ? (
          <p className="text-sm font-semibold">No rules yet. Add one below.</p>
        ) : (
          <ul className="divide-y divide-grid border-y-2 border-ink">
            {rules.map((row) => {
              const outcome = result?.outcomes.find((candidate) => candidate.ruleId === row.spec.id);
              const broken = outcome?.kind === "failed";
              const focused = props.focusedRuleId === row.spec.id;
              const subjectKey = row.compiled.ok ? row.compiled.subjectKey : undefined;
              const sentence = row.compiled.ok ? describeRule(view, row.compiled.ast) : row.spec.text;
              const sentenceClass = `text-sm leading-snug font-semibold ${broken ? "text-red-ink" : ""}`;
              return (
                <li key={row.spec.id} className={`flex items-start gap-2 py-2 ${focused ? "bg-red-wash" : ""}`}>
                  <input
                    type="checkbox"
                    checked={row.enabled}
                    disabled={props.busy || !row.compiled.ok}
                    onChange={() => props.onToggle(row.spec.id)}
                    aria-label={`Include the rule “${sentence}”`}
                    title={!row.compiled.ok ? "This rule does not compile, so it cannot be included." : props.busy ? props.busyReason : undefined}
                    aria-describedby={props.busy ? "rules-locked" : undefined}
                    className="mt-1 size-4 shrink-0 accent-ink"
                  />
                  <div className={`min-w-0 flex-1 ${row.enabled ? "" : "text-pencil"}`}>
                    {subjectKey !== undefined ? (
                      <button
                        type="button"
                        onClick={() => props.onJump(subjectKey)}
                        title={`${row.compiled.ok ? row.compiled.canonical : row.spec.text}\nShow ${subjectKey} in the grid`}
                        className={`nb-focus block w-full text-left hover:underline ${sentenceClass}`}
                      >
                        {sentence}
                      </button>
                    ) : (
                      <p className={sentenceClass} title={row.compiled.ok ? row.compiled.canonical : row.spec.text}>
                        {sentence}
                      </p>
                    )}
                    {/* The rule id stays available on hover, for the technical details elsewhere. */}
                    <p className="text-[11px] text-pencil" title={`Rule ${row.spec.id}`}>
                      {row.spec.origin === "inferred" ? "Suggested" : "Yours"}
                    </p>
                    {reasonOf(outcome, props.sentenceOf) !== undefined ? (
                      <p className="mt-0.5 text-[11px] leading-snug text-ink">{reasonOf(outcome, props.sentenceOf)}</p>
                    ) : null}
                  </div>
                  <Status outcome={outcome} onOpen={() => props.onFocusFailure(row.spec.id)} />
                  {row.spec.origin === "analyst" ? (
                    <button
                      type="button"
                      onClick={() => props.onRemove(row.spec.id)}
                      disabled={props.busy}
                      title={props.busy ? props.busyReason : "Remove this rule"}
                      aria-describedby={props.busy ? "rules-locked" : undefined}
                      aria-label={`Remove the rule “${sentence}”`}
                      className="nb-focus shrink-0 p-0.5 hover:bg-lime disabled:opacity-40"
                    >
                      <X size={16} aria-hidden />
                    </button>
                  ) : null}
                </li>
              );
            })}
          </ul>
        )}
      </section>
      {props.coverage.riskyTemplates > props.coverage.coveredTemplates ? (
        <section className="ds-warning space-y-1 px-2 py-1.5 text-xs font-semibold">
          <p>
            {formatCount(props.coverage.riskyTemplates - props.coverage.coveredTemplates)} more{" "}
            {props.coverage.riskyTemplates - props.coverage.coveredTemplates === 1 ? "kind of formula" : "kinds of formulas"} can show an error but no
            suggested rule tests {props.coverage.riskyTemplates - props.coverage.coveredTemplates === 1 ? "it" : "them"}. Add a rule for any you care about:
          </p>
          <p className="flex flex-wrap gap-1.5">
            {props.coverage.uncoveredExamples.map((key) => (
              <button key={key} type="button" onClick={() => props.onJump(key)} className="nb-focus underline" title={`Show ${key} in the grid`}>
                {cellTitle(view, key)}
              </button>
            ))}
          </p>
        </section>
      ) : null}
      <RuleBuilder key={view.sha256} view={view} rules={rules} selected={props.selected} busy={props.busy} onAdd={props.onAdd} />
    </div>
  );
}

type Kind = "noError" | "bound" | "monotonic" | "sum";

const KINDS: readonly { readonly kind: Kind; readonly label: string }[] = [
  { kind: "noError", label: "not show an error" },
  { kind: "bound", label: "not drop below" },
  { kind: "monotonic", label: "not decrease" },
  { kind: "sum", label: "equal the sum of" },
];

const ANY_INPUT = "";

function RuleBuilder({
  view,
  rules,
  selected,
  busy,
  onAdd,
}: {
  readonly view: WorkbookView;
  readonly rules: readonly RuleRow[];
  readonly selected: CellKey | undefined;
  readonly busy: boolean;
  readonly onAdd: (text: string) => Promise<CompiledRule | undefined>;
}) {
  // Every evaluated formula cell can be an output and every input can rise: both pickers search all of them.
  // Listed once per snapshot (a load or a re-check), not on every edit: a 300,000-formula sheet takes a moment.
  const snapshot = view.snapshot;
  const outputs = useMemo(
    () => [...view.formulaKeys()].filter((key) => view.cell(key)?.label !== "Unsupported"),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [snapshot],
  );
  const outputSet = useMemo(() => new Set(outputs), [outputs]);
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const inputs = useMemo(() => [...view.inputKeys()], [snapshot]);
  const firstSubject = rules.map((row) => (row.compiled.ok ? row.compiled.subjectKey : undefined)).find((key) => key !== undefined);
  const [output, setOutput] = useState<CellKey | "">(() => firstSubject ?? outputs[0] ?? "");
  const [input, setInput] = useState<string>(ANY_INPUT);
  const [kind, setKind] = useState<Kind>("noError");
  const [bound, setBound] = useState("0");
  const [range, setRange] = useState("");
  const [condition, setCondition] = useState<string>();
  const [message, setMessage] = useState<string>();
  const [pending, setPending] = useState(false);

  const operand = (key: CellKey): string => view.names.get(key) ?? cellOperand(key);
  const selectedOutput = selected !== undefined && selected !== output && outputSet.has(selected) ? selected : undefined;

  let body: string | undefined;
  let problem: string | undefined;
  switch (kind) {
    case "noError":
      body = "have no errors";
      break;
    case "bound":
      if (!/^-?\d+(?:\.\d+)?$/.test(bound.trim())) problem = "The lower bound must be a number.";
      else body = `be >= ${bound.trim()}`;
      break;
    case "monotonic":
      if (input === ANY_INPUT) problem = "Pick the input that rises.";
      else body = `be non-decreasing in ${operand(input as CellKey)}`;
      break;
    case "sum": {
      const trimmed = range.trim();
      const bang = trimmed.lastIndexOf("!");
      const sheet = bang >= 0 ? trimmed.slice(0, bang).replace(/^'(.*)'$/, "$1").replace(/''/g, "'") : output === "" ? "" : splitKey(output).sheet;
      const keys = expandRange(bang >= 0 ? trimmed.slice(bang + 1) : trimmed)
        .map((address): CellKey => `${sheet}!${address.toUpperCase()}`)
        .filter((key) => view.cell(key) !== undefined);
      if (trimmed === "") problem = "Type the range to add up, such as B3:B6.";
      else if (keys.length === 0) problem = `No cell in ${trimmed} holds a value.`;
      else body = `equal the sum of ${keys.map(operand).join(", ")}`;
      break;
    }
  }
  if (output === "") problem = "This workbook has no formula cell to guard.";
  const trimmedCondition = condition?.trim() ?? "";
  const text = body === undefined || output === "" ? undefined : `${trimmedCondition === "" ? "" : `WHEN ${trimmedCondition} `}THE ${operand(output)} SHALL ${body}`;

  const submit = async () => {
    if (text === undefined || problem !== undefined) return;
    setPending(true);
    setMessage(undefined);
    try {
      const compiled = await onAdd(text);
      if (compiled === undefined) setMessage("The worker is not available.");
      else if (!compiled.ok) setMessage(`${compiled.error.message} (character ${compiled.error.offset + 1})`);
      else setCondition(undefined);
    } catch (error) {
      setMessage(error instanceof Error ? error.message : String(error));
    } finally {
      setPending(false);
    }
  };

  return (
    <form
      className="nb space-y-2.5 bg-paper p-3"
      onSubmit={(event) => {
        event.preventDefault();
        void submit();
      }}
    >
      <p className="ds-display text-sm">New rule</p>

      <div className="flex flex-wrap items-center gap-1.5 text-sm font-semibold">
        <span>When</span>
        {kind === "monotonic" ? (
          <CellPicker
            view={view}
            label="Input"
            candidates={inputs}
            value={input === ANY_INPUT ? "" : (input as CellKey)}
            onChange={(key) => setInput(key)}
            placeholder="Search inputs"
            className="w-48"
          />
        ) : (
          <span
            aria-describedby="input-fixed"
            title="The audit varies every input that feeds the output."
            className={`${FIELD} inline-flex items-center border-dashed text-pencil`}
          >
            any input
          </span>
        )}
        <span>{kind === "monotonic" ? "rises," : "changes,"}</span>
      </div>
      {kind !== "monotonic" ? (
        <p id="input-fixed" className="-mt-1 text-[11px] text-pencil">
          The input is fixed to “any input” for this kind of rule: the audit varies every input that feeds the output. Pick “not
          decrease” to choose one.
        </p>
      ) : null}

      <div className="flex flex-wrap items-center gap-1.5 text-sm font-semibold">
        <CellPicker view={view} label="Output" candidates={outputs} value={output} onChange={setOutput} placeholder="Search formulas" className="w-52" />
        {selectedOutput !== undefined ? (
          <button type="button" onClick={() => setOutput(selectedOutput)} className={BUTTON_SMALL} title="Use the cell selected in the grid">
            Use {splitKey(selectedOutput).address}
          </button>
        ) : null}
        <span>shall</span>
        <select
          aria-label="Condition"
          value={kind}
          onChange={(event) => {
            const next = event.target.value as Kind;
            setKind(next);
            if (next === "monotonic" && input === ANY_INPUT && inputs[0] !== undefined) setInput(inputs[0]);
          }}
          className={FIELD}
        >
          {KINDS.map((option) => (
            <option key={option.kind} value={option.kind}>
              {option.label}
            </option>
          ))}
        </select>
        {kind === "bound" ? (
          <input aria-label="Lower bound" value={bound} onChange={(event) => setBound(event.target.value)} inputMode="decimal" className={`${FIELD} w-20 tabular-nums`} />
        ) : null}
        {kind === "sum" ? (
          <input aria-label="Range" value={range} onChange={(event) => setRange(event.target.value)} placeholder="B3:B6" className={`${FIELD} w-28 tabular-nums`} />
        ) : null}
      </div>

      {condition === undefined ? (
        <button type="button" onClick={() => setCondition("")} className={BUTTON_SMALL}>
          <Plus size={12} aria-hidden /> Only if…
        </button>
      ) : (
        <div className="flex items-center gap-1.5 text-sm font-semibold">
          <span>Only if</span>
          <input
            aria-label="Only if"
            value={condition}
            onChange={(event) => setCondition(event.target.value)}
            placeholder="MonthlyBurn > 0"
            className={`${FIELD} flex-1`}
          />
          <button type="button" onClick={() => setCondition(undefined)} aria-label="Remove the condition" className="nb-focus p-0.5 hover:bg-lime">
            <X size={14} aria-hidden />
          </button>
        </div>
      )}

      <div className="flex items-center gap-3">
        <button type="submit" disabled={busy || pending || problem !== undefined || text === undefined} className={BUTTON_PRIMARY}>
          <Plus size={14} aria-hidden />
          Add rule
        </button>
        {problem !== undefined ? (
          <span className="text-xs text-pencil">{problem}</span>
        ) : busy ? (
          <span className="text-xs text-pencil">Wait for the current task to finish.</span>
        ) : pending ? (
          <span className="text-xs text-pencil">Checking the rule…</span>
        ) : null}
      </div>
      {message !== undefined ? (
        <p role="alert" className="text-xs font-bold">
          Not added: {message}
        </p>
      ) : null}
    </form>
  );
}
