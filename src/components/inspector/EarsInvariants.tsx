"use client";

import { Check, Plus, X } from "lucide-react";
import { useState } from "react";
import type { CellKey } from "@/core/contracts";
import type { CompiledRule, RuleOutcome } from "@/worker/protocol";
import { cellOperand, expandRange, formatCount, splitKey } from "../format";
import type { FuzzResult, RuleRow, WorkbookView } from "../types";
import Section, { BUTTON_SECONDARY, FIELD } from "./Section";

type AssertionKind = "noError" | "bound" | "monotonic" | "sum";

const ASSERTIONS: readonly { readonly kind: AssertionKind; readonly label: string }[] = [
  { kind: "noError", label: "SHALL NOT error" },
  { kind: "bound", label: "SHALL remain >=" },
  { kind: "monotonic", label: "SHALL NOT decrease in" },
  { kind: "sum", label: "SHALL equal sum of" },
];

interface Props {
  readonly view: WorkbookView | undefined;
  readonly rules: readonly RuleRow[];
  readonly result: FuzzResult | undefined;
  readonly selected: CellKey | undefined;
  readonly busy: boolean;
  readonly focusedRuleId: string | undefined;
  readonly onAdd: (text: string) => Promise<CompiledRule | undefined>;
  readonly onToggle: (id: string) => void;
  readonly onRemove: (id: string) => void;
  readonly onFocusFailure: (ruleId: string) => void;
}

function OutcomeTag({
  outcome,
  focused,
  timeLimitMs,
  onFocus,
}: {
  readonly outcome: RuleOutcome;
  readonly focused: boolean;
  readonly timeLimitMs: number;
  readonly onFocus: () => void;
}) {
  switch (outcome.kind) {
    case "passed":
      return (
        <span className="inline-flex items-center gap-1 text-xs">
          <Check size={12} aria-hidden /> Passed · {formatCount(outcome.runsCompleted)} runs
        </span>
      );
    case "failed":
      return (
        <button
          type="button"
          onClick={onFocus}
          className={`text-xs font-semibold text-red-ink underline-offset-2 hover:underline focus-visible:outline-2 focus-visible:outline-ink ${focused ? "underline" : ""}`}
        >
          Failed at run {formatCount(outcome.failure.numRuns)}
          {outcome.shrinkInterrupted ? " · shrink cut short" : ""}
        </button>
      );
    case "interrupted":
      return (
        <span className="text-xs text-pencil">
          Interrupted at the {formatCount(timeLimitMs)} ms limit after {formatCount(outcome.runsCompleted)} runs; not a pass
        </span>
      );
    case "rejected":
      return (
        <span className="text-xs text-pencil">
          Not fuzzed ({outcome.code}): {outcome.message}
        </span>
      );
    case "skipped":
      return <span className="text-xs text-pencil">Not fuzzed: {outcome.message}</span>;
  }
}

export default function EarsInvariants(props: Props) {
  const { view, rules, result } = props;
  const enabled = rules.filter((row) => row.enabled && row.compiled.ok).length;
  return (
    <Section number="02" title="EARS Invariants" meta={view === undefined ? undefined : `${enabled} of ${rules.length} on`}>
      {view === undefined ? (
        <p className="text-sm text-pencil">Rules are inferred from the workbook on load. Add your own below.</p>
      ) : (
        <>
          {rules.length === 0 ? (
            <p className="mb-2 text-sm text-pencil">
              No rule could be inferred: no formula that divides or calls an error-prone function is fed by a detected
              input. Add one below.
            </p>
          ) : (
            <ul className="mb-3 space-y-1.5">
              {rules.map((row) => {
                const outcome = result?.outcomes.find((candidate) => candidate.ruleId === row.spec.id);
                const failed = outcome?.kind === "failed";
                return (
                  <li key={row.spec.id} className="flex items-start gap-2 text-sm">
                    <input
                      type="checkbox"
                      checked={row.enabled}
                      disabled={props.busy || !row.compiled.ok}
                      onChange={() => props.onToggle(row.spec.id)}
                      aria-label={`Fuzz rule ${row.spec.id}`}
                      className="mt-1 accent-ink"
                    />
                    <div className={`min-w-0 flex-1 ${row.enabled ? "" : "text-pencil"}`}>
                      <div className="flex items-baseline gap-1.5">
                        <span className={`text-xs font-semibold tabular-nums ${failed ? "text-red-ink" : "text-pencil"}`}>
                          {row.spec.id}
                        </span>
                        <span className={`break-words ${failed ? "text-red-ink" : ""}`}>
                          {row.compiled.ok ? row.compiled.canonical : row.spec.text}
                        </span>
                      </div>
                      {row.spec.basis !== undefined ? <p className="text-xs text-pencil">Inferred: {row.spec.basis}</p> : null}
                      {!row.compiled.ok ? <p className="text-xs text-ink">Does not compile: {row.compiled.error.message}</p> : null}
                      {outcome !== undefined && result !== undefined ? (
                        <OutcomeTag
                          outcome={outcome}
                          focused={props.focusedRuleId === row.spec.id}
                          timeLimitMs={result.timeLimitMs}
                          onFocus={() => props.onFocusFailure(row.spec.id)}
                        />
                      ) : null}
                    </div>
                    {row.spec.origin === "analyst" ? (
                      <button
                        type="button"
                        onClick={() => props.onRemove(row.spec.id)}
                        disabled={props.busy}
                        aria-label={`Remove rule ${row.spec.id}`}
                        className="h-6 shrink-0 px-1 text-pencil hover:text-ink focus-visible:outline-2 focus-visible:outline-ink disabled:opacity-50"
                      >
                        <X size={14} aria-hidden />
                      </button>
                    ) : null}
                  </li>
                );
              })}
            </ul>
          )}
          <RuleBuilder key={view.model.sha256} view={view} selected={props.selected} busy={props.busy} onAdd={props.onAdd} />
        </>
      )}
    </Section>
  );
}

function RuleBuilder({
  view,
  selected,
  busy,
  onAdd,
}: {
  readonly view: WorkbookView;
  readonly selected: CellKey | undefined;
  readonly busy: boolean;
  readonly onAdd: (text: string) => Promise<CompiledRule | undefined>;
}) {
  const [when, setWhen] = useState("");
  const [subject, setSubject] = useState("");
  const [kind, setKind] = useState<AssertionKind>("noError");
  const [bound, setBound] = useState("0");
  const [varied, setVaried] = useState<string>(view.inputs[0]?.key ?? "");
  const [range, setRange] = useState("");
  const [message, setMessage] = useState<string>();
  const [pending, setPending] = useState(false);

  const operandFor = (key: CellKey): string => view.names.get(key) ?? cellOperand(key);
  const selectedText = selected === undefined ? undefined : operandFor(selected);

  let body: string | undefined;
  let problem: string | undefined;
  switch (kind) {
    case "noError":
      body = "have no errors";
      break;
    case "bound":
      if (!/^-?\d+(?:\.\d+)?$/.test(bound.trim())) problem = "The bound must be a number.";
      else body = `be >= ${bound.trim()}`;
      break;
    case "monotonic": {
      if (varied === "") problem = "This workbook has no detected input to vary.";
      else body = `be non-decreasing in ${operandFor(varied as CellKey)}`;
      break;
    }
    case "sum": {
      const trimmed = range.trim();
      const bang = trimmed.lastIndexOf("!");
      const fallbackSheet = selected === undefined ? view.model.sheets[0]?.name : splitKey(selected).sheet;
      const sheet = bang >= 0 ? trimmed.slice(0, bang).replace(/^'(.*)'$/, "$1").replace(/''/g, "'") : fallbackSheet;
      const addresses = expandRange(bang >= 0 ? trimmed.slice(bang + 1) : trimmed);
      const keys = addresses.map((address): CellKey => `${sheet ?? ""}!${address.toUpperCase()}`).filter((key) => view.cells.has(key));
      if (trimmed === "") problem = "Enter a range such as B3:B6.";
      else if (addresses.length === 0) problem = "The range is not an A1 range.";
      else if (keys.length === 0) problem = `No cell in ${trimmed} holds a value.`;
      else body = `equal the sum of ${keys.map(operandFor).join(", ")}`;
      break;
    }
  }
  const subjectText = subject.trim();
  if (subjectText === "" && problem === undefined) problem = "Pick a subject cell.";
  const text = body === undefined ? undefined : `${when.trim() === "" ? "" : `WHEN ${when.trim()} `}THE ${subjectText || "…"} SHALL ${body}`;

  const submit = async () => {
    if (text === undefined || problem !== undefined) return;
    setPending(true);
    setMessage(undefined);
    try {
      const compiled = await onAdd(text);
      if (compiled === undefined) setMessage("The worker is not available.");
      else if (!compiled.ok) setMessage(`${compiled.error.message} (at character ${compiled.error.offset + 1})`);
      else setWhen("");
    } catch (error) {
      setMessage(error instanceof Error ? error.message : String(error));
    } finally {
      setPending(false);
    }
  };

  return (
    <details className="border-t border-rule pt-2">
      <summary className="cursor-pointer text-sm font-semibold select-none">Add rule</summary>
      <div className="mt-2 grid grid-cols-[4.5rem_1fr] items-center gap-x-2 gap-y-1.5 text-sm">
        <label htmlFor="ears-when" className="ds-condensed text-xs text-pencil">
          When
        </label>
        <input
          id="ears-when"
          value={when}
          onChange={(event) => setWhen(event.target.value)}
          placeholder="optional, e.g. MonthlyBurn > 0"
          className={FIELD}
        />
        <label htmlFor="ears-subject" className="ds-condensed text-xs text-pencil">
          The
        </label>
        <div className="flex min-w-0 gap-1.5">
          <input
            id="ears-subject"
            value={subject}
            onChange={(event) => setSubject(event.target.value)}
            placeholder="defined name or Sheet!A1"
            className={`${FIELD} flex-1`}
          />
          <button
            type="button"
            disabled={selectedText === undefined}
            onClick={() => selectedText !== undefined && setSubject(selectedText)}
            className={BUTTON_SECONDARY}
            title="Use the cell selected in the grid"
          >
            {selectedText === undefined ? "Selected" : `Use ${selected === undefined ? "" : splitKey(selected).address}`}
          </button>
        </div>
        <label htmlFor="ears-kind" className="ds-condensed text-xs text-pencil">
          Shall
        </label>
        <div className="flex min-w-0 gap-1.5">
          <select
            id="ears-kind"
            value={kind}
            onChange={(event) => setKind(event.target.value as AssertionKind)}
            className={`${FIELD} ${kind === "noError" ? "flex-1" : "w-40 shrink-0"}`}
          >
            {ASSERTIONS.map((assertion) => (
              <option key={assertion.kind} value={assertion.kind}>
                {assertion.label}
              </option>
            ))}
          </select>
          {kind === "bound" ? (
            <input
              aria-label="Lower bound"
              value={bound}
              onChange={(event) => setBound(event.target.value)}
              inputMode="decimal"
              className={`${FIELD} w-20 tabular-nums`}
            />
          ) : null}
          {kind === "monotonic" ? (
            <select aria-label="Input to vary" value={varied} onChange={(event) => setVaried(event.target.value)} className={`${FIELD} flex-1`}>
              {view.inputs.map((input) => (
                <option key={input.key} value={input.key}>
                  {input.label === "" ? input.key : `${input.label} (${input.key})`}
                </option>
              ))}
            </select>
          ) : null}
          {kind === "sum" ? (
            <input
              aria-label="Range to sum"
              value={range}
              onChange={(event) => setRange(event.target.value)}
              placeholder="B3:B6"
              className={`${FIELD} flex-1`}
            />
          ) : null}
        </div>
      </div>
      <p className="mt-2 border-l-2 border-rule pl-2 text-xs break-words">
        <span className="text-pencil">EARS </span>
        {text ?? "…"}
      </p>
      {problem !== undefined ? <p className="mt-1 text-xs text-pencil">{problem}</p> : null}
      {message !== undefined ? (
        <p role="alert" className="mt-1 text-xs font-semibold text-ink">
          Not added: {message}
        </p>
      ) : null}
      <button
        type="button"
        onClick={() => void submit()}
        disabled={busy || pending || problem !== undefined || text === undefined}
        className={`${BUTTON_SECONDARY} mt-2`}
      >
        <Plus size={14} aria-hidden />
        Add rule
      </button>
    </details>
  );
}
