"use client";

import { Check, Download, Minus, ShieldCheck, TriangleAlert, X } from "lucide-react";
import type { CellKey, VerificationReceipt } from "@/core/contracts";
import type { PatchCandidate } from "@/worker/protocol";
import { formatCount, formatMs } from "../format";
import { cellTitle } from "../labels";
import type { ExportState, FuzzResult, PatchCoverage, VerifyState, WorkbookView } from "../types";
import { BUTTON_PRIMARY, BUTTON_SECONDARY, HEADING } from "./ui";

interface Props {
  readonly view: WorkbookView;
  readonly result: FuzzResult | undefined;
  readonly candidate: PatchCandidate | undefined;
  readonly verifications: ReadonlyMap<string, VerifyState>;
  readonly coverage: PatchCoverage | undefined;
  readonly exportState: ExportState | undefined;
  readonly busy: boolean;
  readonly onPickSubject: (subjectKey: CellKey) => void;
  /** Scrolls the grid to a cell and marks it in red ink. */
  readonly onJump: (key: CellKey) => void;
  readonly onVerify: (candidate: PatchCandidate) => void;
  readonly onExport: () => void;
}

function short(hash: string | undefined): string {
  return hash === undefined ? "none" : `${hash.slice(0, 10)}…${hash.slice(-6)}`;
}

type Proof = "passed" | "failed" | "not reached";

/** The Preservation_Property report names the patch and the changed cells (see patch-verifier.ts). */
function proofs(receipt: VerificationReceipt): { readonly fix: Proof; readonly preservation: Proof } {
  if (receipt.passed) return { fix: "passed", preservation: "passed" };
  const preservationFailed = receipt.remainingFailure?.errorMessage?.startsWith(`Patch ${receipt.patchId} changes`) === true;
  return preservationFailed ? { fix: "passed", preservation: "failed" } : { fix: "failed", preservation: "not reached" };
}

function ProofRow({ status, title, detail }: { readonly status: Proof; readonly title: string; readonly detail: string }) {
  const icon = status === "passed" ? <Check size={14} aria-hidden /> : status === "failed" ? <X size={14} aria-hidden /> : <Minus size={14} aria-hidden />;
  return (
    <li className="flex items-start gap-2">
      <span
        className={`flex size-5 shrink-0 items-center justify-center border-2 border-ink ${
          status === "passed" ? "bg-lime" : status === "failed" ? "bg-red-ink text-paper" : "bg-paper"
        }`}
      >
        {icon}
      </span>
      <span>
        <span className="font-bold">{title}</span> <span className="text-pencil">{detail}</span>
      </span>
    </li>
  );
}

/** Formula text with line-break opportunities after commas, operators, and parentheses. */
function Breakable({ text }: { readonly text: string }) {
  const parts: string[] = [];
  let current = "";
  for (const ch of text) {
    current += ch;
    if (",(/*+-=<>".includes(ch)) {
      parts.push(current);
      current = "";
    }
  }
  if (current !== "") parts.push(current);
  return (
    <>
      {parts.map((part, i) => (
        <span key={i}>
          {part}
          {i < parts.length - 1 ? <wbr /> : null}
        </span>
      ))}
    </>
  );
}

/** The guarded formula with the parts the guard adds marked in lime. */
function GuardedFormula({ before, after }: { readonly before: string; readonly after: string }) {
  const at = after.indexOf(before);
  if (at < 0) return <Breakable text={`=${after}`} />;
  return (
    <>
      =
      <mark className="bg-lime text-ink">
        <Breakable text={after.slice(0, at)} />
      </mark>
      <Breakable text={before} />
      <mark className="bg-lime text-ink">
        <Breakable text={after.slice(at + before.length)} />
      </mark>
    </>
  );
}

type CandidateStatus = "verified" | "running" | "not verified" | "ready" | "no guard";

function statusOf(candidate: PatchCandidate, verifications: ReadonlyMap<string, VerifyState>): CandidateStatus {
  if (candidate.patch === undefined) return "no guard";
  const state = verifications.get(candidate.patch.patchId);
  if (state?.status === "running") return "running";
  if (state?.status === "done") return state.receipt.passed ? "verified" : "not verified";
  if (state?.status === "error") return "not verified";
  return "ready";
}

const STATUS_TEXT: Readonly<Record<CandidateStatus, string>> = {
  verified: "verified",
  running: "verifying",
  "not verified": "not verified",
  ready: "guard ready",
  "no guard": "no guard",
};

/** Patched X of Y, the badge, the broken cells, and the one export button for the workbook. */
function Coverage(props: Props & { readonly coverage: PatchCoverage }) {
  const { view, result, coverage, exportState, verifications, candidate: active } = props;
  const candidates = result?.candidates ?? [];
  const complete = coverage.failures > 0 && coverage.patched === coverage.failures;
  const exportable = coverage.verifiedPatchIds.length > 0;
  const remaining = coverage.failures - coverage.patched;
  const base = view.fileName.replace(/\.xlsx$/i, "");
  return (
    <section className="space-y-2.5" aria-label="Patch coverage">
      <div className="flex flex-wrap items-center gap-2">
        <p className="ds-display text-lg tabular-nums">
          Patched {coverage.patched} of {coverage.failures} {coverage.failures === 1 ? "failure" : "failures"}
        </p>
        {complete ? (
          <span className="inline-flex items-center gap-1 border-2 border-ink bg-lime px-1.5 text-[11px] leading-5 font-bold uppercase">
            <Check size={12} aria-hidden /> All verified
          </span>
        ) : exportable ? (
          <span role="status" className="ds-warning inline-flex items-center gap-1 px-1.5 text-[11px] leading-5 font-bold uppercase">
            <TriangleAlert size={12} aria-hidden /> Partially patched
          </span>
        ) : null}
      </div>
      {!complete && exportable ? (
        <p className="ds-warning px-2 py-1.5 text-xs font-semibold">
          {remaining} {remaining === 1 ? "failure stays" : "failures stay"} unpatched ({coverage.unpatchedRuleIds.join(", ")}). The
          export is named {base}.partially-patched.xlsx, not .verified.xlsx.
        </p>
      ) : null}

      {candidates.length > 0 ? (
        <ul className="divide-y divide-grid border-y-2 border-ink">
          {candidates.map((entry) => {
            const status = statusOf(entry, verifications);
            const isActive = entry.subjectKey === active?.subjectKey;
            return (
              <li key={entry.subjectKey} className={`flex items-center gap-2 py-1.5 ${isActive ? "bg-red-wash" : ""}`}>
                <button
                  type="button"
                  onClick={() => props.onPickSubject(entry.subjectKey)}
                  title={`Show ${entry.subjectKey} and its fix`}
                  className="nb-focus min-w-0 flex-1 truncate text-left text-sm font-semibold text-red-ink hover:underline"
                >
                  {cellTitle(view, entry.subjectKey)}
                </button>
                <span className="shrink-0 text-[11px] text-pencil tabular-nums">{entry.ruleIds.join(", ")}</span>
                <span
                  className={`shrink-0 border-2 px-1 text-[10px] leading-4 font-bold uppercase ${
                    status === "verified" ? "border-ink bg-lime" : status === "no guard" || status === "not verified" ? "border-dashed border-ink" : "border-ink"
                  }`}
                >
                  {STATUS_TEXT[status]}
                </span>
              </li>
            );
          })}
        </ul>
      ) : null}

      <div className="flex flex-wrap items-center gap-3">
        <button
          type="button"
          onClick={props.onExport}
          disabled={props.busy || !exportable}
          title={exportable ? undefined : "Verify at least one fix first"}
          className={complete ? BUTTON_PRIMARY : BUTTON_SECONDARY}
        >
          <Download size={14} aria-hidden />
          {exportState?.status === "running" ? "Writing and re-auditing…" : complete ? "Download verified .xlsx" : "Download partially patched .xlsx"}
        </button>
      </div>

      {exportState?.status === "done" ? <ExportReport state={exportState} onJump={props.onJump} /> : null}
      {exportState?.status === "error" ? (
        <p role="alert" className="text-xs font-bold">
          Not exported ({exportState.code}): {exportState.message}
        </p>
      ) : null}
    </section>
  );
}

function ExportReport({ state, onJump }: { readonly state: Extract<ExportState, { status: "done" }>; readonly onJump: (key: CellKey) => void }) {
  const { coverage } = state;
  return (
    <div className={`space-y-1.5 border-2 p-2.5 text-xs ${state.fullyPatched ? "border-ink" : "ds-warning"}`}>
      <p className="font-bold text-ink">
        Downloaded {state.fileName} · {formatCount(state.byteLength)} bytes · {formatMs(state.elapsedMs)}
      </p>
      <p className="text-ink">
        Re-audited the downloaded file: {coverage.patched} of {coverage.failures} broken {coverage.failures === 1 ? "rule passes" : "rules pass"},{" "}
        {coverage.rulesChecked} {coverage.rulesChecked === 1 ? "rule" : "rules"} fuzzed with seed {coverage.seed} and {formatCount(coverage.numRuns)} runs each.
      </p>
      <p className="text-ink">
        Loaded values: {formatCount(coverage.preservedCells)} of {formatCount(coverage.formulaCells)} formula cells unchanged
        {coverage.fixedCells.length > 0 ? "; changed only where a rule broke as loaded:" : "."}
        {coverage.fixedCells.map((key) => (
          <button key={key} type="button" onClick={() => onJump(key)} className="nb-focus ml-1 underline">
            {key}
          </button>
        ))}
      </p>
      <p className="text-pencil" title={state.receipts[0]?.patchedSha256}>
        Patched SHA-256 {short(state.receipts[0]?.patchedSha256)}
      </p>
    </div>
  );
}

export default function PatchPanel(props: Props) {
  const { view, result, candidate, verifications, coverage } = props;
  const candidates = result?.candidates ?? [];
  const verification = candidate?.patch === undefined ? undefined : verifications.get(candidate.patch.patchId);

  if (coverage === undefined || coverage.failures === 0) {
    return <p className="text-sm font-semibold">{result === undefined ? "Nothing to patch yet." : "No rule broke, so there is nothing to patch."}</p>;
  }

  return (
    <div className="space-y-5">
      <Coverage {...props} coverage={coverage} />
      {candidate === undefined ? (
        <p className="text-sm font-semibold">{candidates.length > 0 ? "Pick a broken cell to see its fix." : ""}</p>
      ) : (
        <CandidateDetail {...props} candidate={candidate} verification={verification} view={view} />
      )}
    </div>
  );
}

function CandidateDetail(props: Props & { readonly candidate: PatchCandidate; readonly verification: VerifyState | undefined }) {
  const { view, candidate, verification } = props;
  const patch = candidate.patch;
  const title = (
    <button
      type="button"
      onClick={() => props.onJump(candidate.subjectKey)}
      title={`Show ${candidate.subjectKey} in the grid`}
      className="nb-focus text-left text-sm font-bold hover:underline"
    >
      <span className="text-red-ink">{cellTitle(view, candidate.subjectKey)}</span>
      <span className="text-pencil tabular-nums"> · {candidate.subjectKey}</span>
    </button>
  );

  if (patch === undefined) {
    return (
      <section className="space-y-2">
        {title}
        <div className="border-2 border-dashed border-ink p-3 text-sm">
          <p className="ds-condensed mb-1 text-[11px] font-bold">
            No guard · {candidate.ruleIds.length === 1 ? "rule" : "rules"} {candidate.ruleIds.join(", ")}
          </p>
          <p>{candidate.reason}</p>
        </div>
      </section>
    );
  }

  const receipt = verification?.status === "done" ? verification.receipt : undefined;
  const status = receipt === undefined ? undefined : proofs(receipt);
  return (
    <section className="space-y-4">
      {title}
      <div className="grid grid-cols-2 border-2 border-ink text-sm tabular-nums">
        <div className="min-w-0 border-r-2 border-ink">
          <p className="ds-condensed border-b-2 border-ink bg-red-wash px-2 py-1 text-[11px] font-bold text-red-ink">Original</p>
          <p className="px-2 py-2 break-words">
            <Breakable text={`=${patch.beforeFormula}`} />
          </p>
        </div>
        <div className="min-w-0">
          <p className="ds-condensed border-b-2 border-ink bg-lime px-2 py-1 text-[11px] font-bold">Guarded</p>
          <p className="px-2 py-2 font-semibold break-words">
            <GuardedFormula before={patch.beforeFormula} after={patch.afterFormula} />
          </p>
        </div>
      </div>
      <p className="text-xs text-pencil">{patch.rationale}</p>

      <div className="flex flex-wrap gap-3">
        {receipt?.passed === true ? (
          <span className="inline-flex h-10 items-center gap-1.5 border-2 border-ink bg-paper px-4 text-xs font-extrabold uppercase">
            <Check size={14} aria-hidden />
            Fix verified
          </span>
        ) : (
          <button type="button" onClick={() => props.onVerify(candidate)} disabled={props.busy} className={BUTTON_PRIMARY}>
            <ShieldCheck size={14} aria-hidden />
            {verification?.status === "running" ? "Verifying…" : "Verify fix"}
          </button>
        )}
      </div>

      {verification?.status === "error" ? (
        <p role="alert" className="text-xs font-bold">
          Not verified ({verification.code}): {verification.message}
        </p>
      ) : null}

      {receipt !== undefined && status !== undefined && verification?.status === "done" ? (
        <section className="space-y-2 text-xs">
          <h3 className={HEADING}>
            {receipt.passed ? "Verified" : "Not verified"} in {formatMs(verification.elapsedMs)} · seed {receipt.seed}
          </h3>
          <ul className="space-y-1.5">
            <ProofRow
              status={status.fix}
              title={status.fix === "passed" ? "Fix holds." : "Fix fails."}
              detail={`Every shrunk trigger replayed, then ${formatCount(receipt.numRuns)} fresh runs per rule with seed ${receipt.seed}.`}
            />
            <ProofRow
              status={status.preservation}
              title={
                status.preservation === "passed"
                  ? "Loaded values kept."
                  : status.preservation === "failed"
                    ? "Other cells change."
                    : "Side effects not checked."
              }
              detail={
                status.preservation === "not reached"
                  ? "Runs only after the fix holds."
                  : `The workbook as loaded and ${formatCount(verification.preservationRuns)} seeded inputs where the original passes give the same values.`
              }
            />
          </ul>
          {receipt.remainingFailure !== undefined ? (
            <p className="font-semibold text-red-ink">{receipt.remainingFailure.errorMessage ?? `Rule ${receipt.remainingFailure.ruleId} still breaks.`}</p>
          ) : null}
          <dl className="grid grid-cols-[7rem_1fr] gap-x-2 gap-y-0.5 tabular-nums">
            <dt className="text-pencil">Rules checked</dt>
            <dd className="font-semibold">{receipt.ruleIdsChecked.join(", ")}</dd>
            <dt className="text-pencil">Source SHA-256</dt>
            <dd className="font-semibold" title={receipt.sourceSha256}>
              {short(receipt.sourceSha256)}
            </dd>
            <dt className="text-pencil">Engines</dt>
            <dd>
              HyperFormula {receipt.engines.hyperformula} · ExcelJS {receipt.engines.exceljs} · fast-check {receipt.engines.fastCheck}
            </dd>
          </dl>
        </section>
      ) : null}
    </section>
  );
}
