"use client";

import { Check, Download, ListChecks, Minus, ShieldCheck, Square, Timer, TriangleAlert, X } from "lucide-react";
import type { ReactNode } from "react";
import type { CellKey, PatchProposal, VerificationReceipt } from "@/core/contracts";
import type { CutShort, PatchCandidate } from "@/worker/protocol";
import {
  cutShortText,
  type ExportReadiness,
  familyCoverageText,
  interruptedRuleText,
  isVerified,
  nameRules,
  ruleIdsText,
  verifyFailureText,
  withOriginRules,
} from "../audit-state";
import { omittedSentence } from "../download-gate";
import { formatCount, formatMs, formatScalar } from "../format";
import { DownloadAnyway, OmittedPartsList } from "../OmittedParts";
import { cellTitle } from "../labels";
import type { CheckingState, ExportState, FuzzResult, PatchCoverage, VerifyState } from "../types";
import type { WorkbookView } from "../workbook-view";
import { BUTTON_PRIMARY, BUTTON_SECONDARY, BUTTON_SMALL, HEADING } from "./ui";

interface Props {
  readonly view: WorkbookView;
  readonly result: FuzzResult | undefined;
  /** Why the last audit's fixes no longer apply (an edit or a rule change after it). */
  readonly staleText: string | undefined;
  readonly candidate: PatchCandidate | undefined;
  readonly verifications: ReadonlyMap<string, VerifyState>;
  /** Failing cells whose every broken rule a verified fix proves: never listed as waiting or still broken. */
  readonly fixedSubjects: ReadonlySet<CellKey>;
  readonly coverage: PatchCoverage | undefined;
  readonly exportState: ExportState | undefined;
  readonly readiness: ExportReadiness;
  readonly busy: boolean;
  /** What the disabled verify and download buttons are waiting for. */
  readonly busyReason: string | undefined;
  /** A rule's plain sentence, for engine text that names a rule by id. */
  readonly sentenceOf: (ruleId: string) => string | undefined;
  readonly onPickSubject: (subjectKey: CellKey) => void;
  /** Scrolls the grid to a cell and marks it. */
  readonly onJump: (key: CellKey) => void;
  readonly onVerify: (patchId: string) => void;
  readonly onCancelVerify: (patchId: string) => void;
  readonly onVerifyAll: () => void;
  /** Cells whose re-test the time limit (or Stop) cut off, in every verification so far (P1-2). */
  readonly cutShort: readonly CutShort[];
  /** "Keep checking" is running. */
  readonly checking: CheckingState | undefined;
  readonly onKeepChecking: () => void;
  readonly onStopChecking: () => void;
  /** Runs the audit again, with time for the rules its time limit stopped. */
  readonly onKeepAuditing: () => void;
  /** Download pressed: downloads at once, or asks "Download anyway" first when the copy omits parts (P0-1). */
  readonly onExport: () => void;
  readonly onCancelExport: () => void;
  /** True while the export waits for "Download anyway": the copy will not include `view.omittedParts`. */
  readonly confirmingExport: boolean;
  readonly onConfirmExport: () => void;
  readonly onDismissConfirm: () => void;
  /** The audit sign-off report (Pro), under the download, or on its own when no rule broke. */
  readonly report: ReactNode;
}

type Proof = "passed" | "failed" | "not reached";

/** The Preservation_Property report names the patch and the changed cells (see patch-verifier.ts). */
function proofs(receipt: VerificationReceipt): { readonly fix: Proof; readonly preservation: Proof } {
  if (receipt.passed) return { fix: "passed", preservation: "passed" };
  const preservationFailed = receipt.remainingFailure?.errorMessage?.includes(" changes ") === true && receipt.remainingFailure.errorMessage.startsWith("Patch ");
  return preservationFailed ? { fix: "passed", preservation: "failed" } : { fix: "failed", preservation: "not reached" };
}

function ProofRow({ status, title, detail }: { readonly status: Proof; readonly title: string; readonly detail: string }) {
  const icon = status === "passed" ? <Check size={14} aria-hidden /> : status === "failed" ? <X size={14} aria-hidden /> : <Minus size={14} aria-hidden />;
  return (
    <li className="flex items-start gap-2">
      <span
        className={`flex size-5 shrink-0 items-center justify-center border-2 ${
          status === "passed" ? "border-cool bg-cool text-paper" : status === "failed" ? "border-ink bg-red-ink text-paper" : "border-ink bg-paper"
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

/** The fixed formula with the parts the fix adds marked in lime. */
function FixedFormula({ before, after }: { readonly before: string; readonly after: string }) {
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

type CandidateStatus = "verified" | "running" | "not verified" | "ready" | "no fix";

/** The fix of a candidate that holds a passing receipt: the family fix, or its single-cell form. */
function verifiedOf(candidate: PatchCandidate, verifications: ReadonlyMap<string, VerifyState>): PatchProposal | undefined {
  return [candidate.patch, candidate.singlePatch].find((patch) => patch !== undefined && isVerified(verifications.get(patch.patchId)));
}

function statusOf(candidate: PatchCandidate, verifications: ReadonlyMap<string, VerifyState>): CandidateStatus {
  if (candidate.patch === undefined) return "no fix";
  if (verifiedOf(candidate, verifications) !== undefined) return "verified";
  const states = [candidate.patch, candidate.singlePatch].map((patch) => (patch === undefined ? undefined : verifications.get(patch.patchId)));
  if (states.some((state) => state?.status === "running")) return "running";
  if (states.some((state) => state !== undefined)) return "not verified";
  return "ready";
}

const STATUS_TEXT: Readonly<Record<CandidateStatus, string>> = {
  verified: "fixed",
  running: "verifying",
  "not verified": "not verified",
  ready: "fix ready",
  "no fix": "no automatic fix",
};

function TechnicalDetails({ children }: { readonly children: ReactNode }) {
  return (
    <details className="text-xs">
      <summary className={`${HEADING} cursor-pointer select-none`}>Technical details</summary>
      <dl className="mt-1.5 grid grid-cols-[8rem_1fr] gap-x-2 gap-y-0.5 tabular-nums">{children}</dl>
    </details>
  );
}

/** "every copy in Employees!N5:N3009 (3,000 cells, 6 blocks)" */
function familyPhrase(candidate: PatchCandidate): string {
  const family = candidate.family;
  if (family === undefined || family.cells <= 1) return "";
  const blocks = family.blocks !== undefined && family.blocks > 1 ? `, ${family.blocks} blocks` : "";
  return `${formatCount(family.cells)} copies of this formula in ${family.range}${blocks}`;
}

/**
 * What the time limit left unfinished, and the button that goes on with it
 * (P1-2): re-tests of cells other fixes may already cover, and fixes whose
 * own verification stopped. Nothing here counts as fixed or as broken.
 */
function TimeLimitNotice(props: Props) {
  const { view, checking, verifications } = props;
  const nameOf = (key: CellKey): string => `${cellTitle(view, key)} (${key})`;
  const lines = cutShortText(
    props.cutShort.filter((cut) => !props.fixedSubjects.has(cut.subject)),
    nameOf,
  );
  const stopped = (props.result?.candidates ?? []).flatMap((entry) => {
    const states = [entry.patch, entry.singlePatch].map((patch) => (patch === undefined ? undefined : verifications.get(patch.patchId)));
    if (verifiedOf(entry, verifications) !== undefined) return [];
    const state = states.find((candidate) => candidate?.status === "error" && candidate.code === "INTERRUPTED");
    return state?.status === "error" ? [`${nameOf(entry.subjectKey)}: ${state.message}`] : [];
  });
  if (lines.length + stopped.length === 0 && checking === undefined) return null;
  return (
    <div className="ds-warning space-y-1.5 px-2 py-1.5 text-xs font-semibold" data-testid="time-limit">
      {[...lines, ...stopped].map((line) => (
        <p key={line}>{line}</p>
      ))}
      {checking === undefined ? (
        <button type="button" onClick={props.onKeepChecking} disabled={props.busy} aria-describedby={props.busy ? "patch-busy" : undefined} className={BUTTON_SECONDARY}>
          <Timer size={14} aria-hidden />
          Keep checking
        </button>
      ) : (
        <div className="flex flex-wrap items-center gap-2">
          <span role="status">{checking.stage?.stage ?? "Checking more inputs"}</span>
          <button type="button" onClick={props.onStopChecking} disabled={checking.cancelling === true} className={BUTTON_SMALL}>
            <Square size={10} aria-hidden /> {checking.cancelling === true ? "Stopping" : "Stop"}
          </button>
        </div>
      )}
    </div>
  );
}

/** Rules the audit's own time limit stopped before enough tests ran: not a pass, and not a problem found. */
function UnfinishedRules(props: Props) {
  const { result } = props;
  const rows = (result?.outcomes ?? []).flatMap((outcome) => (outcome.kind === "interrupted" ? [outcome] : []));
  if (result === undefined || rows.length === 0) return null;
  return (
    <div className="ds-warning space-y-1.5 px-2 py-1.5 text-xs font-semibold" data-testid="unfinished-rules">
      {rows.map((outcome) => (
        <p key={outcome.ruleId}>
          {interruptedRuleText(outcome.runsCompleted, result.numRuns)}: “{props.sentenceOf(outcome.ruleId) ?? outcome.ruleId}”. This is not a pass.
        </p>
      ))}
      <button type="button" onClick={props.onKeepAuditing} disabled={props.busy} className={BUTTON_SECONDARY}>
        <Timer size={14} aria-hidden />
        Keep checking {rows.length === 1 ? "this rule" : "these rules"}
      </button>
      <p className="text-pencil">This runs the stress test again without that time limit and clears the fixes verified so far.</p>
    </div>
  );
}

/** Fixed X of Y, the verdict badge, the broken cells, Verify all, and the one export button for the workbook. */
function Coverage(props: Props & { readonly coverage: PatchCoverage }) {
  const { view, result, coverage, exportState, verifications, readiness, candidate: active } = props;
  const candidates = result?.candidates ?? [];
  const base = view.fileName.replace(/\.xlsx$/i, "");
  const toVerify = candidates.filter((entry) => {
    const status = statusOf(entry, verifications);
    return status === "ready" || status === "not verified";
  }).length;
  const badge =
    coverage.verdict === "verified" ? (
      <span className="inline-flex items-center gap-1 border-2 border-cool bg-cool px-1.5 text-[11px] leading-5 font-bold text-paper uppercase">
        <Check size={12} aria-hidden /> All verified
      </span>
    ) : coverage.verdict === "patched" ? (
      <span className="ds-warning inline-flex items-center gap-1 px-1.5 text-[11px] leading-5 font-bold uppercase">
        <TriangleAlert size={12} aria-hidden /> Parity warning
      </span>
    ) : coverage.verdict === "partial" ? (
      <span className="ds-warning inline-flex items-center gap-1 px-1.5 text-[11px] leading-5 font-bold uppercase">
        <TriangleAlert size={12} aria-hidden /> Partially patched
      </span>
    ) : null;
  const fileName =
    coverage.verdict === "verified" ? `${base}.verified.xlsx` : coverage.verdict === "patched" ? `${base}.patched.xlsx` : `${base}.partially-patched.xlsx`;
  const remaining = coverage.failures - coverage.patched;
  const running = exportState?.status === "running" ? exportState : undefined;
  return (
    <section className="space-y-2.5" aria-label="Patch coverage">
      <div className="flex flex-wrap items-center gap-2">
        <p className="ds-display text-lg tabular-nums">
          Fixed {coverage.patched} of {coverage.failures} {coverage.failures === 1 ? "problem" : "problems"}
        </p>
        {badge}
      </div>
      {coverage.familyCells > coverage.verifiedPatchIds.length ? (
        <p className="text-xs font-semibold text-cool">{familyCoverageText(coverage)}: every copy of a fixed formula gets the same guard.</p>
      ) : null}
      {coverage.verdict === "partial" || coverage.verdict === "patched" ? (
        <div className="ds-warning space-y-1 px-2 py-1.5 text-xs font-semibold">
          {remaining > 0 ? (
            <p>
              {remaining} {remaining === 1 ? "broken rule has" : "broken rules have"} no verified fix of {remaining === 1 ? "its" : "their"} own:{" "}
              {coverage.unpatchedRuleIds.map((ruleId) => `“${props.sentenceOf(ruleId) ?? ruleId}”`).join(", ")}.
            </p>
          ) : null}
          {coverage.uncoveredFamilies.map((family) => (
            <p key={family.range}>
              {familyCoverageText({ familyCells: family.cells, patchedFamilyCells: family.patched })} in {family.range}: the other copies of this
              formula still break the same way.
            </p>
          ))}
          {coverage.parityWarnings.map((warning) => (
            <p key={warning.cell}>{warning.message}</p>
          ))}
          <p>The download is named {fileName}, not .verified.xlsx.</p>
        </div>
      ) : null}

      <TimeLimitNotice {...props} />
      <UnfinishedRules {...props} />

      {candidates.length > 0 ? (
        <ul className="divide-y divide-grid border-y-2 border-ink">
          {candidates.map((entry) => {
            const status = statusOf(entry, verifications);
            const isActive = active !== undefined && entry.subjects.includes(active.subjectKey);
            const fixed = status === "verified";
            return (
              <li key={`${entry.subjectKey}:${entry.patch?.patchId ?? "none"}`} className={`flex items-center gap-2 py-1.5 ${isActive ? (fixed ? "bg-cool-wash" : "bg-red-wash") : ""}`}>
                <button
                  type="button"
                  onClick={() => props.onPickSubject(entry.subjectKey)}
                  title={`Show ${entry.subjectKey} and its fix`}
                  className={`nb-focus min-w-0 flex-1 truncate text-left text-sm font-semibold hover:underline ${fixed ? "text-cool" : "text-red-ink"}`}
                >
                  {fixed ? <Check size={12} className="mr-1 inline-block" aria-hidden /> : null}
                  {cellTitle(view, entry.subjectKey)}
                  {entry.subjects.length > 1 ? <span className="text-pencil"> +{entry.subjects.length - 1}</span> : null}
                  {entry.followUpOf !== undefined ? (
                    <span className="ml-1 text-[11px] font-normal text-pencil" title="Proposed after another fix verified: this cell still broke for a second reason.">
                      second fix
                    </span>
                  ) : null}
                </button>
                {entry.patch?.siblings !== undefined ? (
                  <span className="shrink-0 text-[11px] text-pencil tabular-nums" title={familyPhrase(entry)}>
                    all {formatCount(entry.patch.siblings.length + 1)} copies
                  </span>
                ) : null}
                <span
                  className={`shrink-0 border-2 px-1 text-[10px] leading-4 font-bold uppercase ${
                    fixed ? "border-cool bg-cool text-paper" : status === "no fix" || status === "not verified" ? "border-dashed border-ink" : "border-ink"
                  }`}
                >
                  {STATUS_TEXT[status]}
                </span>
              </li>
            );
          })}
        </ul>
      ) : null}

      {/* P0-1: what the download leaves out, named before the button is pressed. */}
      {props.confirmingExport ? null : <OmittedPartsList parts={view.omittedParts} id="export-omitted" />}
      <div className="flex flex-wrap items-center gap-3">
        {toVerify > 0 ? (
          <button type="button" onClick={props.onVerifyAll} disabled={props.busy} aria-describedby={props.busy ? "patch-busy" : undefined} className={BUTTON_SECONDARY}>
            <ListChecks size={14} aria-hidden />
            Verify all ({toVerify})
          </button>
        ) : null}
        <button
          type="button"
          onClick={props.onExport}
          disabled={props.busy || !readiness.ready || props.confirmingExport}
          aria-describedby={
            !readiness.ready ? "export-blocked" : props.busy ? "patch-busy" : view.omittedParts.length > 0 && !props.confirmingExport ? "export-omitted" : undefined
          }
          className={coverage.verdict === "verified" ? BUTTON_PRIMARY : BUTTON_SECONDARY}
        >
          <Download size={14} aria-hidden />
          {running !== undefined
            ? "Writing and re-checking…"
            : coverage.verdict === "verified"
              ? "Download verified .xlsx"
              : coverage.verdict === "patched"
                ? "Download patched .xlsx"
                : "Download partially patched .xlsx"}
        </button>
        {running !== undefined ? (
          <button type="button" onClick={props.onCancelExport} disabled={running.cancelling === true} className={BUTTON_SMALL}>
            <Square size={10} aria-hidden /> {running.cancelling === true ? "Stopping" : "Stop"}
          </button>
        ) : null}
      </div>
      {props.confirmingExport ? (
        <DownloadAnyway
          parts={view.omittedParts}
          what={fileName}
          onConfirm={props.onConfirmExport}
          onCancel={props.onDismissConfirm}
          busyReason={props.busy ? (props.busyReason ?? "Wait for the current job to finish.") : undefined}
        />
      ) : null}
      {running?.stage !== undefined ? (
        <p className="text-xs font-semibold" role="status">
          {running.stage.stage} ({running.stage.done + 1} of {running.stage.total})
        </p>
      ) : null}
      {/* Every disabled button here gets its reason in words: busy first, then why the download waits. */}
      {props.busy && props.busyReason !== undefined && running === undefined ? (
        <p id="patch-busy" className="text-xs font-semibold text-pencil">
          {props.busyReason}
        </p>
      ) : null}
      {!readiness.ready ? (
        <p id="export-blocked" className="text-xs font-semibold text-pencil">
          Download: {readiness.reason}
        </p>
      ) : null}

      {exportState?.status === "done" ? <ExportReport state={exportState} onJump={props.onJump} sentenceOf={props.sentenceOf} /> : null}
      {exportState?.status === "error" ? (
        <p role="alert" className="text-xs font-bold">
          Not exported: {nameRules(exportState.message, props.sentenceOf)}
        </p>
      ) : null}
    </section>
  );
}

function ExportReport({
  state,
  onJump,
  sentenceOf,
}: {
  readonly state: Extract<ExportState, { status: "done" }>;
  readonly onJump: (key: CellKey) => void;
  readonly sentenceOf: (ruleId: string) => string | undefined;
}) {
  const { coverage } = state;
  const alsoPassing = coverage.alsoPassingRuleIds.map((ruleId) => `“${sentenceOf(ruleId) ?? ruleId}”`).join(", ");
  const receipt = state.receipts[0];
  return (
    <div className={`space-y-1.5 border-2 p-2.5 text-xs ${state.fullyPatched ? "border-cool" : "ds-warning"}`}>
      <p className="font-bold text-ink">
        Downloaded {state.fileName} · {formatCount(state.byteLength)} bytes · {formatMs(state.elapsedMs)}
      </p>
      <p className="text-ink">
        DreadSheet opened the downloaded file again and re-ran the audit on it: {coverage.patched} of {coverage.failures} broken{" "}
        {coverage.failures === 1 ? "rule is" : "rules are"} fixed by a verified patch of {coverage.failures === 1 ? "its" : "their"} own.
        {coverage.alsoPassingRuleIds.length > 0
          ? ` ${alsoPassing} also ${coverage.alsoPassingRuleIds.length === 1 ? "passes" : "pass"} now, through a fix on a cell ${coverage.alsoPassingRuleIds.length === 1 ? "it reads" : "they read"}, but ${coverage.alsoPassingRuleIds.length === 1 ? "has" : "have"} no verified fix of ${coverage.alsoPassingRuleIds.length === 1 ? "its" : "their"} own.`
          : ""}
      </p>
      {coverage.familyCells > 0 ? (
        <p className="text-ink">
          {familyCoverageText(coverage)}; the file rewrites {formatCount(coverage.cellsPatched)} {coverage.cellsPatched === 1 ? "cell" : "cells"} in all.
        </p>
      ) : null}
      {coverage.loadedErrorsFixed > 0 ? (
        <p className="text-ink">
          {formatCount(coverage.loadedErrorsFixed)} {coverage.loadedErrorsFixed === 1 ? "cell that already showed an error in your file now shows" : "cells that already showed an error in your file now show"} the
          guard&apos;s value instead.
        </p>
      ) : null}
      {coverage.editsWritten > 0 ? (
        <p className="text-ink">
          The file also holds your {formatCount(coverage.editsWritten)} edited {coverage.editsWritten === 1 ? "cell" : "cells"}; the audit and the re-check ran on them.
        </p>
      ) : null}
      {coverage.parityWarnings.map((warning) => (
        <p key={warning.cell} className="font-semibold">
          {warning.message} The file stores DreadSheet&apos;s value; Excel recalculates it on open.
        </p>
      ))}
      <p className="text-ink">
        Your current numbers: {formatCount(coverage.preservedCells)} of {formatCount(coverage.formulaCells)} formula cells unchanged
        {coverage.fixedCells.length > 0 ? "; changed only where a rule broke with the file's own values:" : "."}
        {coverage.fixedCells.map((key) => (
          <button key={key} type="button" onClick={() => onJump(key)} className="nb-focus ml-1 underline">
            {key}
          </button>
        ))}
      </p>
      {state.omittedParts.length > 0 ? (
        <p className="font-semibold text-ink" data-testid="receipt-omitted">
          {omittedSentence(state.omittedParts, "after")} You chose Download anyway; the receipt records the same list.
        </p>
      ) : null}
      <TechnicalDetails>
        <dt className="text-pencil">Rules re-checked</dt>
        <dd className="font-semibold">
          {coverage.rulesChecked}, up to {formatCount(coverage.numRuns)} tests each
        </dd>
        <dt className="text-pencil">Test ID (seed)</dt>
        <dd className="font-semibold">{coverage.seed}</dd>
        <dt className="text-pencil">Patched SHA-256</dt>
        <dd className="font-semibold break-all">{receipt?.patchedSha256 ?? "none"}</dd>
        {receipt?.omittedParts !== undefined ? (
          <>
            <dt className="text-pencil">Not included</dt>
            <dd className="font-semibold break-all">{receipt.omittedParts.flatMap((part) => part.parts).join(", ")}</dd>
          </>
        ) : null}
      </TechnicalDetails>
    </div>
  );
}

export default function PatchPanel(props: Props) {
  const { view, result, candidate, verifications, coverage } = props;
  const candidates = result?.candidates ?? [];

  if (props.staleText !== undefined) {
    return (
      <p className="ds-warning px-2 py-1.5 text-sm font-semibold" role="alert">
        {props.staleText}
      </p>
    );
  }
  if (result === undefined) {
    return <p className="text-sm font-semibold">Run a stress test first to generate verified fixes.</p>;
  }
  if (coverage === undefined || coverage.failures === 0) {
    return (
      <div className="space-y-2.5">
        <p className="text-sm font-semibold">No rule broke, so there is nothing to fix.</p>
        <UnfinishedRules {...props} />
        {props.report}
      </div>
    );
  }

  return (
    <div className="space-y-5">
      <Coverage {...props} coverage={coverage} />
      {props.report}
      {candidate === undefined ? (
        <p className="text-sm font-semibold">{candidates.length > 0 ? "Pick a broken cell to see its fix." : ""}</p>
      ) : (
        <CandidateDetail {...props} candidate={candidate} verifications={verifications} view={view} />
      )}
    </div>
  );
}

function CandidateDetail(props: Props & { readonly candidate: PatchCandidate }) {
  const { view, candidate, verifications } = props;
  const patch = candidate.patch;
  const verifiedPatch = verifiedOf(candidate, verifications);
  const fixed = verifiedPatch !== undefined;
  const title = (
    <button
      type="button"
      onClick={() => props.onJump(candidate.subjectKey)}
      title={`Show ${candidate.subjectKey} in the grid`}
      className="nb-focus text-left text-sm font-bold hover:underline"
    >
      <span className={fixed ? "text-cool" : "text-red-ink"}>{cellTitle(view, candidate.subjectKey)}</span>
      <span className="text-pencil tabular-nums"> · {candidate.subjectKey}</span>
    </button>
  );

  if (patch === undefined) {
    return (
      <section className="space-y-2">
        {title}
        <div className="border-2 border-dashed border-ink p-3 text-sm">
          <p className="ds-condensed mb-1 text-[11px] font-bold">No automatic fix</p>
          <p>{nameRules(candidate.reason ?? "", props.sentenceOf)}</p>
        </div>
      </section>
    );
  }

  const familyState = verifications.get(patch.patchId);
  const singleState = candidate.singlePatch === undefined ? undefined : verifications.get(candidate.singlePatch.patchId);
  // What the panel describes: the verified fix, else the one being verified or last tried.
  const shownPatch = verifiedPatch ?? (singleState !== undefined && familyState === undefined ? candidate.singlePatch : patch) ?? patch;
  const verification = verifications.get(shownPatch.patchId);
  const receipt = verification?.status === "done" ? verification.receipt : undefined;
  const status = receipt === undefined ? undefined : proofs(receipt);
  const target = `${patch.target.sheet}!${patch.target.address}` as CellKey;
  // A guard in a cell the failing cell reads is proven against that cell's own "no errors" rule.
  const sentenceOf = withOriginRules(props.sentenceOf, `${cellTitle(view, target)} (${target})`);
  const yours = formatScalar(view.cell(candidate.subjectKey)?.value, view.cell(candidate.subjectKey)?.numFmt);
  const fixedValue =
    verification?.status === "done" ? (verification.fixedValues?.[candidate.subjectKey] ?? verification.fixedValue) : undefined;
  const familyFailed = familyState?.status === "error" || (familyState?.status === "done" && !familyState.receipt.passed);
  const running = verification?.status === "running" ? verification : undefined;
  // A later fix may prove a cell this one left waiting or broken; the lists show only cells still open.
  const waitingList = verification?.status === "done" ? (verification.waitingSubjects ?? []).filter((key) => !props.fixedSubjects.has(key)) : [];
  const waiting = new Set(waitingList);
  const stillBroken =
    verification?.status === "done" ? (verification.uncoveredSubjects ?? []).filter((key) => !waiting.has(key) && !props.fixedSubjects.has(key)) : [];
  const followUps = (props.result?.candidates ?? []).filter((entry) => entry.followUpOf === shownPatch.patchId).length;

  return (
    <section className="space-y-4">
      {title}
      {candidate.followUpOf !== undefined ? (
        <p className="text-xs font-semibold">
          A second fix: with the first fix in place this cell still broke for another reason, and this guard is for that reason. It is verified with
          the first fix written in.
        </p>
      ) : null}
      {candidate.prerequisiteOf !== undefined ? (
        <p className="text-xs font-semibold">
          Added while verifying the fix for {cellTitle(view, candidate.subjectKey)}: that fix still broke on an error that starts in {target}. DreadSheet
          verified this guard first, then that fix again with this guard in place.
        </p>
      ) : null}
      {candidate.upstream !== undefined ? (
        <p className="text-xs font-semibold">
          The error starts in{" "}
          <button type="button" onClick={() => props.onJump(target)} className="nb-focus underline">
            {cellTitle(view, target)} ({target})
          </button>
          , which {candidate.subjectKey} reads, so the guard goes there.
        </p>
      ) : null}
      <div className="grid grid-cols-2 border-2 border-ink text-sm tabular-nums">
        <div className="min-w-0 border-r-2 border-ink">
          <p className="ds-condensed border-b-2 border-ink bg-red-wash px-2 py-1 text-[11px] font-bold text-red-ink">Original · {patch.target.address}</p>
          <p className="px-2 py-2 break-words">
            <Breakable text={`=${patch.beforeFormula}`} />
          </p>
        </div>
        <div className="min-w-0">
          <p className="ds-condensed border-b-2 border-ink bg-lime px-2 py-1 text-[11px] font-bold">Fixed formula</p>
          <p className="px-2 py-2 font-semibold break-words">
            <FixedFormula before={patch.beforeFormula} after={patch.afterFormula} />
          </p>
        </div>
      </div>
      <p className="text-xs text-pencil">{nameRules(patch.rationale, sentenceOf)}</p>
      {patch.siblings !== undefined ? (
        <p className="border-2 border-cool bg-cool-wash px-2 py-1.5 text-xs font-semibold text-cool">
          One fix for the whole formula: the same guard is written into all {familyPhrase(candidate)}, each reading its own cells, and the
          verification tests the first, last, and a few copies in between.
          {candidate.subjects.length > 1 ? ` It covers the ${candidate.subjects.length} failing cells listed above.` : ""}
        </p>
      ) : null}

      <div className="flex flex-wrap items-center gap-3">
        {fixed ? (
          <span className="inline-flex h-10 items-center gap-1.5 border-2 border-cool bg-cool-wash px-4 text-xs font-extrabold text-cool uppercase">
            <Check size={14} aria-hidden />
            {verifiedPatch === candidate.singlePatch ? `Fix verified for ${patch.target.address} only` : "Fix verified"}
          </span>
        ) : running !== undefined ? (
          <>
            <span className="inline-flex h-10 items-center gap-1.5 border-2 border-ink bg-lime px-4 text-xs font-extrabold uppercase">Verifying…</span>
            <button type="button" onClick={() => props.onCancelVerify(shownPatch.patchId)} disabled={running.cancelling === true} className={BUTTON_SMALL}>
              <Square size={10} aria-hidden /> {running.cancelling === true ? "Stopping" : "Stop"}
            </button>
          </>
        ) : (
          <button
            type="button"
            onClick={() => props.onVerify(patch.patchId)}
            disabled={props.busy}
            aria-describedby={props.busy ? "verify-busy" : undefined}
            className={BUTTON_PRIMARY}
          >
            <ShieldCheck size={14} aria-hidden />
            {patch.siblings === undefined ? "Verify fix" : `Verify fix for all ${formatCount(patch.siblings.length + 1)} copies`}
          </button>
        )}
        {!fixed && familyFailed && candidate.singlePatch !== undefined && singleState === undefined ? (
          <button type="button" onClick={() => props.onVerify(candidate.singlePatch?.patchId ?? "")} disabled={props.busy} className={BUTTON_SECONDARY}>
            Fix only {patch.target.address}
          </button>
        ) : null}
        {!fixed && props.busy && props.busyReason !== undefined && running === undefined ? (
          <p id="verify-busy" className="self-center text-xs font-semibold text-pencil">
            {props.busyReason}
          </p>
        ) : null}
      </div>
      {running?.stage !== undefined ? (
        <p className="text-xs font-semibold" role="status">
          {running.stage.stage} ({running.stage.done + 1} of {running.stage.total})
        </p>
      ) : null}
      {!fixed && familyFailed && candidate.singlePatch !== undefined ? (
        <p className="text-xs font-semibold text-pencil">
          The fix did not verify for every copy. “Fix only {patch.target.address}” guards that cell alone; the download is then partially patched
          and says how many copies stay unguarded.
        </p>
      ) : null}

      {verification?.status === "error" ? (
        <p role="alert" className="text-xs font-bold">
          Not verified: {nameRules(verification.message, sentenceOf)}
        </p>
      ) : null}

      {receipt !== undefined && status !== undefined && verification?.status === "done" ? (
        <section className="space-y-2 text-xs">
          <h3 className={HEADING}>
            {receipt.passed ? "Verified" : "Not verified"} in {formatMs(verification.elapsedMs)}
          </h3>
          <ul className="space-y-1.5">
            <ProofRow
              status={status.fix}
              title={status.fix === "passed" ? "The break can no longer happen." : "The fix does not hold."}
              detail={`DreadSheet re-ran the failing example${
                fixedValue !== undefined ? ` (the cell now gives ${formatScalar(fixedValue, view.cell(candidate.subjectKey)?.numFmt)})` : ""
              }, then ${formatCount(receipt.numRuns)} new tests per rule${
                receipt.familyCellsChecked !== undefined && receipt.familyCellsChecked.length > 0
                  ? `, and tested ${receipt.familyCellsChecked.length} other copies of the formula (${receipt.familyCellsChecked.join(", ")})`
                  : ""
              }.`}
            />
            <ProofRow
              status={status.preservation}
              title={
                status.preservation === "passed"
                  ? "Your current numbers are unchanged."
                  : status.preservation === "failed"
                    ? "Other cells change."
                    : "Side effects not checked."
              }
              detail={
                status.preservation === "not reached"
                  ? "This check runs only after the fix holds."
                  : `With your values${yours === "" ? "" : ` (${yours} today)`} and ${formatCount(verification.preservationRuns)} other test inputs where the original works, both formulas give the same results${
                      receipt.cellsPatched !== undefined ? ` in all ${formatCount(receipt.cellsPatched)} copies` : ""
                    }.${
                      receipt.loadedErrorsFixed !== undefined && receipt.loadedErrorsFixed.length > 0
                        ? ` ${formatCount(receipt.loadedErrorsFixed.length)} ${receipt.loadedErrorsFixed.length === 1 ? "copy already shows" : "copies already show"} an error in your file (${receipt.loadedErrorsFixed.slice(0, 3).join(", ")}${receipt.loadedErrorsFixed.length > 3 ? ", …" : ""}); the fix clears ${receipt.loadedErrorsFixed.length === 1 ? "it" : "them"} too.`
                        : ""
                    }`
              }
            />
          </ul>
          {receipt.remainingFailure !== undefined ? <p className="font-semibold text-red-ink">{verifyFailureText(receipt, sentenceOf)}</p> : null}
          {receipt.passed && waitingList.length > 0 ? (
            <p className="border-2 border-dashed border-ink px-2 py-1.5 font-semibold">
              Not tested yet: {waitingList.map((key) => `${cellTitle(view, key)} (${key})`).join(", ")}. They also read cells that other fixes in
              this list change, so DreadSheet tests them again once each of those fixes is verified or fails.
            </p>
          ) : null}
          {receipt.passed && stillBroken.length > 0 ? (
            <p className="border-2 border-dashed border-ink px-2 py-1.5 font-semibold">
              Still broken with this fix: {stillBroken.map((key) => `${cellTitle(view, key)} (${key})`).join(", ")}. Their errors also have another
              cause.{" "}
              {followUps > 0
                ? "A second fix for them is listed above; verify it next (Verify all does)."
                : "DreadSheet found no automatic fix for that cause, so their rules stay unfixed."}
            </p>
          ) : null}
          <TechnicalDetails>
            <dt className="text-pencil">Rules checked</dt>
            <dd className="font-semibold">{ruleIdsText(receipt.ruleIdsChecked, target)}</dd>
            <dt className="text-pencil">Test ID (seed)</dt>
            <dd className="font-semibold">{receipt.seed}</dd>
            <dt className="text-pencil">Source SHA-256</dt>
            <dd className="font-semibold break-all">{receipt.sourceSha256}</dd>
            <dt className="text-pencil">Engines</dt>
            <dd>
              HyperFormula {receipt.engines.hyperformula} · ExcelJS {receipt.engines.exceljs} · fast-check {receipt.engines.fastCheck}
            </dd>
          </TechnicalDetails>
        </section>
      ) : null}
    </section>
  );
}
