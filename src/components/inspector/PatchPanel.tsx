"use client";

import { Check, Download, Minus, ShieldCheck, X } from "lucide-react";
import type { CellKey, VerificationReceipt } from "@/core/contracts";
import type { PatchCandidate } from "@/worker/protocol";
import { formatCount, formatMs } from "../format";
import { cellTitle } from "../labels";
import type { ExportState, FuzzResult, VerifyState, WorkbookView } from "../types";
import { BUTTON_PRIMARY, BUTTON_SECONDARY, HEADING } from "./ui";

interface Props {
  readonly view: WorkbookView;
  readonly result: FuzzResult | undefined;
  readonly subjectKey: CellKey | undefined;
  readonly candidate: PatchCandidate | undefined;
  readonly verification: VerifyState | undefined;
  readonly exportState: ExportState | undefined;
  readonly busy: boolean;
  readonly onPickSubject: (subjectKey: CellKey) => void;
  readonly onVerify: (candidate: PatchCandidate) => void;
  readonly onExport: (patchId: string) => void;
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

export default function PatchPanel(props: Props) {
  const { view, result, candidate, verification, exportState } = props;
  const candidates = result?.candidates ?? [];

  if (candidate === undefined) {
    return (
      <div className="space-y-3">
        <p className="text-sm font-semibold">{candidates.length === 0 ? "Nothing to patch yet." : "Pick a broken cell."}</p>
        {candidates.length > 0 ? (
          <ul className="space-y-2">
            {candidates.map((entry) => (
              <li key={entry.subjectKey}>
                <button
                  type="button"
                  onClick={() => props.onPickSubject(entry.subjectKey)}
                  className="nb-focus flex w-full items-center gap-2 border-2 border-ink bg-paper px-3 py-2 text-left text-sm font-semibold hover:bg-lime/30"
                >
                  <span className="text-red-ink">{cellTitle(view, entry.subjectKey)}</span>
                  <span className="ml-auto text-xs text-pencil">{entry.patch === undefined ? "no guard" : "guard ready"}</span>
                </button>
              </li>
            ))}
          </ul>
        ) : null}
      </div>
    );
  }

  const patch = candidate.patch;
  if (patch === undefined) {
    return (
      <div className="space-y-2">
        <p className="text-sm font-bold text-red-ink">{cellTitle(view, candidate.subjectKey)}</p>
        <div className="border-2 border-dashed border-ink p-3 text-sm">
          <p className="ds-condensed mb-1 text-[11px] font-bold">No guard available</p>
          <p>{candidate.reason}</p>
        </div>
      </div>
    );
  }

  const receipt = verification?.status === "done" ? verification.receipt : undefined;
  const status = receipt === undefined ? undefined : proofs(receipt);
  return (
    <div className="space-y-4">
      <p className="text-sm font-bold">
        <span className="text-red-ink">{cellTitle(view, candidate.subjectKey)}</span>
        <span className="text-pencil tabular-nums"> · {patch.target.sheet}!{patch.target.address}</span>
      </p>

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
        <button
          type="button"
          onClick={() => props.onExport(patch.patchId)}
          disabled={props.busy || receipt?.passed !== true}
          title={receipt?.passed === true ? undefined : "Verify the fix first"}
          className={receipt?.passed === true ? BUTTON_PRIMARY : BUTTON_SECONDARY}
        >
          <Download size={14} aria-hidden />
          {exportState?.status === "running" ? "Writing…" : "Download verified .xlsx"}
        </button>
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
              detail={`Every shrunk trigger replayed, then ${formatCount(receipt.numRuns)} fresh runs per rule.`}
            />
            <ProofRow
              status={status.preservation}
              title={
                status.preservation === "passed"
                  ? "Nothing else changes."
                  : status.preservation === "failed"
                    ? "Other cells change."
                    : "Side effects not checked."
              }
              detail={
                status.preservation === "not reached"
                  ? "Runs only after the fix holds."
                  : `${formatCount(receipt.numRuns)} seeded inputs where the original passes give the same values.`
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
            {exportState?.status === "done" ? (
              <>
                <dt className="text-pencil">Patched SHA-256</dt>
                <dd className="font-semibold" title={exportState.receipt.patchedSha256}>
                  {short(exportState.receipt.patchedSha256)}
                </dd>
                <dt className="text-pencil">Downloaded</dt>
                <dd className="font-semibold">
                  {exportState.fileName} · {formatCount(exportState.byteLength)} bytes
                </dd>
              </>
            ) : null}
            <dt className="text-pencil">Engines</dt>
            <dd>
              HyperFormula {receipt.engines.hyperformula} · ExcelJS {receipt.engines.exceljs} · fast-check {receipt.engines.fastCheck}
            </dd>
          </dl>
        </section>
      ) : null}

      {exportState?.status === "error" ? (
        <p role="alert" className="text-xs font-bold">
          Not exported ({exportState.code}): {exportState.message}
        </p>
      ) : null}
    </div>
  );
}
