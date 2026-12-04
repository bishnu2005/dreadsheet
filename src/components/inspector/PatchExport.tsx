"use client";

import { ArrowDown, Download, ShieldCheck } from "lucide-react";
import type { CellKey, FuzzFailureReport, VerificationReceipt } from "@/core/contracts";
import type { PatchCandidate } from "@/worker/protocol";
import { formatCount, formatMs, formatScalar, splitKey } from "../format";
import type { ExportState, VerifyState, WorkbookView } from "../types";
import Section, { BUTTON_PRIMARY } from "./Section";
import { inputName } from "./ShrinkStepper";

interface Props {
  readonly view: WorkbookView | undefined;
  readonly failure: FuzzFailureReport | undefined;
  readonly subjectKey: CellKey | undefined;
  readonly candidate: PatchCandidate | undefined;
  readonly verification: VerifyState | undefined;
  readonly exportState: ExportState | undefined;
  readonly busy: boolean;
  readonly onVerify: (candidate: PatchCandidate) => void;
  readonly onExport: (patchId: string) => void;
}

function cellName(view: WorkbookView, key: CellKey): string {
  const name = view.names.get(key) ?? view.inputByKey.get(key)?.label ?? "";
  return name === "" ? key : `${name} ${splitKey(key).address}`;
}

function short(hash: string | undefined): string {
  return hash === undefined ? "none" : `${hash.slice(0, 12)}…${hash.slice(-6)}`;
}

type ProofStatus = "passed" | "failed" | "not reached";

/** The Preservation_Property report names the patch and the changed cells (see patch-verifier.ts). */
function proofs(receipt: VerificationReceipt): { fix: ProofStatus; preservation: ProofStatus } {
  if (receipt.passed) return { fix: "passed", preservation: "passed" };
  const preservationFailed = receipt.remainingFailure?.errorMessage?.startsWith(`Patch ${receipt.patchId} changes`) === true;
  return preservationFailed ? { fix: "passed", preservation: "failed" } : { fix: "failed", preservation: "not reached" };
}

function ProofLine({ name, status, detail }: { readonly name: string; readonly status: ProofStatus; readonly detail: string }) {
  return (
    <li className="flex gap-2">
      <span className={`w-20 shrink-0 font-semibold ${status === "failed" ? "text-red-ink" : status === "passed" ? "" : "text-pencil"}`}>
        {status === "passed" ? "Passed" : status === "failed" ? "Failed" : "Not reached"}
      </span>
      <span>
        <span className="font-semibold">{name}.</span> <span className="text-pencil">{detail}</span>
      </span>
    </li>
  );
}

function Receipt({ view, receipt, elapsedMs }: { readonly view: WorkbookView; readonly receipt: VerificationReceipt; readonly elapsedMs: number }) {
  const status = proofs(receipt);
  const remaining = receipt.remainingFailure;
  return (
    <div className="mt-2 border-l-2 border-ink pl-2 text-xs">
      <p className="mb-1 flex items-center gap-1 text-sm font-semibold">
        <ShieldCheck size={14} aria-hidden />
        {receipt.passed ? "Verified" : "Not verified"} in {formatMs(elapsedMs)}
      </p>
      <ul className="space-y-1">
        <ProofLine
          name="Fix"
          status={status.fix}
          detail={`Each shrunk counterexample replayed on the patched workbook, then ${formatCount(receipt.numRuns)} fresh runs per rule.`}
        />
        <ProofLine
          name="Preservation"
          status={status.preservation}
          detail={`${formatCount(receipt.numRuns)} seeded assignments: where every rule passes on the original, every formula cell keeps its value.`}
        />
      </ul>
      {remaining !== undefined ? (
        <p className="mt-1 text-red-ink">
          {remaining.errorMessage ?? `Rule ${remaining.ruleId} still fails.`} Input:{" "}
          {Object.entries(remaining.counterexample)
            .map(([key, value]) => `${cellName(view, key as CellKey)} = ${formatScalar(value, view.cells.get(key as CellKey)?.numFmt)}`)
            .join(", ")}
        </p>
      ) : null}
      <dl className="mt-1.5 grid grid-cols-[6.5rem_1fr] gap-x-2 text-pencil tabular-nums">
        <dt>Rules checked</dt>
        <dd className="text-ink">{receipt.ruleIdsChecked.join(", ")}</dd>
        <dt>Seed</dt>
        <dd className="text-ink">{receipt.seed}</dd>
        <dt>Source SHA-256</dt>
        <dd className="truncate text-ink" title={receipt.sourceSha256}>
          {short(receipt.sourceSha256)}
        </dd>
        <dt>Engines</dt>
        <dd className="text-ink">
          HyperFormula {receipt.engines.hyperformula} · ExcelJS {receipt.engines.exceljs} · fast-check {receipt.engines.fastCheck}
        </dd>
        <dt>Ledger changes</dt>
        <dd className="text-ink">
          {receipt.ledgerChanges.length === 0
            ? "none"
            : receipt.ledgerChanges.map((entry) => `${entry.ref.sheet}!${entry.ref.address} ${entry.label}`).join(", ")}
        </dd>
        <dt>Issued</dt>
        <dd className="text-ink">{receipt.createdAt}</dd>
      </dl>
    </div>
  );
}

export default function PatchExport(props: Props) {
  const { view, failure, subjectKey, candidate, verification, exportState } = props;
  const patch = candidate?.patch;
  const receipt = verification?.status === "done" ? verification.receipt : undefined;
  return (
    <Section number="04" title="Counterexample, Patch & Export">
      {view === undefined || failure === undefined ? (
        <p className="text-sm text-pencil">
          Pick a failing rule to see its minimal input, the root-cause chain, and a guarded formula. Only a patch that
          passes re-verification with the same seed can be downloaded.
        </p>
      ) : (
        <div className="space-y-3 text-sm">
          <div>
            <h3 className="ds-condensed mb-1 text-xs font-semibold text-pencil">Minimal failing input</h3>
            <table className="w-full border-collapse text-sm tabular-nums">
              <tbody>
                {Object.entries(failure.counterexample).map(([key, value]) => (
                  <tr key={key} className="border-t border-grid first:border-t-0">
                    <td className="py-0.5 pr-2">{inputName(view, key as CellKey)}</td>
                    <td className="py-0.5 text-right font-semibold text-red-ink">
                      {formatScalar(value, view.cells.get(key as CellKey)?.numFmt)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          <div>
            <h3 className="ds-condensed mb-1 text-xs font-semibold text-pencil">Root-cause chain</h3>
            <ol className="text-sm tabular-nums">
              {[...failure.precedents, ...(subjectKey === undefined ? [] : [subjectKey])].map((key, i, chain) => (
                <li key={key}>
                  <div className={`flex gap-2 ${i === chain.length - 1 ? "font-semibold" : ""}`}>
                    <span className="min-w-0 flex-1 truncate" title={key}>
                      {cellName(view, key)}
                    </span>
                    <span className="text-red-ink">
                      {key in failure.observed ? formatScalar(failure.observed[key], view.cells.get(key)?.numFmt) : ""}
                    </span>
                  </div>
                  {i < chain.length - 1 ? <ArrowDown size={12} className="text-pencil" aria-hidden /> : null}
                </li>
              ))}
            </ol>
            {failure.errorMessage !== undefined ? <p className="mt-1 text-xs text-red-ink">{failure.errorMessage}</p> : null}
            <p className="mt-1 text-xs text-pencil tabular-nums">
              Found at run {formatCount(failure.numRuns)} · replay seed {failure.seed}, path {failure.path}
            </p>
          </div>

          <div>
            <h3 className="ds-condensed mb-1 text-xs font-semibold text-pencil">Patch</h3>
            {patch !== undefined && candidate !== undefined ? (
              <>
                <p className="text-xs text-pencil">{patch.target.sheet}!{patch.target.address}</p>
                <p className="break-all text-pencil line-through">={patch.beforeFormula}</p>
                <p className="font-semibold break-all">={patch.afterFormula}</p>
                <p className="mt-1 text-xs text-pencil">{patch.rationale}</p>
                <div className="mt-2 flex flex-wrap gap-2">
                  <button
                    type="button"
                    onClick={() => props.onVerify(candidate)}
                    disabled={props.busy || receipt?.passed === true}
                    className={BUTTON_PRIMARY}
                  >
                    <ShieldCheck size={14} aria-hidden />
                    {verification?.status === "running" ? "Verifying" : "Verify patch"}
                  </button>
                  <button
                    type="button"
                    onClick={() => props.onExport(patch.patchId)}
                    disabled={props.busy || receipt?.passed !== true}
                    className={BUTTON_PRIMARY}
                    title={receipt?.passed === true ? undefined : "Verify the patch first"}
                  >
                    <Download size={14} aria-hidden />
                    {exportState?.status === "running" ? "Writing" : "Download verified .xlsx"}
                  </button>
                </div>
                {verification?.status === "running" ? (
                  <p className="mt-1 text-xs text-pencil">
                    Re-fuzzing {candidate.verifyConfig.rules.map((rule) => rule.id).join(", ")} with seed {candidate.verifyConfig.seed} on
                    the original and the patched workbook.
                  </p>
                ) : null}
                {verification?.status === "error" ? (
                  <p role="alert" className="mt-1 text-xs font-semibold">
                    Not verified ({verification.code}): {verification.message}
                  </p>
                ) : null}
                {receipt !== undefined && verification?.status === "done" ? (
                  <Receipt view={view} receipt={receipt} elapsedMs={verification.elapsedMs} />
                ) : null}
                {exportState?.status === "done" ? (
                  <p className="mt-2 text-xs">
                    Downloaded <span className="font-semibold">{exportState.fileName}</span> ({formatCount(exportState.byteLength)} bytes),
                    SHA-256 <span className="tabular-nums" title={exportState.receipt.patchedSha256}>{short(exportState.receipt.patchedSha256)}</span>.
                    Excel recalculates it on open.
                  </p>
                ) : null}
                {exportState?.status === "error" ? (
                  <p role="alert" className="mt-1 text-xs font-semibold">
                    Not exported ({exportState.code}): {exportState.message}
                  </p>
                ) : null}
              </>
            ) : candidate?.reason !== undefined ? (
              <p className="text-xs">No patch proposed: {candidate.reason}</p>
            ) : (
              <p className="text-xs text-pencil">No patch proposal for this cell.</p>
            )}
          </div>
        </div>
      )}
    </Section>
  );
}
