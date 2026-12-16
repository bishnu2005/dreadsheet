"use client";

import { FileText, KeyRound } from "lucide-react";
import { useState } from "react";
import { makeReportPdf } from "@/report/make-report";
import { buildReport, reportFileName, type ReportInput } from "@/report/report-model";
import { downloadBytes, PDF_MIME } from "../download";
import { formatCount } from "../format";
import { BUTTON_SECONDARY, BUTTON_SMALL, HEADING } from "../inspector/ui";
import { LicenceForm, LicenceStatus } from "./LicencePanel";
import { licensedTo, useLicence } from "./licence-store";

type Made = { readonly status: "making" } | { readonly status: "done"; readonly fileName: string; readonly bytes: number } | { readonly status: "error"; readonly message: string };

interface Props {
  readonly input: Omit<ReportInput, "generatedAt" | "licensedTo">;
  /** Fixes proposed but not verified yet. */
  readonly unverified: number;
  /** Fixes verified but not in a downloaded copy yet. */
  readonly undownloaded: boolean;
  /** Why the button waits (another job is running). */
  readonly busyReason: string | undefined;
}

/** "Audit sign-off report (Pro)" in the Patch & Export panel: the key when locked, the PDF button when unlocked. */
export default function ReportSection({ input, unverified, undownloaded, busyReason }: Props) {
  const licence = useLicence();
  const [made, setMade] = useState<Made>();
  /** The key form stays folded until asked for, so it never pushes a free user's fixes down the panel. */
  const [entering, setEntering] = useState(false);

  const make = async () => {
    if (licence === undefined) return;
    setMade({ status: "making" });
    try {
      const bytes = await makeReportPdf(buildReport({ ...input, generatedAt: new Date().toISOString(), licensedTo: licensedTo(licence) }));
      const fileName = reportFileName(input.view.fileName);
      downloadBytes(bytes, fileName, PDF_MIME);
      setMade({ status: "done", fileName, bytes: bytes.byteLength });
    } catch (error) {
      setMade({ status: "error", message: error instanceof Error ? error.message : String(error) });
    }
  };

  const making = made?.status === "making";
  return (
    <section aria-label="Audit sign-off report" data-testid="report-section" className="space-y-2 border-t-2 border-ink pt-3 text-xs">
      <h3 className={HEADING}>Audit sign-off report (Pro)</h3>
      <p className="text-ink">A PDF with the file&apos;s SHA-256, every rule and finding, the formulas before and after, the receipts, and a block to sign.</p>
      {licence === undefined ? (
        entering ? (
          <LicenceForm feature="The report is part of DreadSheet Pro. Auditing, fixing, and downloading workbooks stay free." />
        ) : (
          <button type="button" onClick={() => setEntering(true)} className={BUTTON_SMALL}>
            <KeyRound size={12} aria-hidden />
            Enter licence key
          </button>
        )
      ) : (
        <>
          {unverified > 0 ? (
            <p className="font-semibold text-ink">
              {formatCount(unverified)} {unverified === 1 ? "fix is" : "fixes are"} not verified yet. The report will say so.
            </p>
          ) : undownloaded ? (
            <p className="font-semibold text-ink">Download the fixed workbook first if the report should include its SHA-256.</p>
          ) : null}
          <button type="button" onClick={() => void make()} disabled={making || busyReason !== undefined} aria-describedby={busyReason === undefined ? undefined : "report-busy"} className={BUTTON_SECONDARY}>
            <FileText size={14} aria-hidden />
            {making ? "Making the report…" : "Download PDF report"}
          </button>
          {busyReason === undefined ? null : (
            <p id="report-busy" className="font-semibold text-pencil">
              {busyReason}
            </p>
          )}
          {made?.status === "done" ? (
            <p role="status" className="font-semibold text-cool">
              Downloaded {made.fileName} · {formatCount(made.bytes)} bytes
            </p>
          ) : null}
          {made?.status === "error" ? (
            <p role="alert" className="font-bold text-red-ink">
              No report: {made.message}
            </p>
          ) : null}
          <LicenceStatus />
        </>
      )}
    </section>
  );
}
