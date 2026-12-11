"use client";

import { Download, TriangleAlert } from "lucide-react";
import type { OmittedPart } from "@/core/contracts";
import { OMITTED_REASON, omittedItems } from "./download-gate";

/**
 * "This copy will not include:" and the list, shown before a download is
 * offered (Phase 0 P0-1). Renders nothing when the copy keeps everything.
 */
export function OmittedPartsList({ parts, id }: { readonly parts: readonly OmittedPart[]; readonly id?: string }) {
  if (parts.length === 0) return null;
  return (
    <div id={id} className="ds-warning space-y-1 px-2.5 py-2 text-xs" data-testid="omitted-parts">
      <p className="flex items-center gap-1.5 font-bold text-ink">
        <TriangleAlert size={14} aria-hidden />
        This copy will not include:
      </p>
      <ul className="list-disc space-y-0.5 pl-6 font-semibold text-ink">
        {omittedItems(parts).map((item) => (
          <li key={item}>{item}</li>
        ))}
      </ul>
      <p className="text-pencil">{OMITTED_REASON}</p>
    </div>
  );
}

/**
 * The explicit confirmation a download that omits parts waits for. The list
 * is repeated here so the analyst confirms exactly what they read.
 */
export function DownloadAnyway({
  parts,
  what,
  onConfirm,
  onCancel,
  busyReason,
}: {
  readonly parts: readonly OmittedPart[];
  /** "the patched workbook", "your edited copy". */
  readonly what: string;
  readonly onConfirm: () => void;
  readonly onCancel: () => void;
  /** Why "Download anyway" waits (another job is running); enabled when undefined. */
  readonly busyReason?: string | undefined;
}) {
  return (
    <div role="alertdialog" aria-label="Download anyway?" aria-describedby="omitted-confirm-list" className="nb space-y-2 bg-paper p-2.5 text-xs">
      <p className="font-bold text-ink">Download {what} anyway?</p>
      <OmittedPartsList parts={parts} id="omitted-confirm-list" />
      <div className="flex flex-wrap items-center gap-2">
        <button
          type="button"
          onClick={onConfirm}
          disabled={busyReason !== undefined}
          title={busyReason}
          className="nb-btn nb-focus inline-flex h-9 items-center justify-center gap-1.5 bg-lime px-3 text-xs disabled:opacity-40"
        >
          <Download size={14} aria-hidden />
          Download anyway
        </button>
        <button type="button" onClick={onCancel} className="nb-btn nb-focus inline-flex h-9 items-center justify-center gap-1.5 bg-paper px-3 text-xs hover:bg-lime/40">
          Cancel
        </button>
      </div>
    </div>
  );
}
