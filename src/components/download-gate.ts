/**
 * Export honesty (Phase 0 P0-1): a download that leaves content of the
 * workbook out waits for an explicit "Download anyway".
 *
 * The list comes from the worker (`WorkbookSnapshot.omittedParts`, read at
 * load by core/export-loss.ts); this module only words it and decides
 * whether a click downloads at once or asks first.
 */
import type { OmittedPart } from "@/core/contracts";
import { omittedPartText, omittedPartsText } from "@/core/export-loss";

/** The downloads a workspace offers: the verified/patched export and the edited copy. */
export type DownloadKind = "export" | "edits";

/** What a click on a download button does: download now, or ask "Download anyway" first. */
export function downloadStep(parts: readonly OmittedPart[]): "download" | "confirm" {
  return parts.length > 0 ? "confirm" : "download";
}

/** One line per kind: "1 chart", "2 slicers", "the macro project (VBA)". */
export function omittedItems(parts: readonly OmittedPart[]): string[] {
  return parts.map(omittedPartText);
}

/**
 * "This copy will not include: 1 chart and 2 slicers." before a download, "This copy does not
 * include: …" after it. Undefined when the copy keeps everything.
 */
export function omittedSentence(parts: readonly OmittedPart[], when: "before" | "after" = "before"): string | undefined {
  if (parts.length === 0) return undefined;
  return `This copy ${when === "before" ? "will not include" : "does not include"}: ${omittedPartsText(parts)}.`;
}

/** Why: shown under every list, so the analyst knows the original file is safe. */
export const OMITTED_REASON = "DreadSheet writes the workbook again with ExcelJS, which cannot keep them. Your original file is not changed.";
