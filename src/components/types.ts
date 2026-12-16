/** UI-side view models. Everything in them comes from worker responses. */
import type { CellKey, CellScalar, InstantScanReport, OmittedPart, VerificationReceipt } from "@/core/contracts";
import type { LinkReport } from "@/core/link-finder";
import type { CompiledRule, ExportCoverage, ResponseOf, RuleCoverage, RuleSpec } from "@/worker/protocol";
import type { CellDisplayState } from "./audit-state";
import type { WorkbookView } from "./workbook-view";

export type { PatchCoverage } from "./audit-state";
export type { ViewCell } from "./workbook-view";
export { WorkbookView } from "./workbook-view";

/** Inspector tabs; the landing feature sections map onto them one to one. */
export type InspectorTab = "scan" | "rules" | "trigger" | "patch";

/** Everything the workspace shows about one loaded workbook. */
export interface WorkbookState {
  readonly view: WorkbookView;
  readonly scan: InstantScanReport;
  readonly coverage: RuleCoverage;
  /** Links to other workbooks, as the file holds them; absent when they could not be read. */
  readonly links?: LinkReport;
  readonly loadMs: number;
}

export interface RuleRow {
  readonly spec: RuleSpec;
  readonly compiled: CompiledRule;
  readonly enabled: boolean;
}

export type Focus =
  | {
      readonly kind: "scan";
      /** Finding id from the instant scan, e.g. "loop:Loan!C9". */
      readonly id: string;
      readonly title: string;
      readonly cells: readonly CellKey[];
    }
  | { readonly kind: "failure"; readonly ruleId: string };

export type FuzzProgress = ResponseOf<"FUZZ_PROGRESS">;
export type FuzzResult = ResponseOf<"FUZZ_DONE">;

export interface RunState {
  readonly requestId: string;
  readonly startedAt: number;
  readonly elapsedMs: number;
  readonly progress?: FuzzProgress;
  readonly cancelling: boolean;
}

/** A stage of a long request, from the worker's PROGRESS messages. */
export interface StageState {
  readonly stage: string;
  readonly done: number;
  readonly total: number;
}

export type VerifyState =
  | { readonly status: "running"; readonly requestId?: string; readonly stage?: StageState; readonly cancelling?: boolean }
  | {
      readonly status: "done";
      readonly receipt: VerificationReceipt;
      /** Seeded assignments of the preservation check, besides the workbook as loaded. */
      readonly preservationRuns: number;
      /** The fixed formula's value under the failing example, when the worker could compute it. */
      readonly fixedValue?: CellScalar;
      /** Every failing cell the fix covers, under its own failing example. */
      readonly fixedValues?: Readonly<Record<CellKey, CellScalar>>;
      /** Failing cells of the candidate that still break with the fix in place: their rules stay unfixed. */
      readonly uncoveredSubjects?: readonly CellKey[];
      /** Failing cells of the candidate tested once the other fixes they read verify. */
      readonly waitingSubjects?: readonly CellKey[];
      readonly elapsedMs: number;
    }
  | { readonly status: "error"; readonly code: string; readonly message: string };

/** "Keep checking" while it runs: the re-tests the time limit cut off. */
export interface CheckingState {
  readonly requestId: string;
  readonly stage?: StageState;
  readonly cancelling?: boolean;
}

/** One export of the workbook with every verified patch, checked by re-loading the file. */
export type ExportState =
  | { readonly status: "running"; readonly requestId?: string; readonly stage?: StageState; readonly cancelling?: boolean }
  | {
      readonly status: "done";
      readonly fileName: string;
      readonly fullyPatched: boolean;
      readonly byteLength: number;
      readonly coverage: ExportCoverage;
      readonly receipts: readonly VerificationReceipt[];
      /** What the downloaded copy does not include, confirmed with "Download anyway" (P0-1); empty when nothing. */
      readonly omittedParts: readonly OmittedPart[];
      readonly elapsedMs: number;
    }
  | { readonly status: "error"; readonly code: string; readonly message: string };

/** Per-cell highlight state for the grid. */
export interface Highlight {
  /** Position along the precedent chain, inputs first; drives the delay of the break animation. */
  readonly chain: ReadonlyMap<CellKey, number>;
  readonly muted: boolean;
  /** Values shown in place of the cached ones (the failing example, or the fixed value). */
  readonly overlay: ReadonlyMap<CellKey, string>;
  /** What each highlighted cell shows: a test value, a cell in between, the broken output, or the fixed output. */
  readonly states: ReadonlyMap<CellKey, CellDisplayState>;
}

export type Notice = { readonly tone: "info" | "warning" | "error"; readonly text: string };

/** Where an open tab's workbook comes from: a file of the user's, or the Try Demo workbook. The bytes are read only when the tab loads. */
export type WorkbookSource = { readonly kind: "file"; readonly file: Blob } | { readonly kind: "demo" };

/** One tab of the top bar: a new-tab page, Batch mode, or a workbook in its own worker. */
export type TabEntry =
  | { readonly id: string; readonly kind: "blank" }
  | { readonly id: string; readonly kind: "batch" }
  | { readonly id: string; readonly kind: "workbook"; readonly fileName: string; readonly source: WorkbookSource; readonly openTab?: InspectorTab };

/** What a workbook tab reports to the tab bar. */
export interface TabSummary {
  readonly phase: "loading" | "ready" | "busy" | "error";
  /** Filled cells, once loaded. */
  readonly cells?: number;
  /** Broken rules not fixed yet, after an audit. */
  readonly open?: number;
  /** Every broken rule has a verified fix. */
  readonly fixed?: boolean;
  /** Edits or verified fixes not downloaded yet: closing asks first. */
  readonly unsaved: boolean;
  /** A short line for the tab's tooltip. */
  readonly detail: string;
}
