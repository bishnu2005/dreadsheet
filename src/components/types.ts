/** UI-side view models. Everything in them comes from worker responses. */
import type {
  CellKey,
  CellTrustEntry,
  InstantScanReport,
  TrustLabel,
  VerificationReceipt,
  WorkbookCell,
  WorkbookModel,
} from "@/core/contracts";
import type { CompiledRule, DetectedInput, ExportCoverage, ResponseOf, RuleSpec } from "@/worker/protocol";

export type Screen = "landing" | "workspace";

/** Inspector tabs; the landing capability buttons map onto them one to one. */
export type InspectorTab = "scan" | "rules" | "trigger" | "patch";

export interface WorkbookView {
  readonly fileName: string;
  readonly model: WorkbookModel;
  readonly ledger: readonly CellTrustEntry[];
  readonly scan: InstantScanReport;
  readonly inputs: readonly DetectedInput[];
  readonly cells: ReadonlyMap<CellKey, WorkbookCell>;
  readonly trust: ReadonlyMap<CellKey, CellTrustEntry>;
  readonly inputByKey: ReadonlyMap<CellKey, DetectedInput>;
  /** Single-cell defined names, for display. */
  readonly names: ReadonlyMap<CellKey, string>;
  /** Nearest row label (text to the left) of every formula cell. */
  readonly rowLabels: ReadonlyMap<CellKey, string>;
  readonly counts: Readonly<Record<TrustLabel, number>>;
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

export type VerifyState =
  | { readonly status: "running" }
  | {
      readonly status: "done";
      readonly receipt: VerificationReceipt;
      /** Seeded assignments of the preservation check, besides the workbook as loaded. */
      readonly preservationRuns: number;
      readonly elapsedMs: number;
    }
  | { readonly status: "error"; readonly code: string; readonly message: string };

/** One export of the workbook with every verified patch, checked by re-loading the file. */
export type ExportState =
  | { readonly status: "running" }
  | {
      readonly status: "done";
      readonly fileName: string;
      readonly fullyPatched: boolean;
      readonly byteLength: number;
      readonly coverage: ExportCoverage;
      readonly receipts: readonly VerificationReceipt[];
      readonly elapsedMs: number;
    }
  | { readonly status: "error"; readonly code: string; readonly message: string };

/** Broken rules of the last audit against the rules a verified patch covers. */
export interface PatchCoverage {
  readonly failures: number;
  readonly patched: number;
  /** Patch ids with a passing receipt, in candidate order: what an export writes. */
  readonly verifiedPatchIds: readonly string[];
  readonly unpatchedRuleIds: readonly string[];
}

/** Per-cell highlight state for the grid. */
export interface Highlight {
  /** Position along the red chain, inputs first; drives the blast delay. */
  readonly chain: ReadonlyMap<CellKey, number>;
  readonly muted: boolean;
  /** Values shown in place of the cached ones (shrink replay). */
  readonly overlay: ReadonlyMap<CellKey, string>;
}

export type Notice = { readonly tone: "info" | "error"; readonly text: string };
