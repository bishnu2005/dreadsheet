/** UI-side view models. Everything in them comes from worker responses. */
import type {
  CellKey,
  CellScalar,
  CellTrustEntry,
  InstantScanReport,
  TrustLabel,
  VerificationReceipt,
  WorkbookCell,
  WorkbookModel,
} from "@/core/contracts";
import type { CompiledRule, DetectedInput, ExportCoverage, ResponseOf, RuleSpec } from "@/worker/protocol";
import type { CellDisplayState } from "./audit-state";

export type { PatchCoverage } from "./audit-state";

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
      /** The fixed formula's value under the failing example, when the worker could compute it. */
      readonly fixedValue?: CellScalar;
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
