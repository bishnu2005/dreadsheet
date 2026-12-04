/**
 * Human-readable names for cells and rules. Pure functions over worker data.
 */
import type { CellKey, ComparisonOp, EarsOperand, EarsPredicate, EarsRuleAst } from "@/core/contracts";
import { splitKey } from "./format";
import type { WorkbookView } from "./types";

/** Defined name, input label, or row label of a cell; "" when none. */
export function cellName(view: WorkbookView, key: CellKey): string {
  return view.names.get(key) ?? (view.inputByKey.get(key)?.label || undefined) ?? view.rowLabels.get(key) ?? "";
}

/** "Revenue B2", or "Runway!B2" when the cell has no name. */
export function cellTitle(view: WorkbookView, key: CellKey): string {
  const name = cellName(view, key);
  return name === "" ? key : `${name} ${splitKey(key).address}`;
}

function operandKey(view: WorkbookView, operand: EarsOperand): CellKey | undefined {
  if (operand.kind === "cell") return `${operand.ref.sheet}!${operand.ref.address}`;
  if (operand.kind !== "name") return undefined;
  const lower = operand.name.toLowerCase();
  for (const [key, name] of view.names) if (name.toLowerCase() === lower) return key;
  return undefined;
}

function operandText(view: WorkbookView, operand: EarsOperand): string {
  switch (operand.kind) {
    case "name":
      return operand.name;
    case "cell": {
      const key = operandKey(view, operand);
      return key === undefined ? `${operand.ref.sheet}!${operand.ref.address}` : cellTitle(view, key);
    }
    case "number":
      return String(operand.value);
    case "string":
      return JSON.stringify(operand.value);
    case "boolean":
      return operand.value ? "TRUE" : "FALSE";
  }
}

const OP_TEXT: Readonly<Record<ComparisonOp, string>> = {
  "=": "=",
  "<>": "≠",
  "<": "<",
  "<=": "≤",
  ">": ">",
  ">=": "≥",
};

const BOUND_TEXT: Readonly<Record<ComparisonOp, string>> = {
  "=": "always equals",
  "<>": "never equals",
  "<": "stays below",
  "<=": "stays at or below",
  ">": "stays above",
  ">=": "never drops below",
};

function predicateText(view: WorkbookView, predicate: EarsPredicate): string {
  switch (predicate.kind) {
    case "compare":
      return `${operandText(view, predicate.left)} ${OP_TEXT[predicate.op]} ${operandText(view, predicate.right)}`;
    case "and":
      return predicate.clauses.map((clause) => predicateText(view, clause)).join(" and ");
    case "or":
      return predicate.clauses.map((clause) => predicateText(view, clause)).join(" or ");
    case "not":
      return `not (${predicateText(view, predicate.clause)})`;
    case "isError":
      return `${operandText(view, predicate.operand)} is an error`;
    case "isNumber":
      return `${operandText(view, predicate.operand)} is a number`;
    case "monotonic":
      return `${operandText(view, predicate.subject)} rises with ${operandText(view, predicate.input)}`;
    case "conservation_sum":
      return `${operandText(view, predicate.subject)} is a sum`;
  }
}

/** Plain-English sentence for a compiled rule, e.g. "RunwayMonths B5 never shows an error". */
export function describeRule(view: WorkbookView, ast: EarsRuleAst): string {
  const subject = operandText(view, ast.subject);
  const assertion = ast.assertion;
  let body: string;
  if (assertion.kind === "not" && assertion.clause.kind === "isError") {
    body = `${subject} never shows an error`;
  } else if (assertion.kind === "compare" && assertion.right.kind === "number") {
    body = `${subject} ${BOUND_TEXT[assertion.op]} ${assertion.right.value}`;
  } else if (assertion.kind === "monotonic") {
    body = `${subject} never drops when ${operandText(view, assertion.input)} rises`;
  } else if (assertion.kind === "conservation_sum") {
    const parts = assertion.operands.map((operand) => operandText(view, operand));
    body = `${subject} equals the sum of ${parts.length <= 3 ? parts.join(", ") : `${parts.length} cells`}`;
  } else {
    body = `${subject}: ${predicateText(view, assertion)}`;
  }
  return ast.trigger === undefined ? body : `When ${predicateText(view, ast.trigger)}, ${body}`;
}
