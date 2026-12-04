/**
 * Reference_Evaluator for P2 (test-only). Evaluates expressions built from
 * `+ - * /`, unary minus, `SUM`, `MIN`, `MAX`, `ABS`, `ROUND`, and `IF` with
 * Excel semantics, in exact rational arithmetic (BigInt numerator and
 * denominator), so it shares no floating-point code with HyperFormula.
 *
 * Excel semantics implemented:
 * - Binary operators evaluate both operands; the left operand's error wins,
 *   then the right operand's. Division by exactly 0 is `#DIV/0!`.
 * - `SUM`, `MIN`, `MAX` return the first error among their arguments in
 *   argument order, otherwise the sum, minimum, or maximum.
 * - `ABS` and unary minus propagate an error.
 * - `ROUND(x, n)` with an integer literal `n` (negative allowed) rounds half
 *   away from zero at the n-th decimal digit, as Excel does on decimal values.
 * - `IF(c, a, b)` propagates an error in `c`, otherwise evaluates only `a` when
 *   `c` is non-zero and only `b` when it is zero, so an error in the other
 *   branch has no effect.
 *
 * Literals are integers or values with two decimals, at most 1,000 in
 * magnitude, and nesting depth is bounded, so no intermediate value can
 * overflow to `#NUM!`: every expression is over finite numbers (Req 17.5).
 */
import type { CellScalar, ExcelErrorCode } from "../../src/core/contracts";

// ---------------------------------------------------------------------------
// Exact rationals
// ---------------------------------------------------------------------------

export interface Rational {
  /** Numerator; carries the sign. */
  readonly n: bigint;
  /** Denominator, always > 0; `n / d` is in lowest terms. */
  readonly d: bigint;
}

// tsconfig targets ES2017, which has no BigInt literals (`0n`).
const B0 = BigInt(0);
const B1 = BigInt(1);
const B2 = BigInt(2);
const B10 = BigInt(10);

function abs(x: bigint): bigint {
  return x < B0 ? -x : x;
}

function gcd(a: bigint, b: bigint): bigint {
  let x = abs(a);
  let y = abs(b);
  while (y !== B0) [x, y] = [y, x % y];
  return x;
}

/** `n / d` in lowest terms. Accepts safe integers or bigints. */
export function rational(numerator: bigint | number, denominator: bigint | number = 1): Rational {
  const n = BigInt(numerator);
  const d = BigInt(denominator);
  if (d === B0) throw new Error("rational: zero denominator");
  const sign = d < B0 ? -B1 : B1;
  const g = gcd(n, d) || B1;
  return { n: (sign * n) / g, d: abs(d) / g };
}

const ZERO = rational(0);

function pow10(exponent: number): bigint {
  let result = B1;
  for (let i = 0; i < exponent; i++) result *= B10;
  return result;
}

function add(a: Rational, b: Rational): Rational {
  return rational(a.n * b.d + b.n * a.d, a.d * b.d);
}

function sub(a: Rational, b: Rational): Rational {
  return rational(a.n * b.d - b.n * a.d, a.d * b.d);
}

function mul(a: Rational, b: Rational): Rational {
  return rational(a.n * b.n, a.d * b.d);
}

function div(a: Rational, b: Rational): Rational {
  return rational(a.n * b.d, a.d * b.n);
}

function cmp(a: Rational, b: Rational): number {
  const diff = a.n * b.d - b.n * a.d;
  return diff < B0 ? -1 : diff > B0 ? 1 : 0;
}

function isZero(a: Rational): boolean {
  return a.n === B0;
}

function negate(a: Rational): Rational {
  return { n: -a.n, d: a.d };
}

function absolute(a: Rational): Rational {
  return { n: abs(a.n), d: a.d };
}

/** Half away from zero at `digits` decimal places (negative digits round left of the point). */
function roundHalfAway(a: Rational, digits: number): { readonly value: Rational; readonly tie: boolean } {
  const scaleUp = digits >= 0 ? pow10(digits) : B1;
  const scaleDown = digits >= 0 ? B1 : pow10(-digits);
  // y = |a| * 10^digits as yn / yd.
  const yn = abs(a.n) * scaleUp;
  const yd = a.d * scaleDown;
  const twice = B2 * yn;
  const tie = twice % yd === B0 && (twice / yd) % B2 === B1;
  const rounded = (twice + yd) / (B2 * yd); // floor(y + 1/2)
  const signed = a.n < B0 ? -rounded : rounded;
  return { value: rational(signed * scaleDown, scaleUp), tie };
}

/** Nearest double to the rational (exact enough: both conversions are within 1 ulp here). */
export function toNumber(a: Rational): number {
  const value = Number(a.n) / Number(a.d);
  return value === 0 ? 0 : value;
}

// ---------------------------------------------------------------------------
// Expressions
// ---------------------------------------------------------------------------

export type BinaryOp = "+" | "-" | "*" | "/";
export type Aggregate = "SUM" | "MIN" | "MAX";

export type Expr =
  | { readonly kind: "num"; readonly value: Rational }
  | { readonly kind: "neg"; readonly arg: Expr }
  | { readonly kind: "bin"; readonly op: BinaryOp; readonly left: Expr; readonly right: Expr }
  | { readonly kind: "agg"; readonly fn: Aggregate; readonly args: readonly Expr[] }
  | { readonly kind: "abs"; readonly arg: Expr }
  | { readonly kind: "round"; readonly arg: Expr; readonly digits: number }
  | { readonly kind: "if"; readonly cond: Expr; readonly then: Expr; readonly otherwise: Expr };

/** Exact decimal text of a literal, e.g. `-12.5` or `0.07`. */
export function decimalText(value: Rational): string {
  let scale = 0;
  let scaled = value;
  while (scaled.d !== B1) {
    scaled = mul(scaled, rational(10));
    scale++;
    if (scale > 20) throw new Error("decimalText: not a finite decimal");
  }
  const negative = scaled.n < B0;
  const digits = abs(scaled.n).toString().padStart(scale + 1, "0");
  const text = scale === 0 ? digits : `${digits.slice(0, -scale)}.${digits.slice(-scale)}`;
  return negative ? `-${text}` : text;
}

/** Binding strength: 1 for `+ -`, 2 for `* /`, 3 for unary minus (and negative literals), 4 for atoms. */
function precedence(expr: Expr): number {
  switch (expr.kind) {
    case "bin":
      return expr.op === "+" || expr.op === "-" ? 1 : 2;
    case "neg":
      return 3;
    case "num":
      return expr.value.n < B0 ? 3 : 4;
    default:
      return 4;
  }
}

/**
 * Formula text without a leading `=`. Parentheses appear only where Excel's
 * precedence needs them (left-associative binary operators), so the parser's
 * precedence handling is exercised too.
 */
export function render(expr: Expr, minPrecedence = 0): string {
  let text: string;
  switch (expr.kind) {
    case "num":
      text = decimalText(expr.value);
      break;
    case "neg":
      text = `-${render(expr.arg, 3)}`;
      break;
    case "bin": {
      const p = precedence(expr);
      text = `${render(expr.left, p)}${expr.op}${render(expr.right, p + 1)}`;
      break;
    }
    case "agg":
      text = `${expr.fn}(${expr.args.map((arg) => render(arg)).join(",")})`;
      break;
    case "abs":
      text = `ABS(${render(expr.arg)})`;
      break;
    case "round":
      text = `ROUND(${render(expr.arg)},${expr.digits})`;
      break;
    case "if":
      text = `IF(${render(expr.cond)},${render(expr.then)},${render(expr.otherwise)})`;
      break;
  }
  return precedence(expr) < minPrecedence ? `(${text})` : text;
}

// ---------------------------------------------------------------------------
// Evaluation
// ---------------------------------------------------------------------------

type Value = { readonly kind: "num"; readonly value: Rational } | { readonly kind: "error"; readonly code: ExcelErrorCode };

export interface Evaluation {
  readonly value: CellScalar;
  /**
   * A `ROUND` whose argument is a computed value lying exactly halfway between
   * two results. HyperFormula 3.5 rounds as `Math.round(x * 10^n) / 10^n` on the
   * binary double, so for such a value (398/80 = 4.975, or 1.005 typed as a
   * literal) it can round toward zero where Excel rounds away from zero. P2
   * skips these expressions; ties on literals are kept and checked.
   */
  readonly computedRoundTie: boolean;
}

function isLiteral(expr: Expr): boolean {
  return expr.kind === "num" || (expr.kind === "neg" && isLiteral(expr.arg));
}

class Evaluator {
  computedRoundTie = false;

  eval(expr: Expr): Value {
    switch (expr.kind) {
      case "num":
        return { kind: "num", value: expr.value };
      case "neg": {
        const arg = this.eval(expr.arg);
        return arg.kind === "error" ? arg : { kind: "num", value: negate(arg.value) };
      }
      case "abs": {
        const arg = this.eval(expr.arg);
        return arg.kind === "error" ? arg : { kind: "num", value: absolute(arg.value) };
      }
      case "bin": {
        const left = this.eval(expr.left);
        const right = this.eval(expr.right);
        if (left.kind === "error") return left;
        if (right.kind === "error") return right;
        switch (expr.op) {
          case "+":
            return { kind: "num", value: add(left.value, right.value) };
          case "-":
            return { kind: "num", value: sub(left.value, right.value) };
          case "*":
            return { kind: "num", value: mul(left.value, right.value) };
          case "/":
            return isZero(right.value)
              ? { kind: "error", code: "#DIV/0!" }
              : { kind: "num", value: div(left.value, right.value) };
        }
        break;
      }
      case "agg": {
        const values = expr.args.map((arg) => this.eval(arg));
        const error = values.find((value) => value.kind === "error");
        if (error !== undefined) return error;
        const numbers = values.map((value) => (value.kind === "num" ? value.value : ZERO));
        if (expr.fn === "SUM") return { kind: "num", value: numbers.reduce(add, ZERO) };
        const pick = expr.fn === "MIN" ? -1 : 1;
        return { kind: "num", value: numbers.reduce((best, next) => (cmp(next, best) === pick ? next : best)) };
      }
      case "round": {
        const arg = this.eval(expr.arg);
        if (arg.kind === "error") return arg;
        const rounded = roundHalfAway(arg.value, expr.digits);
        if (rounded.tie && !isLiteral(expr.arg)) this.computedRoundTie = true;
        return { kind: "num", value: rounded.value };
      }
      case "if": {
        const cond = this.eval(expr.cond);
        if (cond.kind === "error") return cond;
        return isZero(cond.value) ? this.eval(expr.otherwise) : this.eval(expr.then);
      }
    }
  }
}

export function evaluate(expr: Expr): Evaluation {
  const evaluator = new Evaluator();
  const result = evaluator.eval(expr);
  const value: CellScalar = result.kind === "error" ? { kind: "error", code: result.code } : toNumber(result.value);
  return { value, computedRoundTie: evaluator.computedRoundTie };
}
