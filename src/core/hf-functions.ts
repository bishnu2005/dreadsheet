/**
 * Worksheet functions DreadSheet registers with HyperFormula, replacing the
 * built-in implementation where it does not match Excel.
 *
 * IRR: HyperFormula 3.5 runs Newton's method from the guess and returns
 * `#NUM!` when it does not converge in 50 steps, which happens for long
 * monthly series (60 or 360 cash flows) whose rate Excel finds. This version
 * runs the same Newton search first, so it returns the root Newton reaches
 * from the guess, as Excel does; when Newton fails it brackets a sign change
 * of the net present value around the guess and bisects it. It returns
 * `#NUM!` only when the flows have no sign change or no root exists in
 * (-0.99, 100] (for example `[1, -1, 1]`).
 *
 * Registration is global to HyperFormula (a static function registry), so
 * every instance the core builds uses it; `registerParityFunctions` is
 * idempotent.
 */
import { CellError, ErrorType, FunctionArgumentType, FunctionPlugin, HyperFormula, type SimpleRangeValue } from "hyperformula";

/** Newton steps before falling back to bracketing; HyperFormula and Excel use a similar budget. */
const NEWTON_STEPS = 50;
/** Rate change that ends the search, as in HyperFormula. */
const RATE_TOLERANCE = 1e-10;
const LOWEST_RATE = -0.99;
const HIGHEST_RATE = 100;

/** Net present value at `rate` of `values` paid at periods 0, 1, 2, ... and its derivative. */
function npvAndSlope(values: readonly number[], rate: number): { npv: number; slope: number } {
  let npv = 0;
  let slope = 0;
  const base = 1 + rate;
  let factor = 1;
  for (let i = 0; i < values.length; i++) {
    npv += values[i] / factor;
    if (i > 0) slope -= (i * values[i]) / (factor * base);
    factor *= base;
  }
  return { npv, slope };
}

function newton(values: readonly number[], guess: number): number | undefined {
  let rate = guess;
  const scale = Math.max(1, ...values.map((value) => Math.abs(value)));
  for (let step = 0; step < NEWTON_STEPS; step++) {
    const { npv, slope } = npvAndSlope(values, rate);
    if (!Number.isFinite(npv) || !Number.isFinite(slope)) return undefined;
    if (Math.abs(npv) <= 1e-13 * scale) return rate;
    if (Math.abs(slope) < 1e-300) return undefined;
    let next = rate - npv / slope;
    if (!Number.isFinite(next)) return undefined;
    if (next <= -1) next = (rate - 1) / 2;
    if (Math.abs(next - rate) < RATE_TOLERANCE) return next;
    rate = next;
  }
  return undefined;
}

/** Bisection on a sign change of the NPV; `undefined` when the bracket holds none. */
function bisect(values: readonly number[], low: number, high: number): number | undefined {
  let a = low;
  let b = high;
  let fa = npvAndSlope(values, a).npv;
  const fb = npvAndSlope(values, b).npv;
  if (!Number.isFinite(fa) || !Number.isFinite(fb) || Math.sign(fa) === Math.sign(fb)) return undefined;
  for (let step = 0; step < 200 && b - a > RATE_TOLERANCE * Math.max(1, Math.abs(a)); step++) {
    const mid = (a + b) / 2;
    const fm = npvAndSlope(values, mid).npv;
    if (!Number.isFinite(fm)) return undefined;
    if (fm === 0) return mid;
    if (Math.sign(fm) === Math.sign(fa)) {
      a = mid;
      fa = fm;
    } else {
      b = mid;
    }
  }
  return (a + b) / 2;
}

/** Rates scanned for a sign change, finer near 0 where business rates sit. */
function scanRates(): number[] {
  const rates: number[] = [];
  for (let r = LOWEST_RATE; r < -0.1; r += 0.01) rates.push(r);
  for (let r = -0.1; r < 0.1; r += 0.0005) rates.push(r);
  for (let r = 0.1; r < 2; r += 0.01) rates.push(r);
  for (let r = 2; r <= HIGHEST_RATE; r *= 1.1) rates.push(r);
  return rates;
}

const SCAN = scanRates();

/**
 * The internal rate of return of `values` from `guess`, or `undefined` when
 * there is none to find. Exported for tests.
 */
export function internalRateOfReturn(values: readonly number[], guess = 0.1): number | undefined {
  if (!values.some((value) => value > 0) || !values.some((value) => value < 0)) return undefined;
  const found = newton(values, guess);
  if (found !== undefined && found > -1 && Number.isFinite(found)) return found;
  // Newton did not converge: the bracket around a sign change nearest the guess.
  let best: number | undefined;
  let previous = SCAN[0];
  let previousNpv = npvAndSlope(values, previous).npv;
  for (const rate of SCAN.slice(1)) {
    const npv = npvAndSlope(values, rate).npv;
    if (Number.isFinite(npv) && Number.isFinite(previousNpv) && Math.sign(npv) !== Math.sign(previousNpv)) {
      const root = bisect(values, previous, rate);
      if (root !== undefined && (best === undefined || Math.abs(root - guess) < Math.abs(best - guess))) best = root;
    }
    previous = rate;
    previousNpv = npv;
  }
  return best;
}

/** A value HyperFormula keeps as a typed number (percent, currency) carries its number in `val`. */
function numberOf(value: unknown): number | undefined {
  if (typeof value === "number") return value;
  if (typeof value === "object" && value !== null && "val" in value) {
    const inner = (value as { readonly val: unknown }).val;
    return typeof inner === "number" ? inner : undefined;
  }
  return undefined;
}

class ParityFinancialPlugin extends FunctionPlugin {
  static implementedFunctions = {
    IRR: {
      method: "irr",
      parameters: [{ argumentType: FunctionArgumentType.RANGE }, { argumentType: FunctionArgumentType.NUMBER, defaultValue: 0.1 }],
    },
  };

  irr(ast: unknown, state: unknown): unknown {
    const args = (ast as { readonly args: unknown }).args;
    return this.runFunction(args as never, state as never, this.metadata("IRR"), (range: SimpleRangeValue, guess: number) => {
      if (guess <= -1) return new CellError(ErrorType.VALUE);
      const values: number[] = [];
      // Excel ignores text, logical values, and empty cells in the range; an error propagates.
      for (const value of range.valuesFromTopLeftCorner()) {
        if (value instanceof CellError) return value;
        const number = numberOf(value);
        if (number !== undefined) values.push(number);
      }
      const rate = internalRateOfReturn(values, guess);
      return rate === undefined ? new CellError(ErrorType.NUM) : rate;
    });
  }
}

let registered = false;

/** Registers DreadSheet's functions with HyperFormula once, before the first instance is built. */
export function registerParityFunctions(): void {
  if (registered) return;
  HyperFormula.registerFunction("IRR", ParityFinancialPlugin, { enGB: { IRR: "IRR" } });
  registered = true;
}
