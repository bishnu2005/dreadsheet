/**
 * Ed25519 signature verification in plain JavaScript (RFC 8032, pure Ed25519),
 * with the SHA-512 it needs (FIPS 180-4).
 *
 * Why not Web Crypto: `crypto.subtle` exists only in a secure context (https,
 * or localhost). A static export opened from another http address has none,
 * and a licence key must unlock Pro there too, offline. Verifying handles
 * only public data, so it does not need to run in constant time; nothing here
 * signs, and no private key ever reaches this code (tools/licence.ts signs).
 *
 * Numbers are BigInts made with `BigInt(...)`: the project compiles for
 * ES2017, which has no `1n` literals.
 */

const ZERO = BigInt(0);
const ONE = BigInt(1);
const TWO = BigInt(2);

// ---------------------------------------------------------------------------
// SHA-512
// ---------------------------------------------------------------------------

const BITS_64 = BigInt(64);
const MASK_64 = (ONE << BITS_64) - ONE;

/** The largest integer r with r^power <= value. */
function integerRoot(value: bigint, power: number): bigint {
  let low = ZERO;
  let high = ONE << BigInt(Math.ceil(value.toString(2).length / power) + 1);
  while (high - low > ONE) {
    const middle = (low + high) >> ONE;
    let raised = ONE;
    for (let i = 0; i < power; i++) raised *= middle;
    if (raised <= value) low = middle;
    else high = middle;
  }
  return low;
}

function firstPrimes(count: number): number[] {
  const primes: number[] = [];
  for (let n = 2; primes.length < count; n++) if (primes.every((prime) => n % prime !== 0)) primes.push(n);
  return primes;
}

interface Sha512Constants {
  /** The first 64 bits of the fractions of the square roots of the first 8 primes. */
  readonly start: readonly bigint[];
  /** The first 64 bits of the fractions of the cube roots of the first 80 primes. */
  readonly round: readonly bigint[];
}

let constants: Sha512Constants | undefined;

/** Computed from their definition on first use, so no 88-number table can hold a typing mistake. */
function sha512Constants(): Sha512Constants {
  constants ??= {
    start: firstPrimes(8).map((prime) => integerRoot(BigInt(prime) << BigInt(128), 2) & MASK_64),
    round: firstPrimes(80).map((prime) => integerRoot(BigInt(prime) << BigInt(192), 3) & MASK_64),
  };
  return constants;
}

function rotateRight(word: bigint, bits: number): bigint {
  return ((word >> BigInt(bits)) | (word << BigInt(64 - bits))) & MASK_64;
}

/** SHA-512 of `message`: 64 bytes. */
export function sha512(message: Uint8Array): Uint8Array {
  const { start, round } = sha512Constants();
  const h = [...start];
  // The message, a 1 bit, zeros, and its length in bits as a 128-bit big-endian number.
  const padded = new Uint8Array(Math.ceil((message.length + 17) / 128) * 128);
  padded.set(message);
  padded[message.length] = 0x80;
  let bits = BigInt(message.length) * BigInt(8);
  for (let i = padded.length - 1; bits > ZERO; i--) {
    padded[i] = Number(bits & BigInt(255));
    bits >>= BigInt(8);
  }
  const w = new Array<bigint>(80).fill(ZERO);
  for (let offset = 0; offset < padded.length; offset += 128) {
    for (let t = 0; t < 16; t++) {
      let word = ZERO;
      for (let j = 0; j < 8; j++) word = (word << BigInt(8)) | BigInt(padded[offset + t * 8 + j]);
      w[t] = word;
    }
    for (let t = 16; t < 80; t++) {
      const x = w[t - 15];
      const y = w[t - 2];
      const s0 = rotateRight(x, 1) ^ rotateRight(x, 8) ^ (x >> BigInt(7));
      const s1 = rotateRight(y, 19) ^ rotateRight(y, 61) ^ (y >> BigInt(6));
      w[t] = (w[t - 16] + s0 + w[t - 7] + s1) & MASK_64;
    }
    let [a, b, c, d, e, f, g, k] = h;
    for (let t = 0; t < 80; t++) {
      const s1 = rotateRight(e, 14) ^ rotateRight(e, 18) ^ rotateRight(e, 41);
      const choose = (e & f) ^ ((e ^ MASK_64) & g);
      const t1 = (k + s1 + choose + round[t] + w[t]) & MASK_64;
      const s0 = rotateRight(a, 28) ^ rotateRight(a, 34) ^ rotateRight(a, 39);
      const majority = (a & b) ^ (a & c) ^ (b & c);
      k = g;
      g = f;
      f = e;
      e = (d + t1) & MASK_64;
      d = c;
      c = b;
      b = a;
      a = (t1 + s0 + majority) & MASK_64;
    }
    [a, b, c, d, e, f, g, k].forEach((value, i) => {
      h[i] = (h[i] + value) & MASK_64;
    });
  }
  const out = new Uint8Array(64);
  h.forEach((word, i) => {
    for (let j = 7; j >= 0; j--) {
      out[i * 8 + j] = Number(word & BigInt(255));
      word >>= BigInt(8);
    }
  });
  return out;
}

// ---------------------------------------------------------------------------
// The curve: -x^2 + y^2 = 1 + d x^2 y^2 over the integers mod p
// ---------------------------------------------------------------------------

/** 2^255 - 19. */
const P = (ONE << BigInt(255)) - BigInt(19);
/** The order of the base point. */
const L = (ONE << BigInt(252)) + BigInt("27742317777372353535851937790883648493");

function mod(value: bigint): bigint {
  const rest = value % P;
  return rest >= ZERO ? rest : rest + P;
}

function power(base: bigint, exponent: bigint): bigint {
  let result = ONE;
  let square = mod(base);
  for (let e = exponent; e > ZERO; e >>= ONE) {
    if ((e & ONE) === ONE) result = mod(result * square);
    square = mod(square * square);
  }
  return result;
}

/** 1 / value, by Fermat's little theorem. */
function inverse(value: bigint): bigint {
  return power(value, P - TWO);
}

const D = mod(BigInt(-121665) * inverse(BigInt(121666)));
/** A square root of -1. */
const SQRT_MINUS_ONE = power(TWO, (P - ONE) / BigInt(4));

/** A point in extended coordinates: x = X/Z, y = Y/Z, xy = T/Z. */
interface Point {
  readonly x: bigint;
  readonly y: bigint;
  readonly z: bigint;
  readonly t: bigint;
}

const IDENTITY: Point = { x: ZERO, y: ONE, z: ONE, t: ZERO };

function add(p: Point, q: Point): Point {
  const a = mod((p.y - p.x) * (q.y - q.x));
  const b = mod((p.y + p.x) * (q.y + q.x));
  const c = mod(TWO * D * p.t * q.t);
  const d = mod(TWO * p.z * q.z);
  const e = b - a;
  const f = d - c;
  const g = d + c;
  const h = b + a;
  return { x: mod(e * f), y: mod(g * h), z: mod(f * g), t: mod(e * h) };
}

function multiply(point: Point, scalar: bigint): Point {
  let result = IDENTITY;
  let doubling = point;
  for (let s = scalar; s > ZERO; s >>= ONE) {
    if ((s & ONE) === ONE) result = add(result, doubling);
    doubling = add(doubling, doubling);
  }
  return result;
}

function samePoint(p: Point, q: Point): boolean {
  return mod(p.x * q.z - q.x * p.z) === ZERO && mod(p.y * q.z - q.y * p.z) === ZERO;
}

/** The point with this y and the given parity of x, or undefined when y is not on the curve (RFC 8032, 5.1.3). */
function pointFromY(y: bigint, odd: boolean): Point | undefined {
  if (y >= P) return undefined;
  const u = mod(y * y - ONE);
  const v = mod(D * y * y + ONE);
  // x = u v^3 (u v^7)^((p-5)/8) is a root of u/v, or of -u/v, when u/v has one.
  const v3 = mod(v * v * v);
  let x = mod(u * v3 * power(u * v3 * v3 * v, (P - BigInt(5)) / BigInt(8)));
  const check = mod(v * x * x);
  if (check !== u) {
    if (check !== mod(-u)) return undefined;
    x = mod(x * SQRT_MINUS_ONE);
  }
  if (x === ZERO && odd) return undefined;
  if (((x & ONE) === ONE) !== odd) x = P - x;
  return { x, y, z: ONE, t: mod(x * y) };
}

function littleEndian(bytes: Uint8Array): bigint {
  let value = ZERO;
  for (let i = bytes.length - 1; i >= 0; i--) value = (value << BigInt(8)) | BigInt(bytes[i]);
  return value;
}

function decodePoint(bytes: Uint8Array): Point | undefined {
  const packed = littleEndian(bytes);
  const sign = BigInt(255);
  return pointFromY(packed & ((ONE << sign) - ONE), packed >> sign === ONE);
}

/** y = 4/5, x even. */
const BASE = pointFromY(mod(BigInt(4) * inverse(BigInt(5))), false);

/**
 * Whether `signature` (64 bytes) is the Ed25519 signature of `message` under
 * `publicKey` (32 bytes): [S]B = R + [k]A with k = SHA-512(R, A, message).
 * Anything malformed is false, never an exception.
 */
export function verifyEd25519(signature: Uint8Array, message: Uint8Array, publicKey: Uint8Array): boolean {
  if (signature.length !== 64 || publicKey.length !== 32 || BASE === undefined) return false;
  const a = decodePoint(publicKey);
  const r = decodePoint(signature.subarray(0, 32));
  const s = littleEndian(signature.subarray(32));
  // S must be reduced, or every signature would have a second valid form.
  if (a === undefined || r === undefined || s >= L) return false;
  const hashed = new Uint8Array(64 + message.length);
  hashed.set(signature.subarray(0, 32));
  hashed.set(publicKey, 32);
  hashed.set(message, 64);
  const k = littleEndian(sha512(hashed)) % L;
  return samePoint(multiply(BASE, s), add(r, multiply(a, k)));
}
