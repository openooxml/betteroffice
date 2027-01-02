/** A fraction of whole numbers, `below` above zero and not always in lowest terms: amounts such as 0.29 have no exact binary number. */
interface Fraction {
  readonly above: bigint;
  readonly below: bigint;
}

/** What is calculated is the fraction itself, except for a root such as that of 2. */
export interface Exact extends Fraction {
  /** How far the true value can be from the fraction. */
  readonly off?: Fraction;
  /** The value is `of`, which is above zero, to the power `to`; neither is `off`. */
  readonly root?: { readonly of: Exact; readonly to: Exact };
}

/** The numbers went beyond what is calculated exactly. */
export class ExactSizeError extends Error {
  constructor(readonly large: boolean) {
    super(large ? 'number too large' : 'number too long');
  }
}

/** A value that is only known nearly could be on either side of what the result depends on. */
export class InexactError extends Error {}

const MAX_BITS = 20_000;
const LIMIT = 1n << BigInt(MAX_BITS);
/** How far a power of binary numbers can be from the true one, as a part of it: much more than engines are. */
const POWER_ERROR = 2 ** -45;
/** The same for a number turned into a binary one. */
const BINARY_ERROR = 2 ** -50;
const TINY = 1e-280;

export const ZERO: Exact = { above: 0n, below: 1n };
export const ONE: Exact = { above: 1n, below: 1n };

const size = (value: bigint) => value < 0n ? -value : value;
/** The bits of a whole number above zero, up to three too many. */
const bitsOf = (value: bigint) => value.toString(16).length * 4;
const longest = ({ above, below }: Fraction) => bitsOf(size(above) > below ? size(above) : below);
/** The power of two near a fraction above zero, up to four too high or too low. */
const powerOfTwo = ({ above, below }: Fraction) => bitsOf(above) - bitsOf(below);

function exact(above: bigint, below: bigint): Exact {
  if (size(above) >= LIMIT || below >= LIMIT) throw new ExactSizeError(size(above) / below >= 10n ** 15n);
  return { above, below };
}

/** `value` with `off`, which is made a little larger where that makes it shorter. */
function within({ above, below }: Exact, off: Fraction): Exact {
  const length = longest(off);
  if (length <= 200) return { above, below, off };
  const shift = BigInt(64 + bitsOf(off.below) - bitsOf(off.above));
  return { above, below, off: shift < 0n ? { above: (off.above / (off.below << -shift) + 1n) << -shift, below: 1n }
    : { above: (off.above << shift) / off.below + 1n, below: 1n << shift } };
}

const offOf = ({ off }: Exact): Fraction => off ?? ZERO;
const sizeOf = ({ above, below }: Fraction): Fraction => ({ above: size(above), below });
const sum = (a: Fraction, b: Fraction): Fraction => ({ above: a.above * b.below + b.above * a.below, below: a.below * b.below });
const times = (a: Fraction, b: Fraction): Fraction => ({ above: a.above * b.above, below: a.below * b.below });
const less = (a: Fraction, b: Fraction): Fraction => sum(a, { above: -b.above, below: b.below });

/** What `read` makes of `value`, which must be the same for the least and the most it can be. */
function certain<T>(value: Exact, read: (value: Fraction) => T): T {
  if (!value.off) return read(value);
  const result = read(less(value, value.off));
  if (result !== read(sum(value, value.off))) throw new InexactError();
  return result;
}

/** Reads `-12.50` and `1.5e+21`. */
export function exactNumber(text: string | number): Exact {
  const [, sign, whole, fraction = '', power = '0'] = /^(-?)(\d+)(?:\.(\d+))?(?:e([-+]\d+))?$/.exec(String(text)) ?? [];
  if (whole === undefined) throw new ExactSizeError(true);
  const shift = Number(power) - fraction.length;
  const digits = BigInt(`${sign}${whole}${fraction}`);
  return shift < 0 ? exact(digits, 10n ** BigInt(-shift)) : exact(digits * 10n ** BigInt(shift), 1n);
}

/** The closest binary number, or nearly. */
export function approximate({ above, below }: Fraction): number {
  // Each side loses only its own last bits: with those of the longer one, the other could be nothing.
  const [top, bottom] = [size(above), below].map((value) => Math.max(0, bitsOf(value) - 100)) as [number, number];
  const half = Math.trunc((top - bottom) / 2);
  return Number(above >> BigInt(top)) / Number(below >> BigInt(bottom)) * 2 ** half * 2 ** (top - bottom - half);
}

const signOfFraction = ({ above }: Fraction) => above > 0n ? 1 : above < 0n ? -1 : 0;
export const signOf = (value: Exact) => value.root ? 1 : certain(value, signOfFraction);
export const negated = ({ above, below, off }: Exact): Exact => ({ above: -above, below, off });
export const absolute = ({ above, below, off }: Exact): Exact => ({ above: size(above), below, off });

export function compareExact(a: Exact, b: Exact): number {
  if (!a.off && !b.off) return signOfFraction({ above: a.above * b.below - b.above * a.below, below: 1n });
  if (!b.off && b.above === 0n) return signOf(a);
  return !a.off && a.above === 0n ? -signOf(b) : signOf(add(a, negated(b)));
}

function addedExactly(a: Fraction, b: Fraction): Exact {
  if (a.below === b.below) return exact(a.above + b.above, a.below);
  if (a.below % b.below === 0n) return exact(a.above + b.above * (a.below / b.below), a.below);
  if (b.below % a.below === 0n) return exact(a.above * (b.below / a.below) + b.above, b.below);
  return exact(a.above * b.below + b.above * a.below, a.below * b.below);
}

export function add(a: Exact, b: Exact): Exact {
  const result = addedExactly(a, b);
  return a.off || b.off ? within(result, sum(offOf(a), offOf(b))) : result;
}

export function multiply(a: Exact, b: Exact): Exact {
  const result = exact(a.above * b.above, a.below * b.below);
  return a.off || b.off ? within(result, sum(sum(times(sizeOf(a), offOf(b)), times(sizeOf(b), offOf(a))), times(offOf(a), offOf(b)))) : result;
}

const overturned = ({ above, below }: Fraction): Fraction => above < 0n ? { above: -below, below: -above } : { above: below, below: above };

/** `by` cannot be zero. */
export function divide(a: Exact, by: Exact): Exact {
  const over = overturned(by);
  if (!by.off) return multiply(a, over);
  // 1/(b - off) is the farthest from 1/b.
  const least = less(sizeOf(by), by.off);
  if (least.above <= 0n) throw new InexactError();
  return multiply(a, within(exact(over.above, over.below), times(by.off, times(overturned(sizeOf(by)), overturned(least)))));
}

/** What is left of `a` after whole times `by`, with the sign of `a`. `by` cannot be zero. */
export const remainder = (a: Exact, by: Exact) => a.off || by.off ? add(a, negated(multiply(by, truncated(divide(a, by)))))
  : exact((a.above * by.below) % (by.above * a.below), a.below * by.below);

export const truncated = (value: Exact): Exact => ({ above: certain(value, ({ above, below }) => above / below), below: 1n });

/** `value` times ten to the power `digits`, as a whole number with halves away from zero. */
export function scaledTo(value: Exact, digits: number): bigint {
  const scale = 10n ** BigInt(Math.abs(digits));
  return certain(value, ({ above, below }) => {
    const [top, bottom] = digits < 0 ? [above, below * scale] : [above * scale, below];
    const rounded = (size(top) * 2n + bottom) / (bottom * 2n);
    return top < 0n ? -rounded : rounded;
  });
}

/** More decimal places than a number below {@link LIMIT} can have before its point. */
const MAX_PLACES = Math.ceil(MAX_BITS * Math.log10(2)) + 1;

/** Halves go away from zero; `digits` below zero round tens and hundreds. */
export function roundedTo(value: Exact, digits: number): Exact {
  // A number that so many places do not change is not changed by more, and any other is too long.
  const places = Math.max(-MAX_PLACES, Math.min(digits, MAX_PLACES));
  const scale = 10n ** BigInt(Math.abs(places));
  const rounded = scaledTo(value, places);
  if (places < 0) return exact(rounded * scale, 1n);
  return !value.off && rounded * value.below === value.above * scale ? value : exact(rounded, scale);
}

function inLowestTerms({ above, below }: Fraction): Fraction {
  let [common, rest] = [size(above), below];
  while (rest) [common, rest] = [rest, common % rest];
  return { above: above / common, below: below / common };
}

/** The whole number that makes `value` to the power `degree`, if there is one. */
function wholeRoot(value: bigint, degree: bigint): bigint | null {
  if (value < 2n || degree === 1n) return value;
  const length = BigInt(bitsOf(value));
  if (degree > length) return null;
  let root = 1n << (length / degree + 1n);
  for (let next = root; next > 0n;) {
    next = ((degree - 1n) * root + value / root ** (degree - 1n)) / degree;
    if (next >= root) break;
    root = next;
  }
  return root ** degree === value ? root : null;
}

/** `a` to the power `by` without rounding, where that is a fraction and has not too many digits. */
function raisedExactly(a: Fraction, by: Fraction): Exact | null {
  const { above: times, below: degree } = inLowestTerms(by);
  if (degree !== 1n && a.above < 0n) return null;
  const { above, below } = inLowestTerms(a);
  const [top, bottom] = [wholeRoot(above, degree), wholeRoot(below, degree)];
  if (top === null || bottom === null) return null;
  if (size(top) <= 1n && bottom === 1n) return times % 2n === 0n && (top !== 0n || times === 0n) ? ONE : { above: top, below: 1n };
  if (size(times) * BigInt(longest({ above: top, below: bottom })) > BigInt(MAX_BITS)) return null;
  const raised = exact(top ** size(times), bottom ** size(times));
  return times < 0n ? divide(ONE, raised) : raised;
}

/** Exact where the result is a fraction, unless it makes too many digits. `a` cannot be zero where `by` is below it. */
export function power(a: Exact, by: Exact): Exact {
  if (a.root && !by.off) return power(a.root.of, multiply(a.root.to, by));
  const found = a.off || by.off ? null : raisedExactly(a, by);
  if (found) return found;
  // A base that binary numbers cannot hold is taken as `base` times two to the power `shift`.
  const near = a.above === 0n ? 0 : powerOfTwo(sizeOf(a));
  const shift = Math.abs(near) < 900 ? 0 : near - 4 * Math.sign(near);
  const base = approximate(shift < 0 ? { above: a.above << BigInt(-shift), below: a.below } : { above: a.above, below: a.below << BigInt(shift) });
  const exponent = approximate(by);
  let result = base ** exponent * 2 ** (shift * exponent);
  if (!Number.isFinite(result)) throw new ExactSizeError(true);
  const least = less(sizeOf(a), offOf(a));
  if (least.above <= 0n) throw new InexactError();
  const baseOff = a.off ? approximate(times(a.off, overturned(least))) * 1.01 : 0;
  const exponentOff = by.off ? approximate(by.off) * 1.01 : 0;
  const logBase = Math.log(Math.abs(base)) + shift * Math.LN2;
  let change = Math.abs(exponent) * (BINARY_ERROR + baseOff) +
    (Math.abs(logBase) + baseOff) * (Math.abs(exponent) * BINARY_ERROR + exponentOff);
  const root = !a.off && !by.off && a.above > 0n ? { of: a, to: by } : undefined;
  if (Math.abs(result) < TINY) {
    if (!root) throw new InexactError();
    // Bound the logarithm before underflow. Near one, subtract as fractions to keep the digits the exponent magnifies.
    const log = shift === 0 && Math.abs(base - 1) <= 0.5 ? Math.log1p(approximate(less(a, ONE))) : logBase;
    const magnitude = log * exponent;
    if (!Number.isFinite(magnitude) || Math.abs(log) < TINY) throw new InexactError();
    change = Math.abs(magnitude) * POWER_ERROR;
    if (magnitude + change < Math.log(TINY)) {
      const tiny = exactNumber(TINY);
      return { ...tiny, off: tiny, root };
    }
    result = Math.exp(magnitude);
  }
  if (!(change < 1)) throw new InexactError();
  const off = exactNumber(String(Math.abs(result) * (Math.expm1(change * 1.01) + POWER_ERROR)));
  return { ...within(exactNumber(String(result)), off), root };
}
