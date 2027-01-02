// @betteroffice/docx declaration yrs/exactNumber.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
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
    readonly root?: {
        readonly of: Exact;
        readonly to: Exact;
    };
}
/** The numbers went beyond what is calculated exactly. */
export declare class ExactSizeError extends Error {
    readonly large: boolean;
    constructor(large: boolean);
}
/** A value that is only known nearly could be on either side of what the result depends on. */
export declare class InexactError extends Error {
}
export declare const ZERO: Exact;
export declare const ONE: Exact;
/** Reads `-12.50` and `1.5e+21`. */
export declare function exactNumber(text: string | number): Exact;
/** The closest binary number, or nearly. */
export declare function approximate({ above, below }: Fraction): number;
export declare const signOf: (value: Exact) => 0 | 1 | -1;
export declare const negated: ({ above, below, off }: Exact) => Exact;
export declare const absolute: ({ above, below, off }: Exact) => Exact;
export declare function compareExact(a: Exact, b: Exact): number;
export declare function add(a: Exact, b: Exact): Exact;
export declare function multiply(a: Exact, b: Exact): Exact;
/** `by` cannot be zero. */
export declare function divide(a: Exact, by: Exact): Exact;
/** What is left of `a` after whole times `by`, with the sign of `a`. `by` cannot be zero. */
export declare const remainder: (a: Exact, by: Exact) => Exact;
export declare const truncated: (value: Exact) => Exact;
/** `value` times ten to the power `digits`, as a whole number with halves away from zero. */
export declare function scaledTo(value: Exact, digits: number): bigint;
/** Halves go away from zero; `digits` below zero round tens and hundreds. */
export declare function roundedTo(value: Exact, digits: number): Exact;
/** Exact where the result is a fraction, unless it makes too many digits. `a` cannot be zero where `by` is below it. */
export declare function power(a: Exact, by: Exact): Exact;
export {};
