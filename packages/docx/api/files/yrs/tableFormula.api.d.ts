// @betteroffice/docx declaration yrs/tableFormula.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import { type Exact } from './exactNumber';
import { type TablePayload } from './storyPlainText';
/**
 * Word's table formulas (`=SUM(ABOVE) \# "0.00"`), read with the separators of a language: where
 * the decimal mark is a comma, arguments are separated by `;` or by a comma not between digits.
 */
/** Errors that a cell can show; {@link FormulaErrorCode} has the others, which are only returned. */
export declare const FORMULA_ERRORS: {
    readonly 'missing-cell': "Not In Table";
    readonly 'no-cells': "No Cells";
    readonly cycle: "Circular Reference";
    readonly 'divide-by-zero': "Zero Divide";
    readonly 'not-a-number': "Not a Number";
    readonly 'too-large': "Number Too Large";
};
export type FormulaCellError = keyof typeof FORMULA_ERRORS;
export type FormulaErrorCode = FormulaCellError | 'syntax' | 'unknown-function' | 'argument-count' | 'picture' | 'unsupported' | 'ambiguous-number' | 'too-complex' | 'inexact';
export declare class FormulaError extends Error {
    readonly code: FormulaErrorCode;
    private readonly detail;
    constructor(code: FormulaErrorCode, detail?: string);
    /** It comes from the values in the table, which can be corrected without touching the formula. */
    get dependsOnValues(): boolean;
    /** What the cell shows, or `null` when the formula or a number it needs could not be read. */
    text(errors?: Partial<Record<FormulaCellError, string>>): string | null;
}
/**
 * The number format of a field code, and the switches that keep the look of its result. Any other
 * switch is `unsupported`.
 */
export declare function formulaSwitches(instruction: string): {
    picture: string | null;
    kept: string;
};
/** The formula of a field code without its switches, and its numeric picture. */
export declare function describeFormula(instruction: string): {
    formula: string;
    format: string | null;
};
/** Writes `value` as Word's numeric picture says; a missing `#` digit takes no room. */
export declare function formatNumber(number: Exact | number, picture: string, language: string): string;
/** Text of a cell, and its formulas as they stand in it; one that is `unreadable` holds more than its code. */
export type FormulaCellPart = string | {
    instruction: string;
    result: string;
    unreadable?: boolean;
};
/** Calculates the formulas of one table; a formula another one reads is calculated first. */
export declare class TableFormulas {
    private readonly read;
    private readonly language;
    private readonly rows;
    private readonly places;
    private readonly headers;
    private readonly parts;
    private readonly shown;
    private readonly numbers;
    private readonly reading;
    private work;
    private mixed?;
    constructor(table: TablePayload, read: (story: string) => readonly FormulaCellPart[], language: string);
    /** What `instruction` shows in the cell of `story`. Throws a {@link FormulaError}. */
    calculate(story: string, instruction: string): string;
    private spend;
    private evaluate;
    private result;
    /** The cells on one side of a formula, from the one beside it on. */
    private side;
    private number;
    private partsOf;
    /** Whether a cell of the table is {@link writtenOtherwise}, by the results stored in it. */
    private otherwise;
    /** The text of a cell, and its value where one formula makes all its digits. */
    private show;
}
