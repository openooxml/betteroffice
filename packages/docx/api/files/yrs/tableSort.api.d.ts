// @betteroffice/docx declaration yrs/tableSort.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
/** Order of table rows by one column; without `type` the values decide between date, number and text. */
export interface DocxTableSortKey {
    /** Zero-based column. */
    column: number;
    direction: 'ascending' | 'descending';
    type?: 'text' | 'number' | 'date';
}
/**
 * Milliseconds of a date: `2.03.2025`, `2.03.25`, `2025-03-02`, `2 March 2025`, `March 2, 2025` or `III 2025`,
 * with or without a time. `monthFirst` reads `3/2/25` as March 2; with dots the day always comes first.
 */
export declare function readTableDate(text: string, language: string, monthFirst?: boolean): number | null;
/** The new order of `rows`, blanks before every value and equal rows as they were, or the reason it cannot be told. */
export declare function sortRows(rows: readonly (readonly string[])[], keys: readonly DocxTableSortKey[], language: string): number[] | string;
