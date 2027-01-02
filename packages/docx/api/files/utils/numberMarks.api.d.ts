// @betteroffice/docx declaration utils/numberMarks.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
export interface NumberMarks {
    decimal: '.' | ',';
    /** A space stands for any mark other than a dot or a comma. */
    group: '.' | ',' | ' ';
}
/** How `language` writes numbers with Latin digits; English for an unknown one. */
export declare function numberMarks(language: string): NumberMarks;
