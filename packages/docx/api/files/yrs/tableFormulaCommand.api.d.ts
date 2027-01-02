// @betteroffice/docx declaration yrs/tableFormulaCommand.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { YrsCellLoc, YrsLoc, YrsStoryRange, YrsTableRange } from './index';
import type { DocxTableFormulaPatch, DocxTableFormulasPatch, DocxWorkerCommandEngine } from './residentCommandProtocol';
/** An instruction and result for the formula at `at`. */
export interface FormulaWrite {
    at: YrsLoc;
    instruction: string;
    result: string;
}
/** `over` is the text the inserted formula takes the place of. */
export type FormulaEdit = {
    insert: FormulaWrite;
    over: YrsStoryRange | null;
} | {
    update: FormulaWrite[];
};
/** The formula a command would change and its number format. */
export declare function cellFormula(engine: DocxWorkerCommandEngine, selected: YrsStoryRange): {
    formula: string;
    format: string | null;
} | null;
/** Calculates the new formula of a cell, or every formula of its table, or says why it cannot. */
export declare function prepareFormulas(engine: DocxWorkerCommandEngine, { focused, range }: {
    focused: YrsCellLoc;
    range: YrsTableRange;
}, patch: DocxTableFormulaPatch | DocxTableFormulasPatch, selected: YrsStoryRange): FormulaEdit | {
    reason: string;
};
