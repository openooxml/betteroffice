// @betteroffice/docx declaration yrs/residentCommandTables.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { YrsCellLoc, YrsLoc, YrsTableLoc, YrsTableRange } from './index';
import { type TableCellAnchor, type TablePayload } from './storyPlainText';
import type { DocxCommandIntent, DocxCommandSelection, DocxRowFormat, DocxWorkerCommandEngine, DocxWorkerCommandState, TableSplitRefusal } from './residentCommandProtocol';
export type TableCommandKind = 'autoFitTable' | 'insertTableRow' | 'insertTableColumn' | 'deleteTableRow' | 'deleteTableColumn' | 'deleteTable' | 'mergeTableCells' | 'splitTableCell' | 'splitTable' | 'setTableCellShading' | 'setTableBorders' | 'setTableProperties' | 'setTableHeaderRows';
export type TableCommandIntent = Extract<DocxCommandIntent, {
    kind: TableCommandKind;
}>;
export declare const MIN_COLUMN_TWIPS = 300;
export declare const MAX_TABLE_TWIPS = 31680;
export interface DocxTableCommandTarget {
    /** Width of every laid-out column once the command is applied. */
    columnWidths?: number[];
    /** What fixes the table at the sum of `columnWidths`; missing when it has these properties. */
    fixedWidth?: {
        tableLayout: 'fixed';
        widthType: 'dxa';
        width: number;
    };
    rowFormats?: DocxRowFormat[];
    focused: YrsCellLoc;
    range: YrsTableRange;
    table: YrsTableLoc;
    near: YrsLoc | null;
    /** Current row indexes in their sorted order. */
    order?: number[];
    /** Grid widths that fit the content, none when the table already has them, `null` until the document is laid out. */
    fittedColumns?: number[] | null;
}
export declare function isTableCommandKind(kind: string): kind is TableCommandKind;
/** @internal The table the selection is in, and the cells selected there. */
export declare function resolveTableTarget(engine: DocxWorkerCommandEngine, selection: DocxCommandSelection): {
    focused: YrsCellLoc;
    range: YrsTableRange;
    table: YrsTableLoc;
} | null;
export declare function nearTable(engine: DocxWorkerCommandEngine, table: YrsTableLoc): YrsLoc | null;
/** Live tables holding a story, innermost first; empty outside tables. */
export declare function liveTableAncestors(engine: DocxWorkerCommandEngine, story: string): YrsTableLoc[];
export declare function preflightTableCommand(engine: DocxWorkerCommandEngine, command: TableCommandIntent, selection: DocxCommandSelection): {
    target: DocxTableCommandTarget;
} | {
    reason: string;
};
/**
 * Halves of a floating table would overlap, a field owns the table in its result, and saving the halves
 * would lose what a merged cell, also one of a table inside, hides in the cells below its first row.
 */
export declare function tableSplitRefusal(engine: DocxWorkerCommandEngine, table: YrsTableLoc, payload: TablePayload & {
    blockId?: unknown;
}): TableSplitRefusal | null;
/** @internal The last row a cell of `range` starts in. Word gives no height to the rows below it and leaves their page breaks alone. */
export declare function lastStartingRow(anchors: readonly TableCellAnchor[], range: YrsTableRange): number;
/**
 * @internal `range` widened to hold whole every cell it touches, as the engine widens it. One slot
 * stays in its row and takes every column of its cell: Word gives a width to all of them and a
 * height to the first row alone.
 */
export declare function wholeCellRange(anchors: readonly TableCellAnchor[], range: YrsTableRange): YrsTableRange;
export declare function syncCellSelectionWithCaret(engine: DocxWorkerCommandEngine, story: string): void;
export interface TableCommandSink {
    caret(at: YrsLoc): void;
    repair(): boolean;
}
/** Runs inside the caller's discrete undo group. */
export declare function applyTableCommand(engine: DocxWorkerCommandEngine, state: DocxWorkerCommandState, command: TableCommandIntent, target: DocxTableCommandTarget, keep: YrsLoc, sink: TableCommandSink): void;
