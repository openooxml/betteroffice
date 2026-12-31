// @betteroffice/docx declaration yrs/storyPlainText.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { YrsLoc, YrsSession, YrsTableRange } from './index';
/** @internal */
export type PlainTextReader = Pick<YrsSession, 'storySegments'>;
/** @internal */
export declare const MAX_TABLE_COLUMNS = 16384;
interface TablePayloadCell {
    story: string;
    tcPr?: Record<string, unknown>;
}
/** @internal */
export interface TablePayloadRow {
    trPr?: Record<string, unknown>;
    cells: TablePayloadCell[];
}
/** @internal */
export interface TablePayload {
    tblPr?: Record<string, unknown>;
    grid?: unknown[];
    rows: TablePayloadRow[];
}
/** @internal How many leading rows repeat on every page the table runs onto. */
export declare function leadingHeaderRows(payload: TablePayload): number;
/** @internal */
export interface TableCellAnchor {
    row: number;
    column: number;
    rowspan: number;
    colspan: number;
    story: string;
}
/** @internal The rows a cell selection covers, grown until no merged cell of the table, whose `anchors` come row by row, reaches out of them. */
export declare function selectedTableRows(anchors: readonly Pick<TableCellAnchor, 'row' | 'rowspan'>[], { anchor, head }: {
    anchor: {
        row: number;
    };
    head: {
        row: number;
    };
}): {
    first: number;
    last: number;
};
/** Plain text of one non-table embed; tables use {@link tablePlainText}. @internal */
export declare function embedPlainText(reader: PlainTextReader, kind: string, payload: Record<string, unknown>): string;
/** Tab-separated rows, without grid padding for oversized blocks. @internal */
export declare function tablePlainText(reader: PlainTextReader, payload: TablePayload, range?: {
    top: number;
    bottom: number;
    left: number;
    right: number;
}): string[];
/** Plain text of story units `[from, to)`: paragraphs end in newlines, tables become tab-separated rows. @internal */
export declare function storyPlainText(reader: PlainTextReader, story: string, from?: number, to?: number): string;
export declare function tableRowGrid(trPr?: Record<string, unknown>): {
    before: number;
    after: number;
};
/** @internal */
export declare function tableAnchors(payload: TablePayload): {
    anchors: TableCellAnchor[];
    columns: number;
};
/** @internal The rows and columns `range` covers once grown over every merged cell it touches; ends are exclusive. */
export declare function expandedCellRange(anchors: readonly TableCellAnchor[], range: YrsTableRange): {
    top: number;
    bottom: number;
    left: number;
    right: number;
};
/**
 * @internal Whether merging `range` moves text between rows with different pending insertions or deletions.
 * Resolving one of those rows would then keep or drop text of the other.
 */
export declare function mergeMixesRowSuggestions(payload: TablePayload, range: YrsTableRange): boolean;
/** @internal Story offset of `loc`: the paragraph's span start plus the loc offset. */
export declare function storyOffsetForLoc(reader: Pick<YrsSession, 'locateParagraph'>, loc: YrsLoc): number;
export {};
