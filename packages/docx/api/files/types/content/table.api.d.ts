// @betteroffice/docx declaration types/content/table.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
/**
 * Tables (`w:tbl`), rows (`w:tr`), and cells (`w:tc`).
 */
import type { TableFormatting, TableRowFormatting, TableCellFormatting } from '../formatting';
import type { BlockContent } from './section';
import type { TablePropertyChange, TableRowPropertyChange, TableCellPropertyChange, TableStructuralChangeInfo, TrackedChangeInfo } from './trackedChange';
/**
 * Table cell (`w:tc`). Holds nested block content (paragraphs and nested
 * tables), cell-level formatting (borders, shading, vertical merge),
 * tracked property changes, and tracked structural changes for cell
 * insert/delete/merge operations.
 */
export interface TableCell {
    type: 'tableCell';
    /** Cell formatting */
    formatting?: TableCellFormatting;
    /** Cell-level tracked property changes (w:tcPrChange) */
    propertyChanges?: TableCellPropertyChange[];
    /** Tracked structural changes (cell insert/delete/merge) */
    structuralChange?: TableStructuralChangeInfo;
    /** Cell content (paragraphs, tables, etc.) */
    content: BlockContent[];
    /** Bookmark boundaries between the previous cell (or the row start) and this cell, as source XML */
    leadingBookmarks?: string[];
}
/**
 * Table row (`w:tr`) — an ordered list of `TableCell` plus row-level
 * formatting (height, repeated header, cantSplit) and tracked changes
 * for inserts/deletes.
 */
export interface TableRow {
    type: 'tableRow';
    extraAttributes?: {
        name: string;
        value: string;
    }[];
    /** The `w:tblPrEx` of the row as source XML, where it sets more than cell margins */
    propertyExceptions?: string;
    /** Row formatting */
    formatting?: TableRowFormatting;
    /** Row-level tracked property changes (w:trPrChange) */
    propertyChanges?: TableRowPropertyChange[];
    /** Tracked structural changes (row insert/delete) */
    structuralChange?: TableStructuralChangeInfo;
    /** Tracked deletion of a row whose `structuralChange` is a `tableRowInsertion`.
     * A deletion alone goes in `structuralChange`. */
    structuralDeletion?: TrackedChangeInfo;
    /** Cells in this row */
    cells: TableCell[];
    /** Bookmark boundaries between the previous row (or the table start) and this row, as source XML */
    leadingBookmarks?: string[];
    /** Bookmark boundaries after the last cell, as source XML */
    trailingBookmarks?: string[];
}
/**
 * Table (`w:tbl`) — a block-level grid of rows × cells. Tables carry
 * their own formatting layer (borders, shading, alignment, indent,
 * floating placement) and an explicit column-width grid in twips. Tables
 * can nest arbitrarily through `TableCell.content`.
 *
 * See ECMA-376 §17.4.
 */
export interface Table {
    type: 'table';
    /** Table formatting */
    formatting?: TableFormatting;
    /** Table-level tracked property changes (w:tblPrChange) */
    propertyChanges?: TablePropertyChange[];
    /** Column widths in twips */
    columnWidths?: number[];
    /** The tracked change of the grid (`w:tblGridChange`), as source XML */
    gridChange?: string;
    /** Table rows */
    rows: TableRow[];
    /** Bookmark boundaries after the last row, as source XML */
    trailingBookmarks?: string[];
}
