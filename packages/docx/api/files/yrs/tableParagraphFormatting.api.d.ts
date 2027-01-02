// @betteroffice/docx declaration yrs/tableParagraphFormatting.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { ParagraphFormatting, Table, TableBorders, TableCellFormatting, TableLook, TextFormatting } from '../types/document';
import type { Style } from '../types/styles';
export type RegionEdges = [top: boolean, bottom: boolean, left: boolean, right: boolean];
type NamedLookFlag = Exclude<keyof TableLook, 'value'>;
/** Every flag of `look`; a table without one has Word's default `04A0`. */
export declare function tableLookFlags(look: TableLook | undefined): Record<NamedLookFlag, boolean>;
export declare function tableCellParagraphFormatting(table: Table, style: Style | undefined, rowIndex: number, startColumn: number, endColumn: number, columns: number): ParagraphFormatting | undefined;
export declare function tableCellRunFormatting(table: Table, style: Style | undefined, rowIndex: number, startColumn: number, endColumn: number, columns: number): TextFormatting | undefined;
/** Whether a cell takes its top, bottom, left and right border from the table's outer sides. */
export declare function cellOuterEdges(rows: number, rowIndex: number, startColumn: number, endColumn: number, totalColumns: number): RegionEdges;
/** The sides with `start` and `end` read as `left` and `right` where the file names only those. A `bidi` table keeps them. */
export declare function leftRightBorders<T extends TableBorders | undefined>(borders: T, bidi: boolean): T;
/** The shading and edge borders a cell takes from its table style's `tcPr` and active conditional parts. */
export declare function tableCellStyleProperties(table: Table, style: Style | undefined, rowIndex: number, startColumn: number, endColumn: number, columns: number, rowspan: number, outer: RegionEdges): Pick<TableCellFormatting, 'shading' | 'borders'> | undefined;
export declare function tableColumnCount(table: Table): number;
export {};
