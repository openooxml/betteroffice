// @betteroffice/docx declaration yrs/tableStyleOptions.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
/** The table styles a document can use, with what a picker needs to draw a preview of each. */
import type { BorderSpec } from '../types/colors';
import type { Theme } from '../types/drawingml';
import type { Style, StyleDefinitions } from '../types/styles';
import { tableLookFlags } from './tableParagraphFormatting';
export type DocxTableStyleRegionName = NonNullable<Style['tblStylePr']>[number]['type'];
/** A border of a table style region; `null` removes the one a wider region draws. */
export type DocxTableStyleBorder = {
    style: BorderSpec['style'];
    size: number;
    color?: string;
} | null;
/** What a table style draws in one region of a table. Colors are RGB hex without `#`. */
export type DocxTableStyleRegion = {
    fill?: string;
    color?: string;
    bold?: boolean;
    italic?: boolean;
    borders?: Partial<Record<'top' | 'left' | 'bottom' | 'right' | 'insideH' | 'insideV', DocxTableStyleBorder>>;
};
export type DocxTableStyleOption = {
    styleId: string;
    name: string;
    /** One of the styles Word offers everywhere, which this document does not define yet. */
    builtin: boolean;
    regions: Partial<Record<DocxTableStyleRegionName, DocxTableStyleRegion>>;
};
export interface BuiltinTableStyle {
    style: Style;
    /** The `w:style` element a file that uses the style holds. */
    xml: string;
}
export declare function builtinTableStyles(): BuiltinTableStyle[];
/**
 * Whether the table style id `styleId` stands for Word's style `builtin`. Where a table of the file
 * names that id without a definition, the engine gives the style the id with `_` and a number.
 */
export declare const isBuiltinTableStyle: (styleId: string | null | undefined, builtin: string) => boolean;
/** Every style option of a table without a look of its own: that of its style, else of the default one. */
export declare function inheritedTableLook(definitions: StyleDefinitions | undefined, styleId: string | null | undefined): ReturnType<typeof tableLookFlags>;
/** The document's table styles but its default one, then the built-in ones it does not define. */
export declare function tableStyleOptions(definitions: StyleDefinitions | undefined, theme: Theme | undefined): DocxTableStyleOption[];
/** Whether `error` is the engine's refusal of a table style that neither the document nor Word defines. @internal */
export declare function isUnknownTableStyleRefusal(error: unknown): boolean;
