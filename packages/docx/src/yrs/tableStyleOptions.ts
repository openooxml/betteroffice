/** The table styles a document can use, with what a picker needs to draw a preview of each. */

import { builtinTableStylesWire } from '../docx/parseWasm';
import type { BorderSpec } from '../types/colors';
import type { Theme } from '../types/drawingml';
import type { TableBorders, TableCellFormatting, TextFormatting } from '../types/formatting';
import type { Style, StyleDefinitions } from '../types/styles';
import { resolveColorToHex } from '../utils/drawingmlColor';
import { tableLookFlags } from './tableParagraphFormatting';

export type DocxTableStyleRegionName = NonNullable<Style['tblStylePr']>[number]['type'];

/** A border of a table style region; `null` removes the one a wider region draws. */
export type DocxTableStyleBorder = { style: BorderSpec['style']; size: number; color?: string } | null;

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

let builtins: BuiltinTableStyle[] | undefined;

export function builtinTableStyles(): BuiltinTableStyle[] {
  return (builtins ??= JSON.parse(builtinTableStylesWire()) as BuiltinTableStyle[]);
}

/**
 * Whether the table style id `styleId` stands for Word's style `builtin`. Where a table of the file
 * names that id without a definition, the engine gives the style the id with `_` and a number.
 */
export const isBuiltinTableStyle = (styleId: string | null | undefined, builtin: string): boolean =>
  styleId === builtin || styleId?.replace(/_\d+$/, '') === builtin;

/** Every style option of a table without a look of its own: that of its style, else of the default one. */
export function inheritedTableLook(definitions: StyleDefinitions | undefined, styleId: string | null | undefined): ReturnType<typeof tableLookFlags> {
  const tables = (definitions?.styles ?? []).filter((style) => style.type === 'table');
  const style = tables.find((entry) => entry.styleId === styleId) ?? tables.find((entry) => entry.default);
  return tableLookFlags(style?.tblPr?.look);
}

const SIDES = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'] as const;

function region(
  borders: TableBorders | undefined, cell: TableCellFormatting | undefined, text: TextFormatting | undefined,
  theme: Theme | undefined
): DocxTableStyleRegion {
  const result: DocxTableStyleRegion = {};
  const fill = resolveColorToHex(cell?.shading?.fill, theme);
  const color = resolveColorToHex(text?.color, theme);
  if (fill) result.fill = fill;
  if (color) result.color = color;
  if (text?.bold !== undefined) result.bold = text.bold;
  if (text?.italic !== undefined) result.italic = text.italic;
  for (const side of SIDES) {
    const border = cell?.borders?.[side] ?? borders?.[side];
    if (!border) continue;
    const line = resolveColorToHex(border.color, theme);
    (result.borders ??= {})[side] = border.style === 'none' || border.style === 'nil' ? null
      : { style: border.style, size: border.size ?? 0, ...(line ? { color: line } : {}) };
  }
  return result;
}

function option(style: Style, builtin: boolean, theme: Theme | undefined): DocxTableStyleOption {
  const regions: DocxTableStyleOption['regions'] = {
    wholeTable: region(style.tblPr?.borders, style.tcPr, style.rPr, theme),
  };
  for (const part of style.tblStylePr ?? []) {
    const own = region(part.tblPr?.borders, part.tcPr, part.rPr, theme);
    regions[part.type] = part.type === 'wholeTable'
      ? { ...regions.wholeTable, ...own, borders: { ...regions.wholeTable?.borders, ...own.borders } } : own;
  }
  return { styleId: style.styleId, name: style.name ?? style.styleId, builtin, regions };
}

/** The document's table styles but its default one, then the built-in ones it does not define. */
export function tableStyleOptions(definitions: StyleDefinitions | undefined, theme: Theme | undefined): DocxTableStyleOption[] {
  if (!definitions) return [];
  const own = definitions.styles.filter((style) => style.type === 'table');
  const names = new Set(own.map((style) => style.name));
  const ids = new Set(definitions.styles.map((style) => style.styleId));
  return [
    ...own.filter((style) => !style.default && !style.hidden && !style.semiHidden).map((style) => option(style, false, theme)),
    ...builtinTableStyles().filter(({ style }) => !names.has(style.name) && !ids.has(style.styleId))
      .map(({ style }) => option(style, true, theme)),
  ];
}

/** Whether `error` is the engine's refusal of a table style that neither the document nor Word defines. @internal */
export function isUnknownTableStyleRefusal(error: unknown): boolean {
  return (error instanceof Error ? error.message : String(error)).includes('there is no table style ');
}
