import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { preloadEditWasm } from '../wasm/edit';
import { readResidentToolbarMetadata } from './residentToolbarMetadata';

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
}, 30_000);

const metadataOf = (styles: unknown[], theme?: unknown) => readResidentToolbarMetadata(JSON.stringify({ referencedFonts: [],
  envelope: { wireVersion: 1, document: { package: { styles: { styles }, ...(theme ? { theme } : {}) } } } }));

test('toolbar_metadata_keeps_custom_style_previews_without_document_or_engine_peers', () => {
  const metadata = readResidentToolbarMetadata(JSON.stringify({ referencedFonts: ['Zed', 'Ada', 'Ada'], envelope: { wireVersion: 1, document: { package: { styles: { styles: [
    { styleId: 'Hidden', type: 'paragraph', hidden: true },
    { styleId: 'Character', type: 'character' },
    { styleId: 'Custom', type: 'paragraph', name: 'Custom heading', uiPriority: 1, rPr: { fontSize: 32, bold: true, color: { rgb: '123456' } } },
    { styleId: 'Normal', type: 'paragraph', name: 'Normal', uiPriority: 0 },
  ] } } } } }));
  const { tableStyles, ...paragraph } = metadata;
  expect(paragraph).toEqual({ styles: [
    { styleId: 'Normal', name: 'Normal', priority: 0, fontSize: undefined, bold: undefined, italic: undefined, color: undefined },
    { styleId: 'Custom', name: 'Custom heading', priority: 1, fontSize: 32, bold: true, italic: undefined, color: '123456' },
  ], fontFamilies: ['Ada', 'Zed'], defaultText: { fontFamily: 'Calibri', fontSizePt: 11 } });
});

test('toolbar_metadata_names_the_font_of_a_paragraph_without_a_style', () => {
  const read = (styles: unknown, theme?: unknown) => readResidentToolbarMetadata(JSON.stringify({ referencedFonts: [],
    envelope: { wireVersion: 1, document: { package: { styles, ...(theme ? { theme } : {}) } } } })).defaultText;
  const docDefaults = { rPr: { fontSize: 26, fontFamily: { ascii: 'Cambria', hAnsi: 'Cambria' } } };
  expect(read({ docDefaults, styles: [] })).toEqual({ fontFamily: 'Cambria', fontSizePt: 13 });
  expect(read({ docDefaults, styles: [{ styleId: 'Normalny', type: 'paragraph', default: true, rPr: { fontSize: 23 } }] }))
    .toEqual({ fontFamily: 'Cambria', fontSizePt: 11.5 });
  expect(read({ docDefaults: { rPr: { fontSize: 22, fontFamily: { asciiTheme: 'minorHAnsi' } } }, styles: [] },
    { fontScheme: { minorFont: { latin: 'Aptos' } } })).toEqual({ fontFamily: 'Aptos', fontSizePt: 11 });
  expect(read(undefined)).toEqual({ fontFamily: 'Calibri', fontSizePt: 11 });
  const table = (style: object) => read({ docDefaults, styles: [{ styleId: 'Table', type: 'table', ...style }] });
  expect(table({ rPr: { bold: true } })).toEqual({ fontFamily: 'Cambria', fontSizePt: 13 });
  expect(table({ rPr: { fontSize: 20 } })).toBeUndefined();
  expect(table({ tblStylePr: [{ type: 'firstRow', rPr: { fontFamily: { ascii: 'Arial' } } }] })).toBeUndefined();
});

test('toolbar_metadata_lists_the_table_styles_of_the_document_before_the_built_in_ones_it_lacks', () => {
  const { tableStyles } = metadataOf([
    { styleId: 'Standardowy', type: 'table', name: 'Normal Table', default: true },
    { styleId: 'Tabela-Siatka', type: 'table', name: 'Table Grid', tblPr: { borders: { top: { style: 'single', size: 8, color: { rgb: 'C00000' } } } } },
    { styleId: 'PlainTable1', type: 'paragraph', name: 'Not a table style' },
    { styleId: 'Ukryty', type: 'table', name: 'Ukryty', semiHidden: true },
  ]);
  expect(tableStyles![0]).toEqual({ styleId: 'Tabela-Siatka', name: 'Table Grid', builtin: false,
    regions: { wholeTable: { borders: { top: { style: 'single', size: 8, color: 'C00000' } } } } });
  expect(tableStyles!.slice(1).every((style) => style.builtin)).toBe(true);
  const ids = tableStyles!.map((style) => style.styleId);
  expect(ids).toContain('TableGridLight');
  for (const id of ['TableGrid', 'PlainTable1', 'Standardowy', 'Ukryty']) expect(ids).not.toContain(id);
  expect(tableStyles!.find((style) => style.styleId === 'GridTable4-Accent1')!.regions.firstRow).toEqual({
    fill: '4472C4', color: 'FFFFFF', bold: true,
    borders: { top: { style: 'single', size: 4, color: '4472C4' }, left: { style: 'single', size: 4, color: '4472C4' },
      bottom: { style: 'single', size: 4, color: '4472C4' }, right: { style: 'single', size: 4, color: '4472C4' }, insideH: null, insideV: null },
  });
});

test('built_in_table_styles_are_previewed_in_the_theme_colors_of_the_document', () => {
  const { tableStyles } = metadataOf([], { colorScheme: { accent1: '156082', lt1: 'FFFFFF' } });
  expect(tableStyles!.find((style) => style.styleId === 'GridTable4-Accent1')!.regions.firstRow!.fill).toBe('156082');
});
