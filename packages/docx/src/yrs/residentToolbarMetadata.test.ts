import { expect, test } from 'bun:test';
import { readResidentToolbarMetadata } from './residentToolbarMetadata';

test('toolbar_metadata_keeps_custom_style_previews_without_document_or_engine_peers', () => {
  const metadata = readResidentToolbarMetadata(JSON.stringify({ referencedFonts: ['Zed', 'Ada', 'Ada'], envelope: { wireVersion: 1, document: { package: { styles: { styles: [
    { styleId: 'Hidden', type: 'paragraph', hidden: true },
    { styleId: 'Character', type: 'character' },
    { styleId: 'Custom', type: 'paragraph', name: 'Custom heading', uiPriority: 1, rPr: { fontSize: 32, bold: true, color: { rgb: '123456' } } },
    { styleId: 'Normal', type: 'paragraph', name: 'Normal', uiPriority: 0 },
  ] } } } } }));
  expect(metadata).toEqual({ styles: [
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
