import { expect, test } from 'bun:test';
import { docxTextMarkAttrKeys } from './edits';
import { marksKeyToYrsAttrs, stableStringify, yrsAttrsToMarksKey } from './yrsToDocument';

test('yrsAttrsToMarksKey round-trips through marksKeyToYrsAttrs across mark shapes', () => {
  const cases: Array<Record<string, unknown>> = [
    {},
    { bold: true, italic: true, boldCs: true, italicCs: false },
    {
      superscript: true,
      allCaps: true,
      smallCaps: true,
      emboss: true,
      imprint: true,
      textShadow: true,
      textOutline: true,
      hidden: true,
      rtl: true,
      snapToGrid: false,
    },
    {
      highlight: 'yellow',
      underline: { style: 'single' },
      strike: { double: false },
      textColor: { rgb: 'C00000' },
      fontSize: { size: 24, sizeCs: 24 },
      fontFamily: { ascii: 'Calibri', hAnsi: 'Calibri', asciiTheme: 'minorHAnsi' },
      language: { eastAsia: 'en-GB', latin: 'en-US' },
      runStyle: { styleId: 'Strong' },
      characterSpacing: { kerning: 24, spacing: 20 },
      emphasisMark: { type: 'dot' },
      textEffect: { effect: 'shimmer' },
      typography: { contextualAlternates: true, ligatures: 'standard' },
    },
    {
      directionScopes: [{ start: 0, end: 4, rtl: true }],
      rPrChange: [{ info: { author: 'Ada', id: 1 }, previousFormatting: { bold: true } }],
    },
  ];
  for (const attrs of cases) {
    const key = yrsAttrsToMarksKey(attrs);
    expect(key).toBeDefined();
    const decoded = marksKeyToYrsAttrs(key);
    expect(decoded).not.toBeNull();
    expect(stableStringify(decoded)).toBe(stableStringify(attrs));
  }
});

test('yrsAttrsToMarksKey ignores non-formatting attrs and declines non-round-trippable values', () => {
  const key = yrsAttrsToMarksKey({
    bold: true,
    hyperlink: { href: 'https://example.com/a|b' },
    ins: { id: '1:1' },
    del: null,
    italic: null,
  });
  expect(key).toBe('bold:{}');
  expect(marksKeyToYrsAttrs(key)).toEqual({ bold: true });

  expect(yrsAttrsToMarksKey({ bold: false })).toBeUndefined();
  expect(yrsAttrsToMarksKey({ snapToGrid: true })).toBeUndefined();
  expect(yrsAttrsToMarksKey({ boldCs: 'yes' })).toBeUndefined();
  expect(yrsAttrsToMarksKey({ highlight: { color: 'yellow' } })).toBeUndefined();
  expect(yrsAttrsToMarksKey({ fontFamily: { ascii: 'Bad|Font' } })).toBeUndefined();
  expect(yrsAttrsToMarksKey({ textColor: { rgb: 'FF0000', themeColor: null } })).toBeUndefined();
  expect(yrsAttrsToMarksKey({ language: { eastAsia: null } })).toBeUndefined();
  expect(yrsAttrsToMarksKey({ comment: { id: 1 } })).toBeUndefined();
  expect(yrsAttrsToMarksKey({ footnoteRef: { id: 2 } })).toBeUndefined();
  expect(yrsAttrsToMarksKey({ 'bad:key': { value: 1 } })).toBeUndefined();
  expect(yrsAttrsToMarksKey({ insertion: { revisionId: 1 } })).toBeUndefined();
  expect(yrsAttrsToMarksKey({ deletion: { revisionId: 1 } })).toBeUndefined();
});

test('yrsAttrsToMarksKey uses the released tokens for representable marks', () => {
  expect(yrsAttrsToMarksKey({ bold: true, italic: true, underline: { style: 'single' } }))
    .toBe('bold:{}|italic:{}|underline:{"style":"single","color":null}');
  expect(yrsAttrsToMarksKey({ snapToGrid: false })).toBe('snapToGrid:false');
});

test('docxTextMarkAttrKeys mirrors Rust mark_attr_keys across all marks', () => {
  expect([...docxTextMarkAttrKeys(undefined)]).toEqual([]);
  expect([...docxTextMarkAttrKeys({ bold: true })].sort()).toEqual(['bold']);
  expect([...docxTextMarkAttrKeys({ bold: false, italic: false })].sort()).toEqual([
    'bold',
    'italic',
  ]);
  expect([...docxTextMarkAttrKeys({ underline: true, color: 'C00000' })].sort()).toEqual([
    'color',
    'textColor',
    'underline',
  ]);
  expect([...docxTextMarkAttrKeys({ strike: true, highlight: 'yellow' })].sort()).toEqual([
    'doubleStrike',
    'highlight',
    'strike',
  ]);
  expect([...docxTextMarkAttrKeys({ verticalAlign: 'superscript' })].sort()).toEqual([
    'subscript',
    'superscript',
    'vertAlign',
  ]);
  expect([...docxTextMarkAttrKeys({ fontSizePt: 12, fontFamily: 'Georgia' })].sort()).toEqual([
    'fontFamily',
    'fontSize',
    'fontSizeCs',
    'rFonts',
    'sz',
  ]);
});
