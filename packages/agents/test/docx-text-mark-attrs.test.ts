import { expect, test } from 'bun:test';
import { docxTextMarkAttrKeys } from '../src/docx-text-mark-attrs';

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
