import type { DocxTextMarkName, DocxTextMarks } from '@betteroffice/docx/yrs';

const DOCX_TEXT_MARK_ATTR_KEYS: Record<DocxTextMarkName, readonly string[]> = {
  bold: ['bold'],
  italic: ['italic'],
  underline: ['underline'],
  strike: ['strike', 'doubleStrike'],
  verticalAlign: ['superscript', 'subscript', 'vertAlign'],
  color: ['textColor', 'color'],
  highlight: ['highlight'],
  fontSizePt: ['fontSize', 'fontSizeCs', 'sz'],
  fontFamily: ['fontFamily', 'rFonts'],
};

export function docxTextMarkAttrKeys(marks: DocxTextMarks | undefined): ReadonlySet<string> {
  const keys = new Set<string>();
  if (!marks) return keys;
  for (const key of Object.keys(marks) as DocxTextMarkName[]) {
    if (marks[key] === undefined) continue;
    for (const attr of DOCX_TEXT_MARK_ATTR_KEYS[key] ?? []) keys.add(attr);
  }
  return keys;
}
