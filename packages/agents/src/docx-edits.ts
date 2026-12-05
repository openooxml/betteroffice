import { engines } from '#agents-engines';
import type { SectionPropertyPatch, SectionStartKind, DocxEditStep, DocxParagraphInput, DocxParagraphTarget, DocxTextMarks, TableCellAnchor, TablePayload, YrsRawOp, YrsSession, YrsStorySegment } from '@betteroffice/docx/yrs';
import type { BlockContent, ParagraphContent, Run, TextFormatting, ParagraphFormatting } from '@betteroffice/docx/types/document';
import { docxTextMarkAttrKeys } from './docx-text-mark-attrs';
import { plainText } from './prototype';
import { DocumentToolError, type TableCellPosition } from './types';

export interface TableCell {
  story: string;
  tableIndex: number;
  rows: number;
  columns: number;
  anchors: TableCellAnchor[];
  anchor: TableCellAnchor;
  mergedRows: Set<number>;
}

export interface ParagraphStyle { id: string; name?: string; isDefault: boolean }

type Pilcrow = Extract<YrsStorySegment, { kind: 'pilcrow' }>;
const PROTECTED = new Set(['ins', 'del', 'hyperlink', 'rPrChange']);
const runAttributes = (attributes: Record<string, unknown>) => Object.fromEntries(Object.entries(attributes).filter(([key]) => !PROTECTED.has(key)));
const PARAGRAPH_PROPERTIES = new Set([
  'pStyle', 'numPr', 'numPrFromStyle', '_originalFormatting', 'defaultTextFormatting',
  'alignment', 'spaceBefore', 'spaceAfter', 'spaceBeforeLines', 'spaceAfterLines',
  'beforeAutospacing', 'afterAutospacing', 'lineSpacing', 'lineSpacingRule', 'spacingExplicit',
  'indentLeft', 'indentRight', 'indentFirstLine', 'hangingIndent', 'borders', 'shading', 'tabs',
  'pageBreakBefore', 'keepNext', 'keepLines', 'widowControl', 'contextualSpacing', 'snapToGrid',
  'autoSpaceDE', 'autoSpaceDN', 'outlineLevel', 'bidi', 'language',
]);
const ONE_OFF = new Set(['pageBreakBefore', 'frame']);
const LIST_PROPERTIES = [...PARAGRAPH_PROPERTIES,
  'listNumFmt', 'listIsBullet', 'listMarker', 'listMarkerHidden', 'listMarkerBold', 'listMarkerItalic', 'listMarkerColor',
  'listMarkerFontFamily', 'listMarkerFontSize', 'listMarkerSuffix', 'listLevelNumFmts', 'listAbstractNumId', 'adjustRightInd',
].filter(key => !ONE_OFF.has(key));

function tableAnchors(payload: TablePayload): { anchors: TableCellAnchor[]; columns: number } {
  const limit = 16_384;
  const span = (value: unknown) => typeof value === 'number' && Number.isInteger(value) && value > 0 ? value : 1;
  let merges: Array<{ start: number; end: number; lastRow: number }> = [];
  const anchors: TableCellAnchor[] = [];
  let columns = Math.min(payload.grid?.length ?? 0, limit);
  payload.rows.forEach((row, rowIndex) => {
    merges = merges.filter(merge => merge.lastRow >= rowIndex);
    const next: typeof merges = [];
    const original = row.trPr?._originalFormatting as Record<string, unknown> | undefined;
    const grid = (key: string) => {
      const value = row.trPr && key in row.trPr ? row.trPr[key] : original?.[key];
      return typeof value === 'number' && Number.isInteger(value) && value >= 0 ? Math.min(value, limit) : 0;
    };
    let column = grid('gridBefore');
    let index = 0;
    for (const cell of row.cells ?? []) {
      while (index < merges.length && merges[index].start <= column) {
        const merge = merges[index++];
        column = Math.max(column, merge.end); next.push(merge);
      }
      const rowspan = Math.max(1, Math.min(span(cell.tcPr?.rowspan), payload.rows.length - rowIndex));
      const colspan = Math.max(1, Math.min(span(cell.tcPr?.colspan), limit - column));
      anchors.push({ row: rowIndex, column, rowspan, colspan, story: cell.story });
      if (rowspan > 1) next.push({ start: column, end: column + colspan, lastRow: rowIndex + rowspan - 1 });
      column += colspan;
      columns = Math.max(columns, column);
    }
    while (index < merges.length) next.push(merges[index++]);
    columns = Math.max(columns, Math.min(limit, next.reduce((end, merge) => Math.max(end, merge.end), column) + grid('gridAfter')));
    merges = next;
  });
  return { anchors, columns };
}

export function tableCells(story: string, segments: readonly YrsStorySegment[]): Map<string, TableCell> {
  const cells = new Map<string, TableCell>();
  let tableIndex = 0;
  for (const segment of segments) {
    if (segment.kind !== 'embed' || segment.embedKind !== 'table') continue;
    const payload = segment.payload as unknown as TablePayload;
    if (Array.isArray(payload.rows)) {
      const { anchors, columns } = tableAnchors(payload);
      const mergedRows = new Set<number>();
      payload.rows.forEach((row, index) => {
        if (row.cells.some(cell => {
          const original = cell.tcPr?._originalFormatting as Record<string, unknown> | undefined;
          return cell.tcPr?.vMerge !== undefined || original?.vMerge !== undefined;
        })) mergedRows.add(index);
      });
      for (const anchor of anchors) {
        if (anchor.rowspan > 1) for (let row = anchor.row; row < anchor.row + anchor.rowspan; row++) mergedRows.add(row);
        if (anchor.story) cells.set(anchor.story, { story, tableIndex, rows: payload.rows.length, columns, anchors, anchor, mergedRows });
      }
    }
    tableIndex++;
  }
  return cells;
}

export function cellPosition(cell: TableCell): TableCellPosition {
  const { rowspan, colspan } = cell.anchor;
  return { story: cell.story, index: cell.tableIndex + 1, row: cell.anchor.row + 1, column: cell.anchor.column + 1, rows: cell.rows, columns: cell.columns, ...(rowspan > 1 && { rowSpan: rowspan }), ...(colspan > 1 && { colSpan: colspan }) };
}

export function resolveStyle(styles: readonly ParagraphStyle[], wanted: string, kind = 'Paragraph'): string {
  const key = (value: string) => value.toLowerCase().replace(/[^\p{L}\p{N}]/gu, '');
  const target = key(wanted);
  const found = styles.find(style => style.id === wanted) ?? styles.find(style => key(style.id) === target || (style.name !== undefined && key(style.name) === target));
  if (found) return found.id;
  const shared = (value: string) => { let length = 0; while (length < value.length && value[length] === target[length]) length++; return length; };
  const nearby = styles.map(style => ({ id: style.id, score: Math.max(shared(key(style.id)), shared(key(style.name ?? ''))) }))
    .sort((a, b) => b.score - a.score).slice(0, 12).map(style => style.id);
  throw new DocumentToolError('UNKNOWN_STYLE', `${kind} style "${wanted}" is not defined in this document. Use one of validStyles.`, { style: wanted, validStyles: nearby });
}

export function lineText(text: string) {
  if (typeof text !== 'string' || /[^\t\r\n\u0020-\ud7ff\ue000-\ufffd\u{10000}-\u{10ffff}]/u.test(text)) {
    throw new DocumentToolError('INVALID_ARGUMENT', 'Text must contain only valid XML 1.0 characters.');
  }
  if (/[\t\r\n\u2028\u2029\ufffc]/.test(text)) {
    throw new DocumentToolError('INVALID_ARGUMENT', 'Paragraph and cell text must be one line of plain text without tabs, line breaks or object placeholders.');
  }
}

export function commentBody(author: string, text: string) {
  plainText(author);
  plainText(text);
  if (/[\t\r\n\u000b\u000c\ufffc\ufffe\uffff]/.test(author) || /[\t\r\u000b\u000c\ufffc\ufffe\uffff]/.test(text)) {
    throw new DocumentToolError('INVALID_ARGUMENT', 'Comment author is one line and comment text is plain text, one paragraph per line: no tabs, carriage returns, object placeholders or noncharacters.');
  }
  return text.split('\n').map(line => ({ type: 'paragraph', formatting: {}, content: line ? [{ type: 'run', formatting: {}, content: [{ type: 'text', text: line }] }] : [] }));
}

export function requireParagraph(draft: YrsSession, target: DocxParagraphTarget) {
  if (!draft.hasStory(target.story) || draft.paragraphIdCount(target.story, target.paraId) === 0) {
    throw new DocumentToolError('UNKNOWN_REF', 'An earlier edit in this batch removed this paragraph.');
  }
}

export function hostEdit(draft: YrsSession, step: DocxEditStep) {
  const result = draft.applyEdits({ expectVersion: draft.version(), source: 'agent', history: 'none', steps: [step] });
  if (!result.ok) throw new DocumentToolError(result.failure.code.toUpperCase().replaceAll('-', '_'), result.failure.message);
  return result.receipts[0];
}

export function deleteParagraph(draft: YrsSession, target: DocxParagraphTarget) {
  if (draft.paragraphSpans(target.story).length < 2) {
    throw new DocumentToolError('LAST_PARAGRAPH', 'A table cell or story keeps at least one paragraph. Use delete_table_row to remove a row.');
  }
  hostEdit(draft, { op: 'deleteParagraphs', story: target.story, firstParaId: target.paraId, lastParaId: target.paraId });
}

export function notInTable(): never {
  throw new DocumentToolError('NOT_IN_TABLE', 'This paragraph is not in a table cell. Use a ref whose outline entry has table.');
}

function locate(draft: YrsSession, parent: string, story: string): TableCell {
  return tableCells(parent, draft.storySegments(parent)).get(story) ?? notInTable();
}

function covering(anchors: readonly TableCellAnchor[], row: number, column: number) {
  return anchors.find(anchor => anchor.row <= row && row < anchor.row + anchor.rowspan && anchor.column <= column && column < anchor.column + anchor.colspan);
}

function requireUnmergedRow(cell: TableCell) {
  if (cell.mergedRows.has(cell.anchor.row)) {
    throw new DocumentToolError('UNSUPPORTED_TARGET', 'This row participates in a vertical merge. Choose another row.');
  }
}

export function insertTableRow(draft: YrsSession, target: DocxParagraphTarget, parent: string, position: 'before' | 'after', texts: readonly string[]): DocxParagraphTarget[] {
  const cell = locate(draft, parent, target.story);
  requireUnmergedRow(cell);
  const { story, tableIndex, columns, anchors, anchor } = cell;
  const templates = Array.from({ length: columns }, (_, column) => covering(anchors, anchor.row, column)?.story);
  const receipt = draft.insertRow({ story, tableIndex, row: anchor.row, column: anchor.column }, position === 'before' ? 'above' : 'below');
  if (receipt.createdStoryIds.length !== texts.length) {
    throw new DocumentToolError('UNSUPPORTED_TARGET', 'A vertically merged cell crosses this row boundary. Insert next to another row.');
  }
  return receipt.createdStoryIds.map((cell, column) => {
    const paraId = receipt.newParaIds[column];
    const template = templates[column];
    const source: YrsStorySegment[] = template ? draft.storySegments(template) : [];
    const properties = source.find((segment): segment is Pilcrow => segment.kind === 'pilcrow')?.properties;
    for (const [key, value] of Object.entries(properties ?? {})) {
      if (PARAGRAPH_PROPERTIES.has(key)) draft.setParagraphAttr(paraId, key, value);
    }
    const run = source.find(segment => segment.kind === 'text');
    const attrs = runAttributes(run?.attributes ?? {});
    if (texts[column]) draft.applyRawOps(cell, [{ op: 'insert', index: 0, text: texts[column], attrs }]);
    return { story: cell, paraId };
  });
}

const SINGLE_BORDER = { style: 'single', size: 4, color: { rgb: '000000' } };

/** The section's text width in twips immediately after `paraId`. */
function textWidth(draft: YrsSession, paraId: string): number {
  const number = draft.paragraphs('body').findIndex(paragraph => paragraph.paraId === paraId) + 1;
  const sections = draft.listSections();
  const { resolved } = sections.find(section => number < section.lastParagraph) ?? sections.at(-1) ?? { resolved: {} as Record<string, number | undefined> };
  return Math.max(720, (resolved.pageWidth ?? 12240) - (resolved.marginLeft ?? 1440) - (resolved.marginRight ?? 1440) - (resolved.gutter ?? 0));
}

function tableInsertionPoint(draft: YrsSession, target: DocxParagraphTarget) {
  const { story } = target;
  const segments = draft.storySegments(story);
  const mark = segments.findIndex(segment => segment.kind === 'pilcrow' && segment.paraId === target.paraId);
  const next = segments.slice(mark + 1).find(segment =>
    segment.kind === 'pilcrow' || (segment.kind === 'embed' && BLOCK_EMBEDS.has(segment.embedKind)));
  if (next?.kind === 'pilcrow') return { story, paraId: next.paraId, offset: 0 };

  const offset = draft.paragraphSpans(story).find(span => span.paraId === target.paraId)!.length;
  const paraId = draft.splitParagraph({ ...target, offset }).secondParaId;
  return { story, paraId, offset: 0 };
}

/** Inserts a table of `rows` after the body paragraph `target`, as wide as its section's text, styled by `styleId` or else with single cell borders. */
export function insertTable(draft: YrsSession, target: DocxParagraphTarget, rows: readonly (readonly string[])[], styleId?: string): DocxParagraphTarget[] {
  const columns = Math.max(...rows.map(row => row.length));
  const width = textWidth(draft, target.paraId);
  const borders = styleId ? undefined : { top: SINGLE_BORDER, bottom: SINGLE_BORDER, left: SINGLE_BORDER, right: SINGLE_BORDER };
  const column = Math.max(1, Math.floor(width / columns));
  const table: Parameters<YrsSession['insertTableFragment']>[1] = {
    tblPr: {
      width: column * columns, widthType: 'dxa',
      ...(styleId && { styleId, look: { firstRow: true, lastRow: false, firstColumn: true, lastColumn: false, noHBand: false, noVBand: true } }),
    },
    grid: Array.from({ length: columns }, () => column),
    rows: rows.map(row => ({
      trPr: {},
      cells: Array.from({ length: columns }, (_, index) => ({
        tcPr: { rowspan: 1, colspan: 1, ...(borders && { borders }) },
        content: [...(row[index] ? [{ kind: 'text' as const, text: row[index] }] : []), { kind: 'pilcrow' as const }],
      })),
    })),
  };
  const receipt = draft.insertTableFragment(tableInsertionPoint(draft, target), table);
  const skipped = receipt.newParaIds.length - receipt.createdStoryIds.length;
  return receipt.createdStoryIds.map((story, index) => ({ story, paraId: receipt.newParaIds[skipped + index] }));
}

export function deleteTableRow(draft: YrsSession, target: DocxParagraphTarget, parent: string): boolean {
  const cell = locate(draft, parent, target.story);
  requireUnmergedRow(cell);
  if (cell.rows === 1) {
    throw new DocumentToolError('UNSUPPORTED_TARGET', 'A table keeps at least one row.');
  }
  const { story, tableIndex, anchor } = cell;
  const at = { story, tableIndex, row: anchor.row, column: anchor.column };
  return draft.deleteRow({ anchor: at, head: at }).deletedTable;
}

export function mergeCells(draft: YrsSession, from: DocxParagraphTarget, to: DocxParagraphTarget, parent: string) {
  const first = locate(draft, parent, from.story);
  const [a, b] = [first.anchor, locate(draft, parent, to.story).anchor];
  const top = Math.min(a.row, b.row);
  const left = Math.min(a.column, b.column);
  const bottom = Math.max(a.row + a.rowspan, b.row + b.rowspan);
  const right = Math.max(a.column + a.colspan, b.column + b.colspan);
  const inside = first.anchors.filter(cell => cell.row >= top && cell.row + cell.rowspan <= bottom && cell.column >= left && cell.column + cell.colspan <= right);
  if (inside.length < 2) throw new DocumentToolError('INVALID_ARGUMENT', 'from and to are in the same cell. Name paragraphs of two different corner cells.');
  if (inside.reduce((area, cell) => area + cell.rowspan * cell.colspan, 0) !== (bottom - top) * (right - left)) {
    throw new DocumentToolError('UNSUPPORTED_TARGET', 'This range cuts through a merged cell or a gap in the table. Choose corners that enclose whole cells.');
  }
  const at = (anchor: TableCellAnchor) => ({ story: first.story, tableIndex: first.tableIndex, row: anchor.row, column: anchor.column });
  draft.mergeCells({ anchor: at(a), head: at(b) });
  const story = inside[0].story;
  const paragraphs = draft.storySegments(story).filter((segment): segment is Pilcrow => segment.kind === 'pilcrow').map(({ paraId }) => ({ story, paraId }));
  return { rowSpan: bottom - top, colSpan: right - left, paragraphs };
}

export function insertSectionBreak(draft: YrsSession, target: DocxParagraphTarget, kind: SectionStartKind) {
  requireParagraph(draft, target);
  hostEdit(draft, { op: 'insertSectionBreakAfter', target: { story: target.story, paraId: target.paraId }, kind });
}

export function setSection(draft: YrsSession, section: string, properties: SectionPropertyPatch) {
  hostEdit(draft, { op: 'setSectionProperties', section, properties });
}

/** The zero-based list level of a paragraph with these pilcrow properties, or undefined outside a list. */
export function listLevel(properties: Record<string, unknown>): number | undefined {
  const numPr = properties.numPr as { numId?: number | null; ilvl?: number | null } | null | undefined;
  return numPr?.numId ? numPr.ilvl ?? 0 : undefined;
}

function paragraphMarkAttrs(formatting: TextFormatting | null | undefined): Record<string, unknown> | undefined {
  if (!formatting) return undefined;
  const attrs: Record<string, unknown> = {};
  const pick = (source: object, keys: readonly string[]) => Object.fromEntries(
    Object.entries(source).filter(([key, value]) => keys.includes(key) && value != null),
  );
  for (const key of ['bold', 'italic', 'allCaps', 'smallCaps', 'emboss', 'imprint', 'hidden', 'rtl'] as const) {
    if (formatting[key]) attrs[key] = true;
  }
  if (formatting.underline && formatting.underline.style !== 'none') attrs.underline = pick(formatting.underline, ['style', 'color']);
  if (formatting.strike || formatting.doubleStrike) attrs.strike = { double: formatting.doubleStrike || false };
  if (formatting.color && !formatting.color.auto) attrs.textColor = pick(formatting.color, ['rgb', 'themeColor', 'themeTint', 'themeShade']);
  const fill = formatting.shading?.fill;
  const shadingHighlight = (!formatting.shading?.pattern || formatting.shading.pattern === 'clear') && fill?.rgb && !fill.auto
    ? (fill.rgb.startsWith('#') ? fill.rgb : `#${fill.rgb}`) : undefined;
  const highlight = formatting.highlight && formatting.highlight !== 'none' ? formatting.highlight : shadingHighlight;
  if (highlight) attrs.highlight = highlight;
  if (formatting.fontSize != null || formatting.fontSizeCs != null) {
    attrs.fontSize = Object.fromEntries(Object.entries({ size: formatting.fontSize, sizeCs: formatting.fontSizeCs }).filter(([, value]) => value != null));
  }
  if (formatting.fontFamily) attrs.fontFamily = pick(formatting.fontFamily, ['ascii', 'hAnsi', 'eastAsia', 'cs', 'asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'csTheme']);
  if (formatting.vertAlign === 'superscript' || formatting.vertAlign === 'subscript') attrs[formatting.vertAlign] = true;
  const spacing = pick(formatting, ['spacing', 'position', 'scale', 'kerning']);
  if (Object.keys(spacing).length) attrs.characterSpacing = spacing;
  if (formatting.shadow) attrs.textShadow = true;
  if (formatting.outline) attrs.textOutline = true;
  if (formatting.emphasisMark && formatting.emphasisMark !== 'none') attrs.emphasisMark = { type: formatting.emphasisMark };
  if (formatting.snapToGrid === false) attrs.snapToGrid = false;
  if (formatting.effect && formatting.effect !== 'none') attrs.textEffect = { effect: formatting.effect };
  if (formatting.modernEffects) attrs.modernTextEffects = { effects: formatting.modernEffects };
  if (formatting.styleId) attrs.runStyle = { styleId: formatting.styleId };
  return attrs;
}

const BLOCK_EMBEDS = new Set(['table', 'blockSdt', 'pageBreak', 'columnBreak']);

function paragraphSegments(draft: YrsSession, target: DocxParagraphTarget) {
  const segments = draft.storySegments(target.story);
  const end = segments.findIndex(segment => segment.kind === 'pilcrow' && segment.paraId === target.paraId);
  let start = end;
  while (start > 0 && segments[start - 1].kind !== 'pilcrow') start--;
  while (start < end) {
    const segment = segments[start];
    if (segment.kind !== 'embed' || !BLOCK_EMBEDS.has(segment.embedKind)) break;
    start++;
  }
  return { content: segments.slice(start, end), mark: segments[end] as Pilcrow };
}

export function formatParagraph(draft: YrsSession, target: DocxParagraphTarget, delta: Parameters<YrsSession['formatTextTarget']>[1]) {
  const result = draft.formatTextTarget({ kind: 'paragraph', story: target.story, paraId: target.paraId }, delta);
  if (!result.ok) throw new DocumentToolError(result.failure.code.toUpperCase().replaceAll('-', '_'), result.failure.message);
  return result.keptUnchanged ?? {};
}

function runPartLength(part: Run['content'][number]): number {
  if (part.type === 'text') return part.text.length;
  if (part.type === 'symbol') {
    const codePoint = Number.parseInt(part.char, 16);
    return Number.isInteger(codePoint) && codePoint >= 0 && codePoint <= 0x10ffff ? String.fromCodePoint(codePoint).length : 0;
  }
  if (['instrText', 'fieldChar', 'footnoteRefMark', 'endnoteRefMark', 'separator', 'continuationSeparator'].includes(part.type)) return 0;
  if (part.type === 'break' && part.breakType && part.breakType !== 'textWrapping') return 0;
  return 1;
}

function firstTextOffset(run: Run): number | undefined {
  let offset = 0;
  for (const part of run.content) {
    if (part.type === 'text' && part.text.length > 0) return offset;
    offset += runPartLength(part);
  }
  return undefined;
}

function segmentAtOffset(content: readonly YrsStorySegment[], at: number): YrsStorySegment | undefined {
  let offset = 0;
  for (const segment of content) {
    const start = offset;
    offset += segment.kind === 'text' ? segment.text.length : 1;
    if (start <= at && at < offset) return segment;
  }
  return undefined;
}

function sameAttrValue(left: unknown, right: unknown): boolean {
  if (Object.is(left, right)) return true;
  if (Array.isArray(left) && Array.isArray(right)) {
    return left.length === right.length && left.every((entry, index) => sameAttrValue(entry, right[index]));
  }
  if (left && right && typeof left === 'object' && typeof right === 'object' && !Array.isArray(left) && !Array.isArray(right)) {
    const a = left as Record<string, unknown>;
    const b = right as Record<string, unknown>;
    const keys = Object.keys(a);
    return keys.length === Object.keys(b).length && keys.every(key => key in b && sameAttrValue(a[key], b[key]));
  }
  return false;
}

function inlineLength(child: ParagraphContent): number {
  switch (child.type) {
    case 'run': return child.content.reduce((length, part) => length + runPartLength(part), 0);
    case 'hyperlink': return (child.structuredChildren ?? child.children).reduce((length, part) =>
      length + (part.type === 'run' ? inlineLength(part) : ['simpleField', 'complexField', 'inlineSdt', 'mathEquation'].includes(part.type) ? 1 : 0), 0);
    case 'complexField': return 1 + [...(child.structuredCode?.inline ?? []), ...(child.structuredResult?.inline ?? [])]
      .filter(part => part.type === 'hyperlink' || part.type === 'simpleField').reduce((length, part) => length + inlineLength(part), 0);
    case 'insertion': case 'deletion': case 'moveFrom': case 'moveTo': return child.content.reduce((length, part) => length + inlineLength(part), 0);
    case 'simpleField': case 'inlineSdt': case 'mathEquation': return 1;
    default: return 0;
  }
}

function openingRun(draft: YrsSession, target: DocxParagraphTarget, source: NonNullable<ReturnType<YrsSession['materializeDocx']>>, inheritance: ReturnType<YrsSession['runInheritance']>, pick: 'first' | 'last' | number = 'first'): { run?: Run; start?: number; offset: number; tableRun?: TextFormatting; tableParagraph?: ParagraphFormatting; paragraphFormatting?: ParagraphFormatting } | undefined {
  const key = JSON.stringify([target.story, target.paraId]);
  // Lookup IDs exist only in this read projection, including for paragraphs without saved IDs.
  const view: YrsSession = { ...draft, storyParagraphIds: story => draft.paragraphSpans(story).map(({ paraId }) => JSON.stringify([story, paraId])) };
  const pkg = engines.get('docx').module.yrs.yrsToDocument(view, source).package;
  const find = (blocks: readonly BlockContent[], tableRun?: TextFormatting, tableParagraph?: ParagraphFormatting): ReturnType<typeof openingRun> => {
    for (const block of blocks) {
      if (block.type === 'paragraph' && block.paraId === key) {
        let offset = 0;
        let match: { run: Run; start: number; offset: number } | undefined;
        for (const child of block.content) {
          const length = inlineLength(child);
          if (child.type === 'run') {
            const textAt = firstTextOffset(child);
            if (textAt !== undefined && typeof pick === 'number' && offset <= pick && pick < offset + length) {
              match = { run: child, start: offset, offset };
              break;
            }
            if (textAt !== undefined && typeof pick !== 'number') {
              match = { run: child, start: offset, offset: offset + textAt };
              if (pick === 'first') break;
            }
          }
          offset += length;
        }
        return { ...(match ?? { offset: 0 }), tableRun, tableParagraph, paragraphFormatting: block.formatting };
      }
      if (block.type === 'table') {
        const baseline = inheritance.tableAttributes(block);
        for (const [rowIndex, row] of block.rows.entries()) for (const [cellIndex, cell] of row.cells.entries()) {
          const cellFormatting = baseline.rows[rowIndex]?.[cellIndex];
          const run = find(cell.content, cellFormatting?.runFormatting ?? undefined, cellFormatting?.paragraphFormatting ?? undefined);
          if (run) return run;
        }
      }
      const run = block.type === 'blockSdt' ? find(block.content, tableRun, tableParagraph) : undefined;
      if (run) return run;
    }
  };
  return find([
    ...pkg.document.content,
    ...[pkg.headers, pkg.footers].flatMap(parts => [...(parts?.values() ?? [])].flatMap(part => part.content)),
    ...[...(pkg.footnotes ?? []), ...(pkg.endnotes ?? [])].flatMap(note => note.content),
  ]);
}

function anchorRunFormat(draft: YrsSession, target: DocxParagraphTarget) {
  const { content, mark } = paragraphSegments(draft, target);
  const source = draft.materializeDocx();
  const inheritance = draft.runInheritance(source?.package.styles);
  let attrs: Record<string, unknown> | undefined;
  let plainAttrs: Record<string, unknown> | undefined;
  let formatting: TextFormatting | undefined;
  let paragraphFormatting: ParagraphFormatting | undefined;
  let tableParagraph: ParagraphFormatting | undefined;
  let tableRun: TextFormatting | undefined;
  try {
    const selected = source ? openingRun(draft, target, source, inheritance) : undefined;
    paragraphFormatting = selected?.paragraphFormatting;
    tableParagraph = selected?.tableParagraph;
    tableRun = selected?.tableRun;
    formatting = selected?.run?.formatting;
    const style = typeof mark.properties.pStyle === 'string' ? mark.properties.pStyle : null;
    const copyAttrs = (run: Extract<YrsStorySegment, { kind: 'text' }>, fallback?: false) => {
      const copied = runAttributes(run.attributes);
      const runStyle = copied.runStyle as { styleId?: string } | undefined;
      const inherited = inheritance.attributes(style, runStyle?.styleId ?? null, tableRun);
      for (const key of ['boldCs', 'italicCs'] as const) {
        const value = formatting?.[key] ?? inherited[key] ?? fallback;
        if (typeof value === 'boolean') copied[key] ??= value;
      }
      return copied;
    };
    const plainRun = selected?.start !== undefined ? segmentAtOffset(content, selected.start) : undefined;
    if (plainRun?.kind === 'text') plainAttrs = copyAttrs(plainRun, false);
    const run = selected?.run ? segmentAtOffset(content, selected.offset) : undefined;
    if (run?.kind === 'text' && !run.attributes.hyperlink && !run.attributes.ins && !run.attributes.del) {
      attrs = copyAttrs(run);
    }
  } finally { inheritance.dispose(); }
  return { attrs, plainAttrs, formatting, paragraphFormatting, tableParagraph, tableRun, styles: source?.package.styles, markProperties: mark.properties };
}

const HANDLED_MARKS = new Set(['bold', 'italic', 'underline']);

function cleanRunAttrs(attributes: Record<string, unknown>): Record<string, unknown> {
  return Object.fromEntries(Object.entries(runAttributes(attributes)).filter(([, value]) => value != null));
}

function anchorBase(attrs: Record<string, unknown>, inherited: Record<string, unknown>, defaultFormatting?: TextFormatting | null): Record<string, unknown> {
  const base = cleanRunAttrs(attrs);
  for (const key of ['boldCs', 'italicCs'] as const) {
    if (base[key] === undefined && (inherited[key] === true || defaultFormatting?.[key] === true)) base[key] = false;
  }
  return base;
}

function recordedRunFormatting(base: TextFormatting | undefined, marks: DocxTextMarks | undefined, live: Record<string, unknown>, inherited: Record<string, unknown> = {}): TextFormatting {
  const formatting: TextFormatting = base ? structuredClone(base) : {};
  for (const key of ['bold', 'italic'] as const) {
    if (live[key]) {
      if (marks?.[key] === true || inherited[key] !== true || formatting[key] === false) formatting[key] = true;
    } else if (marks?.[key] === false || inherited[key] === true) {
      formatting[key] = false;
    } else if (formatting[key] === true) {
      delete formatting[key];
    }
  }
  const underline = live.underline as TextFormatting['underline'];
  if (underline) {
    if (marks?.underline !== undefined || formatting.underline?.style === 'none'
      || (!formatting.underline && !sameAttrValue(underline, inherited.underline))) {
      formatting.underline = underline;
    }
  } else if (marks?.underline === false || marks?.underline === 'none' || inherited.underline) {
    formatting.underline = { style: 'none' };
  } else if (marks?.underline !== undefined || (formatting.underline && formatting.underline.style !== 'none')) {
    delete formatting.underline;
  }
  return formatting;
}

function unmarkedText(paragraph: DocxParagraphInput): string | undefined {
  if (!paragraph.runs) return paragraph.text;
  if (paragraph.runs.some(run => Object.values(run.marks ?? {}).some(value => value !== undefined))) return undefined;
  return paragraph.runs.map(run => run.text).join('');
}

function plainAnchorText(paragraph: DocxParagraphInput): string | undefined {
  if (paragraph.runs && paragraph.runs.length !== 1) return undefined;
  return unmarkedText(paragraph);
}

type RunsBase = {
  attrs: Record<string, unknown>;
  inherited?: Record<string, unknown>;
  formatting?: TextFormatting;
  exact?: boolean;
};

function applyPlainRunAttrs(draft: YrsSession, target: DocxParagraphTarget, attrs: Record<string, unknown>) {
  const current = paragraphSegments(draft, target).content;
  const cleared = Object.fromEntries(current.flatMap(segment => Object.keys(runAttributes(segment.attributes)).map(key => [key, null])));
  formatParagraph(draft, target, { other: { ...cleared, ...attrs } });
}

function applyAnchorRunFormat(draft: YrsSession, created: readonly DocxParagraphTarget[], plain: readonly (string | undefined)[], attrs: Record<string, unknown>, formatting: TextFormatting | undefined) {
  created.forEach((entry, index) => {
    const text = plain[index];
    if (!text) return;
    draft.setParagraphAttr(entry.paraId, '_originalRunBoundaries', [{ text, formatting: formatting ?? {} }]);
    applyPlainRunAttrs(draft, entry, attrs);
  });
}

function attrsAtOffset(content: readonly YrsStorySegment[], offset: number): Record<string, unknown> {
  let cursor = 0;
  for (const segment of content) {
    const length = segment.kind === 'text' ? segment.text.length : 1;
    if (cursor <= offset && offset < cursor + length) return runAttributes(segment.attributes);
    cursor += length;
  }
  return {};
}

function applyRunsBase(
  draft: YrsSession,
  created: readonly DocxParagraphTarget[],
  paragraphs: readonly DocxParagraphInput[],
  baseFor: (index: number) => RunsBase | undefined,
) {
  const { yrsAttrsToMarksKey } = engines.get('docx').module.yrs;
  created.forEach(({ story, paraId }, index) => {
    const paragraph = paragraphs[index];
    const source = baseFor(index);
    if (!source) return;
    const runs = paragraph.runs ?? [];
    const nonEmpty = runs.filter(run => run.text.length > 0);
    if (!nonEmpty.length) return;
    const base = cleanRunAttrs(source.attrs);
    const { content } = paragraphSegments(draft, { story, paraId });
    const totalLen = nonEmpty.reduce((sum, run) => sum + run.text.length, 0);
    const textStart = draft.locateParagraph(story, paraId).end - totalLen;
    const ops: YrsRawOp[] = [];
    const recordBoundaries = nonEmpty.every(run => Object.entries(run.marks ?? {}).every(([key, value]) => value === undefined || HANDLED_MARKS.has(key)));
    const boundaries: Array<{ text: string; formatting: TextFormatting; marksKey?: string }> = [];
    let offset = 0;
    for (const run of nonEmpty) {
      const current = attrsAtOffset(content, offset);
      const marked = docxTextMarkAttrKeys(run.marks);
      const finalAttrs: Record<string, unknown> = {};
      const patch: Record<string, unknown> = {};
      for (const key of marked) {
        if (key in current && current[key] !== null && current[key] !== undefined) {
          finalAttrs[key] = current[key];
        }
      }
      for (const [key, value] of Object.entries(base)) {
        if (marked.has(key)) continue;
        finalAttrs[key] = value;
        if (JSON.stringify(current[key] ?? null) !== JSON.stringify(value)) patch[key] = value;
      }
      for (const key of Object.keys(current)) {
        if (!marked.has(key) && !(key in base)) patch[key] = null;
      }
      if (Object.keys(patch).length > 0) {
        ops.push({ op: 'format', index: textStart + offset, len: run.text.length, attrs: patch });
      }
      if (recordBoundaries) {
        const formatting = recordedRunFormatting(source.formatting, run.marks, finalAttrs, source.inherited);
        const marksKey = source.exact !== false ? yrsAttrsToMarksKey(finalAttrs) : undefined;
        boundaries.push({
          text: run.text,
          formatting,
          ...(marksKey !== undefined ? { marksKey } : {}),
        });
      }
      offset += run.text.length;
    }
    if (recordBoundaries && (source.formatting !== undefined || boundaries.every(boundary => boundary.marksKey !== undefined))) {
      draft.setParagraphAttr(paraId, '_originalRunBoundaries', boundaries);
    }
    if (ops.length > 0) draft.applyRawOps(story, ops);
  });
}

const LIST_DERIVED = ['listNumFmt', 'listIsBullet', 'listMarker', 'listMarkerHidden', 'listMarkerBold', 'listMarkerItalic', 'listMarkerColor', 'listMarkerFontFamily', 'listMarkerFontSize', 'listMarkerSuffix', 'listLevelNumFmts', 'listAbstractNumId', 'listStartOverride'];
const DIRECT_FLATTENED = new Set([...PARAGRAPH_PROPERTIES, 'cnfStyle', 'adjustRightInd'].filter(key => !['pStyle', '_originalFormatting', 'defaultTextFormatting', 'numPrFromStyle'].includes(key)));

function directProperties(anchor: Record<string, unknown>, inherited: ParagraphFormatting | undefined): Record<string, unknown> {
  const original = anchor._originalFormatting;
  const direct: Record<string, unknown> = { ...(original && typeof original === 'object' ? original : {}) };
  for (const key of ['alignment', 'widowControl', 'autoSpaceDE', 'autoSpaceDN', 'adjustRightInd', 'bidi', 'cnfStyle'] as const) {
    const value = anchor[key] ?? undefined;
    if (JSON.stringify(value ?? null) !== JSON.stringify(direct[key] ?? inherited?.[key] ?? null)) direct[key] = value;
  }
  const sameNumPr = (left: unknown, right: unknown) => {
    const a = left as ParagraphFormatting['numPr'] | null;
    const b = right as ParagraphFormatting['numPr'] | null;
    return a != null && b != null && a.numId === b.numId && (a.ilvl ?? 0) === (b.ilvl ?? 0);
  };
  const styleNumbering = direct.numPrFromStyle ?? anchor.numPrFromStyle;
  if ((direct.numPr == null || sameNumPr(direct.numPr, styleNumbering)) && sameNumPr(anchor.numPr, styleNumbering ?? inherited?.numPr)) {
    delete direct.numPr;
  } else if (!sameNumPr(anchor.numPr, direct.numPr)) {
    direct.numPr = anchor.numPr ?? undefined;
  }
  delete direct.numPrFromStyle;
  return Object.fromEntries(Object.entries(direct).filter(([key, value]) => key !== 'styleId' && !ONE_OFF.has(key) && value !== undefined));
}

function applyDirectProperties(draft: YrsSession, target: DocxParagraphTarget, current: Record<string, unknown> | undefined, direct: Record<string, unknown>, effective: string | null, anchor: Record<string, unknown>) {
  const set = (key: string, value: unknown) => {
    if (JSON.stringify(current?.[key] ?? null) !== JSON.stringify(value ?? null)) draft.setParagraphAttr(target.paraId, key, value ?? null);
  };
  set('_originalFormatting', { ...(effective ? { styleId: effective } : {}), ...direct });
  for (const [key, value] of Object.entries(direct)) {
    if (key === 'runProperties') {
      const anchorStyle = typeof anchor.pStyle === 'string' ? anchor.pStyle : null;
      if (effective === anchorStyle) set('defaultTextFormatting', anchor.defaultTextFormatting ?? null);
      continue;
    }
    if (key !== 'numPrFromStyle' && DIRECT_FLATTENED.has(key)) set(key, value);
  }
  if ('numPr' in direct) {
    set('numPrFromStyle', null);
    for (const key of LIST_DERIVED) set(key, anchor[key] ?? null);
  }
}

function copiedProperties(anchor: Record<string, unknown>, original: unknown): Record<string, unknown> {
  const properties: Record<string, unknown> = { ...anchor };
  if (original && typeof original === 'object') properties._originalFormatting = Object.fromEntries(Object.entries(original as Record<string, unknown>).filter(([key]) => !ONE_OFF.has(key)));
  return properties;
}

function applyCopiedProperties(draft: YrsSession, story: string, created: readonly DocxParagraphTarget[], properties: Record<string, unknown>, keys: readonly string[]) {
  const current = new Map(draft.storySegments(story).flatMap((segment): Array<[string, Record<string, unknown>]> => segment.kind === 'pilcrow' ? [[segment.paraId, segment.properties]] : []));
  created.forEach(({ paraId }) => {
    for (const key of keys) {
      const value = properties[key] ?? null;
      if (JSON.stringify(current.get(paraId)?.[key] ?? null) !== JSON.stringify(value)) draft.setParagraphAttr(paraId, key, value);
    }
  });
}

function refuseNumberedInsert(
  draft: YrsSession,
  step: Extract<DocxEditStep, { op: 'insertParagraphs' }>,
  inheritance: ReturnType<YrsSession['runInheritance']>,
  anchorStyle: string | null,
  blocked: (index: number) => boolean,
) {
  const isNumbered = ({ styleId }: DocxParagraphInput) =>
    !!inheritance.paragraphFormatting(styleId ?? anchorStyle, undefined)?.numPr?.numId;
  if (!step.paragraphs.some((paragraph, index) => blocked(index) && isNumbered(paragraph))) return;
  const index = step.paragraphs.findIndex(isNumbered);
  if (index === -1) return;
  const paragraph = step.paragraphs[index];
  const text = plainAnchorText(paragraph);
  const probe = text ? step.paragraphs.map((entry, i) => i === index
    ? { styleId: entry.styleId, runs: [{ text, marks: { bold: false } }] }
    : entry) : step.paragraphs;
  const validation = draft.validateEdits({
    expectVersion: draft.version(), source: 'agent', history: 'none',
    steps: [{ ...step, paragraphs: probe }],
  });
  if (!validation.ok) throw new DocumentToolError(validation.failure.code.toUpperCase().replaceAll('-', '_'), validation.failure.message);
}

export function insertParagraphsWithAnchorFormat(draft: YrsSession, target: DocxParagraphTarget, paragraphs: readonly DocxParagraphInput[]): DocxParagraphTarget[] {
  const anchor = anchorRunFormat(draft, target);
  const anchorStyle = typeof anchor.markProperties.pStyle === 'string' ? anchor.markProperties.pStyle : null;
  const plain = paragraphs.map(plainAnchorText);
  const step = { op: 'insertParagraphs', target, at: 'end', paragraphs } as const;
  const numberingInheritance = draft.runInheritance(anchor.styles);
  let created: DocxParagraphTarget[];
  try {
    refuseNumberedInsert(draft, step, numberingInheritance, anchorStyle, () => true);
    created = hostEdit(draft, step).newParagraphs;
  } finally { numberingInheritance.dispose(); }
  if (anchor.plainAttrs) applyAnchorRunFormat(draft, created, plain, anchor.plainAttrs, anchor.formatting);
  if (!anchor.attrs || plain.every(text => text !== undefined)) return created;
  const anchorRunStyle = (anchor.attrs.runStyle as { styleId?: string } | undefined)?.styleId ?? null;
  const defaultStyle = anchor.styles?.styles?.find(style => style.type === 'paragraph' && style.default)?.styleId ?? null;
  const inheritance = draft.runInheritance(anchor.styles);
  let anchorInherited: Record<string, unknown>;
  let inherited: Record<string, unknown>[];
  try {
    anchorInherited = inheritance.attributes(anchorStyle, anchorRunStyle, anchor.tableRun);
    inherited = paragraphs.map(({ styleId }) => inheritance.attributes(styleId ?? anchorStyle, anchorRunStyle, anchor.tableRun));
  } finally { inheritance.dispose(); }
  const anchorBaseInherited = cleanRunAttrs(anchorInherited);
  applyRunsBase(
    draft,
    created,
    paragraphs,
    index => plain[index] === undefined ? {
      attrs: anchorBase(anchor.attrs!, inherited[index]),
      inherited: inherited[index],
      formatting: anchor.formatting ?? {},
      exact: (paragraphs[index].styleId ?? anchorStyle ?? defaultStyle) === (anchorStyle ?? defaultStyle)
        || sameAttrValue(anchorBaseInherited, cleanRunAttrs(inherited[index])),
    } : undefined,
  );
  return created;
}

export function insertParagraphsBefore(draft: YrsSession, target: DocxParagraphTarget, paragraphs: readonly DocxParagraphInput[], runFormat?: 'style' | 'anchor'): DocxParagraphTarget[] {
  const anchor = anchorRunFormat(draft, target);
  const { markProperties } = anchor;
  const anchorStyle = typeof markProperties.pStyle === 'string' ? markProperties.pStyle : null;
  const defaultStyle = anchor.styles?.styles?.find(style => style.type === 'paragraph' && style.default)?.styleId ?? null;
  const effective = paragraphs.map(({ styleId }) => styleId ?? anchorStyle);
  const plain = paragraphs.map(runFormat === 'anchor' ? plainAnchorText : unmarkedText);
  const plainAttrs = runFormat === 'anchor' ? anchor.plainAttrs : undefined;
  const useAnchor = runFormat === 'anchor' && anchor.attrs !== undefined;
  const anchorRunStyle = useAnchor ? (anchor.attrs!.runStyle as { styleId?: string } | undefined)?.styleId ?? null : null;
  const inheritance = draft.runInheritance(anchor.styles);
  let created: DocxParagraphTarget[] = [];
  let anchorInherited: Record<string, unknown> = {};
  let inherited: Record<string, unknown>[] = [];
  const numberedByStyle: boolean[] = [];
  try {
    const direct = directProperties(markProperties, inheritance.paragraphFormatting(anchorStyle, anchor.tableParagraph));
    const sourceRunProperties = anchor.paragraphFormatting?.runProperties;
    const withAuthoredFonts = direct.runProperties && sourceRunProperties ? {
      ...direct,
      runProperties: {
        ...(direct.runProperties as TextFormatting),
        fontFamily: sourceRunProperties.fontFamily,
      },
    } : direct;
    const seeded: DocxParagraphInput[] = paragraphs.map((paragraph, index) => {
      const styleId = effective[index];
      if (paragraph.runs) return styleId ? { runs: paragraph.runs, styleId } : { runs: paragraph.runs };
      return styleId ? { text: paragraph.text, styleId } : { text: paragraph.text };
    });
    const step = { op: 'insertParagraphs', target, at: 'start', paragraphs: seeded } as const;
    const copiesDirectProperties = Object.keys(direct).length > 0;
    refuseNumberedInsert(draft, step, inheritance, anchorStyle,
      index => runFormat === 'anchor' || paragraphs[index].styleId === undefined || copiesDirectProperties);
    created = hostEdit(draft, step).newParagraphs;
    if (useAnchor) anchorInherited = inheritance.attributes(anchorStyle, anchorRunStyle, anchor.tableRun);
    inherited = effective.map((style, index) => inheritance.attributes(style, plain[index] === undefined ? anchorRunStyle : null, anchor.tableRun));
    const current = new Map(draft.storySegments(target.story).flatMap((segment): Array<[string, Record<string, unknown>]> => segment.kind === 'pilcrow' ? [[segment.paraId, segment.properties]] : []));
    created.forEach((entry, index) => {
      const properties = current.get(entry.paraId);
      numberedByStyle[index] = (properties?._originalFormatting as ParagraphFormatting | undefined)?.numPrFromStyle != null;
      if (!numberedByStyle[index]) {
        applyDirectProperties(draft, entry, properties,
          plain[index] === undefined ? withAuthoredFonts : direct, effective[index], markProperties);
      }
    });
  } finally { inheritance.dispose(); }
  const defaultFormatting = markProperties.defaultTextFormatting as TextFormatting | null | undefined;
  if (plainAttrs) {
    applyAnchorRunFormat(draft, created, plain, plainAttrs, anchor.formatting);
  } else {
    created.forEach((entry, index) => {
      if (plain[index] && !numberedByStyle[index]) applyPlainRunAttrs(draft, entry, inherited[index]);
    });
  }
  if (useAnchor) {
    const attrs = anchor.attrs!;
    const anchorBaseInherited = cleanRunAttrs(anchorInherited);
    applyRunsBase(
      draft,
      created,
      paragraphs,
      index => plain[index] === undefined ? {
        attrs: anchorBase(attrs, inherited[index], effective[index] === anchorStyle ? defaultFormatting : undefined),
        inherited: inherited[index],
        formatting: anchor.formatting ?? {},
        exact: (effective[index] ?? defaultStyle) === (anchorStyle ?? defaultStyle)
          || sameAttrValue(anchorBaseInherited, cleanRunAttrs(inherited[index])),
      } : undefined,
    );
  } else {
    applyRunsBase(
      draft,
      created,
      paragraphs,
      index => plain[index] === undefined && !numberedByStyle[index] ? { attrs: inherited[index], inherited: inherited[index] } : undefined,
    );
  }
  return created;
}

/** Inserts paragraphs after a list item with its list, level, style and paragraph formatting; text takes its last plain run's formatting. */
export function continueList(draft: YrsSession, target: DocxParagraphTarget, paragraphs: readonly DocxParagraphInput[]): DocxParagraphTarget[] {
  const { content, mark: anchor } = paragraphSegments(draft, target);
  if (listLevel(anchor.properties) === undefined) {
    throw new DocumentToolError('UNSUPPORTED_TARGET', 'This paragraph is not a list item. Use a ref whose outline entry has list, or omit list.');
  }
  const source = draft.materializeDocx();
  const inheritance = draft.runInheritance(source?.package.styles);
  const step = { op: 'insertParagraphs', target, at: 'end', paragraphs } as const;
  const anchorStyle = typeof anchor.properties.pStyle === 'string' ? anchor.properties.pStyle : null;
  const plain = paragraphs.map(unmarkedText);
  let plainBase: Pick<RunsBase, 'attrs' | 'formatting'> | undefined;
  let markedBase: RunsBase | undefined;
  const originalFormatting = anchor.properties._originalFormatting as ParagraphFormatting | undefined;
  const markAttrs = paragraphMarkAttrs(anchor.properties.defaultTextFormatting as TextFormatting | null | undefined);
  let copiedFormatting = originalFormatting;
  try {
    refuseNumberedInsert(draft, step, inheritance, anchorStyle, () => true);
    if (plain.some(text => text !== undefined)) {
      let last: { attrs: Record<string, unknown>; offset: number } | undefined;
      let offset = 0;
      for (const segment of content) {
        if (segment.kind === 'text' && !segment.attributes.hyperlink) {
          last = { attrs: runAttributes(segment.attributes), offset };
        }
        offset += segment.kind === 'text' ? segment.text.length : 1;
      }
      const selected = source ? openingRun(draft, target, source, inheritance, last?.offset) : undefined;
      copiedFormatting = selected?.paragraphFormatting ?? copiedFormatting;
      const attrs = last?.attrs ?? markAttrs;
      if (attrs) {
        const formatting = last ? selected?.run?.formatting : (selected?.paragraphFormatting ?? originalFormatting)?.runProperties;
        plainBase = { attrs, formatting };
      }
    }
    if (plain.some(text => text === undefined)) {
      const selected = source ? openingRun(draft, target, source, inheritance, 'last') : undefined;
      copiedFormatting = selected?.paragraphFormatting ?? copiedFormatting;
      const candidate = selected?.run ? segmentAtOffset(content, selected.offset) : undefined;
      const isPlain = (segment: YrsStorySegment | undefined): segment is Extract<YrsStorySegment, { kind: 'text' }> =>
        segment?.kind === 'text' && !segment.attributes.hyperlink && !segment.attributes.ins && !segment.attributes.del;
      const run = source ? (isPlain(candidate) ? candidate : undefined) : content.filter(isPlain).at(-1);
      const formatting = run ? selected?.run?.formatting : (selected?.paragraphFormatting ?? originalFormatting)?.runProperties;
      const attrs = run ? runAttributes(run.attributes) : markAttrs && { ...markAttrs };
      const runStyle = (run ? (run.attributes.runStyle as { styleId?: string } | undefined)?.styleId : formatting?.styleId) ?? null;
      const inherited = inheritance.attributes(anchorStyle, runStyle, selected?.tableRun);
      if (attrs) {
        for (const key of ['boldCs', 'italicCs'] as const) {
          if (attrs[key] == null) {
            const value = formatting?.[key] ?? (inherited[key] === true ? true : undefined);
            if (typeof value === 'boolean') attrs[key] = value;
          }
        }
        markedBase = { attrs, inherited, formatting: formatting ?? {}, exact: source !== null };
      } else {
        markedBase = { attrs: inherited, inherited, exact: source !== null };
      }
    }
  } finally { inheritance.dispose(); }
  let seeded = paragraphs;
  if (plainBase && plain.some(Boolean)) {
    const validation = draft.validateEdits({ expectVersion: draft.version(), source: 'agent', history: 'none', steps: [step] });
    if (!validation.ok) throw new DocumentToolError(validation.failure.code.toUpperCase().replaceAll('-', '_'), validation.failure.message);
    seeded = paragraphs.map((paragraph, index) => plain[index] === undefined ? paragraph : { text: '', styleId: paragraph.styleId });
  }
  const created = hostEdit(draft, { ...step, paragraphs: seeded }).newParagraphs;
  applyCopiedProperties(draft, target.story, created, copiedProperties(anchor.properties, copiedFormatting), LIST_PROPERTIES);
  created.forEach(({ story, paraId }, index) => {
    const text = plain[index];
    if (!plainBase || !text) return;
    draft.setParagraphAttr(paraId, '_originalRunBoundaries', [{ text, formatting: plainBase.formatting ?? {} }]);
    draft.applyRawOps(story, [{ op: 'insert', index: draft.locateParagraph(story, paraId).start, text, attrs: plainBase.attrs }]);
  });
  applyRunsBase(draft, created, paragraphs, index => plain[index] === undefined ? markedBase : undefined);
  return created;
}

export function commentRoot(session: YrsSession, id: string) {
  const comments = new Map(session.listComments().map(comment => [comment.id, comment]));
  const seen = new Set<string>();
  let comment = comments.get(id);
  if (!comment) throw new DocumentToolError('UNKNOWN_REF', "Unknown comment ID. List office_outline with story 'comments'.");
  while (comment.parentId !== null) {
    if (seen.has(comment.id)) throw new DocumentToolError('INVALID_ARGUMENT', 'Comment thread has cyclic parents.');
    seen.add(comment.id);
    const parent = comments.get(comment.parentId);
    if (!parent) throw new DocumentToolError('UNSUPPORTED_TARGET', 'Comment thread has a missing parent.');
    comment = parent;
  }
  return comment;
}

export function commentRanges(session: YrsSession, id: string) {
  let anchors: ReturnType<YrsSession['resolveComment']>;
  try { anchors = session.resolveComment(id); }
  catch { throw new DocumentToolError('UNSUPPORTED_TARGET', 'Comment thread has an unresolved anchor.'); }
  const ranges = anchors.filter(anchor => anchor.end > anchor.start).map(anchor => {
    const paragraphs = session.paragraphSpans(anchor.story)
      .map(p => ({ ...p, ...session.locateParagraph(anchor.story, p.paraId) }));
    const point = (offset: number, end: boolean) => {
      const paragraph = paragraphs.find(p => p.start <= offset && offset <= p.end && (!end || p.start < offset))
        ?? paragraphs.find(p => p.start <= offset && offset <= p.end);
      if (!paragraph) throw new DocumentToolError('UNSUPPORTED_TARGET', 'Comment anchor is outside editable paragraphs.');
      return { paraId: paragraph.paraId, offset: offset - paragraph.start };
    };
    if (session.listStories().stories.find(story => story.story === anchor.story)?.root !== 'body') {
      throw new DocumentToolError('UNSUPPORTED_TARGET', 'Comment replies need a document body anchor.');
    }
    return { story: anchor.story, start: point(anchor.start, false), end: point(anchor.end, true) };
  });
  if (!ranges.length) throw new DocumentToolError('UNSUPPORTED_TARGET', 'Comment thread has no live text anchor.');
  return ranges;
}

const COMMENT_MARKERS = new Set(['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd', 'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd']);

function guardedText(node: unknown): string {
  if (Array.isArray(node)) return node.map(guardedText).join('');
  if (!node || typeof node !== 'object') return '';
  const item = node as { type?: string; text?: string };
  if (item.type === 'text') return item.text ?? '';
  const record = node as Record<string, unknown>;
  let text = '';
  for (const key of ['structuredChildren', 'structuredResult', 'content', 'children', 'fieldResult', 'inline']) {
    if (key === 'children' && record.structuredChildren !== undefined) continue;
    if (key === 'content' && record.structuredResult !== undefined) continue;
    if (key === 'fieldResult' && record.structuredResult !== undefined) continue;
    text += guardedText(record[key]);
  }
  return text;
}

export function replaceCommentText(session: YrsSession, id: string, find: string, replace: string): number {
  plainText(find);
  plainText(replace);
  if (!find || /[\t\r\n\u000b\u000c\ufffc\ufffe\uffff]/.test(find) || /[\t\r\n\u000b\u000c\ufffc\ufffe\uffff]/.test(replace)) {
    throw new DocumentToolError('INVALID_ARGUMENT', 'Comment find and replace are one line of plain text: no tabs, line breaks, object placeholders or noncharacters.');
  }
  const comment = session.listComments().find(entry => entry.id === id);
  if (!comment) throw new DocumentToolError('UNKNOWN_REF', "Unknown comment ID. List office_outline with story 'comments'.");
  const body: Array<Record<string, unknown>> = typeof comment.body === 'string'
    ? [{ type: 'paragraph', formatting: {}, content: comment.body ? [{ type: 'run', formatting: {}, content: [{ type: 'text', text: comment.body }] }] : [] }]
    : Array.isArray(comment.body) ? structuredClone(comment.body) as Array<Record<string, unknown>> : [];
  if (body.some(paragraph => paragraph?.type !== 'paragraph')) {
    throw new DocumentToolError('UNSUPPORTED_TARGET', 'This comment holds more than plain paragraphs, which replace_comment_text leaves unchanged.');
  }
  interface Segment { part: { type?: string; text?: string }; start: number; end: number }
  const plans: Array<{ paragraph: Record<string, unknown>; occurrences: Array<[number, number]>; segments: Segment[] }> = [];
  let replacements = 0;
  for (const paragraph of body) {
    if (paragraph?.type !== 'paragraph' || !Array.isArray(paragraph.content)) continue;
    let text = '';
    const segments: Segment[] = [];
    const guarded: Array<[number, number]> = [];
    const barriers = new Set<number>();
    for (const item of paragraph.content as Array<Record<string, unknown>>) {
      if (item?.type === 'run' && Array.isArray(item.content)) {
        for (const part of item.content as Array<{ type?: string; text?: string }>) {
          if (part?.type === 'text' && typeof part.text === 'string') {
            segments.push({ part, start: text.length, end: text.length + part.text.length });
            text += part.text;
          } else barriers.add(text.length);
        }
      } else if (item && COMMENT_MARKERS.has(item.type as string)) barriers.add(text.length);
      else {
        const start = text.length;
        text += guardedText(item);
        guarded.push([start, text.length]);
        barriers.add(start);
        barriers.add(text.length);
      }
    }
    const occurrences: Array<[number, number]> = [];
    for (let at = text.indexOf(find); at >= 0; at = text.indexOf(find, at + find.length)) {
      const end = at + find.length;
      if (guarded.some(([start, stop]) => start < end && at < stop) || [...barriers].some(point => at < point && point < end)) {
        throw new DocumentToolError('UNSUPPORTED_TARGET', 'The text crosses a field, hyperlink or other non-run content in this comment, which replace_comment_text leaves unchanged.');
      }
      occurrences.push([at, end]);
    }
    if (occurrences.length) { plans.push({ paragraph, occurrences, segments }); replacements += occurrences.length; }
  }
  if (!replacements) {
    const excerpt = commentText(comment.body).replace(/\n$/, '').slice(0, 80);
    throw new DocumentToolError('NO_MATCH', `Comment ${id} does not contain ${JSON.stringify(find.slice(0, 80))}. Comment text begins ${JSON.stringify(excerpt)}.`);
  }
  for (const { occurrences, segments } of plans) {
    for (const [start, end] of [...occurrences].reverse()) {
      const touched = segments.filter(segment => segment.start < end && start < segment.end);
      const first = touched[0];
      const last = touched[touched.length - 1];
      for (const segment of touched) {
        const prefix = segment === first ? (segment.part.text ?? '').slice(0, start - segment.start) : '';
        const suffix = segment === last ? (segment.part.text ?? '').slice(end - segment.start) : '';
        segment.part.text = prefix + (segment === first ? replace : '') + suffix;
      }
    }
  }
  session.updateComment(id, { body });
  return replacements;
}

export function commentText(body: unknown): string {
  if (typeof body === 'string') return body;
  if (Array.isArray(body)) return body.map(commentText).join('');
  if (!body || typeof body !== 'object') return '';
  const node = body as { type?: string; text?: string; content?: unknown; children?: unknown; rows?: Array<{ cells: unknown[] }> };
  if (node.type === 'text') return node.text ?? '';
  const content = node.content ?? node.children ?? node.rows?.flatMap(row => row.cells);
  return commentText(content) + (node.type === 'paragraph' ? '\n' : '');
}
