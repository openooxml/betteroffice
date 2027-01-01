import type {
  YrsAuthor,
  YrsLoc,
  YrsSession,
  YrsStoryRange,
  YrsStorySegment,
  YrsTableRange,
  YrsInlineFormatDelta,
} from './index';
import {
  embedPlainText,
  storyPlainText,
  tableAnchors,
  tablePlainText,
  type TablePayload,
} from './storyPlainText';
import { linkedPageNumber } from './linkedPageNumber';
import { isUnavailableTablePayload, tableUnavailableError } from './tableUnavailable';

/** @internal Version of the internal clipboard payload; a reader ignores other versions. */
export const DOCX_CLIPBOARD_FRAGMENT_VERSION = 2;

/**
 * @internal One unit of a table cell's story. `attributes` are raw yrs run or embed attributes as
 * `storySegments` reports them; `format` is a semantic patch applied on top (HTML import uses it).
 */
export type DocxFragmentSegment =
  | { kind: 'text'; text: string; attributes?: Record<string, unknown>; format?: YrsInlineFormatDelta }
  | { kind: 'tab' | 'break'; payload?: Record<string, unknown>; attributes?: Record<string, unknown> }
  | { kind: 'pilcrow'; properties?: Record<string, unknown>; attributes?: Record<string, unknown> }
  | { kind: 'table'; table: DocxTableFragment; attributes?: Record<string, unknown> };

/** @internal A cell's `content` ends with a pilcrow; `shading` is a hex fill applied like `setCellShading`. */
export interface DocxTableFragmentCell {
  tcPr: Record<string, unknown>;
  content: DocxFragmentSegment[];
  shading?: string;
}

/** @internal */
export interface DocxTableFragmentRow {
  trPr: Record<string, unknown>;
  cells: DocxTableFragmentCell[];
}

/** @internal A rectangular table, its cells in row order with `rowspan`/`colspan` in `tcPr`. */
export interface DocxTableFragment {
  tblPr: Record<string, unknown>;
  /** Column widths in twips; empty splits the default table width evenly. */
  grid: number[];
  rows: DocxTableFragmentRow[];
}

export type DocxClipboardInline = { text: string } | { image: Record<string, unknown> };

/**
 * @internal One formatted run of a clipboard paragraph; the runs of a paragraph join to its `text`.
 * A run with `format.other` replaces the character formatting at the paste target, as Keep Source does.
 */
export interface DocxClipboardRun {
  text: string;
  format?: YrsInlineFormatDelta;
  href?: string;
  tooltip?: string;
}

/** @internal A paragraph's leading tables and ordered inline content. With `inlines`, `runs` pairs one to one with its text entries. */
export interface DocxClipboardParagraph {
  tables?: DocxTableFragment[];
  text: string;
  inlines?: DocxClipboardInline[];
  runs?: DocxClipboardRun[];
}

/** @internal Copied or pasted content in document order; consecutive paragraphs are separate paragraphs. */
export interface DocxClipboardFragment {
  paragraphs: DocxClipboardParagraph[];
}

/**
 * @internal What a copy writes: plain text plus a fragment, null when the selection exceeds the fragment limits.
 * `leftOut` names the selected embed kinds the slice drops or keeps only as text.
 */
export interface DocxClipboardSlice {
  text: string;
  fragment: DocxClipboardFragment | null;
  leftOut?: string[];
}

/** @internal */
export function clipboardFragmentHasPictures(fragment: DocxClipboardFragment | null): boolean {
  return fragment?.paragraphs.some(paragraph => paragraph.inlines?.some(inline => 'image' in inline)) ?? false;
}

/** @internal Whether a fragment holds only text, so it can paste wherever text can. */
export function clipboardFragmentIsTextOnly(fragment: DocxClipboardFragment): boolean {
  return !clipboardFragmentHasPictures(fragment) && fragment.paragraphs.every(paragraph => (paragraph.tables ?? []).length === 0);
}

/** @internal A paragraph's inline content in order, its text as formatted runs where it has them. */
export function clipboardParagraphUnits(paragraph: DocxClipboardParagraph): Array<DocxClipboardRun | { image: Record<string, unknown> }> {
  const { inlines, runs } = paragraph;
  if (!runs) return inlines ?? (paragraph.text === '' ? [] : [{ text: paragraph.text }]);
  if (!inlines) return runs;
  let next = 0;
  return inlines.map(inline => 'image' in inline ? inline : runs[next++]!);
}

/** @internal Above this many formatted runs a paste inserts its text without run formatting. */
export const MAX_PASTE_FORMATTED_RUNS = 300;

/** @internal How many formatted runs the paragraphs of a fragment carry. */
export function clipboardFragmentRunCount(fragment: DocxClipboardFragment): number {
  return fragment.paragraphs.reduce((total, paragraph) => total + (paragraph.runs?.length ?? 0), 0);
}

function withinFormattedRunLimit(fragment: DocxClipboardFragment): DocxClipboardFragment {
  if (clipboardFragmentRunCount(fragment) <= MAX_PASTE_FORMATTED_RUNS) return fragment;
  return {
    paragraphs: fragment.paragraphs.map(({ runs: _runs, inlines, ...paragraph }) => {
      if (!inlines) return paragraph;
      const joined: DocxClipboardInline[] = [];
      for (const inline of inlines) {
        const last = joined.at(-1);
        if ('text' in inline && last && 'text' in last) joined[joined.length - 1] = { text: last.text + inline.text };
        else joined.push(inline);
      }
      return { ...paragraph, inlines: joined };
    }),
  };
}

const MAX_FRAGMENT_CELLS = 10_000;
const MAX_FRAGMENT_PARAGRAPHS = 1_000;
const MAX_FRAGMENT_TEXT = 1_000_000;
const MAX_FRAGMENT_DEPTH = 8;
const MAX_FRAGMENT_MEDIA = 64 * 1024 * 1024;
const MAX_FRAGMENT_RUNS = 100_000;
const MAX_HREF_LENGTH = 8192;
const MAX_TOOLTIP_LENGTH = 1024;
const RUN_ATTRIBUTE_TEXT = /^[\p{L}\p{M}\p{N} _.,'#&()+-]{1,128}$/u;
const HYPERLINK_HREF = /^(?:https?:|mailto:|#)[^\s\u0000-\u0020]*$/iu;
const THEME_SLOTS: Readonly<Record<string, string>> = {
  dark1: 'dk1', text1: 'dk1', tx1: 'dk1', light1: 'lt1', background1: 'lt1', bg1: 'lt1',
  dark2: 'dk2', text2: 'dk2', tx2: 'dk2', light2: 'lt2', background2: 'lt2', bg2: 'lt2',
  hyperlink: 'hlink', followedhyperlink: 'folHlink', folhlink: 'folHlink',
};
const DEFAULT_THEME_COLORS: Readonly<Record<string, string>> = {
  dk1: '000000', lt1: 'FFFFFF', dk2: '44546A', lt2: 'E7E6E6', accent1: '4472C4', accent2: 'ED7D31',
  accent3: 'A5A5A5', accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47', hlink: '0563C1', folHlink: '954F72',
};

type FieldCheck = (value: unknown) => boolean;
type RunAttributeShape = true | false | FieldCheck | Readonly<Record<string, FieldCheck>>;
const FORMAT_DELTA_KEYS = new Set(['bold', 'italic', 'underline', 'strike', 'color', 'highlight', 'fontSize', 'fontFamily', 'language', 'other']);
const LANGUAGE_SLOTS = new Set(['latin', 'eastAsia', 'bidi']);

/** The language tags the engine accepts, so a pasted tag can never fail after the paste began. */
function validLanguageTag(value: unknown): boolean {
  if (typeof value !== 'string' || value.length > 35) return false;
  const [first = '', ...rest] = value.split('-');
  return /^[a-z]{2,8}$/iu.test(first) && rest.every(part => /^[a-z0-9]{1,8}$/iu.test(part));
}

const oneOf = (...values: string[]): FieldCheck => value => typeof value === 'string' && values.includes(value);
const integer = (min: number, max: number): FieldCheck => value =>
  typeof value === 'number' && Number.isInteger(value) && value >= min && value <= max;
const fontName: FieldCheck = value => typeof value === 'string' && RUN_ATTRIBUTE_TEXT.test(value);
const hexColor: FieldCheck = value => typeof value === 'string' && (/^[0-9a-f]{6}$/iu.test(value) || value === 'auto');
const HIGHLIGHT_NAMES = ['black', 'blue', 'cyan', 'green', 'magenta', 'red', 'yellow', 'white', 'darkBlue', 'darkCyan',
  'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray', 'lightGray'];
const highlight: FieldCheck = value => typeof value === 'string' && (HIGHLIGHT_NAMES.includes(value) || /^#?[0-9a-f]{6}$/iu.test(value));
const UNDERLINE_STYLES = ['single', 'words', 'double', 'thick', 'dotted', 'dottedHeavy', 'dash', 'dashedHeavy', 'dashLong',
  'dashLongHeavy', 'dotDash', 'dashDotHeavy', 'dotDotDash', 'dashDotDotHeavy', 'wave', 'wavyHeavy', 'wavyDouble'];

/**
 * Run attributes a clipboard run may carry. Pasted payloads come from any page that can write the
 * clipboard, so this list and these shapes are checked on paste as well as on copy. References that
 * only mean something in the source document (`runStyle`, theme slots) are resolved away on copy.
 */
const RUN_ATTRIBUTE_SHAPES: Readonly<Record<string, RunAttributeShape>> = {
  bold: true, italic: true, boldCs: true, italicCs: true, superscript: true, subscript: true,
  allCaps: true, smallCaps: true, emboss: true, imprint: true, textShadow: true, textOutline: true,
  hidden: true, rtl: true, cs: true, doubleStrike: true, snapToGrid: false, highlight,
  underline: { style: oneOf(...UNDERLINE_STYLES), color: hexColor },
  strike: { double: value => typeof value === 'boolean' },
  textColor: { rgb: hexColor },
  fontSize: { size: integer(1, 3276), sizeCs: integer(1, 3276) },
  fontFamily: { ascii: fontName, hAnsi: fontName, eastAsia: fontName, cs: fontName },
  characterSpacing: { spacing: integer(-31680, 31680), position: integer(-3168, 3168), scale: integer(1, 600), kerning: integer(0, 3276) },
  typography: {
    ligatures: oneOf('none', 'standard', 'contextual', 'historical', 'discretional',
      'standardContextual', 'standardHistorical', 'contextualHistorical', 'standardDiscretional',
      'contextualDiscretional', 'historicalDiscretional', 'standardContextualHistorical',
      'standardContextualDiscretional', 'standardHistoricalDiscretional',
      'contextualHistoricalDiscretional', 'all', 'discretionary', 'standardDiscretionary',
      'contextualDiscretionary', 'historicalDiscretionary', 'standardContextualDiscretionary',
      'standardHistoricalDiscretionary', 'contextualHistoricalDiscretionary'),
    contextualAlternates: value => typeof value === 'boolean',
  },
  emphasisMark: { type: oneOf('dot', 'comma', 'circle', 'underDot') },
  textEffect: { effect: oneOf('blinkBackground', 'lights', 'antsBlack', 'antsRed', 'shimmer', 'sparkle') },
  language: { latin: validLanguageTag, eastAsia: validLanguageTag, bidi: validLanguageTag },
};

function runAttributeOk(shape: RunAttributeShape, value: unknown): boolean {
  if (typeof shape === 'boolean') return value === shape;
  if (typeof shape === 'function') return shape(value);
  return plainObject(value) && Object.keys(value).length > 0 &&
    Object.entries(value).every(([field, entry]) => Object.hasOwn(shape, field) && shape[field]!(entry));
}

function runAttributesOk(value: unknown): boolean {
  return plainObject(value) && Object.entries(value).every(([key, entry]) =>
    Object.hasOwn(RUN_ATTRIBUTE_SHAPES, key) && runAttributeOk(RUN_ATTRIBUTE_SHAPES[key]!, entry));
}

function themedRgb(color: Record<string, unknown>, themeColors: Readonly<Record<string, string>> | undefined): string | null {
  const direct = typeof color.rgb === 'string' ? color.rgb.replace(/^#/, '') : null;
  const slot = typeof color.themeColor === 'string' ? color.themeColor : null;
  if (!slot) return direct;
  const canonical = THEME_SLOTS[slot.toLowerCase()] ?? slot;
  const base = (themeColors?.[slot] ?? themeColors?.[canonical] ?? DEFAULT_THEME_COLORS[canonical] ?? direct)?.replace(/^#/, '');
  if (!base || !/^[0-9a-f]{6}$/iu.test(base)) return direct;
  const fraction = (value: unknown): number | null =>
    typeof value === 'string' && /^[0-9a-f]{2}$/iu.test(value) ? Number.parseInt(value, 16) / 255 : null;
  const tint = fraction(color.themeTint);
  const shade = fraction(color.themeShade);
  const channels = [0, 2, 4].map(index => Number.parseInt(base.slice(index, index + 2), 16));
  const adjusted = channels.map(channel => tint !== null ? channel * tint + 255 * (1 - tint) : shade !== null ? channel * shade : channel);
  return adjusted.map(channel => Math.round(channel).toString(16).padStart(2, '0')).join('').toUpperCase();
}

/** Direct formatting of a run, which reads the same in any document: seeding already merged its styles in. */
function directRunAttributes(
  attributes: Record<string, unknown>,
  themeColors: Readonly<Record<string, string>> | undefined,
): Record<string, unknown> {
  const direct: Record<string, unknown> = {};
  for (const [key, shape] of Object.entries(RUN_ATTRIBUTE_SHAPES)) {
    let value = attributes[key];
    if (key === 'textColor' && plainObject(value)) {
      const rgb = themedRgb(value, themeColors);
      value = rgb ? { rgb } : undefined;
    } else if (plainObject(value) && typeof shape === 'object' && shape !== null) {
      value = Object.fromEntries(Object.entries(value).filter(([field, entry]) =>
        Object.hasOwn(shape, field) && (shape as Readonly<Record<string, FieldCheck>>)[field]!(entry)));
    }
    if (runAttributeOk(shape, value)) direct[key] = value;
  }
  return direct;
}

/** @internal A clipboard run with portable formatting and a validated link. */
export function clipboardRun(
  text: string,
  attributes: Record<string, unknown>,
  themeColors?: Readonly<Record<string, string>>,
): DocxClipboardRun {
  const link = record(attributes.hyperlink);
  const href = typeof link?.href === 'string' && validHref(link.href) ? link.href : undefined;
  const tooltip = href && validTooltip(link?.tooltip) ? link.tooltip : undefined;
  return {
    text,
    format: { other: directRunAttributes(attributes, themeColors) },
    ...(href ? { href } : {}),
    ...(tooltip ? { tooltip } : {}),
  };
}

/** @internal */
export function clipboardHighlightName(name: string): string | undefined {
  const lower = name.toLowerCase();
  return HIGHLIGHT_NAMES.find(value => value.toLowerCase() === lower);
}

function validHref(value: unknown): value is string {
  return typeof value === 'string' && value.length <= MAX_HREF_LENGTH && HYPERLINK_HREF.test(value) && wellFormed(value);
}

function validTooltip(value: unknown): value is string {
  return typeof value === 'string' && value !== '' && value.length <= MAX_TOOLTIP_LENGTH && wellFormed(value);
}
const IMAGE_DATA_URL = /^data:image\/[a-z0-9.+-]+;base64,[a-z0-9+/]+={0,2}$/iu;
const IMAGE_IDENTITY_KEYS = new Set(['rId', '_kind', 'id', 'embedId', 'docPrId', 'docPr', 'drawingId',
  'paraId', 'ooxmlParaId', 'sourceParaId', 'paraOrigin', 'content', 'value', 'sdtType', 'propertiesJson']);

function independentImage(payload: Record<string, unknown>): Record<string, unknown> {
  return Object.fromEntries(Object.entries(payload).filter(([key]) => !IMAGE_IDENTITY_KEYS.has(key)));
}

function validImage(value: unknown): value is Record<string, unknown> {
  return plainObject(value) && jsonValue(value) && !Object.hasOwn(value, '_kind') &&
    typeof value.src === 'string' && value.src.length <= MAX_FRAGMENT_MEDIA && IMAGE_DATA_URL.test(value.src) &&
    ['widthEmu', 'heightEmu'].every(key => value[key] === undefined ||
      (typeof value[key] === 'number' && Number.isFinite(value[key]) && value[key] > 0));
}
const LINE_BREAK = /[\n\r\u000B\u2028\u2029]/u;
const LONE_SURROGATE = /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;
const XML_ILLEGAL = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/;
const RUN_KEYS = new Set(['text', 'format', 'href', 'tooltip']);

/** Whether `value` is valid Unicode that XML 1.0 can hold, which the engine's JSON reader and a saved file require. */
function wellFormed(value: string): boolean {
  return !LONE_SURROGATE.test(value) && !XML_ILLEGAL.test(value);
}

function plainObject(value: unknown): value is Record<string, unknown> {
  if (value === null || typeof value !== 'object' || Array.isArray(value)) return false;
  const prototype = Object.getPrototypeOf(value);
  return prototype === Object.prototype || prototype === null;
}

function jsonValue(value: unknown, depth = 0): boolean {
  if (depth > 32) return false;
  if (value === null || typeof value === 'boolean') return true;
  if (typeof value === 'string') return wellFormed(value);
  if (typeof value === 'number') return Number.isFinite(value);
  if (Array.isArray(value)) return value.every(entry => jsonValue(entry, depth + 1));
  return plainObject(value) && Object.entries(value).every(([key, entry]) => wellFormed(key) && jsonValue(entry, depth + 1));
}

function optionalMap(value: unknown): boolean {
  return value === undefined || (plainObject(value) && jsonValue(value));
}

/** @internal Strict shape and size check for a pasted or copied clipboard fragment. */
export function validClipboardFragment(value: unknown): value is DocxClipboardFragment {
  const budget = { cells: MAX_FRAGMENT_CELLS, text: MAX_FRAGMENT_TEXT, media: MAX_FRAGMENT_MEDIA, runs: MAX_FRAGMENT_RUNS };
  const text = (entry: unknown, allowEmpty: boolean): boolean => {
    if (typeof entry !== 'string' || (!allowEmpty && entry === '') || LINE_BREAK.test(entry) || !wellFormed(entry)) return false;
    budget.text -= entry.length;
    return budget.text >= 0;
  };
  const spanOf = (tcPr: Record<string, unknown>, key: 'rowspan' | 'colspan'): number | null => {
    const span = tcPr[key];
    if (span === undefined || span === null) return 1;
    if (typeof span !== 'number' || !Number.isInteger(span) || span < 1 || span > 1000) return null;
    return span;
  };
  const formatOk = (format: unknown): boolean => {
    if (format === undefined) return true;
    if (!plainObject(format) || !jsonValue(format)) return false;
    if (!Object.keys(format).every(key => FORMAT_DELTA_KEYS.has(key))) return false;
    const language = format.language;
    if (language !== undefined && language !== null &&
      !(plainObject(language) && Object.entries(language).every(([slot, tag]) =>
        LANGUAGE_SLOTS.has(slot) && (tag === null || validLanguageTag(tag))))) return false;
    const boolOrNull = (entry: unknown): boolean => entry === undefined || entry === null || typeof entry === 'boolean';
    if (!boolOrNull(format.bold) || !boolOrNull(format.italic)) return false;
    const underline = format.underline;
    if (underline !== undefined && underline !== null && typeof underline !== 'boolean' &&
      !(plainObject(underline) &&
        (underline.style === undefined || typeof underline.style === 'string') &&
        (underline.color === undefined || typeof underline.color === 'string'))) return false;
    const strike = format.strike;
    if (strike !== undefined && strike !== null && typeof strike !== 'boolean' &&
      !(plainObject(strike) && (strike.double === undefined || typeof strike.double === 'boolean'))) return false;
    const color = format.color;
    if (color !== undefined && color !== null) {
      if (!plainObject(color)) return false;
      const rgb = typeof color.rgb === 'string';
      const theme = typeof color.themeColor === 'string';
      if (rgb === theme) return false;
      if (color.rgb !== undefined && !rgb) return false;
      if (color.themeColor !== undefined && !theme) return false;
    }
    if (format.highlight !== undefined && format.highlight !== null && typeof format.highlight !== 'string') return false;
    const fontSize = format.fontSize;
    if (fontSize !== undefined && fontSize !== null &&
      (typeof fontSize !== 'number' || !Number.isFinite(fontSize) || fontSize <= 0)) return false;
    const fontFamily = format.fontFamily;
    if (fontFamily !== undefined && fontFamily !== null &&
      !(plainObject(fontFamily) && typeof fontFamily.ascii === 'string' &&
        (fontFamily.hAnsi === undefined || typeof fontFamily.hAnsi === 'string'))) return false;
    const other = format.other;
    if (other !== undefined &&
      !(plainObject(other) && !('ins' in other) && !('del' in other) && !('hyperlink' in other) && !('rPrChange' in other))) return false;
    return true;
  };
  const segment = (entry: unknown, depth: number): boolean => {
    if (!plainObject(entry) || !optionalMap(entry.attributes)) return false;
    switch (entry.kind) {
      case 'text': return text(entry.text, false) && formatOk(entry.format);
      case 'tab': case 'break': return optionalMap(entry.payload);
      case 'pilcrow': return optionalMap(entry.properties);
      case 'table': return table(entry.table, depth + 1);
      default: return false;
    }
  };
  const table = (entry: unknown, depth: number): boolean => {
    if (depth > MAX_FRAGMENT_DEPTH || !plainObject(entry) || !optionalMap(entry.tblPr) || entry.tblPr === undefined) return false;
    if (!Array.isArray(entry.grid) || !entry.grid.every(width => typeof width === 'number' && Number.isFinite(width) && width > 0)) return false;
    if (!Array.isArray(entry.rows) || entry.rows.length === 0 || entry.rows.length > 1000) return false;
    const rowsOk = entry.rows.every(row => plainObject(row) && row.trPr !== undefined && optionalMap(row.trPr) &&
      Array.isArray(row.cells) && row.cells.length <= 1000 && row.cells.every(cell => {
        if (!plainObject(cell) || cell.tcPr === undefined || !optionalMap(cell.tcPr)) return false;
        const tcPr = cell.tcPr as Record<string, unknown>;
        if (spanOf(tcPr, 'rowspan') === null || spanOf(tcPr, 'colspan') === null) return false;
        if (cell.shading !== undefined && (typeof cell.shading !== 'string' || !/^[0-9a-f]{6}$/iu.test(cell.shading))) return false;
        if (--budget.cells < 0 || !Array.isArray(cell.content) || cell.content.length === 0) return false;
        const last = cell.content.at(-1);
        return plainObject(last) && last.kind === 'pilcrow' && cell.content.every(item => segment(item, depth));
      }));
    if (!rowsOk) return false;
    const rows = entry.rows as Array<{ cells: Array<{ tcPr: Record<string, unknown> }> }>;
    const occupied: boolean[][] = rows.map(() => []);
    let columns = 0;
    let cellCount = 0;
    for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
      let column = 0;
      for (const cell of rows[rowIndex]!.cells) {
        while (occupied[rowIndex]![column]) column += 1;
        const rowspan = spanOf(cell.tcPr, 'rowspan')!;
        const colspan = spanOf(cell.tcPr, 'colspan')!;
        if (rowIndex + rowspan > rows.length || column + colspan > 1000) return false;
        for (let r = rowIndex; r < rowIndex + rowspan; r += 1) {
          for (let c = column; c < column + colspan; c += 1) {
            if (occupied[r]![c]) return false;
            occupied[r]![c] = true;
          }
        }
        cellCount += 1;
        column += colspan;
        columns = Math.max(columns, column);
      }
    }
    if (cellCount === 0) return false;
    if (entry.grid.length > 0 && entry.grid.length !== columns) return false;
    for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
      if (rows[rowIndex]!.cells.length === 0) {
        for (let column = 0; column < columns; column += 1) {
          if (!occupied[rowIndex]![column]) return false;
        }
      }
    }
    return true;
  };
  if (!plainObject(value) || !Array.isArray(value.paragraphs) || value.paragraphs.length === 0 ||
    value.paragraphs.length > MAX_FRAGMENT_PARAGRAPHS) return false;
  return value.paragraphs.every(paragraph => {
    if (!plainObject(paragraph) || !text(paragraph.text, true) ||
      !(paragraph.tables === undefined || (Array.isArray(paragraph.tables) && paragraph.tables.every(entry => table(entry, 1))))) return false;
    if (paragraph.runs !== undefined) {
      if (!Array.isArray(paragraph.runs) || paragraph.runs.length === 0) return false;
      budget.runs -= paragraph.runs.length;
      if (budget.runs < 0) return false;
      let joined = '';
      for (const run of paragraph.runs) {
        if (!plainObject(run) || !Object.keys(run).every(key => RUN_KEYS.has(key)) || typeof run.text !== 'string' || run.text === '' || LINE_BREAK.test(run.text) || !wellFormed(run.text)) return false;
        if (run.format !== undefined &&
          !(plainObject(run.format) && Object.keys(run.format).every(key => key === 'other') && runAttributesOk(run.format.other ?? {}))) return false;
        if (run.href !== undefined && !validHref(run.href)) return false;
        if (run.tooltip !== undefined && !validTooltip(run.tooltip)) return false;
        joined += run.text;
      }
      if (joined !== paragraph.text) return false;
      if (paragraph.inlines !== undefined) {
        if (!Array.isArray(paragraph.inlines)) return false;
        const texts = paragraph.inlines.filter(inline => plainObject(inline) && 'text' in inline);
        const runs = paragraph.runs as Array<{ text: string }>;
        if (texts.length !== runs.length || !texts.every((inline, index) => (inline as { text: unknown }).text === runs[index]!.text)) return false;
      }
    }
    if (paragraph.inlines === undefined) return true;
    if (!Array.isArray(paragraph.inlines) || paragraph.inlines.length > MAX_FRAGMENT_TEXT) return false;
    let plain = '';
    for (const inline of paragraph.inlines) {
      if (!plainObject(inline) || Object.keys(inline).length !== 1) return false;
      if ('text' in inline) {
        if (typeof inline.text !== 'string' || inline.text === '' || LINE_BREAK.test(inline.text) || !wellFormed(inline.text)) return false;
        plain += inline.text;
      } else if ('image' in inline) {
        if (!validImage(inline.image)) return false;
        budget.media -= (inline.image.src as string).length;
        if (budget.media < 0) return false;
      } else return false;
    }
    return plain === paragraph.text;
  });
}

/** @internal Sessions a table read needs: the raw payload plus story segments. */
export type ClipboardTableReader = Pick<YrsSession, 'tablePayload' | 'storySegments'> & { mediaDataUrl?(source: string): string | null | undefined };

/** @internal Engine surface a fragment paste needs. */
export type ClipboardPasteEngine = Pick<
  YrsSession,
  'deleteRange' | 'splitParagraph' | 'insertText' | 'insertTableFragment' | 'validateTableFragment' | 'insertImage' |
  'clearFormatting' | 'formatRange' | 'setHyperlink'
>;

/** @internal Inclusive grid bounds for {@link readTableFragment}. */
export interface ClipboardTableRect {
  top: number;
  bottom: number;
  left: number;
  right: number;
}

/** @internal Copy source: a multi-cell range, or story units `[from, to)`. */
export type ClipboardSliceTarget = { cells: YrsTableRange } | { story: string; from: number; to: number };

function record(value: unknown): Record<string, unknown> | null {
  return typeof value === 'object' && value !== null && !Array.isArray(value)
    ? (value as Record<string, unknown>)
    : null;
}

function copiedMap(value: unknown): Record<string, unknown> | undefined {
  const map = record(value);
  return map && Object.keys(map).length > 0 ? { ...map } : undefined;
}

interface RawCell {
  story: string;
  tcPr?: unknown;
}

/** @internal Raw table payload lowered to the anchor reader's shape, or null. */
export function clipboardTablePayload(value: unknown): TablePayload | null {
  const map = record(value);
  if (!map || !Array.isArray(map.rows)) return null;
  return {
    ...(record(map.tblPr) ? { tblPr: map.tblPr as Record<string, unknown> } : {}),
    ...(Array.isArray(map.grid) ? { grid: map.grid } : {}),
    rows: map.rows as TablePayload['rows'],
  };
}

function requireAvailableTable(raw: unknown): void {
  const map = record(raw);
  if (map && isUnavailableTablePayload(map)) throw tableUnavailableError();
}

function requireAvailableEmbedTables(
  reader: ClipboardTableReader,
  kind: string,
  payload: Record<string, unknown>,
  seen: Set<string> = new Set(),
): void {
  const story = (id: unknown): void => {
    if (typeof id !== 'string' || seen.has(id)) return;
    seen.add(id);
    for (const segment of reader.storySegments(id)) {
      if (segment.kind === 'embed') requireAvailableEmbedTables(reader, segment.embedKind, segment.payload, seen);
    }
  };
  switch (kind) {
    case 'table':
      requireAvailableTable(payload);
      for (const row of Array.isArray(payload.rows) ? payload.rows : []) {
        const cells = record(row)?.cells;
        for (const cell of Array.isArray(cells) ? cells : []) story(record(cell)?.story);
      }
      return;
    case 'sdt':
      for (const item of Array.isArray(payload.content) ? payload.content : []) {
        const entry = record(item);
        if (entry && entry.kind !== 'text') requireAvailableEmbedTables(reader, String(entry.kind), record(entry.payload) ?? {}, seen);
      }
      return;
    case 'blockSdt':
      story(payload.story);
      return;
    default:
      return;
  }
}

function rawRows(payload: { rows?: unknown }): Array<{ cells?: unknown; trPr?: unknown }> {
  if (!payload || !Array.isArray(payload.rows) || payload.rows.length === 0) {
    throw new Error('Table payload holds no rows');
  }
  return payload.rows as Array<{ cells?: unknown; trPr?: unknown }>;
}

type LeftOutReport = (kind: string, unsupported: boolean) => void;

function cellContent(reader: ClipboardTableReader, story: string, onLeftOut?: LeftOutReport): DocxFragmentSegment[] {
  const content: DocxFragmentSegment[] = [];
  for (const segment of reader.storySegments(story)) {
    if (segment.kind === 'text') {
      if (segment.text === '' || segment.attributes?.del != null) continue;
      content.push({
        kind: 'text',
        text: segment.text,
        ...(Object.keys(segment.attributes).length > 0 ? { attributes: { ...segment.attributes } } : {}),
      });
    } else if (segment.kind === 'pilcrow') {
      if (onLeftOut && recordsColumnBreak(segment.properties)) onLeftOut('columnBreak', false);
      content.push({
        kind: 'pilcrow',
        ...(Object.keys(segment.properties).length > 0 ? { properties: { ...segment.properties } } : {}),
        ...(Object.keys(segment.attributes).length > 0 ? { attributes: { ...segment.attributes } } : {}),
      });
    } else if (segment.embedKind === 'tab' || segment.embedKind === 'break') {
      content.push({
        kind: segment.embedKind,
        ...(Object.keys(segment.payload).length > 0 ? { payload: { ...segment.payload } } : {}),
        ...(Object.keys(segment.attributes).length > 0 ? { attributes: { ...segment.attributes } } : {}),
      });
    } else if (segment.embedKind === 'table') {
      requireAvailableTable(segment.payload);
      content.push({
        kind: 'table',
        table: fragmentFromPayload(reader, segment.payload, undefined, onLeftOut),
        ...(Object.keys(segment.attributes).length > 0 ? { attributes: { ...segment.attributes } } : {}),
      });
    } else {
      if (segment.attributes?.del != null && linkedPageNumber(segment)) continue;
      for (const part of embedTextSegments(reader, segment, onLeftOut)) content.push(part);
    }
  }
  return content;
}

function embedTextSegments(
  reader: ClipboardTableReader,
  segment: Extract<YrsStorySegment, { kind: 'embed' }>,
  onLeftOut?: LeftOutReport,
): DocxFragmentSegment[] {
  const out: DocxFragmentSegment[] = [];
  requireAvailableEmbedTables(reader, segment.embedKind, segment.payload);
  const text = embedPlainText(reader, segment.embedKind, segment.payload);
  if (onLeftOut) reportLeftOut(reader, segment.embedKind, segment.payload, text, onLeftOut);
  const parts = text.split('\n');
  const attributes = Object.keys(segment.attributes).length > 0 ? { ...segment.attributes } : undefined;
  parts.forEach((text, index) => {
    if (index > 0) out.push({ kind: 'pilcrow' });
    if (text !== '') out.push({ kind: 'text', text, ...(attributes ? { attributes: { ...attributes } } : {}) });
  });
  return out;
}

function clipboardControlText(
  reader: ClipboardTableReader,
  kind: 'sdt' | 'blockSdt',
  payload: Record<string, unknown>,
  depth = 0,
): boolean {
  if (depth > MAX_FRAGMENT_DEPTH) return false;
  const textLike = (itemKind: unknown, value: unknown): boolean => {
    switch (itemKind) {
      case 'tab': case 'break': case 'pilcrow':
        return true;
      case 'sdt': case 'blockSdt': {
        const nested = record(value);
        return nested !== null && clipboardControlText(reader, itemKind, nested, depth + 1);
      }
      default:
        return false;
    }
  };
  if (kind === 'blockSdt') {
    return typeof payload.story === 'string' && reader.storySegments(payload.story).every(segment =>
      segment.kind === 'text' || segment.kind === 'pilcrow' || textLike(segment.embedKind, segment.payload));
  }
  return Array.isArray(payload.content) && payload.content.every(item => plainObject(item) &&
    (item.kind === 'text' ? typeof item.text === 'string' : textLike(item.kind, item.payload)));
}

function clipboardTextEmbed(reader: ClipboardTableReader, kind: string, payload: Record<string, unknown>, text: string): boolean {
  switch (kind) {
    case 'bookmark': case 'bookmarkStart': case 'bookmarkEnd':
    case 'commentAnchor': case 'commentReference': case 'commentRangeStart': case 'commentRangeEnd':
    case 'rangeMarker': case 'rangeStart': case 'rangeEnd':
    case 'permStart': case 'permEnd':
    case 'moveFromRangeStart': case 'moveFromRangeEnd': case 'moveToRangeStart': case 'moveToRangeEnd':
      return true;
    case 'field':
      return payload.modelKind === 'commentReference' || text !== '';
    case 'sdt': case 'blockSdt':
      return text !== '' && clipboardControlText(reader, kind, payload);
    case 'math':
      return text !== '';
    case 'shape': case 'chart': case 'opaqueDrawing': case 'horizontalRule':
    case 'noteRef': case 'pageBreak': case 'columnBreak': case 'opaque':
      return false;
    default:
      return false;
  }
}

const TEXT_ONLY_EMBEDS = new Set(['math', 'sdt', 'blockSdt']);

function reportLeftOut(reader: ClipboardTableReader, kind: string, payload: Record<string, unknown>, text: string, onLeftOut: LeftOutReport): void {
  const carried = clipboardTextEmbed(reader, kind, payload, text);
  if (!carried || TEXT_ONLY_EMBEDS.has(kind)) onLeftOut(kind, !carried);
}

/**
 * Whether the paragraph recorded a column break between its runs. The recorded offsets go stale
 * as the paragraph is edited, so the break is taken to sit anywhere in it.
 */
function recordsColumnBreak(properties: Record<string, unknown>): boolean {
  const boundaries = properties._originalRunBoundaries;
  return Array.isArray(boundaries) && boundaries.some(value => {
    const breaks = record(value)?.breaks;
    return Array.isArray(breaks) && breaks.some(entry => record(entry)?.type === 'column');
  });
}

const BLOCK_EMBEDS = new Set(['table', 'blockSdt', 'pageBreak', 'columnBreak']);

const UNCARRIED_PICTURE_SELECTION = 'Picture selection contains unsupported clipboard objects: ';

/**
 * The kinds a picture selection's slice read names as uncarried when it throws, so a cut can be
 * refused after the error crossed the worker boundary as a message; null for any other error.
 * @internal
 */
export function clipboardLeftOutInError(error: unknown): string[] | null {
  const message = error instanceof Error ? error.message : typeof error === 'string' ? error : '';
  const at = message.indexOf(UNCARRIED_PICTURE_SELECTION);
  if (at < 0) return null;
  const kinds = message.slice(at + UNCARRIED_PICTURE_SELECTION.length).split(', ').filter(Boolean);
  return kinds.length > 0 ? kinds : null;
}

function shadingOf(tcPr: Record<string, unknown>): string | undefined {
  const color = typeof tcPr.backgroundColor === 'string' ? tcPr.backgroundColor.replace(/^#+/, '') : null;
  return color && /^[0-9a-f]{6}$/iu.test(color) ? color : undefined;
}

function fragmentFromPayload(
  reader: ClipboardTableReader,
  payload: { tblPr?: unknown; grid?: unknown; rows?: unknown },
  rect?: ClipboardTableRect,
  onLeftOut?: LeftOutReport,
): DocxTableFragment {
  const rows = rawRows(payload);
  const tablePayload: TablePayload = { rows: rows as TablePayload['rows'] };
  const { anchors, columns } = tableAnchors(tablePayload);
  const rowCount = rows.length;
  const full: ClipboardTableRect = {
    top: 0,
    bottom: rowCount - 1,
    left: 0,
    right: Math.max(columns - 1, 0),
  };
  const clamp = (value: number, max: number): number => Math.min(Math.max(value, 0), Math.max(max, 0));
  let next = rect
    ? {
        top: clamp(Math.min(rect.top, rect.bottom), rowCount - 1),
        bottom: clamp(Math.max(rect.top, rect.bottom), rowCount - 1),
        left: clamp(Math.min(rect.left, rect.right), columns - 1),
        right: clamp(Math.max(rect.left, rect.right), columns - 1),
      }
    : { ...full };
  for (;;) {
    const before = `${next.top}:${next.bottom}:${next.left}:${next.right}`;
    for (const anchor of anchors) {
      if (
        anchor.row <= next.bottom &&
        anchor.row + anchor.rowspan - 1 >= next.top &&
        anchor.column <= next.right &&
        anchor.column + anchor.colspan - 1 >= next.left
      ) {
        next = {
          top: Math.min(next.top, anchor.row),
          bottom: Math.max(next.bottom, anchor.row + anchor.rowspan - 1),
          left: Math.min(next.left, anchor.column),
          right: Math.max(next.right, anchor.column + anchor.colspan - 1),
        };
      }
    }
    if (`${next.top}:${next.bottom}:${next.left}:${next.right}` === before) break;
  }
  const { top, bottom, left, right } = next;
  const byRow = new Map<number, typeof anchors>();
  for (const anchor of anchors) {
    if (
      anchor.row >= top &&
      anchor.row + anchor.rowspan - 1 <= bottom &&
      anchor.column >= left &&
      anchor.column + anchor.colspan - 1 <= right
    ) {
      const list = byRow.get(anchor.row) ?? [];
      list.push(anchor);
      byRow.set(anchor.row, list);
    }
  }
  if (byRow.size === 0) throw new Error('Table selection holds no cells');
  const fragmentRows: DocxTableFragmentRow[] = [];
  for (let rowIndex = top; rowIndex <= bottom; rowIndex += 1) {
    const cells = (byRow.get(rowIndex) ?? []).sort((a, b) => a.column - b.column);
    fragmentRows.push({
      trPr: copiedMap(rows[rowIndex]?.trPr) ?? {},
      cells: cells.map((anchor) => {
        const raw = (rows[anchor.row]?.cells as RawCell[] | undefined)?.find(
          (cell) => cell?.story === anchor.story,
        );
        const tcPr = { ...(record(raw?.tcPr) ?? {}) };
        const shading = shadingOf(tcPr);
        if (shading !== undefined) delete tcPr.backgroundColor;
        return {
          tcPr: {
            ...tcPr,
            rowspan: anchor.rowspan,
            colspan: anchor.colspan,
          },
          content: cellContent(reader, anchor.story, onLeftOut),
          ...(shading !== undefined ? { shading } : {}),
        };
      }),
    });
  }
  const grid =
    Array.isArray(payload.grid) &&
    payload.grid.every((width) => typeof width === 'number' && Number.isFinite(width) && width > 0)
      ? (payload.grid as number[]).slice(left, right + 1)
      : [];
  const tblPr = { ...(record(payload.tblPr) ?? {}) };
  if (
    (left > 0 || right < columns - 1) &&
    tblPr.widthType === 'dxa' &&
    typeof tblPr.width === 'number' &&
    grid.length > 0
  ) {
    tblPr.width = grid.reduce((sum, width) => sum + width, 0);
  }
  return { tblPr, grid, rows: fragmentRows };
}

/**
 * Reads one rectangular table as a fragment. `rect` is inclusive; it expands
 * to fully cover every merged cell it touches.
 * @internal
 */
export function readTableFragment(
  reader: ClipboardTableReader,
  table: { story: string; tableIndex: number },
  rect?: ClipboardTableRect,
): DocxTableFragment {
  const raw = reader.tablePayload(table.story, table.tableIndex);
  if (!raw) throw new Error(`Table ${table.tableIndex} was not found in story ${table.story}`);
  requireAvailableTable(raw);
  const payload = clipboardTablePayload(raw);
  if (!payload) throw new Error(`Table ${table.tableIndex} in story ${table.story} holds no rows`);
  return fragmentFromPayload(reader, payload, rect);
}

/**
 * Reads the clipboard slice for a copy: always plain text, plus a fragment
 * when the selection holds tables or pictures.
 * @internal
 */
export function readClipboardSlice(
  reader: ClipboardTableReader,
  target: ClipboardSliceTarget,
  themeColors?: Readonly<Record<string, string>>,
): DocxClipboardSlice {
  if ('cells' in target) {
    const { anchor, head } = target.cells;
    const raw = reader.tablePayload(anchor.story, anchor.tableIndex);
    requireAvailableTable(raw);
    const payload = clipboardTablePayload(raw);
    const range = {
      top: Math.min(anchor.row, head.row),
      bottom: Math.max(anchor.row, head.row),
      left: Math.min(anchor.column, head.column),
      right: Math.max(anchor.column, head.column),
    };
    const text = payload ? tablePlainText(reader, payload, target.cells).join('\n') : '';
    const cellsLeftOut = new Set<string>();
    const fragment = payload
      ? { paragraphs: [{ tables: [fragmentFromPayload(reader, payload, range, kind => { cellsLeftOut.add(kind); })], text: '' }] }
      : null;
    return { text, fragment, ...(cellsLeftOut.size > 0 ? { leftOut: [...cellsLeftOut] } : {}) };
  }
  const from = Math.min(target.from, target.to);
  const to = Math.max(target.from, target.to);
  const text = storyPlainText(reader, target.story, from, to);
  const paragraphs: DocxClipboardParagraph[] = [];
  let current: { tables: DocxTableFragment[]; text: string; inlines: DocxClipboardInline[]; runs: DocxClipboardRun[] } = { tables: [], text: '', inlines: [], runs: [] };
  let sawRichContent = false;
  let sawBoundary = false;
  let sawUnrepresentableEmbed = false;
  const push = (): void => {
    paragraphs.push({
      ...(current.tables.length > 0 ? { tables: current.tables } : {}),
      text: current.text,
      ...(current.inlines.some(inline => 'image' in inline) ? { inlines: current.inlines } : {}),
      ...(current.runs.length > 0 ? { runs: current.runs } : {}),
    });
    current = { tables: [], text: '', inlines: [], runs: [] };
  };
  const appendText = (value: string, attributes: Record<string, unknown>): void => {
    if (value === '') return;
    current.text += value;
    current.inlines.push({ text: value });
    current.runs.push(clipboardRun(value, attributes, themeColors));
  };
  const appendPlainText = (value: string, attributes: Record<string, unknown>): void => {
    const parts = value.split('\n');
    appendText(parts[0] ?? '', attributes);
    for (const part of parts.slice(1)) {
      sawBoundary = true;
      push();
      appendText(part, attributes);
    }
  };
  const leftOut = new Set<string>();
  const leaveOut: LeftOutReport = (kind, unsupported) => {
    leftOut.add(kind);
    if (unsupported) sawUnrepresentableEmbed = true;
  };
  let offset = 0;
  let paragraphStart = 0;
  let ended: { start: number; pilcrow: number } | null = null;
  for (const segment of reader.storySegments(target.story)) {
    const start = offset;
    offset += segment.kind === 'text' ? segment.text.length : 1;
    if (segment.kind === 'pilcrow') {
      if (from < to && from <= start && to > paragraphStart && recordsColumnBreak(segment.properties)) leftOut.add('columnBreak');
      ended = { start: paragraphStart, pilcrow: start };
      paragraphStart = offset;
    } else if (segment.kind === 'embed' && BLOCK_EMBEDS.has(segment.embedKind)) {
      if (ended && segment.embedKind === 'columnBreak' && from < to && from <= ended.pilcrow && to > ended.start) leftOut.add('columnBreak');
      if (segment.embedKind !== 'pageBreak' && segment.embedKind !== 'columnBreak') ended = null;
      paragraphStart = offset;
    } else {
      ended = null;
    }
    if (offset <= from || start >= to) continue;
    if (segment.kind === 'text') {
      appendText(segment.text.slice(Math.max(from, start) - start, Math.min(to, offset) - start), segment.attributes);
    } else if (segment.kind === 'pilcrow') {
      sawBoundary = true;
      push();
    } else if (segment.embedKind === 'table') {
      requireAvailableTable(segment.payload);
      if (current.inlines.length > 0) push();
      current.tables.push(fragmentFromPayload(reader, segment.payload, undefined, leaveOut));
      sawRichContent = true;
    } else if (segment.embedKind === 'image') {
      const image = independentImage(segment.payload);
      const source = image.src;
      image.src = typeof source === 'string' && source.startsWith('media:') ? reader.mediaDataUrl?.(source) : source;
      if (!validImage(image)) throw new Error('Picture clipboard media is unavailable or invalid');
      current.inlines.push({ image });
      sawRichContent = true;
    } else if (segment.embedKind === 'tab') {
      appendText('\t', segment.attributes);
    } else if (segment.embedKind === 'break') {
      sawBoundary = true;
      push();
    } else {
      requireAvailableEmbedTables(reader, segment.embedKind, segment.payload);
      const plain = embedPlainText(reader, segment.embedKind, segment.payload);
      reportLeftOut(reader, segment.embedKind, segment.payload, plain, leaveOut);
      appendPlainText(plain, segment.attributes);
    }
  }
  if (sawBoundary || current.tables.length > 0 || current.inlines.length > 0) push();
  const report = leftOut.size > 0 ? { leftOut: [...leftOut] } : {};
  const fragment = sawRichContent || paragraphs.some(paragraph => paragraph.text !== '') ? { paragraphs } : null;
  if (!fragment) return { text, fragment, ...report };
  if (clipboardFragmentHasPictures(fragment)) {
    if (sawUnrepresentableEmbed) throw new Error(`${UNCARRIED_PICTURE_SELECTION}${[...leftOut].join(', ')}`);
    if (!validClipboardFragment(fragment)) throw new Error('Clipboard fragment exceeds the supported size or shape');
    return { text, fragment, ...report };
  }
  const runsFit = validClipboardFragment({ paragraphs: paragraphs.map(({ text: paragraphText, runs }) => ({ text: paragraphText, ...(runs ? { runs } : {}) })) });
  if (runsFit) return { text, fragment, ...report };
  if (!sawRichContent) return { text, fragment: null, ...report };
  return { text, fragment: { paragraphs: paragraphs.map(({ runs: _runs, ...paragraph }) => paragraph) }, ...report };
}

const INHERITED_MARKS = ['bold', 'italic', 'underline', 'strike'] as const;

function formatInsertedRun(
  engine: ClipboardPasteEngine,
  range: YrsStoryRange,
  run: DocxClipboardRun,
  inheritedMarks: ReadonlySet<string> | null = null,
): void {
  if (inheritedMarks) {
    const delta: Record<string, unknown> = {};
    for (const key of inheritedMarks) delta[key] = run.format?.other?.[key] ?? null;
    if (inheritedMarks.size > 0) engine.formatRange(range, delta as YrsInlineFormatDelta);
  } else {
    const { other, ...typed } = run.format ?? {};
    if (other) engine.clearFormatting(range);
    if (Object.keys(typed).length > 0 || Object.keys(other ?? {}).length > 0) engine.formatRange(range, run.format!);
  }
  if (run.href) engine.setHyperlink(range, { href: run.href, ...(run.tooltip ? { tooltip: run.tooltip } : {}) });
}

/**
 * Pastes a fragment over a story range, returning the caret. Deletes a
 * non-collapsed range first, then replays each paragraph: splits for
 * paragraphs after the first, inserts tables, then text. With
 * `keepInherited`, pasted runs keep the formatting at the paste point and
 * set only their own bold, italic, underline and strikethrough.
 * @internal
 */
export function applyClipboardFragment(
  engine: ClipboardPasteEngine,
  range: YrsStoryRange,
  source: DocxClipboardFragment,
  suggesting?: YrsAuthor,
  keepInherited = false,
): YrsLoc {
  const fragment = withinFormattedRunLimit(source);
  for (const paragraph of fragment.paragraphs) {
    for (const table of paragraph.tables ?? []) engine.validateTableFragment(table);
    for (const inline of paragraph.inlines ?? []) {
      if ('image' in inline && !validImage(inline.image)) throw new Error('Invalid clipboard picture');
    }
  }
  let caret: YrsLoc = {
    story: range.story,
    paraId: range.start.paraId,
    offset: range.start.offset,
  };
  if (range.start.paraId !== range.end.paraId || range.start.offset !== range.end.offset) {
    const removed = engine.deleteRange(range, suggesting);
    if (!removed.range) throw new Error('Delete receipt lacks range');
    caret = {
      story: removed.range.story,
      paraId: removed.range.start.paraId,
      offset: removed.range.start.offset,
    };
  }
  const inheritedMarks = keepInherited
    ? new Set(INHERITED_MARKS.filter(key => fragment.paragraphs.some(paragraph =>
      (paragraph.runs ?? []).some(run => run.format?.other?.[key] !== undefined))))
    : null;
  fragment.paragraphs.forEach((paragraph, index) => {
    if (index > 0) {
      const split = engine.splitParagraph(caret, suggesting);
      caret = { story: caret.story, paraId: split.secondParaId, offset: 0 };
    }
    for (const table of paragraph.tables ?? []) {
      caret = engine.insertTableFragment(caret, table, suggesting).after;
    }
    for (const unit of clipboardParagraphUnits(paragraph)) {
      const inserted = 'image' in unit
        ? engine.insertImage(caret, independentImage(unit.image), suggesting)
        : engine.insertText(caret, unit.text, suggesting);
      if (!inserted.range) throw new Error('Clipboard insertion receipt lacks range');
      caret = { story: inserted.range.story, ...inserted.range.end };
      if ('text' in unit && (!inheritedMarks || paragraph.runs)) formatInsertedRun(engine, inserted.range, unit, inheritedMarks);
    }
  });
  return caret;
}
