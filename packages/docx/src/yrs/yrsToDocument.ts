import { sectionPropertiesEqual } from './sections';
/** yrs-to-OOXML save projection. */

/* eslint-disable max-lines -- the inverse mapping stays co-located with its save orchestrator */

import { resolveThemeFont } from '../utils/fontResolver';
import { mergeFontFamily } from '../utils/fontFamilyMerge';
import { engineProgressTick } from '../utils/engineProgress';
import { serializeRun } from '../docx/serializer';
import { headerFooterFilename } from '../docx/rezip/parts';
import { readDocxContainer } from '../docx/zipContainer';
import { headerFooterAliasOf, markHeaderFooterAlias } from '../docx/headerFooterAliasProjection';
import { markCopiedRevisionInfos, markRevisionInfo } from '../docx/sessionRevisionIds';
import { addedFootnoteIds } from './addedFootnotes';
import { headerFooterStory, sessionMaterializedSource, sessionSourcePackage } from './sessionInternals';
import {
  crossingFallback,
  crossStoryComments,
  holdsCommentMark,
  noteWrittenWhole,
  type CommentMarkKind,
  type CrossingComment,
} from './crossStoryComments';
import { createStyleResolver, type StyleResolver } from '../styles';
import { hasTrackedControlContent } from '../utils/trackedControlContent';
import { isRawXml, type RawXml } from '../types/content/rawXml';
import { seededCellIndices } from './tableRowSpans';
import { pixelsToEmu } from '../utils/units';
import {
  applyContentControlValue,
  type ContentControlValue,
} from './contentControlValues';
import { sdtAttrsToProps } from '../types/sdtAttributes';
import { tableRowGrid } from './storyPlainText';
import { markCreatedListParagraph } from './listDefinitionSave';
import { fieldsInChangesSessions } from './fieldsInChanges';
import {
  paragraphAttrsToFormatting,
  sameValue,
  tableAttrsToFormatting,
  tableCellAttrsToFormatting,
  tableRowAttrsToFormatting,
  type ParagraphSaveAttrs,
  type TableCellSaveAttrs,
  type TableRowSaveAttrs,
  type TableSaveAttrs,
} from './saveFormatting';
import type {
  Document,
  BlockContent,
  Paragraph,
  ParagraphContent,
  ParagraphFormatting,
  Run,
  RunContent,
  HorizontalRuleContent,
  TextFormatting,
  ThemeFontScheme,
  Hyperlink,
  HyperlinkContent,
  TrackedChangeInfo,
  Table,
  TableRow,
  TableCell,
  TableBorders,
  SimpleField,
  ComplexField,
  StructuredFieldContent,
  FieldType,
  FieldInlineContent,
  MathEquation,
  Image,
  ColorValue,
  Shape,
  Chart,
  InlineSdt,
  SdtProperties,
  Comment,
  Footnote,
  Endnote,
  HeaderFooter,
  SectionProperties,
} from '../types/document';
import type {
  YrsLoc, YrsRawMark, YrsRunInheritance, YrsSession, YrsStickyPosition, YrsStorySegment, YrsTableInheritance,
} from './index';
import { isUnavailableTablePayload, markGated, refuseUnavailableTables, tableUnavailableError } from './tableUnavailable';

type Attrs = Record<string, unknown>;

interface YrsImageAttrs {
  src?: string;
  alt?: string;
  title?: string;
  width?: number;
  height?: number;
  rId?: string;
  wrapType?: Image['wrap']['type'];
  transform?: string;
  distTop?: number;
  distBottom?: number;
  distLeft?: number;
  distRight?: number;
  position?: {
    relativeHeight?: number;
    horizontal?: { relativeTo?: string; posOffset?: number; align?: string };
    vertical?: { relativeTo?: string; posOffset?: number; align?: string };
  };
  borderWidth?: number;
  borderColor?: string;
  borderColorValue?: ColorValue;
  borderStyle?: string;
  wrapText?: string;
  hlinkHref?: string;
  cropTop?: number;
  cropRight?: number;
  cropBottom?: number;
  cropLeft?: number;
  shapeType?: string;
  opacity?: number;
  layoutInCell?: boolean;
  noChangeAspect?: boolean;
  allowOverlap?: boolean;
  horizontalRule?: boolean;
  effectExtentTop?: number;
  effectExtentRight?: number;
  effectExtentBottom?: number;
  effectExtentLeft?: number;
}

interface TextItem {
  kind: 'text';
  text: string;
  attributes: Attrs;
  sourceRun?: { index: number; previous: number; changed: boolean };
}

interface EmbedItem {
  kind: 'embed';
  embedKind: string;
  payload: Attrs;
  attributes: Attrs;
  projectedFieldLengths?: ProjectedFieldLengths;
  /** The field `payload.fieldData` was written from, whose session changes have no number yet. */
  restoredField?: ComplexField;
}

type InlineItem = TextItem | EmbedItem;

interface ProjectedFieldLengths {
  live: number;
  seeded: number;
}

const projectedFieldLengths = new WeakMap<ComplexField, ProjectedFieldLengths>();

const PARAGRAPH_ATTR_DEFAULTS: Attrs = {
  paraId: null,
  textId: null,
  alignment: null,
  spaceBefore: null,
  spaceAfter: null,
  lineSpacing: null,
  lineSpacingRule: null,
  spacingExplicit: null,
  indentLeft: null,
  indentRight: null,
  indentFirstLine: null,
  hangingIndent: false,
  numPr: null,
  numPrFromStyle: null,
  listNumFmt: null,
  listIsBullet: null,
  listMarker: null,
  listMarkerHidden: null,
  listMarkerFontFamily: null,
  listMarkerFontSize: null,
  listMarkerSuffix: null,
  listLevelNumFmts: null,
  listAbstractNumId: null,
  listStartOverride: null,
  styleId: null,
  borders: null,
  shading: null,
  tabs: null,
  pageBreakBefore: null,
  renderedPageBreakBefore: null,
  keepNext: null,
  keepLines: null,
  widowControl: null,
  contextualSpacing: null,
  snapToGrid: null,
  autoSpaceDE: null,
  autoSpaceDN: null,
  adjustRightInd: null,
  cnfStyle: null,
  defaultTextFormatting: null,
  sectionBreakType: null,
  bidi: null,
  outlineLevel: null,
  bookmarks: null,
  _originalFormatting: null,
  _originalRunBoundaries: null,
  _sectionProperties: null,
  pPrIns: null,
  pPrDel: null,
  pPrChange: null,
};

const TABLE_ATTR_DEFAULTS: Attrs = {
  styleId: null,
  width: null,
  widthType: null,
  justification: null,
  columnWidths: null,
  tableLayout: null,
  floating: null,
  cellMargins: null,
  look: null,
  bidi: null,
  _originalFormatting: null,
  tblPrChange: null,
};

const TABLE_ROW_ATTR_DEFAULTS: Attrs = {
  height: null,
  heightRule: null,
  isHeader: false,
  _originalFormatting: null,
  trIns: null,
  trDel: null,
  trPrChange: null,
};

const TABLE_CELL_ATTR_DEFAULTS: Attrs = {
  colspan: 1,
  rowspan: 1,
  colwidth: null,
  width: null,
  widthType: null,
  verticalAlign: null,
  backgroundColor: null,
  borders: null,
  margins: null,
  textDirection: null,
  noWrap: false,
  _originalFormatting: null,
  _originalResolvedFill: null,
  cellMarker: null,
  tcPrChange: null,
};

interface CommentBoundary {
  id: number;
  kind: 'start' | 'end';
  offset: number;
}

interface RawMarkBoundary extends CommentBoundary {
  xml: string;
}

interface BookmarkBoundary extends CommentBoundary {
  name?: string;
  colFirst?: number;
  colLast?: number;
}

interface BreakRevision {
  type: TrackedWrapper['type'];
  info: TrackedChangeInfo;
}

/** The text of a paragraph or of a control in it, one character per story unit. */
interface OpenedText {
  text: string;
}

/** What a break stands in: a tracked change with its units, a link, or a control with the offset in its text. */
type BreakHolder =
  | { type: 'change'; change: BreakRevision; from: number; to: number }
  | { type: 'link'; link: Hyperlink }
  | { type: 'control'; content: OpenedText; offset: number };

/** The breaks of a paragraph as the file was opened. */
interface OpenedBreaks extends OpenedText {
  breaks: Array<{
    offset: number;
    type: BlockBreakKind;
    /** The outer one first. */
    holders: BreakHolder[];
    /** The units around a break the story does not hold: one in a link or control inside a change. */
    unseen?: { from: number; to: number };
  }>;
}

/** Where a break stands now. The units beside it tell whether a change of it still stands. */
interface BreakPlace {
  at: number;
  type: BlockBreakKind;
  holders: Array<BreakHolder & { beside?: number[] }>;
  /** Whether the story does not hold it. */
  unseen: boolean;
}

interface OriginalRunBoundary {
  text: string;
  noteMarks?: string[];
  /** Flow breaks the run held, at their offsets into `text`. */
  breaks?: Array<{ offset: number; type: 'page' | 'column' }>;
  marksKey?: string;
  formatting?: TextFormatting;
  propertyChanges?: Run['propertyChanges'];
  inline?: boolean;
  /** False for the unit of a kept inline element seeded as an embed, which is no run. */
  formatsRun?: boolean;
}

interface LiveParagraphBreaks {
  leading: readonly BlockBreakKind[];
  trailing: readonly BlockBreakKind[];
  leadingPage: boolean;
  /**
   * The places of the breaks of a paragraph of `units`, when they are known; `partial` leaves out those the
   * story holds. `ordinary` ones are in no change, link or control, and not `clear` when new text can be of
   * either side of one.
   */
  places?: { units: number; breaks: BreakPlace[]; partial: boolean; ordinary?: { clear: boolean } };
}

interface TableCellPayload {
  tcPr?: Attrs;
  story?: string;
}

interface TableRowPayload {
  trPr?: Attrs;
  cells?: TableCellPayload[];
}

interface TablePayload extends Attrs {
  tblPr?: Attrs;
  grid?: unknown[];
  rows?: TableRowPayload[];
}

const BOOLEAN_MARKS = new Set([
  'bold',
  'italic',
  'superscript',
  'subscript',
  'allCaps',
  'smallCaps',
  'emboss',
  'imprint',
  'textShadow',
  'textOutline',
  'hidden',
  'rtl',
]);

function asObject(value: unknown): Attrs | undefined {
  return value !== null && typeof value === 'object' && !Array.isArray(value)
    ? (value as Attrs)
    : undefined;
}

function asFiniteNumber(value: unknown): number | undefined {
  return typeof value === 'number' && Number.isFinite(value) ? value : undefined;
}

function asString(value: unknown): string | undefined {
  return typeof value === 'string' ? value : undefined;
}

function dropNulls(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(dropNulls);
  const object = asObject(value);
  if (!object) return value;
  const result: Attrs = {};
  for (const [key, entry] of Object.entries(object)) {
    if (entry === null || entry === undefined) continue;
    result[key] = dropNulls(entry);
  }
  return result;
}

const SIMPLE_JSON_KEY = /^[A-Za-z0-9_$]+$/;
const NON_FORMATTING_ATTRS = new Set(['hyperlink', 'ins', 'del']);

/** @internal */
export function stableStringify(value: unknown): string {
  if (value === null || value === undefined) return 'null';
  if (Array.isArray(value)) {
    let result = '[';
    const length = value.length;
    for (let index = 0; index < length; index += 1) {
      if (index > 0) result += ',';
      if (index in value) {
        const entry = stableStringify(value[index]);
        if (entry !== undefined) result += entry;
      }
    }
    return result + ']';
  }
  const object = asObject(value);
  if (object) return stableStringifyObject(object);
  return JSON.stringify(value);
}

function stableStringifyObject(value: Attrs, omitted?: ReadonlySet<string>): string {
  let result = '{';
  let separator = '';
  for (const key of Object.keys(value).sort()) {
    if (omitted?.has(key)) continue;
    const quotedKey = SIMPLE_JSON_KEY.test(key) ? '"' + key + '"' : JSON.stringify(key);
    result += separator + quotedKey + ':' + stableStringify(value[key]);
    separator = ',';
  }
  return result + '}';
}

/** @internal */
export function stableStringifyWithout(value: Attrs, omitted: ReadonlySet<string>): string {
  return stableStringifyObject(value, omitted);
}

function formattingAttrs(attributes: Attrs): Attrs {
  const result = { ...attributes };
  delete result.hyperlink;
  delete result.ins;
  delete result.del;
  return result;
}

/** Converts attributes without manufacturing mark objects. */
function attrsToTextFormatting(attributes: Attrs, includeStyleUnderline = false): TextFormatting {
  const formatting: TextFormatting = {};

  if (attributes.bold) formatting.bold = true;
  if (attributes.italic) formatting.italic = true;
  if (attributes.boldCs) formatting.boldCs = true;
  if (attributes.italicCs) formatting.italicCs = true;

  const underline = asObject(attributes.underline);
  if (underline && (underline.inheritedHyperlink !== true ||
      (includeStyleUnderline && underline.style !== 'none'))) {
    formatting.underline = {
      style: (asString(underline.style) || 'single') as NonNullable<
        TextFormatting['underline']
      >['style'],
      color: (asObject(underline.color) ?? null) as TextFormatting['color'],
    };
  }

  const strike = asObject(attributes.strike);
  if (strike) {
    if (strike.double) formatting.doubleStrike = true;
    else formatting.strike = true;
  }

  const textColor = asObject(attributes.textColor);
  if (textColor && textColor.inheritedHyperlink !== true) {
    formatting.color = {
      rgb: (asString(textColor.rgb) ?? null) as string | undefined,
      themeColor: (textColor.themeColor ?? null) as NonNullable<
        TextFormatting['color']
      >['themeColor'],
      themeTint: (asString(textColor.themeTint) ?? null) as string | undefined,
      themeShade: (asString(textColor.themeShade) ?? null) as string | undefined,
    };
  }

  const highlight = asString(attributes.highlight) ?? asString(asObject(attributes.highlight)?.color);
  if (highlight !== undefined) formatting.highlight = highlight as TextFormatting['highlight'];

  const fontSize = asObject(attributes.fontSize);
  if (fontSize) {
    const size = asFiniteNumber(fontSize.size);
    const sizeCs = asFiniteNumber(fontSize.sizeCs);
    if (size !== undefined) formatting.fontSize = size;
    if (sizeCs !== undefined) formatting.fontSizeCs = sizeCs;
  }

  const fontFamily = asObject(attributes.fontFamily);
  if (fontFamily) {
    const ascii = asString(fontFamily.ascii);
    formatting.fontFamily = {
      ascii: (ascii ?? null) as string | undefined,
      hAnsi: (asString(fontFamily.hAnsi) ?? null) as string | undefined,
      eastAsia: asString(fontFamily.eastAsia),
      cs: asString(fontFamily.cs),
      asciiTheme: (fontFamily.asciiTheme ?? null) as NonNullable<
        TextFormatting['fontFamily']
      >['asciiTheme'],
      hAnsiTheme: asString(fontFamily.hAnsiTheme),
      eastAsiaTheme: asString(fontFamily.eastAsiaTheme),
      csTheme: asString(fontFamily.csTheme),
      hint: asString(fontFamily.hint) as NonNullable<TextFormatting['fontFamily']>['hint'],
    };
  }

  if (attributes.superscript) formatting.vertAlign = 'superscript';
  if (attributes.subscript) formatting.vertAlign = 'subscript';
  if (attributes.allCaps) formatting.allCaps = true;
  if (attributes.smallCaps) formatting.smallCaps = true;

  const spacing = asObject(attributes.characterSpacing);
  if (spacing) {
    const charSpacing = asFiniteNumber(spacing.spacing);
    const position = asFiniteNumber(spacing.position);
    const scale = asFiniteNumber(spacing.scale);
    const kerning = asFiniteNumber(spacing.kerning);
    if (charSpacing !== undefined) formatting.spacing = charSpacing;
    if (position !== undefined) formatting.position = position;
    if (scale !== undefined) formatting.scale = scale;
    if (kerning !== undefined) formatting.kerning = kerning;
  }

  if (attributes.emboss) formatting.emboss = true;
  if (attributes.imprint) formatting.imprint = true;
  if (attributes.textShadow) formatting.shadow = true;

  const emphasis = asObject(attributes.emphasisMark);
  if (emphasis) {
    formatting.emphasisMark = (asString(emphasis.type) || 'dot') as NonNullable<
      TextFormatting['emphasisMark']
    >;
  }
  if (attributes.textOutline) formatting.outline = true;
  if (attributes.hidden) formatting.hidden = true;
  if (attributes.rtl) formatting.rtl = true;

  const effect = asObject(attributes.textEffect);
  if (effect) {
    formatting.effect = (asString(effect.effect) || 'blinkBackground') as NonNullable<
      TextFormatting['effect']
    >;
  }

  const modern = asObject(attributes.modernTextEffects);
  const typography = asObject(attributes.typography);
  const ligatures = asString(typography?.ligatures);
  if (ligatures !== undefined) formatting.ligatures = ligatures;
  if (typeof typography?.contextualAlternates === 'boolean') {
    formatting.contextualAlternates = typography.contextualAlternates;
  }
  if (modern?.effects) formatting.modernEffects = modern.effects as TextFormatting['modernEffects'];

  if (attributes.language !== undefined) formatting.language = liveLanguage(undefined, attributes.language);

  const runStyle = asObject(attributes.runStyle);
  const styleId = asString(runStyle?.styleId);
  if (styleId) formatting.styleId = styleId;

  return formatting;
}

/** The run properties a run with these attributes saves with. */
type RunFormatter = (attributes: Attrs) => TextFormatting;

const directFormatting: RunFormatter = (attributes) =>
  attrsToTextFormatting(formattingAttrs(attributes));

function liveLanguage(source: TextFormatting['language'], live: unknown): TextFormatting['language'] {
  const patch = asObject(live);
  if (!patch) return source;
  const result = { ...source };
  for (const slot of ['latin', 'eastAsia', 'bidi'] as const) {
    const key = slot === 'latin' && patch.latin === undefined ? 'val' : slot;
    if (patch[key] === undefined) continue;
    if (patch[key] === null) delete result[slot];
    else result[slot] = asString(patch[key]);
  }
  return Object.values(result).some(value => value !== undefined) ? result : undefined;
}

const ON_OFF_RUN_PROPERTIES = new Set<string>([
  'bold', 'italic', 'allCaps', 'smallCaps', 'strike', 'doubleStrike',
  'outline', 'shadow', 'emboss', 'imprint', 'hidden', 'rtl', 'boldCs', 'italicCs',
]);

const SOURCE_RUN_PROPERTIES = [
  'bold', 'italic', 'fontSize', 'boldCs', 'italicCs', 'fontSizeCs', 'language', 'fontFamily', 'snapToGrid',
] as const;

const lentByLinkStyle = (mark: unknown): boolean => asObject(mark)?.inheritedHyperlink === true;

function canonicalFontPair(fonts: TextFormatting['fontFamily'], name: string, ref: string, theme?: ThemeFontScheme): unknown[] {
  const values = fonts as Record<string, unknown> | undefined;
  const reference = asString(values?.[ref]);
  const explicit = asString(values?.[name]);
  const resolved = reference && resolveThemeFont(reference, theme);
  return [reference ?? null, reference && explicit === resolved ? null : explicit ?? null];
}

function relativeFontFamily(
  live: TextFormatting['fontFamily'],
  inherited: TextFormatting['fontFamily'],
  source: TextFormatting['fontFamily'] | null | undefined,
  theme: ThemeFontScheme | undefined
): TextFormatting['fontFamily'] {
  const expected = source ? mergeFontFamily(inherited, source) : inherited;
  const result: Record<string, unknown> = {};
  for (const [name, ref] of [['ascii', 'asciiTheme'], ['hAnsi', 'hAnsiTheme'], ['eastAsia', 'eastAsiaTheme'], ['cs', 'csTheme']] as const) {
    const unchanged = sameJson(canonicalFontPair(live, name, ref, theme), canonicalFontPair(expected, name, ref, theme));
    const values = (unchanged ? source : live) as Record<string, unknown> | null | undefined;
    for (const key of [name, ref]) if (values?.[key] != null) result[key] = values[key];
  }
  const hint = source?.hint ?? live?.hint;
  if (hint !== undefined) result.hint = hint;
  return Object.keys(result).length ? result as TextFormatting['fontFamily'] : undefined;
}

/** Writes differences from inherited run formatting, including explicit resets. */
function relativeFormatting(attributes: Attrs, inherited: TextFormatting, theme?: ThemeFontScheme): TextFormatting {
  const formatting = directFormatting(attributes);
  const result: Attrs = {};
  for (const key of new Set([...Object.keys(formatting), ...Object.keys(inherited)])) {
    if (key === 'fontFamily' || key === 'language') continue;
    if ((key === 'boldCs' || key === 'italicCs') && typeof attributes[key] !== 'boolean') continue;
    const value = formatting[key as keyof TextFormatting];
    if (sameJson(value, inherited[key as keyof TextFormatting])) continue;
    if (value !== undefined) result[key] = value;
    else if (ON_OFF_RUN_PROPERTIES.has(key)) result[key] = false;
    else if (key === 'color' && !lentByLinkStyle(attributes.textColor)) result[key] = { auto: true };
    else if (key === 'underline' && !lentByLinkStyle(attributes.underline)) {
      result[key] = { style: 'none' };
    }
  }
  const source = asObject(attributes._sourceRunFormatting);
  const fonts = relativeFontFamily(formatting.fontFamily, inherited.fontFamily,
    source?.fontFamily as TextFormatting['fontFamily'] | null | undefined, theme);
  if (fonts) result.fontFamily = fonts;
  for (const key of SOURCE_RUN_PROPERTIES) {
    if (key === 'fontFamily') continue;
    const value = source?.[key];
    if (value === undefined) continue;
    if (key === 'snapToGrid' && value !== false) continue;
    const live = key === 'snapToGrid' ? attributes.snapToGrid
      : ON_OFF_RUN_PROPERTIES.has(key) ? formatting[key] ?? false : formatting[key];
    if ((key === 'language' && attributes.language === undefined) || sameJson(value, live) ||
      ((key === 'boldCs' || key === 'italicCs') && attributes[key] === undefined)) {
      result[key] = value;
    }
  }
  if (attributes.language !== undefined) {
    result.language = liveLanguage(source?.language as TextFormatting['language'], attributes.language);
  }
  return result as TextFormatting;
}

const SPECIAL_RUN_TEXT = /[\u00ad\u2011\uf000-\uf8ff]/;

/** @internal */
export function runContentForText(
  text: string,
  formatting: TextFormatting | (() => TextFormatting)
): RunContent[] {
  if (!SPECIAL_RUN_TEXT.test(text)) {
    return text ? [{ type: 'text', text }] : [];
  }
  if (typeof formatting === 'function') formatting = formatting();
  const content: RunContent[] = [];
  let plainText = '';
  const flushText = (): void => {
    if (!plainText) return;
    content.push({ type: 'text', text: plainText });
    plainText = '';
  };

  const fonts = formatting.fontFamily
    ? [
        formatting.fontFamily.ascii,
        formatting.fontFamily.hAnsi,
        formatting.fontFamily.eastAsia,
        formatting.fontFamily.cs,
      ].filter((font): font is string => Boolean(font))
    : [];
  const symbolFont = fonts.length > 0 && fonts.every((font) => font === fonts[0]) ? fonts[0] : null;

  for (const char of text) {
    const codePoint = char.codePointAt(0) ?? 0;
    if (char === '\u00ad') {
      flushText();
      content.push({ type: 'softHyphen' });
    } else if (char === '\u2011') {
      flushText();
      content.push({ type: 'noBreakHyphen' });
    } else if (symbolFont && codePoint >= 0xf000 && codePoint <= 0xf8ff) {
      flushText();
      content.push({
        type: 'symbol',
        font: symbolFont,
        char: codePoint.toString(16).toUpperCase().padStart(4, '0'),
      });
    } else {
      plainText += char;
    }
  }
  flushText();
  return content;
}

function createTextRun(text: string, attributes: Attrs, format: RunFormatter): Run {
  const formatting = format(attributes);
  return {
    type: 'run',
    ...runPropertyChanges(attributes, format),
    formatting: Object.keys(formatting).length > 0 ? formatting : undefined,
    content: runContentForText(text, () => directFormatting(attributes)),
    ...directionScopes(attributes),
  };
}

function directionScopes(attributes: Attrs): Pick<Run, 'directionScopes'> {
  const scopes = attributes.directionScopes;
  return Array.isArray(scopes) && scopes.length > 0
    ? { directionScopes: scopes as NonNullable<Run['directionScopes']> }
    : {};
}

function runPropertyChanges(attributes: Attrs, format: RunFormatter): Pick<Run, 'propertyChanges'> {
  if (!Array.isArray(attributes.rPrChange) || attributes.rPrChange.length === 0) return {};
  const changes = attributes.rPrChange.map((raw) => {
    const change = asObject(raw);
    if (!change) return raw;
    const previous = asObject(change.previousAttributes);
    const info = asObject(change.info);
    const generated = typeof info?.id === 'string' && !Number.isFinite(Number(info.id));
    return {
      type: 'runPropertyChange',
      ...change,
      ...(previous && generated ? { previousFormatting: format({
        ...previous, _sourceRunFormatting: attributes._sourceRunFormatting,
      }) } : {}),
    };
  });
  return { propertyChanges: propertyChanges(changes) as Run['propertyChanges'] };
}

function appendTextRun(target: Run, source: Run): void {
  for (const item of source.content) {
    const previous = target.content[target.content.length - 1];
    if (previous?.type === 'text' && item.type === 'text') previous.text += item.text;
    else target.content.push(item);
  }
}

function fnv53(value: string): number {
  let hash = 0xcbf29ce484222325n;
  for (const byte of new TextEncoder().encode(value)) {
    hash = (hash ^ BigInt(byte)) * 0x100000001b3n;
    hash &= 0xffffffffffffffffn;
  }
  return Number(hash & ((1n << 53n) - 1n));
}

function revisionId(value: unknown): number {
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  if (typeof value === 'string') {
    const parsed = Number(value);
    if (Number.isFinite(parsed)) return parsed;
    return fnv53(value);
  }
  return 0;
}

function trackedInfo(raw: unknown, _pmShape = false, id?: number): TrackedChangeInfo | null {
  const value = asObject(raw);
  if (!value) return null;
  const author = asString(value.author) || 'Unknown';
  const date = asString(value.date);
  const source = value.revisionId ?? value.id;
  const info = { id: id ?? revisionId(source), author, ...(date ? { date } : {}) };
  return markRevisionInfo(
    info,
    id === undefined && typeof source === 'string' && !Number.isFinite(Number(source))
  );
}

function propertyChanges(changes: unknown[]): unknown[] {
  return changes.map((change) => {
    const value = asObject(change);
    const info = asObject(value?.info);
    const id = info?.revisionId ?? info?.id;
    if (!value || typeof id !== 'string') return change;
    // A change that joined one from the file holds that id's exact text; any other text is a session's own id.
    const number = Number(id);
    const fromFile = Number.isSafeInteger(number) && String(number) === id;
    const written = trackedInfo(info, false, fromFile ? number : fnv53(id))!;
    return { ...value, info: markRevisionInfo(written, !fromFile) };
  });
}

/** The change with the stops of the style that the paragraph had cleared before it: rejecting it must not bring them back. */
function withClearedTabStops(change: unknown): unknown {
  const value = asObject(change);
  const previous = value?.previousFormatting as (ParagraphFormatting & Pick<ParagraphSaveAttrs, '_originalFormatting'>) | undefined;
  const stops = previous?.tabs ?? [];
  const cleared = previous?._originalFormatting?.tabs?.filter(({ alignment, position }) =>
    alignment === 'clear' && !stops.some(stop => stop.position === position)) ?? [];
  if (!cleared.length) return change;
  return { ...value, previousFormatting: { ...previous, tabs: [...stops, ...cleared].sort((a, b) => a.position - b.position) } };
}

/** Serialized ids for a session revision's deletion and insertion. */
export interface RevisionNumbers {
  insertion?: number;
  deletion?: number;
}

type RevisionIds = ReadonlyMap<string, RevisionNumbers>;

function mappedRevisionId(
  raw: unknown,
  kind: keyof RevisionNumbers,
  revisionIds: RevisionIds | undefined
): number | undefined {
  const value = asObject(raw);
  const id = value?.revisionId ?? value?.id;
  return typeof id === 'string' ? revisionIds?.get(id)?.[kind] : undefined;
}

function hyperlinkTarget(link: Hyperlink): string {
  return link.href || (link.anchor ? `#${link.anchor}` : '');
}

function createHyperlink(attributes: Attrs): Hyperlink | null {
  const link = asObject(attributes.hyperlink);
  if (!link) return null;
  const href = asString(link.href) || '';
  if (href.startsWith('#')) {
    return {
      type: 'hyperlink',
      anchor: href.slice(1),
      tooltip: asString(link.tooltip) || undefined,
      ...(typeof link.history === 'boolean' ? { history: link.history } : {}),
      children: [],
    };
  }
  return {
    type: 'hyperlink',
    href,
    tooltip: asString(link.tooltip) || undefined,
    ...(typeof link.history === 'boolean' ? { history: link.history } : {}),
    rId: asString(link.rId) || undefined,
    children: [],
  };
}

function hyperlinkKey(attributes: Attrs): string | null {
  const link = asObject(attributes.hyperlink);
  return link ? asString(link.href) || '' : null;
}

/** Fields standing for the runs of a page reference read from a hyperlink, with those runs as they save. */
const linkedPageReferenceRuns = new WeakMap<ComplexField, Run[]>();

/**
 * The runs a page reference in a hyperlink was read from, with the text and look it shows now. In a
 * tracked deletion, and in a tracked change without a link, that text alone: reading drops a field there.
 */
function savedPageReferenceRuns({ payload, attributes }: EmbedItem, format: RunFormatter): Run[] | undefined {
  const source = asString(payload.linkRuns);
  if (!source) return undefined;
  let runs: Run[];
  try {
    runs = JSON.parse(source) as Run[];
    if (!linkedPageReference(runs)) return undefined;
  } catch {
    return undefined;
  }
  const shown = createTextRun(asString(payload.displayText) || '', attributes, format);
  const deleted = !attributes.ins && attributes.del && asObject(attributes.del)?.isMovePair !== true;
  if (deleted || (!attributes.hyperlink && (attributes.ins || attributes.del))) return [shown];
  const holdsText = (item: RunContent) => item.type === 'text';
  const first = runs.findIndex(run => run.content.some(holdsText));
  return runs.flatMap((run, index): Run[] => {
    const at = run.content.findIndex(holdsText);
    if (at < 0) return [run];
    const part = (content: RunContent[]): Run[] => content.length > 0 ? [{ ...run, content }] : [];
    return [
      ...part(run.content.slice(0, at)),
      ...(index === first ? [shown] : []),
      ...part(run.content.slice(at).filter(item => !holdsText(item))),
    ];
  });
}

function fieldFromPayload(item: EmbedItem, format: RunFormatter): SimpleField | ComplexField {
  const field = storedFieldFromPayload(item, format);
  const runs = field.type === 'complexField' ? savedPageReferenceRuns(item, format) : undefined;
  if (runs) linkedPageReferenceRuns.set(field as ComplexField, runs);
  return field;
}

function storedFieldFromPayload(item: EmbedItem, format: RunFormatter): SimpleField | ComplexField {
  const { payload, attributes } = item;
  const fieldData = asString(payload.fieldData);
  if (fieldData && fieldData.length <= 2_000_000) {
    try {
      const stored = JSON.parse(fieldData) as SimpleField | ComplexField;
      if (fieldData.includes('"media:')) resolveMediaSrcs(stored);
      markCopiedRevisionInfos(item.restoredField, stored);
      const children = stored.type === 'simpleField' ? stored.content : stored.fieldResult;
      if (
        (stored.type === 'simpleField' || stored.type === 'complexField') &&
        typeof stored.instruction === 'string' &&
        Array.isArray(children)
      ) {
        const displayMode = asString(payload.displayMode) as 'result' | 'code' | undefined;
        if (stored.fieldTree && displayMode) stored.fieldTree.displayMode = displayMode;
        if (stored.type === 'complexField' && (
          item.projectedFieldLengths || payload.spanningFieldProjection !== undefined ||
          (payload.resultProjection === undefined && paragraphContentLength(stored) > 1)
        )) {
          projectedFieldLengths.set(stored, item.projectedFieldLengths ?? { live: 1, seeded: 1 });
        }
        return stored;
      }
    } catch {
      // Malformed editor cache: rebuild the same minimal inert field as the save path.
    }
  }

  const formatting = format(attributes);
  const displayRun: Run = {
    type: 'run',
    content: [{ type: 'text', text: asString(payload.displayText) || '' }],
    ...(Object.keys(formatting).length > 0 ? { formatting } : {}),
  };
  const instruction = asString(payload.instruction) || '';
  const fieldType = (asString(payload.fieldType) || 'UNKNOWN') as FieldType;
  const fldLock = payload.fldLock === true || undefined;
  const dirty = payload.dirty === true || undefined;
  const displayMode = (asString(payload.displayMode) || 'result') as 'result' | 'code';
  if (payload.fieldKind === 'complex') {
    return {
      type: 'complexField',
      instruction,
      fieldType,
      fieldCode: [],
      fieldResult: [displayRun],
      fldLock,
      dirty,
      fieldTree: { version: 1, displayMode },
    };
  }
  return {
    type: 'simpleField',
    instruction,
    fieldType,
    content: [displayRun],
    fldLock,
    dirty,
    fieldTree: { version: 1, displayMode },
  };
}

/** `_kind` of the embed a kept inline element holding content seeds as. @internal */
export const RAW_INLINE_KIND = 'rawInline';

/** Kept inline elements written back from their embed, one story unit each. */
const rawInlineEmbeds = new WeakSet<RawXml>();

function rawInlineFromPayload(payload: Attrs): RawXml | null {
  const xml = asString(payload.xml);
  if (xml === undefined) return null;
  const raw: RawXml = { type: 'rawXml', xml };
  rawInlineEmbeds.add(raw);
  return raw;
}

function mathFromPayload(payload: Attrs): MathEquation {
  return {
    type: 'mathEquation',
    display: (asString(payload.display) as 'inline' | 'block') || 'inline',
    ommlXml: asString(payload.ommlXml) || '',
    plainText: asString(payload.plainText) || undefined,
  };
}

function horizontalRuleRun(payload: Attrs, attributes: Attrs, format: RunFormatter): Run {
  const value = asObject(payload.rule);
  const height = asFiniteNumber(value?.height);
  if (
    !value || height === undefined ||
    (value.width != null && asFiniteNumber(value.width) === undefined) ||
    (value.widthPercent != null && asFiniteNumber(value.widthPercent) === undefined) ||
    typeof value.alignment !== 'string' || typeof value.noShade !== 'boolean' ||
    typeof value.color !== 'string' || typeof value.xml !== 'string'
  ) throw new Error('Malformed horizontalRule embed payload');
  const rule: HorizontalRuleContent['rule'] = {
    width: asFiniteNumber(value.width) ?? null,
    widthPercent: asFiniteNumber(value.widthPercent) ?? null,
    height,
    alignment: value.alignment,
    noShade: value.noShade,
    color: value.color,
    xml: value.xml,
  };
  const formatting = format(attributes);
  return {
    type: 'run',
    content: [{ type: 'horizontalRule', rule }],
    ...(Object.keys(formatting).length > 0 ? { formatting } : {}),
  };
}

/** Reads the `media:{n}` image sources of the projection under way as `data:` URLs. */
let projectedMedia: ((token: string) => string | null) | null = null;

function mediaSrc(src: string): string {
  return projectedMedia && src.startsWith('media:') ? (projectedMedia(src) ?? src) : src;
}

function resolveMediaSrcs(value: unknown): void {
  if (Array.isArray(value)) {
    for (const item of value) resolveMediaSrcs(item);
    return;
  }
  const object = asObject(value);
  if (!object) return;
  for (const [key, field] of Object.entries(object)) {
    if (key === 'src' && typeof field === 'string') object[key] = mediaSrc(field);
    else resolveMediaSrcs(field);
  }
}

function imageFromPayload(payload: Attrs): Image {
  const attrs = payload as YrsImageAttrs & Attrs;
  const wrap: Image['wrap'] = {
    type: (asString(attrs.wrapType) || 'inline') as Image['wrap']['type'],
  };
  if (attrs.distTop !== undefined) wrap.distT = pixelsToEmu(Number(attrs.distTop));
  if (attrs.distBottom !== undefined) wrap.distB = pixelsToEmu(Number(attrs.distBottom));
  if (attrs.distLeft !== undefined) wrap.distL = pixelsToEmu(Number(attrs.distLeft));
  if (attrs.distRight !== undefined) wrap.distR = pixelsToEmu(Number(attrs.distRight));
  if (attrs.wrapText) wrap.wrapText = attrs.wrapText as Image['wrap']['wrapText'];

  const image: Image = {
    type: 'image',
    rId: asString(attrs.rId) || '',
    src: mediaSrc(asString(attrs.src) || ''),
    alt: asString(attrs.alt) || undefined,
    title: asString(attrs.title) || undefined,
    shapeType: asString(attrs.shapeType) || undefined,
    size: {
      width: pixelsToEmu(Number(attrs.width) || 0),
      height: pixelsToEmu(Number(attrs.height) || 0),
    },
    wrap,
  };

  if (attrs.transform) {
    const transform: NonNullable<Image['transform']> = {};
    const rotation = attrs.transform.match(/rotate\(([-\d.]+)deg\)/)?.[1];
    if (rotation) transform.rotation = Number.parseFloat(rotation);
    if (attrs.transform.includes('scaleX(-1)')) transform.flipH = true;
    if (attrs.transform.includes('scaleY(-1)')) transform.flipV = true;
    if (transform.rotation || transform.flipH || transform.flipV) image.transform = transform;
  }

  if (attrs.position?.horizontal && attrs.position.vertical) {
    image.position = {
      relativeHeight: attrs.position.relativeHeight,
      horizontal: {
        relativeTo: (attrs.position.horizontal.relativeTo || 'column') as NonNullable<
          Image['position']
        >['horizontal']['relativeTo'],
        alignment: attrs.position.horizontal.align as NonNullable<
          Image['position']
        >['horizontal']['alignment'],
        posOffset: attrs.position.horizontal.posOffset,
      },
      vertical: {
        relativeTo: (attrs.position.vertical.relativeTo || 'paragraph') as NonNullable<
          Image['position']
        >['vertical']['relativeTo'],
        alignment: attrs.position.vertical.align as NonNullable<
          Image['position']
        >['vertical']['alignment'],
        posOffset: attrs.position.vertical.posOffset,
      },
    };
  }

  if (attrs.borderWidth && attrs.borderWidth > 0) {
    const styles: Record<string, NonNullable<Image['outline']>['style']> = {
      solid: 'solid',
      dotted: 'dot',
      dashed: 'dash',
      double: 'solid',
      groove: 'solid',
      ridge: 'solid',
      inset: 'solid',
      outset: 'solid',
    };
    image.outline = {
      width: pixelsToEmu(attrs.borderWidth),
      color: attrs.borderColor ? { rgb: attrs.borderColor.replace('#', '') } : undefined,
      style: (attrs.borderStyle && styles[attrs.borderStyle]) || 'solid',
    };
  }
  if (attrs.hlinkHref) image.hlinkHref = attrs.hlinkHref;

  const crop: NonNullable<Image['crop']> = {};
  if (attrs.cropTop != null) crop.top = attrs.cropTop;
  if (attrs.cropRight != null) crop.right = attrs.cropRight;
  if (attrs.cropBottom != null) crop.bottom = attrs.cropBottom;
  if (attrs.cropLeft != null) crop.left = attrs.cropLeft;
  if (Object.keys(crop).length > 0) image.crop = crop;
  if (attrs.opacity != null && attrs.opacity < 1) image.opacity = attrs.opacity;
  if (attrs.layoutInCell != null) image.layoutInCell = attrs.layoutInCell;
  if (attrs.noChangeAspect != null) image.noChangeAspect = attrs.noChangeAspect;
  if (attrs.allowOverlap != null) image.allowOverlap = attrs.allowOverlap;
  if (attrs.horizontalRule != null) image.horizontalRule = attrs.horizontalRule;

  const padding: NonNullable<Image['padding']> = {};
  if (attrs.effectExtentTop != null) padding.top = pixelsToEmu(attrs.effectExtentTop);
  if (attrs.effectExtentBottom != null) padding.bottom = pixelsToEmu(attrs.effectExtentBottom);
  if (attrs.effectExtentLeft != null) padding.left = pixelsToEmu(attrs.effectExtentLeft);
  if (attrs.effectExtentRight != null) padding.right = pixelsToEmu(attrs.effectExtentRight);
  if (Object.keys(padding).length > 0) image.padding = padding;

  return image;
}

function imageRunFromPayload(payload: Attrs): Run {
  return { type: 'run', content: [{ type: 'drawing', image: imageFromPayload(payload) }] };
}

/** The seeded shape, carrying the text body and everything else no payload field describes. */
function storedShape(value: unknown): Shape | undefined {
  const json = asString(value);
  if (!json) return undefined;
  try {
    const parsed = JSON.parse(json) as Shape;
    if (parsed?.type !== 'shape' || typeof parsed.shapeType !== 'string') return undefined;
    if (!asObject(parsed.size)) parsed.size = { width: 0, height: 0 };
    if (json.includes('"media:')) resolveMediaSrcs(parsed);
    return parsed;
  } catch {
    return undefined;
  }
}

function chartRunFromPayload(payload: Attrs, recovery: ChartRecovery): Run | null {
  const json = asString(payload.chartJson);
  if (!json) {
    recovery.warn('chart run carries no chart payload; keeping the run out of the output');
    return null;
  }
  try {
    const chart = JSON.parse(json) as Chart;
    if (json.includes('"media:')) resolveMediaSrcs(chart);
    if (chart?.type !== 'chart' || typeof chart.chartType !== 'string') {
      recovery.warn('chart run carries a malformed chart payload; keeping the run out of the output');
      return null;
    }
    if (!chart.drawingXml) {
      const drawingXml = recovery.drawingFor(chart.rId, chart.path);
      if (!drawingXml) {
        recovery.unrecoverable(chart.rId, chart.path);
        return null;
      }
      chart.drawingXml = drawingXml;
    }
    return { type: 'run', content: [{ type: 'chart', chart }] };
  } catch {
    recovery.warn('chart run carries an unreadable chart payload; keeping the run out of the output');
    return null;
  }
}

function replayedRunProperties(payload: Attrs, attributes: Attrs, format: RunFormatter): Pick<Run, 'formatting' | 'propertyChanges'> {
  const source = asObject(payload.sourceRun);
  const seeded = asObject(source?.attributes);
  if (!source || !seeded) return {};
  const before = directFormatting(seeded);
  const current = directFormatting(attributes);
  const projected: Attrs = { ...format(attributes) };
  const formatting: Attrs = { ...asObject(source.formatting) };
  for (const key of new Set([...Object.keys(before), ...Object.keys(current)])) {
    if (sameJson(before[key as keyof TextFormatting], current[key as keyof TextFormatting])) continue;
    if (projected[key] === undefined) delete formatting[key];
    else formatting[key] = projected[key];
  }
  return {
    formatting: formatting as TextFormatting,
    ...runPropertyChanges(attributes, format),
  };
}

function opaqueDrawingRunFromPayload(
  payload: Attrs,
  attributes: Attrs,
  format: RunFormatter
): Run | null {
  const kind = asString(payload.kind);
  const xml = asString(payload.xml);
  if (!kind || !xml) return null;
  const preview = asObject(payload.preview);
  const previews = Array.isArray(payload.previews)
    ? payload.previews.map(asObject).filter((image): image is Attrs => !!image).map(imageFromPayload)
    : [];
  const textBox = storedShape(payload.textBoxJson);
  return {
    type: 'run',
    content: [{
      type: 'opaqueDrawing', kind, xml,
      ...(preview ? { preview: imageFromPayload(preview) } : {}),
      ...(previews.length ? { previews } : {}),
      ...(textBox ? { textBox } : {}),
    }],
    ...(kind === 'drawingRun' ? replayedRunProperties(payload, attributes, format) : { formatting: format(attributes) }),
  };
}

function shapeRunFromPayload(payload: Attrs, attributes: Attrs, format: RunFormatter): Run {
  const shape: Shape = storedShape(payload.shapeJson) ?? {
    type: 'shape',
    shapeType: 'rect',
    size: { width: 0, height: 0 },
  };
  const shapeType = asString(payload.shapeType);
  if (shapeType) shape.shapeType = shapeType as Shape['shapeType'];
  const shapeId = asString(payload.shapeId);
  if (shapeId) shape.id = shapeId;
  if (payload.width) shape.size = { ...shape.size, width: pixelsToEmu(Number(payload.width)) };
  if (payload.height) shape.size = { ...shape.size, height: pixelsToEmu(Number(payload.height)) };
  if (Array.isArray(payload.geometryPath) && payload.geometryPath.length > 0) {
    shape.geometryPath = payload.geometryPath as NonNullable<Shape['geometryPath']>;
  }

  if (payload.fillType === 'gradient' && typeof payload.gradientStops === 'string') {
    try {
      const stops = JSON.parse(payload.gradientStops) as Array<{
        position: number;
        color: string;
      }>;
      shape.fill = {
        type: 'gradient',
        gradient: {
          type: (asString(payload.gradientType) || 'linear') as NonNullable<
            NonNullable<Shape['fill']>['gradient']
          >['type'],
          angle: asFiniteNumber(payload.gradientAngle) || undefined,
          stops: stops.map((stop) => ({
            position: stop.position,
            color: { rgb: stop.color.replace('#', '') },
          })),
        },
      };
    } catch {
      shape.fill = {
        type: 'solid',
        color: { rgb: (asString(payload.fillColor) || '000000').replace('#', '') },
      };
    }
  } else if (typeof payload.fillColor === 'string') {
    shape.fill = {
      type: (asString(payload.fillType) || 'solid') as 'solid' | 'none',
      color: { rgb: payload.fillColor.replace('#', '') },
    };
  } else if (payload.fillType === 'none') {
    shape.fill = { type: 'none' };
  }

  if (typeof payload.outlineWidth === 'number' && payload.outlineWidth > 0) {
    const styles: Record<string, NonNullable<Shape['outline']>['style']> = {
      solid: 'solid',
      dotted: 'dot',
      dashed: 'dash',
    };
    const outlineStyle = asString(payload.outlineStyle);
    shape.outline = {
      width: pixelsToEmu(payload.outlineWidth),
      color:
        typeof payload.outlineColor === 'string'
          ? { rgb: payload.outlineColor.replace('#', '') }
          : undefined,
      style: (outlineStyle && styles[outlineStyle]) || 'solid',
    };
  }

  const transform: NonNullable<Shape['transform']> = {};
  if (typeof payload.rotation === 'number') transform.rotation = payload.rotation;
  else if (typeof payload.transform === 'string') {
    const rotation = payload.transform.match(/rotate\(([-\d.]+)deg\)/)?.[1];
    if (rotation) transform.rotation = Number.parseFloat(rotation);
  }
  if (payload.flipH || String(payload.transform || '').includes('scaleX(-1)'))
    transform.flipH = true;
  if (payload.flipV || String(payload.transform || '').includes('scaleY(-1)'))
    transform.flipV = true;
  if (transform.rotation || transform.flipH || transform.flipV) shape.transform = transform;

  return {
    type: 'run', content: [{ type: 'shape', shape }],
    ...(shape.drawingRunXml ? replayedRunProperties(payload, attributes, format) : { formatting: format(attributes) }),
  };
}

function inlineSdtFromPayload(
  payload: Attrs,
  recovery: ChartRecovery,
  format: RunFormatter
): InlineSdt {
  let properties: SdtProperties = sdtAttrsToProps(payload);
  const propertiesJson = asString(payload.propertiesJson);
  if (propertiesJson && propertiesJson.length <= 1_000_000) {
    try {
      const parsed = JSON.parse(propertiesJson) as SdtProperties;
      if (propertiesJson.includes('"media:')) resolveMediaSrcs(parsed);
      if (parsed && typeof parsed === 'object' && typeof parsed.sdtType === 'string') {
        properties = parsed;
      }
    } catch {
      // Keep the individually projected properties.
    }
  }
  const items: InlineItem[] = [];
  for (const raw of Array.isArray(payload.content) ? payload.content : []) {
    const entry = asObject(raw);
    const kind = asString(entry?.kind);
    if (!entry || !kind) continue;
    const attributes = asObject(entry.attrs) ?? {};
    if (kind === 'text') {
      const text = asString(entry.text);
      if (text !== undefined) items.push({ kind: 'text', text, attributes });
      continue;
    }
    items.push({
      kind: 'embed',
      embedKind: kind,
      payload: asObject(entry.payload) ?? {},
      attributes,
    });
  }
  let content = inlineSdtContent(buildParagraphContent(items, recovery, format, undefined, true));
  const authoredValue = contentControlValue(payload.value);
  if (authoredValue) {
    try {
      const applied = applyContentControlValue(properties, authoredValue);
      properties = applied.properties;
      const display = applied.content[0];
      content = inlineSdtContent(display?.type === 'paragraph' ? display.content : []);
    } catch {
      // Preserve the embedded control when a malformed authored value cannot
      // be applied to its captured OOXML properties.
    }
  }
  return { type: 'inlineSdt', properties, content };
}

function inlineSdtContent(content: ParagraphContent[]): InlineSdt['content'] {
  return content.filter(
    (child): child is InlineSdt['content'][number] =>
      child.type === 'run' ||
      child.type === 'hyperlink' ||
      child.type === 'simpleField' ||
      child.type === 'complexField' ||
      child.type === 'inlineSdt' ||
      child.type === 'mathEquation' ||
      child.type === 'insertion' ||
      child.type === 'deletion' ||
      child.type === 'moveFrom' ||
      child.type === 'moveTo'
  );
}

/**
 * What a field's code or its `result` may hold of `content`. Only a result holds tracked changes;
 * a comment's reference stands beside them.
 */
function fieldInlineContent(content: ParagraphContent[], result: boolean): FieldInlineContent[] {
  const parts = result ? content.flatMap(withReferencesBeside) : content;
  return parts.filter(
    (child): child is FieldInlineContent =>
      child.type === 'run' ||
      child.type === 'hyperlink' ||
      child.type === 'simpleField' ||
      child.type === 'complexField' ||
      child.type === 'inlineSdt' ||
      child.type === 'mathEquation' ||
      (result && isTrackedWrapper(child))
  );
}

/** Whether `entry` is the run of a comment reference, or a link that holds nothing else. */
function isCommentReference(entry: ParagraphContent | HyperlinkContent): boolean {
  if (entry.type === 'run') return entry.content.some(item => item.type === 'commentReference');
  const children = entry.type === 'hyperlink' ? entry.structuredChildren ?? entry.children : [];
  return children.length === 1 && isCommentReference(children[0]!);
}

/** `content` in groups, each comment reference alone in its own. */
function aroundReferences<T extends ParagraphContent | HyperlinkContent>(content: readonly T[]): T[][] {
  const groups: T[][] = [];
  for (const [index, entry] of content.entries()) {
    if (index > 0 && !isCommentReference(entry) && !isCommentReference(content[index - 1]!)) groups.at(-1)!.push(entry);
    else groups.push([entry]);
  }
  return groups;
}

/** A tracked change split around the comment references it holds, those in its links too; anything else as it is. */
function withReferencesBeside(child: ParagraphContent): ParagraphContent[] {
  if (!isTrackedWrapper(child)) return [child];
  const content = (child.content as ParagraphContent[]).flatMap((entry): ParagraphContent[] => {
    const parts = entry.type === 'hyperlink' ? aroundReferences(entry.structuredChildren ?? entry.children) : [];
    return parts.length > 1 ? parts.map(part => linkPart(entry as Hyperlink, part)!) : [entry];
  });
  const groups = aroundReferences(content);
  if (groups.length < 2 && !content.some(isCommentReference)) return [child];
  return groups.map(group =>
    isCommentReference(group[0]!) ? group[0]! : { ...child, content: group } as ParagraphContent);
}

function contentControlValue(value: unknown): ContentControlValue | null {
  const authored = asObject(value);
  if (authored?.kind === 'checkbox' && typeof authored.checked === 'boolean') {
    return { kind: 'checkbox', checked: authored.checked };
  }
  if (authored?.kind === 'dropdown' && typeof authored.value === 'string') {
    return { kind: 'dropdown', value: authored.value };
  }
  if (authored?.kind === 'date' && typeof authored.date === 'string') {
    return { kind: 'date', date: authored.date };
  }
  return null;
}

function commentReferenceFromPayload(payload: Attrs): Run | null {
  if (payload.modelKind !== 'commentReference') return null;
  const id = asFiniteNumber(payload.commentId);
  return {
    type: 'run',
    content: [{ type: 'commentReference', ...(id !== undefined ? { id } : {}) }],
  };
}

function ordinaryContentForItem(
  item: InlineItem,
  recovery: ChartRecovery,
  format: RunFormatter
): ParagraphContent | null {
  const content = inlineContentForItem(item, recovery, format);
  return content?.type === 'run'
    ? { ...content, ...runPropertyChanges(item.attributes, format), ...directionScopes(item.attributes) }
    : content;
}

function inlineContentForItem(
  item: InlineItem,
  recovery: ChartRecovery,
  format: RunFormatter
): ParagraphContent | null {
  if (item.kind === 'text') return createTextRun(item.text, item.attributes, format);
  switch (item.embedKind) {
    case 'break':
      return { type: 'run', content: [{ type: 'break' }] };
    case 'tab':
      return tabRun(item.attributes, format);
    case 'image':
      return imageRunFromPayload(item.payload);
    case 'horizontalRule':
      return horizontalRuleRun(item.payload, item.attributes, format);
    case 'shape':
      return shapeRunFromPayload(item.payload, item.attributes, format);
    case 'chart':
      return chartRunFromPayload(item.payload, recovery);
    case 'opaqueDrawing':
      return opaqueDrawingRunFromPayload(item.payload, item.attributes, format);
    case 'field':
      return (
        commentReferenceFromPayload(item.payload) ??
        fieldFromPayload(item, format)
      );
    case 'math':
      return mathFromPayload(item.payload);
    case RAW_INLINE_KIND:
      return rawInlineFromPayload(item.payload);
    case 'sdt':
      return inlineSdtFromPayload(item.payload, recovery, format);
    case 'noteRef': {
      const footnote = item.payload.footnoteRefId;
      const endnote = item.payload.endnoteRefId;
      return {
        type: 'run',
        // A reference from the file is written bare; one to an added note keeps its style.
        ...(footnote !== undefined && recovery.addedNotes.has(Number(footnote)) ? { formatting: format(item.attributes) } : {}),
        content: [
          footnote !== undefined
            ? { type: 'footnoteRef', id: revisionId(footnote) }
            : { type: 'endnoteRef', id: revisionId(endnote) },
        ],
      };
    }
    default:
      return null;
  }
}

function tabRun(attributes: Attrs, format: RunFormatter): Run {
  const formatting = format(attributes);
  return {
    type: 'run',
    ...runPropertyChanges(attributes, format),
    content: [{ type: 'tab' }],
    ...(Object.keys(formatting).length > 0 ? { formatting } : {}),
    ...directionScopes(attributes),
  };
}

function trackedContentForItem(item: InlineItem, info: TrackedChangeInfo, inControl: boolean, recovery: ChartRecovery, format: RunFormatter, revisionIds?: RevisionIds): ParagraphContent | null {
  let child: TrackedWrapper['content'][number];
  if (inControl) {
    const ordinary = ordinaryContentForItem(item, recovery, format);
    child = inlineSdtContent(ordinary ? [ordinary] : [])[0] ?? { type: 'run', content: [] };
  } else if (item.kind === 'embed' && item.embedKind === 'sdt') child = inlineSdtFromPayload(item.payload, recovery, format);
  else if (item.kind === 'embed' && item.embedKind === 'image') child = imageRunFromPayload(item.payload);
  else if (item.kind === 'embed' && item.embedKind === 'tab') child = tabRun(item.attributes, format);
  else if (item.kind === 'embed' && item.embedKind === 'horizontalRule')
    child = horizontalRuleRun(item.payload, item.attributes, format);
  else if (item.kind === 'embed' && item.embedKind === 'shape')
    child = shapeRunFromPayload(item.payload, item.attributes, format);
  else if (item.kind === 'embed' && item.embedKind === 'chart')
    child = chartRunFromPayload(item.payload, recovery) ?? { type: 'run', content: [] };
  else if (item.kind === 'embed' && item.embedKind === 'opaqueDrawing')
    child = opaqueDrawingRunFromPayload(item.payload, item.attributes, format) ?? { type: 'run', content: [] };
  else if (item.kind === 'text') child = createTextRun(item.text, item.attributes, format);
  else
    child =
      (inlineContentForItem(item, recovery, format) as TrackedWrapper['content'][number] | null) ??
      { type: 'run', content: [] };

  if (item.kind === 'embed' && item.embedKind === 'chart' && child.type === 'run' && child.content.length === 0) return null;
  if (child.type === 'run') Object.assign(child, runPropertyChanges(item.attributes, format));
  const hyperlink = createHyperlink(item.attributes);
  if (hyperlink && (child.type === 'run' || child.type === 'mathEquation' || child.type === 'inlineSdt' || child.type === 'simpleField' || child.type === 'complexField')) {
    if (child.type === 'run') {
    Object.assign(child, runPropertyChanges(item.attributes, format));
    hyperlink.children.push(child);
  }
    else hyperlink.structuredChildren = [child];
    child = hyperlink;
  }

  const raw = asObject(item.attributes.ins) ?? asObject(item.attributes.del);
  const isMovePair = raw?.isMovePair === true;
  if (item.attributes.ins) {
    const del = asObject(item.attributes.del);
    const deleted = trackedInfo(del, false, mappedRevisionId(del, 'deletion', revisionIds));
    if (deleted) child = { type: del?.isMovePair === true ? 'moveFrom' : 'deletion', info: deleted, content: [child] };
    return isMovePair
      ? { type: 'moveTo', info, content: [child] }
      : { type: 'insertion', info, content: [child] };
  }
  return isMovePair
    ? { type: 'moveFrom', info, content: [child] }
    : { type: 'deletion', info, content: [child] };
}

/**
 * Adds an item to a hyperlink: a run to its children, and every child, in
 * order, to its structured children once it has them.
 */
function addToHyperlink(
  hyperlink: Hyperlink,
  item: InlineItem,
  recovery: ChartRecovery,
  format: RunFormatter
): void {
  let child: HyperlinkContent | undefined;
  if (item.kind === 'text') child = createTextRun(item.text, item.attributes, format);
  else if (item.embedKind === 'break') {
    child = { type: 'run', content: [{ type: 'break' }] };
  } else if (item.embedKind === 'tab') child = tabRun(item.attributes, format);
  else if (item.embedKind === 'horizontalRule') {
    child = horizontalRuleRun(item.payload, item.attributes, format);
  } else if (item.embedKind === 'image') child = imageRunFromPayload(item.payload);
  else if (item.embedKind === 'shape') child = shapeRunFromPayload(item.payload, item.attributes, format);
  else if (item.embedKind === 'chart') child = chartRunFromPayload(item.payload, recovery) ?? undefined;
  else if (item.embedKind === 'opaqueDrawing') child = opaqueDrawingRunFromPayload(item.payload, item.attributes, format) ?? undefined;
  else if (item.embedKind === 'field') {
    child =
      commentReferenceFromPayload(item.payload) ??
      fieldFromPayload(item, format);
  } else if (item.embedKind === 'math') child = mathFromPayload(item.payload);
  else if (item.embedKind === 'sdt') {
    const control = inlineSdtFromPayload(item.payload, recovery, format);
    if (item.attributes.ins || item.attributes.del || hasTrackedControlContent(control)) child = control;
  }
  if (!child) return;
  if (child.type === 'run') hyperlink.children.push(child);
  if (child.type !== 'run' || hyperlink.structuredChildren) {
    (hyperlink.structuredChildren ??= [...hyperlink.children]).push(child);
  }
}

function projectionSignature(items: InlineItem[]): string {
  const normalized: InlineItem[] = [];
  for (const source of items) {
    const attributes = { ...source.attributes };
    delete attributes.fieldResult;
    delete attributes._sourceRunFormatting;
    const item: InlineItem = source.kind === 'embed' && source.embedKind === 'tab'
      ? { kind: 'text', text: '\t', attributes }
      : { ...source, attributes };
    const previous = normalized.at(-1);
    if (item.kind === 'text' && previous?.kind === 'text' && stableStringify(previous.attributes) === stableStringify(attributes)) {
      previous.text += item.text;
    } else normalized.push(item);
  }
  return stableStringify(normalized);
}

const isPageReference = (item: InlineItem): item is EmbedItem =>
  item.kind === 'embed' && item.embedKind === 'field' && item.payload.fieldType === 'PAGEREF';

/** `items` with their page references showing the numbers of `live`. */
function withPageNumbers(items: InlineItem[], live: readonly EmbedItem[]): InlineItem[] {
  let next = 0;
  return items.map((item) => {
    const shown = isPageReference(item) ? live[next++] : undefined;
    if (!shown) return item;
    const { displayText, fieldData } = shown.payload;
    return { ...item, payload: { ...(item as EmbedItem).payload, displayText, fieldData } } as InlineItem;
  });
}

/** `children` as they were read, with their page references showing `numbers`; one without a number stays as it is. */
function renumbered<T extends FieldInlineContent | HyperlinkContent>(children: readonly T[], numbers: readonly (string | undefined)[]): T[] {
  let next = 0;
  let end = 0;
  let number: string | undefined;
  let text = '';
  const run = (source: Run): Run => ({
    ...source,
    content: source.content.map((item) => {
      if (item.type !== 'text' || !item.text) return item;
      const shown = { ...item, text };
      text = '';
      return shown;
    }),
  });
  const runs = children as readonly HyperlinkContent[];
  return children.map((child, index): T => {
    const reference = index < end ? undefined : linkedPageReference(runs, index);
    if (reference) {
      end = index + reference.runs;
      number = numbers[next++];
      text = number ?? '';
    }
    if (index < end) return child.type === 'run' && number !== undefined ? run(child) as T : child;
    if (child.type === 'hyperlink') {
      if (!child.structuredChildren) return { ...child, children: renumbered(child.children, numbers) };
      const structuredChildren = renumbered(child.structuredChildren, numbers);
      return { ...child, children: structuredChildren.filter(isPlainLinkChild), structuredChildren };
    }
    if (child.type !== 'simpleField' || child.fieldType !== 'PAGEREF') return child;
    number = numbers[next++];
    if (number === undefined) return child;
    text = number;
    const content = child.content.map((entry) => entry.type === 'run' ? run(entry) : entry);
    const inline = content as FieldInlineContent[];
    return {
      ...child, content,
      ...(child.structuredResult ? { structuredResult: { ...child.structuredResult, inline } } : {}),
      ...(child.fieldTree ? { fieldTree: { ...child.fieldTree, result: { ...child.fieldTree.result, inline } } } : {}),
    } as T;
  });
}

function restoreProjectedFieldResults(
  items: InlineItem[],
  recovery: ChartRecovery,
  format: RunFormatter,
  revisionIds?: RevisionIds
): InlineItem[] {
  const owners: { id: number; owner: EmbedItem; position: number }[] = [];
  for (const [position, item] of items.entries()) {
    if (item.kind !== 'embed' || item.embedKind !== 'field') continue;
    const id = asFiniteNumber(asObject(item.payload.resultProjection)?.id);
    if (id !== undefined) owners.push({ id, owner: item, position });
  }
  if (owners.length === 0) return items;
  const groups = new Map<EmbedItem, Map<number, InlineItem[]>>();
  const remaining = items.filter((item, position) => {
    const marker = asObject(item.attributes.fieldResult);
    const id = asFiniteNumber(marker?.id);
    const index = asFiniteNumber(marker?.index);
    const owner = owners.find((entry) => entry.id === id && entry.position > position)?.owner;
    if (index === undefined || !owner) return true;
    const children = groups.get(owner) ?? new Map<number, InlineItem[]>();
    const group = children.get(index) ?? [];
    const attributes = { ...item.attributes };
    delete attributes.fieldResult;
    const noteRef = item.kind === 'embed' && item.embedKind === 'noteRef';
    for (const mark of ['ins', 'del'] as const) {
      if (noteRef || (attributes[mark] && sameJson(attributes[mark], owner.attributes[mark]))) delete attributes[mark];
    }
    group.push({ ...item, attributes });
    children.set(index, group);
    groups.set(owner, children);
    return false;
  });
  for (const { owner } of owners) {
    const stored = fieldFromPayload(owner, format);
    if (stored.type !== 'complexField') continue;
    const marked = owner.payload.spanningFieldProjection !== undefined;
    const projection = asObject(owner.payload.resultProjection);
    const originals = Array.isArray(projection?.children) ? projection.children : [];
    const replacements = new Map<number, FieldInlineContent[]>();
    let edited = false;
    const currentGroups = groups.get(owner);
    const units = (length: number, item: InlineItem) => length + (item.kind === 'text' ? item.text.length : 1);
    const linked = [...(currentGroups?.values() ?? [])].flat()
      .some(item => item.kind === 'embed' && item.payload.linkRuns !== undefined);
    if (marked || linked) {
      const lengths = { live: 1, seeded: 1 };
      for (const group of currentGroups?.values() ?? []) {
        lengths.live = group.reduce(units, lengths.live);
      }
      owner.projectedFieldLengths = lengths;
    }
    for (const raw of originals) {
      const child = asObject(raw);
      const index = asFiniteNumber(child?.index);
      if (index === undefined || !Array.isArray(child?.items)) continue;
      const lengths = owner.projectedFieldLengths;
      if (lengths) lengths.seeded = (child.items as InlineItem[]).reduce(units, lengths.seeded);
      const current = currentGroups?.get(index) ?? [];
      const signature = projectionSignature(current);
      if (signature === projectionSignature(child.items as InlineItem[])) continue;
      const original = index < 0 ? stored.structuredCode?.inline?.[-index - 1] : stored.structuredResult?.inline?.[index];
      const references = current.filter(isPageReference);
      if (original && signature === projectionSignature(withPageNumbers(child.items as InlineItem[], references))) {
        const seeded = (child.items as InlineItem[]).filter(isPageReference);
        const numbers = references.map(({ payload: { displayText } }, at) =>
          displayText === seeded[at]?.payload.displayText ? undefined : asString(displayText) ?? '');
        replacements.set(index, renumbered([original], numbers));
        continue;
      }
      edited = true;
      const rebuilt = fieldInlineContent(
        withPageReferenceRuns(buildParagraphContent(current, recovery, format, revisionIds)), index >= 0);
      replacements.set(index, original?.type === 'hyperlink' ? restoredLinkParts(rebuilt, original, marked) : rebuilt);
    }
    if (replacements.size === 0) continue;
    delete stored.sourceRunXml;
    delete stored.sourceRunDigest;
    const inline = (stored.structuredResult?.inline ?? []).flatMap((child, index) => replacements.get(index) ?? [child]);
    const code = stored.structuredCode?.inline?.flatMap((child, index) => replacements.get(-index - 1) ?? [child]);
    stored.structuredResult = { ...stored.structuredResult, inline };
    if (code) stored.structuredCode = { ...stored.structuredCode, inline: code };
    if (stored.fieldTree) {
      stored.fieldTree.result = { ...stored.fieldTree.result, inline };
      if (code) stored.fieldTree.code = { ...stored.fieldTree.code, inline: code };
    }
    stored.fieldResult = inline.flatMap((child) => child.type === 'run' ? [child]
      : child.type === 'hyperlink' ? child.children.filter((entry): entry is Run => entry.type === 'run')
      : child.type === 'simpleField' && (!edited || child.fieldType === 'PAGEREF')
        ? child.content.filter((entry): entry is Run => entry.type === 'run') : []);
    owner.payload = { ...owner.payload, fieldData: JSON.stringify(stored) };
    owner.restoredField = stored;
  }
  return remaining;
}

type TrackedWrapper = Extract<
  ParagraphContent,
  { type: 'insertion' | 'deletion' | 'moveFrom' | 'moveTo' }
>;

function isTrackedWrapper(content: ParagraphContent | undefined): content is TrackedWrapper {
  return (
    content?.type === 'insertion' ||
    content?.type === 'deletion' ||
    content?.type === 'moveFrom' ||
    content?.type === 'moveTo'
  );
}

function sameRevision(a: TrackedChangeInfo, b: TrackedChangeInfo): boolean {
  return a.id === b.id && a.author === b.author && a.date === b.date;
}

/** Whether `child` stands in `children` of its hyperlink too, and not only in `structuredChildren`. */
function isPlainLinkChild(child: { type: string }): child is Hyperlink['children'][number] {
  return ['run', 'bookmarkStart', 'bookmarkEnd', 'rawXml'].includes(child.type);
}

/** `content` with each page reference read from a hyperlink written as its runs again. */
function withPageReferenceRuns<T extends ParagraphContent | HyperlinkContent>(content: readonly T[]): T[] {
  return content.flatMap((child): T[] => {
    if (child.type === 'complexField') return (linkedPageReferenceRuns.get(child) as T[] | undefined) ?? [child];
    if (child.type === 'hyperlink') {
      const { structuredChildren, ...link } = child;
      if (!structuredChildren?.some(entry => entry.type === 'complexField' && linkedPageReferenceRuns.has(entry))) {
        return [child];
      }
      const children = withPageReferenceRuns(structuredChildren);
      const plain = children.filter(isPlainLinkChild);
      return [{
        ...link, children: plain, ...(plain.length < children.length ? { structuredChildren: children } : {}),
      } as T];
    }
    return isTrackedWrapper(child as ParagraphContent) || child.type === 'inlineSdt'
      ? [{ ...child, content: withPageReferenceRuns((child as TrackedWrapper | InlineSdt).content as ParagraphContent[]) } as T]
      : [child];
  });
}

function buildParagraphContent(
  items: InlineItem[],
  recovery: ChartRecovery,
  format: RunFormatter,
  revisionIds?: RevisionIds,
  inControl = false
): ParagraphContent[] {
  items = restoreProjectedFieldResults(items, recovery, format, revisionIds);
  const content: ParagraphContent[] = [];
  let currentRun: Run | null = null;
  let currentFormattingKey: string | null = null;
  let currentSource: TextItem['sourceRun'];
  const formattingKeys = new Map<string, string>();
  let currentHyperlink: Hyperlink | null = null;

  const flushRun = (): void => {
    if (currentRun) content.push(currentRun);
    currentRun = null;
    currentFormattingKey = null;
    currentSource = undefined;
  };
  const flushHyperlink = (): void => {
    if (currentHyperlink) content.push(currentHyperlink);
    currentHyperlink = null;
  };

  for (const item of items) {
    // An untracked note reference is handled before link marks.
    if (item.kind === 'embed' && item.embedKind === 'noteRef' && !item.attributes.ins && !item.attributes.del) {
      flushRun();
      flushHyperlink();
      const note = ordinaryContentForItem(item, recovery, format);
      if (note) content.push(note);
      continue;
    }
    if (item.kind === 'embed' && item.embedKind === RAW_INLINE_KIND) {
      flushRun();
      flushHyperlink();
      const kept = rawInlineFromPayload(item.payload);
      if (kept) content.push(kept);
      continue;
    }

    const raw = item.attributes.ins ?? item.attributes.del;
    const revision = trackedInfo(
      raw,
      false,
      mappedRevisionId(raw, item.attributes.ins ? 'insertion' : 'deletion', revisionIds)
    );
    if (revision) {
      flushRun();
      flushHyperlink();
      const tracked = trackedContentForItem(item, revision, inControl, recovery, format, revisionIds);
      if (!tracked) continue;
      const previous = content[content.length - 1];
      if (
        isTrackedWrapper(previous) &&
        isTrackedWrapper(tracked) &&
        previous.type === tracked.type &&
        sameRevision(previous.info, tracked.info)
      ) {
        const last = previous.content.splice(-1);
        previous.content.push(...coalesceTrackedContent(
          [...last, ...tracked.content] as ParagraphContent[]
        ) as TrackedWrapper['content']);
      } else {
        content.push(tracked);
      }
      continue;
    }

    const linkKey = hyperlinkKey(item.attributes);
    if (linkKey !== null) {
      flushRun();
      const currentKey = currentHyperlink
        ? hyperlinkTarget(currentHyperlink)
        : null;
      const history = asObject(item.attributes.hyperlink)?.history;
      const linkHistory = typeof history === 'boolean' ? history : undefined;
      if (!currentHyperlink || currentKey !== linkKey || currentHyperlink.history !== linkHistory) {
        flushHyperlink();
        currentHyperlink = createHyperlink(item.attributes);
      }
      if (currentHyperlink) addToHyperlink(currentHyperlink, item, recovery, format);
      continue;
    }

    flushHyperlink();
    if (item.kind === 'text') {
      const nextRun = createTextRun(item.text, item.attributes, format);
      let key = stableStringifyWithout(item.attributes, NON_FORMATTING_ATTRS);
      if (item.sourceRun?.changed) {
        const formatting = stableStringify([nextRun.formatting, nextRun.propertyChanges]);
        let written = formattingKeys.get(formatting);
        if (written === undefined) {
          written = serializeRun({ ...nextRun, content: [] });
          formattingKeys.set(formatting, written);
        }
        key = nextRun.directionScopes ? written + stableStringify(nextRun.directionScopes) : written;
      }
      const source = item.sourceRun;
      const sameSource = source?.index === currentSource?.index;
      const changedNeighbours = source && currentSource && source.changed && currentSource.changed &&
        source.previous === currentSource.index;
      const plain = nextRun.content.every(child => child.type === 'text') &&
        currentRun?.content.every(child => child.type === 'text');
      const compatible = source ? plain && (sameSource || changedNeighbours) : !currentSource;
      if (currentRun && currentFormattingKey === key && compatible) {
        appendTextRun(currentRun, nextRun);
      } else {
        flushRun();
        currentRun = nextRun;
        currentFormattingKey = key;
      }
      currentSource = source;
      continue;
    }

    flushRun();
    const child = ordinaryContentForItem(item, recovery, format);
    if (child) content.push(child);
  }

  flushRun();
  flushHyperlink();
  return content;
}

/** @internal */
export function marksKeyToYrsAttrs(marksKey: string | undefined): Record<string, unknown> | null {
  if (!marksKey) return {};
  const attrs: Attrs = {};
  // Mark attribute JSON does not normally contain `|`; if a custom string
  // does, declining restoration merely coalesces runs and never loses text.
  for (const part of marksKey.split('|')) {
    const colon = part.indexOf(':');
    if (colon <= 0) return null;
    const name = part.slice(0, colon);
    let value: Attrs;
    try {
      value = JSON.parse(part.slice(colon + 1)) as Attrs;
    } catch {
      return null;
    }
    if (name === 'comment' || name === 'footnoteRef') continue;
    if (BOOLEAN_MARKS.has(name)) attrs[name] = true;
    else if (name === 'boldCs' || name === 'italicCs') attrs[name] = value.value;
    else if (name === 'highlight') attrs.highlight = value.color;
    else if (name === 'rPrChange') attrs.rPrChange = value.changes;
    else if (name === 'directionScopes') attrs.directionScopes = value.scopes;
    else if (name === 'insertion' || name === 'deletion') {
      attrs[name === 'insertion' ? 'ins' : 'del'] = dropNulls({
        id: value.revisionId,
        author: value.author,
        date: value.date,
        isMovePair: value.isMovePair,
      });
    } else attrs[name] = dropNulls(value);
  }
  return attrs;
}

/**
 * Encodes live Yrs run attributes into the `marksKey` accepted by {@link marksKeyToYrsAttrs},
 * returning `undefined` when any attribute cannot round-trip verbatim.
 * @internal
 */
export function yrsAttrsToMarksKey(attrs: Record<string, unknown>): string | undefined {
  const parts: string[] = [];
  for (const [key, value] of Object.entries(attrs)) {
    if (
      value === null ||
      value === undefined ||
      NON_FORMATTING_ATTRS.has(key)
    ) {
      continue;
    }
    if (!key || key.includes(':') || key === 'insertion' || key === 'deletion') {
      return undefined;
    }
    let serialized: string;
    if (BOOLEAN_MARKS.has(key)) {
      if (value !== true) return undefined;
      serialized = `${key}:{}`;
    } else if (key === 'snapToGrid') {
      if (value !== false) return undefined;
      serialized = 'snapToGrid:false';
    } else if (key === 'boldCs' || key === 'italicCs') {
      if (typeof value !== 'boolean') return undefined;
      serialized = `${key}:${stableStringify({ value })}`;
    } else if (key === 'highlight') {
      if (typeof value !== 'string') return undefined;
      serialized = `highlight:${stableStringify({ color: value })}`;
    } else if (key === 'rPrChange') {
      serialized = `rPrChange:${stableStringify({ changes: value })}`;
    } else if (key === 'directionScopes') {
      serialized = `directionScopes:${stableStringify({ scopes: value })}`;
    } else {
      const fields = Object.hasOwn(MARKS_KEY_FIELDS, key) ? MARKS_KEY_FIELDS[key] : undefined;
      const object = asObject(value);
      const encoded = fields && object
        ? JSON.stringify(Object.fromEntries([
          ...fields.map(field => [field, object[field] ?? null] as const),
          ...Object.entries(object).filter(([field]) => !fields.includes(field)),
        ]))
        : stableStringify(value);
      if (encoded === undefined) return undefined;
      serialized = `${key}:${encoded}`;
    }
    if (serialized.includes('|')) return undefined;
    parts.push(serialized);
  }
  parts.sort();
  const marksKey = parts.join('|');
  const live = Object.fromEntries(Object.entries(attrs).filter(([, value]) => value != null));
  return stableStringify(marksKeyToYrsAttrs(marksKey)) === stableStringifyWithout(live, NON_FORMATTING_ATTRS)
    ? marksKey : undefined;
}

const MARKS_KEY_FIELDS: Partial<Record<string, readonly string[]>> = {
  underline: ['style', 'color'],
  textColor: ['rgb', 'themeColor', 'themeTint', 'themeShade'],
  fontSize: ['size', 'sizeCs'],
  fontFamily: ['ascii', 'hAnsi', 'eastAsia', 'cs', 'asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'csTheme'],
  characterSpacing: ['spacing', 'position', 'scale', 'kerning'],
  typography: ['ligatures', 'contextualAlternates'],
};

/** Rebuilds the note number marks a run held; they occupy no story unit. */
function noteMarkContent(boundary: OriginalRunBoundary): RunContent[] | null {
  if (!boundary.noteMarks?.length) return null;
  return boundary.noteMarks.map((mark) => ({
    type: mark === 'endnote' ? 'endnoteRefMark' : 'footnoteRefMark',
  }));
}

/**
 * Rebuilds a run from its recorded boundary. Flow breaks occupy no story unit,
 * so without their recorded offsets an authored page break would not be saved.
 */
function boundaryContent(boundary: OriginalRunBoundary, formatting: TextFormatting): RunContent[] {
  const notes = noteMarkContent(boundary);
  if (notes) return notes;
  if (!boundary.breaks?.length) return runContentForText(boundary.text, formatting);
  const content: RunContent[] = [];
  let cursor = 0;
  for (const entry of boundary.breaks) {
    const at = Math.min(Math.max(entry.offset, cursor), boundary.text.length);
    if (at > cursor) {
      content.push(...runContentForText(boundary.text.slice(cursor, at), formatting));
    }
    content.push({ type: 'break', breakType: entry.type });
    cursor = at;
  }
  if (cursor < boundary.text.length) {
    content.push(...runContentForText(boundary.text.slice(cursor), formatting));
  }
  return content;
}

function trackedBreakContent(
  breakType: BlockBreakKind,
  revisions: readonly BreakRevision[] | undefined
): ParagraphContent {
  let node: ParagraphContent = { type: 'run', content: [{ type: 'break', breakType }] };
  if (!revisions?.length) return node;
  for (let index = revisions.length - 1; index >= 0; index -= 1) {
    const revision = revisions[index]!;
    node = {
      type: revision.type,
      info: revision.info,
      content: [node as TrackedWrapper['content'][number]],
    } as TrackedWrapper;
  }
  return node;
}

function coalesceTrackedContent(content: ParagraphContent[]): ParagraphContent[] {
  const result: ParagraphContent[] = [];
  for (const item of content) {
    const previous = result[result.length - 1];
    if (
      isTrackedWrapper(previous) &&
      isTrackedWrapper(item) &&
      previous.type === item.type &&
      sameRevision(previous.info, item.info)
    ) {
      const merged = [...previous.content];
      const last = merged.at(-1);
      const first = item.content[0];
      if (last?.type === 'deletion' && first?.type === 'deletion' && sameRevision(last.info, first.info)) {
        merged[merged.length - 1] = { ...last, content: [...last.content, ...first.content] };
        merged.push(...item.content.slice(1));
      } else {
        merged.push(...item.content);
      }
      result[result.length - 1] = { ...previous, content: merged } as TrackedWrapper;
    } else {
      result.push(item);
    }
  }
  return result;
}

function isFlowBreak(entry: RunContent): entry is Extract<RunContent, { type: 'break' }> & { breakType: BlockBreakKind } {
  return entry.type === 'break' && (entry.breakType === 'page' || entry.breakType === 'column');
}

/** The live text a node projects to, one character per story unit; null when its width is not known. */
function storyText(node: ParagraphContent): string | null {
  const joined = (parts: (string | null)[]): string | null => parts.includes(null) ? null : parts.join('');
  switch (node.type) {
    case 'run':
      return joined(node.content.map(runEntryText));
    case 'hyperlink':
      return joined((node.structuredChildren ?? node.children).map((child) =>
        child.type !== 'run' || child.content.some(isFlowBreak) ? null : storyText(child)));
    case 'insertion':
    case 'deletion':
    case 'moveFrom':
    case 'moveTo':
      return joined((node.content as ParagraphContent[]).map(storyText));
    case 'complexField':
      return paragraphContentLength(node) === 1 ? '\uFFFC' : null;
    case 'rawXml':
      return '\uFFFC'.repeat(baseRawInlineUnits(node));
    default:
      return '\uFFFC'.repeat(paragraphContentLength(node));
  }
}

function runEntryText(entry: RunContent): string | null {
  if (entry.type === 'text') return entry.text;
  if (entry.type === 'softHyphen') return '\u00ad';
  if (entry.type === 'noBreakHyphen') return '\u2011';
  if (entry.type === 'instrText' || entry.type === 'symbol') return null;
  return '\uFFFC'.repeat(runContentLength(entry));
}

/** The breaks `paragraph` was opened with; undefined when it has none or its units are not known. */
function openedBreaks(paragraph: Paragraph | undefined): OpenedBreaks | undefined {
  const recorded = paragraph && projectedBlocks.get(paragraph)?.opened;
  if (recorded) return recorded;
  const holds = (child: ParagraphContent): boolean => child.type === 'run' ? child.content.some(isFlowBreak)
    : child.type === 'hyperlink' ? child.children.some((entry) => entry.type === 'run' && holds(entry))
      : (isTrackedWrapper(child) || child.type === 'inlineSdt') && (child.content as ParagraphContent[]).some(holds);
  if (!paragraph?.content.some(holds)) return undefined;
  const top: OpenedText = { text: '' };
  let known = true;
  const breaks: OpenedBreaks['breaks'] = [];
  const changes: (BreakHolder & { type: 'change' })[] = [];
  const append = (into: OpenedText, units: string | null): void => {
    known &&= units !== null;
    into.text += units ?? '';
  };
  const read = (child: ParagraphContent, into: OpenedText, holders: BreakHolder[]): void => {
    const changed = holders.some(({ type }) => type === 'change');
    const from = into.text.length;
    const first = breaks.length;
    if (child.type === 'run') {
      for (const entry of child.content) {
        if (isFlowBreak(entry)) breaks.push({
          offset: top.text.length, type: entry.breakType,
          holders: holders.map((holder) => holder.type === 'control' && holder.content === into ? { ...holder, offset: into.text.length } : holder),
        });
        append(into, runEntryText(entry));
      }
    } else if (child.type === 'hyperlink') {
      for (const { child: entry, shown } of linkUnits(child)) {
        if (entry.type === 'run' && !shown) read(entry, into, [...holders, { type: 'link', link: child }]);
        else append(into, '\uFFFC'.repeat(shown ? 1 : linkChildLength(entry)));
      }
    } else if (child.type === 'inlineSdt') {
      const content: OpenedText = { text: '' };
      for (const entry of child.content as ParagraphContent[]) read(entry, content, [
        ...holders.map((holder) => holder.type === 'control' && holder.content === into ? { ...holder, offset: from } : holder),
        { type: 'control', content, offset: 0 },
      ]);
      append(into, '\uFFFC');
    } else if (isTrackedWrapper(child)) {
      const holder: BreakHolder & { type: 'change' } = { type: 'change', change: { type: child.type, info: child.info }, from, to: from };
      if (into === top) changes.push(holder);
      for (const entry of child.content as ParagraphContent[]) read(entry, into, [...holders, holder]);
      holder.to = into.text.length;
      // Without a unit of the move nothing tells which side of its range marks the break is on.
      known &&= breaks.length === first || from < holder.to || child.type === 'insertion' || child.type === 'deletion';
    } else if (changed && isField(child)) append(into, fieldsInChanges || into !== top ? '\uFFFC' : '');
    else {
      known &&= flowTokens([child]).every((token) => token === 'visible');
      append(into, storyText(child));
    }
    if (changed && (child.type === 'hyperlink' || child.type === 'inlineSdt')) {
      for (const entry of breaks.slice(first)) {
        entry.unseen = into === top ? { from, to: into.text.length } : { from: top.text.length, to: top.text.length + 1 };
      }
    }
  };
  for (const child of paragraph.content) read(child, top, []);
  // A break alone in its part of a change goes with the text the change holds elsewhere in the paragraph.
  for (const alone of changes.filter(({ from, to }) => from === to)) {
    const rest = changes.find(({ change, from, to }) =>
      from < to && change.type === alone.change.type && sameRevision(change.info, alone.change.info));
    if (rest) Object.assign(alone, { from: rest.from, to: rest.to });
  }
  // A link with more than text in it gives ordinary breaks no sure place.
  if (breaks.every(({ holders }) => holders.length === 0) && paragraph.content.some((child) => child.type === 'hyperlink' && storyText(child) === null)) return undefined;
  return known && breaks.length > 0 ? { text: top.text, breaks } : undefined;
}

/** Whether `change` is around the units `beside` of `content`. A break alone in its change has no such unit, and stays in it. */
function changeStands(content: readonly ParagraphContent[], change: BreakRevision, beside: readonly number[]): boolean {
  const around = (nodes: readonly ParagraphContent[], unit: number): boolean => {
    let start = 0;
    for (const child of nodes) {
      const end = start + paragraphContentLength(child);
      if (unit < end) return isTrackedWrapper(child) && (child.type === change.type && sameRevision(child.info, change.info) ||
        around(child.content as ParagraphContent[], unit - start));
      start = end;
    }
    return false;
  };
  return beside.every((unit) => around(content, unit));
}

/** `content` of a control with a break of it at its opened place, in `holders` as far as they still stand; null when it cannot be split there. */
function withControlBreak(
  content: readonly ParagraphContent[], type: BlockBreakKind, { content: { text }, offset }: BreakHolder & { type: 'control' }, holders: readonly BreakHolder[]
): ParagraphContent[] | null {
  const live = content.map((child) => storyText(child) ?? '\uFFFC'.repeat(paragraphContentLength(child))).join('');
  const alignment = textAlignment(text, live, true);
  const now = (at: number) => mapRecordedOffset(at, text, live, alignment);
  const at = now(offset);
  const next = holders.findIndex((holder) => holder.type === 'control');
  // A shared story still holds a break whose change was resolved with all its text.
  if (!fieldsInChanges && holders.slice(0, next < 0 ? undefined : next).some((holder) =>
    holder.type === 'change' && holder.from < holder.to && now(holder.from) >= now(holder.to))) return null;
  return withBreakAt(content, at, type, holders.filter((holder, index) => {
    if (holder.type !== 'change' || (next >= 0 && index > next) || holder.from === holder.to) return true;
    const [from, to] = [now(holder.from), now(holder.to)];
    const beside = next >= 0 ? [at] : [...(at > from ? [at - 1] : []), ...(at < to ? [at] : [])];
    return from < to && changeStands(content, holder.change, beside);
  }));
}

/** `content` with a break `at` story units in, inside `holders`; null inside content that cannot be split. */
function withBreakAt(
  content: readonly ParagraphContent[], at: number, type: BlockBreakKind, holders: readonly BreakHolder[]
): ParagraphContent[] | null {
  const holder = holders[0];
  const control = holders.findIndex((entry) => entry.type === 'control');
  let start = 0;
  for (const [index, child] of content.entries()) {
    const end = start + paragraphContentLength(child);
    let held: ParagraphContent | null | undefined;
    if (start <= at && (control < 0 ? at <= end : at < end)) {
      if (isTrackedWrapper(child)) {
        const own = holder?.type === 'change' && child.type === holder.change.type && sameRevision(child.info, holder.change.info);
        if (own || control >= 0) {
          const nested = withBreakAt(child.content as ParagraphContent[], at - start, type, own ? holders.slice(1) : holders);
          held = nested && { ...child, content: nested } as TrackedWrapper;
        }
      } else if (control >= 0) {
        const nested = child.type === 'inlineSdt'
          ? withControlBreak(child.content as ParagraphContent[], type, holders[control] as BreakHolder & { type: 'control' }, holders.slice(control + 1))
          : null;
        held = nested && { ...child, content: nested } as InlineSdt;
      } else if (holder?.type === 'link' && child.type === 'hyperlink' && hyperlinkTarget(child) === hyperlinkTarget(holder.link)) {
        const parts = splitItems<HyperlinkContent>(child.structuredChildren ?? child.children, at - start, linkChildLength,
          (entry, offset) => entry.type === 'run' ? splitContent(entry, offset) as Split<Run> | null : null);
        held = parts && linkPart(child, [...parts[0], { type: 'run', content: [{ type: 'break', breakType: type }] }, ...parts[1]]);
      }
    }
    if (held !== undefined) return held && [...content.slice(0, index), held, ...content.slice(index + 1)];
    start = end;
  }
  const parts = splitItems(content, at, paragraphContentLength, splitContent);
  return parts && parts[2] === at
    ? [...parts[0], trackedBreakContent(type, holders.flatMap((entry) => entry.type === 'change' ? [entry.change] : [])), ...parts[1]]
    : null;
}

/** `content` with its breaks at `places`, in each change while the units beside them are, or as it is when it cannot be split there. */
function withOpenedBreaks(
  content: ParagraphContent[], { units, breaks: places }: NonNullable<LiveParagraphBreaks['places']>
): ParagraphContent[] {
  if (content.reduce((sum, child) => sum + paragraphContentLength(child), 0) !== units) return content;
  let placed = content;
  for (const { at, type, holders } of [...places].reverse()) {
    const next = withBreakAt(placed, at, type, holders.filter((holder) =>
      holder.type !== 'change' || !holder.beside || changeStands(content, holder.change, holder.beside)));
    if (!next) return content;
    placed = next;
  }
  return placed;
}

function sourceBreakBoundaries(paragraph: Paragraph | undefined): OriginalRunBoundary[] {
  const memo = paragraph && projectedBlocks.get(paragraph);
  // `openedBreaks` places the breaks of a line opened with one in a change, not what an earlier save left of them.
  if (memo?.sourceRuns || memo?.opened) return memo.sourceRuns ?? [];
  const boundaries: OriginalRunBoundary[] = [];
  for (const child of paragraph?.content ?? []) {
    if (child.type !== 'run') {
      if (child.type === 'rawXml') {
        if (baseRawInlineUnits(child) > 0) boundaries.push({ text: '\uFFFC', formatsRun: false });
        continue;
      }
      if (
        child.type === 'commentRangeStart' || child.type === 'commentRangeEnd' ||
        child.type === 'bookmarkStart' || child.type === 'bookmarkEnd' ||
        child.type === 'moveFromRangeStart' || child.type === 'moveFromRangeEnd' ||
        child.type === 'moveToRangeStart' || child.type === 'moveToRangeEnd'
      ) continue;
      const span = inlineSpanText(child);
      if (span === null) return [];
      boundaries.push({ text: span, inline: true });
      continue;
    }
    let text = '';
    const breaks: NonNullable<OriginalRunBoundary['breaks']> = [];
    for (const entry of child.content) {
      if (entry.type === 'text') text += entry.text;
      else if (entry.type === 'commentReference') text += '\uFFFC';
      else if (entry.type === 'break' && (entry.breakType === 'page' || entry.breakType === 'column')) {
        breaks.push({ offset: text.length, type: entry.breakType });
      } else return [];
    }
    boundaries.push({ text, breaks });
  }
  return boundaries;
}

function isField(content: { type: string }): content is SimpleField | ComplexField {
  return content.type === 'simpleField' || content.type === 'complexField';
}

function inlineSpanText(child: ParagraphContent): string | null {
  switch (child.type) {
    case 'simpleField':
    case 'inlineSdt':
    case 'mathEquation':
      return '￼';
    case 'complexField': {
      const lengths = projectedFieldLengths.get(child);
      if (lengths && lengths.live > 1) return null;
      return [...(child.structuredCode?.inline ?? []), ...(child.structuredResult?.inline ?? [])]
        .some((nested) => nested.type === 'hyperlink' || nested.type === 'simpleField')
        ? null
        : '￼';
    }
    case 'hyperlink':
      return plainRunsText(child.structuredChildren ?? child.children);
    case 'insertion':
    case 'deletion':
    case 'moveFrom':
    case 'moveTo': {
      const spans = child.content.map(nested => isField(nested) ? '￼' : plainRunsText([nested]));
      return spans.includes(null) ? null : spans.join('');
    }
    default:
      return null;
  }
}

function plainRunsText(children: readonly unknown[]): string | null {
  let text = '';
  for (const child of children as ParagraphContent[]) {
    if (child.type !== 'run') return null;
    for (const entry of child.content) {
      if (entry.type !== 'text') return null;
      text += entry.text;
    }
  }
  return text;
}

/**
 * The content a recorded boundary stands for when its breaks are classified. A kept inline
 * element's unit takes no flow token, as its live embed takes none.
 */
function boundarySource(boundary: OriginalRunBoundary): ParagraphContent {
  return boundary.formatsRun === false
    ? { type: 'rawXml', xml: '' }
    : { type: 'run', content: boundaryContent(boundary, {}) };
}

function liveRunBoundaries(
  boundaries: OriginalRunBoundary[],
  live: LiveParagraphBreaks
): OriginalRunBoundary[] {
  const count = boundaries.reduce((sum, boundary) =>
    sum + (noteMarkContent(boundary) ? 0 : (boundary.breaks?.length ?? 0)), 0);
  if (count === 0) return boundaries;
  const source = boundaries.map(boundarySource);
  const hoisted = count - trailingBlockBreaks({ type: 'paragraph', content: source }).length;
  const visible = flowTokens(source).includes('visible');
  let index = 0;
  let leading = 0;
  let trailing = 0;
  return boundaries.map(boundary => {
    if (!boundary.breaks?.length || noteMarkContent(boundary)) return boundary;
    const breaks = boundary.breaks.filter(entry => {
      const before = index++ < hoisted;
      if (before && visible && entry.type === 'page') return live.leadingPage;
      if (before) {
        if (entry.type !== live.leading[leading]) return false;
        leading += 1;
      } else {
        if (entry.type !== live.trailing[trailing]) return false;
        trailing += 1;
      }
      return true;
    });
    return breaks.length === boundary.breaks.length ? boundary : { ...boundary, breaks };
  });
}

function paragraphBreaksAreLive(content: ParagraphContent[], live: LiveParagraphBreaks): boolean {
  const paragraph: Paragraph = { type: 'paragraph', content };
  const tokens = flowTokens(content);
  return (!(tokens[0] === 'page' && tokens.includes('visible')) || live.leadingPage) &&
    leadingBlockBreaks(paragraph).every((kind, index) => kind === live.leading[index]) &&
    trailingBlockBreaks(paragraph).every((kind, index) => kind === live.trailing[index]);
}

/**
 * Writes the leading page break the live paragraph holds first wherever its recorded place was
 * not kept. The story's own break embeds around the paragraph reach the save without it.
 */
function withLiveLeadingPage(content: ParagraphContent[], live: LiveParagraphBreaks): ParagraphContent[] {
  return live.leadingPage && flowTokens(content)[0] !== 'page'
    ? [{ type: 'run', content: [{ type: 'break', breakType: 'page' }] }, ...content]
    : content;
}

function holdsFieldInChange(content: readonly ParagraphContent[]): boolean {
  return content.some(child => isTrackedWrapper(child) ? (child.content as ParagraphContent[]).some(isField)
    : child.type === 'inlineSdt' && holdsFieldInChange(child.content as ParagraphContent[]));
}

/**
 * Whether a line with a field in a change keeps the break it began with. One outside every change
 * stays whatever becomes of them. One in a change stays in a line that lost all it showed while
 * that change still stands or where it held nothing but breaks. Word cuts one change into several
 * at a bookmark, so those of one author and time count as one, and without a time those of one
 * number. One of them can stand elsewhere when the others are resolved.
 */
function leavesItsBreak(source: Paragraph | undefined, content: readonly ParagraphContent[], stands: (revisionId: string) => boolean): boolean {
  const opening = source?.content.find(child => flowTokens([child]).length > 0);
  if (!source || !opening || !holdsFieldInChange(source.content)) return false;
  const tokens = flowTokens(content);
  if (opening.type === 'run') return !tokens.includes('page');
  if (tokens.length > 0) return false;
  if (!isTrackedWrapper(opening)) return opening.type === 'hyperlink' && seededLength(opening) === 0;
  const ofOne = (child: ParagraphContent) => isTrackedWrapper(child) && child.type === opening.type &&
    child.info.author === opening.info.author && child.info.date === opening.info.date &&
    (!!opening.info.date || child.info.id === opening.info.id);
  return content.some(ofOne) || stands(String(opening.info.id)) || source.content.filter(ofOne).every(change => seededLength(change) === 0);
}

function holdsKeptWordInline(content: readonly ParagraphContent[]): boolean {
  return content.some(child =>
    child.type === 'rawXml' ? KEPT_WORD_INLINE.test(child.xml)
      : child.type === 'hyperlink' ? holdsKeptWordInline(child.children as ParagraphContent[])
        : false
  );
}

function restoreRecordedBreaks(
  content: ParagraphContent[],
  items: InlineItem[],
  boundaries: OriginalRunBoundary[],
  liveBreaks: LiveParagraphBreaks
): ParagraphContent[] {
  const breaks: { offset: number; type: BlockBreakKind }[] = [];
  let start = 0;
  for (const boundary of boundaries) {
    let cursor = 0;
    for (const entry of noteMarkContent(boundary) ? [] : (boundary.breaks ?? [])) {
      cursor = Math.min(Math.max(entry.offset, cursor), boundary.text.length);
      breaks.push({ offset: start + cursor, type: entry.type });
    }
    start += boundary.text.length;
  }
  if (breaks.length === 0) return content;
  const source = boundaries.map(boundarySource);
  const trailing = trailingBlockBreaks({ type: 'paragraph', content: source });
  const hoisted = breaks.length - trailing.length;
  const visible = flowTokens(source).includes('visible');
  const kept = breaks.filter(
    (entry, index) => index >= hoisted || (visible && entry.type === 'page') || entry.offset > 0
  );
  const recorded = boundaries.map((boundary) => boundary.text).join('');
  const live = items
    .map((item) => (item.kind === 'text' ? item.text : isBlockBreak(item) ? '' : '\uFFFC'))
    .join('');
  const alignment = textAlignment(recorded, live, true);
  const length = content.reduce((sum, child) => sum + paragraphContentLength(child), 0);
  // A break that closed its line stands behind what is typed at the end of it.
  const closes = kept.map(({ offset }, index) =>
    visible && offset === recorded.length && index >= kept.length - trailing.length);
  if (
    boundaries.some((boundary) => boundary.inline) &&
    !breakPlacesAreCertain(kept.filter((_, index) => !closes[index]).map(({ offset }) => offset), recorded, live, content, alignment, length)
  ) {
    return content;
  }
  const placed = insertBoundaries(
    content,
    kept.map(({ offset }, id) => {
      const mapped = closes[id] ? length : mapRecordedOffset(offset, recorded, live, alignment);
      return { id, kind: 'start', offset: Math.min(Math.max(mapped, 0), length) };
    }),
    (boundary) => ({ type: 'run', content: [{ type: 'break', breakType: kept[boundary.id]!.type }] })
  );
  const placedTrailing = trailingBlockBreaks({ type: 'paragraph', content: placed });
  return placedTrailing.length === trailing.length &&
    placedTrailing.every((kind, index) => kind === trailing[index]) &&
    paragraphBreaksAreLive(placed, liveBreaks)
    ? placed
    : content;
}

interface TextAlignment {
  prefix: number;
  suffix: number;
}

function textAlignment(recorded: string, live: string, prefixFirst: boolean): TextAlignment {
  const shared = Math.min(recorded.length, live.length);
  const same = (index: number, fromEnd: boolean): boolean =>
    fromEnd
      ? recorded[recorded.length - 1 - index] === live[live.length - 1 - index]
      : recorded[index] === live[index];
  let prefix = 0;
  let suffix = 0;
  if (prefixFirst) {
    while (prefix < shared && same(prefix, false)) prefix += 1;
    while (suffix < shared - prefix && same(suffix, true)) suffix += 1;
  } else {
    while (suffix < shared && same(suffix, true)) suffix += 1;
    while (prefix < shared - suffix && same(prefix, false)) prefix += 1;
  }
  return { prefix, suffix };
}

function mapRecordedOffset(
  offset: number,
  recorded: string,
  live: string,
  { prefix, suffix }: TextAlignment
): number {
  return offset <= prefix
    ? offset
    : offset >= recorded.length - suffix
      ? offset + live.length - recorded.length
      : Math.min(offset, live.length - suffix);
}

function atChildBoundaries(content: ParagraphContent[], offsets: number[]): boolean {
  let index = 0;
  let start = 0;
  for (const child of content) {
    const end = start + paragraphContentLength(child);
    while (index < offsets.length && offsets[index]! <= start) index += 1;
    if (index < offsets.length && offsets[index]! < end) {
      if (child.type !== 'run') return false;
      let at = start;
      for (const entry of child.content) {
        const next = at + runContentLength(entry);
        while (index < offsets.length && offsets[index]! <= at) index += 1;
        if (entry.type !== 'text' && index < offsets.length && offsets[index]! < next) return false;
        at = next;
      }
    }
    start = end;
  }
  return true;
}

function breakPlacesAreCertain(
  offsets: number[],
  recorded: string,
  live: string,
  content: ParagraphContent[],
  first: TextAlignment,
  length: number
): boolean {
  if (length !== live.length) return false;
  const last = textAlignment(recorded, live, false);
  const inside = (offset: number, { prefix, suffix }: TextAlignment): boolean =>
    prefix < offset && offset < recorded.length - suffix;
  const mapped: number[] = [];
  for (const offset of offsets) {
    if (inside(offset, first) || inside(offset, last)) return false;
    const place = mapRecordedOffset(offset, recorded, live, first);
    if (place !== mapRecordedOffset(offset, recorded, live, last)) return false;
    mapped.push(place);
  }
  return atChildBoundaries(content, mapped.sort((left, right) => left - right));
}

function restoreOriginalRuns(
  content: ParagraphContent[],
  items: InlineItem[],
  boundaries: OriginalRunBoundary[] | undefined,
  baseParagraph: Paragraph | undefined,
  liveBreaks: LiveParagraphBreaks
): ParagraphContent[] {
  const { places } = liveBreaks;
  const placed = places ? withOpenedBreaks(content, places) : content;
  if (places?.partial) content = placed;
  const known = placed !== content && paragraphBreaksAreLive(placed, liveBreaks) &&
    trailingBlockBreaks({ type: 'paragraph', content: placed }).length === liveBreaks.trailing.length;
  if (known && !places?.ordinary) return placed;
  // Letters can match by chance, units cannot. Letters count where the units leave the side of new text open.
  const restoreBreaks = (recorded: OriginalRunBoundary[]): ParagraphContent[] => {
    const restored = known && places?.ordinary?.clear ? placed : restoreRecordedBreaks(content, items, recorded, liveBreaks);
    return known && restored === content ? placed : restored;
  };
  if (!boundaries?.length) return restoreBreaks(liveRunBoundaries(sourceBreakBoundaries(baseParagraph), liveBreaks));
  const recorded = liveRunBoundaries(boundaries, liveBreaks);
  const fallback = (): ParagraphContent[] => restoreBreaks(recorded);
  if (
    !content.every(
      (child) => child.type === 'run' && child.content.every((entry) => entry.type === 'text')
    ) ||
    items.some((item) => item.kind !== 'text' || item.attributes.hyperlink) ||
    recorded.some((boundary) => boundary.noteMarks?.length && boundary.text.length > 0)
  ) {
    return fallback();
  }
  const fullText = items.map((item) => (item.kind === 'text' ? item.text : '')).join('');
  if (fullText !== recorded.map((boundary) => boundary.text).join('')) return fallback();

  let itemIndex = 0;
  let itemOffset = 0;
  const restoredAttrs: Attrs[] = [];
  for (const boundary of recorded) {
    const expected = marksKeyToYrsAttrs(boundary.marksKey);
    if (!expected) return fallback();
    restoredAttrs.push(expected);
    let remaining = boundary.text.length;
    while (remaining > 0) {
      const item = items[itemIndex];
      if (item?.kind !== 'text') return fallback();
      if (stableStringifyWithout(item.attributes, NON_FORMATTING_ATTRS) !== stableStringify(expected)) {
        return fallback();
      }
      const available = item.text.length - itemOffset;
      const consumed = Math.min(remaining, available);
      remaining -= consumed;
      itemOffset += consumed;
      if (itemOffset === item.text.length) {
        itemIndex += 1;
        itemOffset = 0;
      }
    }
  }

  if (itemIndex !== items.length || itemOffset !== 0) return fallback();

  const source = baseParagraph ? sourceRuns(baseParagraph.content) : [];
  const sourceMatches = source.length === recorded.length && source.every((run, index) => run.text === recorded[index]!.text);
  const restored = recorded.map((boundary, index) => {
    const run: Run = {
      type: 'run',
      content: boundaryContent(boundary, attrsToTextFormatting(restoredAttrs[index])),
      ...directionScopes(restoredAttrs[index]),
    };
    const formatting = sourceMatches ? {
      ...boundary.formatting,
      fontFamily: source[index]!.formatting?.fontFamily,
      language: source[index]!.formatting?.language,
    } : boundary.formatting;
    if (formatting && Object.keys(formatting).length > 0) run.formatting = formatting;
    if (boundary.propertyChanges?.length) run.propertyChanges = boundary.propertyChanges;
    return run;
  });
  return paragraphBreaksAreLive(restored, liveBreaks) ? restored : content;
}

/** The character a symbol seeds as. */
function symbolText(char: string): string {
  const codePoint = Number.parseInt(char, 16);
  return codePoint >= 0 && codePoint <= 0x10ffff ? String.fromCodePoint(codePoint) : '';
}

/** The story units a run entry projects from: one per UTF-16 unit of text, one per inline embed. */
function runContentLength(content: RunContent): number {
  if (content.type === 'text') return content.text.length;
  if (content.type === 'symbol') return symbolText(content.char).length;
  if (
    content.type === 'tab' ||
    content.type === 'softHyphen' ||
    content.type === 'noBreakHyphen' ||
    content.type === 'footnoteRef' ||
    content.type === 'endnoteRef' ||
    content.type === 'horizontalRule' ||
    content.type === 'commentReference' ||
    content.type === 'drawing' ||
    content.type === 'shape' ||
    content.type === 'chart' ||
    content.type === 'opaqueDrawing' ||
    (content.type === 'break' &&
      (content.breakType === undefined || content.breakType === 'textWrapping'))
  ) {
    return 1;
  }
  return 0;
}

function runTextLength(run: Run): number {
  return run.content.reduce((length, content) => length + runContentLength(content), 0);
}

/** The story units a hyperlink child spans: its text, or one for a field or an equation. */
function linkChildLength(child: HyperlinkContent): number {
  if (child.type === 'run') return runTextLength(child);
  return child.type === 'simpleField' ||
    child.type === 'complexField' ||
    child.type === 'inlineSdt' ||
    child.type === 'mathEquation'
    ? 1
    : 0;
}

/** The children of a hyperlink, with the runs of a page reference that seed as one unit as one entry. */
function linkUnits(link: Hyperlink): { child: HyperlinkContent; shown?: Run }[] {
  const children = link.structuredChildren ?? link.children;
  let covered = 0;
  return children.flatMap((child, index) => {
    if (index < covered) return [];
    const reference = linkedPageReference(children, index);
    if (!reference) return [{ child }];
    covered = index + reference.runs;
    return [{ child, shown: reference.shown }];
  });
}

/**
 * The story units projected content spans. Fields, controls and equations
 * are one embed each, with projected complex field children seeded ahead of it.
 */
function paragraphContentLength(content: ParagraphContent): number {
  switch (content.type) {
    case 'run':
      return runTextLength(content);
    case 'hyperlink':
      return linkUnits(content).reduce((sum, { child, shown }) => sum + (shown ? 1 : linkChildLength(child)), 0);
    case 'complexField': {
      const lengths = projectedFieldLengths.get(content);
      if (lengths) return lengths.live;
      return [
        ...(content.structuredCode?.inline ?? []),
        ...(content.structuredResult?.inline ?? []),
      ]
        .filter((child) => child.type === 'hyperlink' || child.type === 'simpleField')
        .reduce((sum, child) => sum + paragraphContentLength(child), 1);
    }
    case 'simpleField':
    case 'inlineSdt':
    case 'mathEquation':
      return 1;
    case 'insertion':
    case 'deletion':
    case 'moveFrom':
    case 'moveTo':
      return content.content.reduce((sum, child) => sum + paragraphContentLength(child), 0);
    case 'rawXml':
      return rawInlineEmbeds.has(content) ? 1 : 0;
    default:
      return 0;
  }
}

/** The story units content of the source was seeded as: a field inside a change is one embed. */
function seededLength(content: ParagraphContent): number {
  return isTrackedWrapper(content)
    ? content.content.reduce((sum, child) => sum + (isField(child) ? 1 : paragraphContentLength(child)), 0)
    : paragraphContentLength(content);
}

type Split<T> = [left: T | null, right: T | null, at: number];

/** Splits `items` `at` story units in and tells where it cut, or null when an item there cannot be split. */
function splitItems<T>(
  items: readonly T[],
  at: number,
  length: (item: T) => number,
  split: (item: T, at: number) => Split<T> | null
): [T[], T[], number] | null {
  const left: T[] = [];
  const right: T[] = [];
  let offset = 0;
  let cut = at;
  for (const item of items) {
    const width = length(item);
    if (offset >= at) right.push(item);
    else if (offset + width <= at) left.push(item);
    else {
      const parts = split(item, at - offset);
      if (!parts) return null;
      if (parts[0]) left.push(parts[0]);
      if (parts[1]) right.push(parts[1]);
      cut = offset + parts[2];
    }
    offset += width;
  }
  return [left, right, cut];
}

/** `at`, or the place in front of the emoji that it would cut: it has two units, and half of one cannot be saved. */
function besideEmoji(text: string, at: number): number {
  return text.codePointAt(at - 1)! > 0xffff ? at - 1 : at;
}

function splitRunContent(content: RunContent, at: number): Split<RunContent> | null {
  if (content.type !== 'text') return null;
  const place = besideEmoji(content.text, at);
  return [
    place > 0 ? { ...content, text: content.text.slice(0, place) } : null,
    { ...content, text: content.text.slice(place) },
    place,
  ];
}

/** One side of a split hyperlink, holding `children` in order. */
function linkPart(link: Hyperlink, children: HyperlinkContent[]): Hyperlink | null {
  if (children.length === 0) return null;
  const legacy = children.filter(
    (child): child is Hyperlink['children'][number] =>
      child.type === 'run' || child.type === 'bookmarkStart' || child.type === 'bookmarkEnd'
  );
  return link.structuredChildren
    ? { ...link, children: legacy, structuredChildren: children }
    : { ...link, children: legacy };
}

/**
 * Splits content `at` story units in: runs between their units, hyperlinks
 * and tracked changes into two halves. Null for content that holds no
 * position there, such as a field.
 */
function splitContent(content: ParagraphContent, at: number): Split<ParagraphContent> | null {
  if (content.type === 'run') {
    const parts = splitItems(content.content, at, runContentLength, splitRunContent);
    return parts && [
      parts[0].length > 0 ? { ...content, content: parts[0] } : null,
      parts[1].length > 0 ? { ...content, content: parts[1] } : null,
      parts[2],
    ];
  }
  if (content.type === 'hyperlink') {
    const children: readonly HyperlinkContent[] = content.structuredChildren ?? content.children;
    const parts = splitItems(children, at, linkChildLength, (child, offset) =>
      child.type === 'run' ? (splitContent(child, offset) as Split<Run> | null) : null
    );
    return parts && [linkPart(content, parts[0]), linkPart(content, parts[1]), parts[2]];
  }
  if (isTrackedWrapper(content)) {
    const parts = splitItems(
      content.content,
      at,
      paragraphContentLength,
      (child, offset) => splitContent(child, offset) as Split<TrackedWrapper['content'][number]> | null
    );
    return parts && [
      parts[0].length > 0 ? { ...content, content: parts[0] } : null,
      parts[1].length > 0 ? { ...content, content: parts[1] } : null,
      parts[2],
    ];
  }
  return null;
}

/**
 * Inserts zero-width markers at story offsets into paragraph content,
 * splitting runs, hyperlinks and tracked changes where one falls inside
 * them. Markers inside content that cannot be split go around it: starts
 * before, ends after.
 */
function insertBoundaries(
  content: ParagraphContent[],
  boundaries: CommentBoundary[],
  makeMarker: (boundary: CommentBoundary) => ParagraphContent = (boundary) =>
    boundary.kind === 'start'
      ? { type: 'commentRangeStart', id: boundary.id }
      : { type: 'commentRangeEnd', id: boundary.id }
): ParagraphContent[] {
  if (boundaries.length === 0) return content;
  const carets = new Set(
    boundaries
      .filter(
        (boundary) =>
          boundary.kind === 'end' &&
          boundaries.some(
            (other) =>
              other.kind === 'start' && other.id === boundary.id && other.offset === boundary.offset
          )
      )
      .map((boundary) => `${boundary.offset}:${boundary.id}`)
  );
  // At one offset: ranges closing, then carets opening and closing, then ranges opening.
  const rank = (boundary: CommentBoundary): number =>
    carets.has(`${boundary.offset}:${boundary.id}`) ? 1 : boundary.kind === 'end' ? 0 : 2;
  const sorted = [...boundaries].sort(
    (left, right) =>
      left.offset - right.offset ||
      rank(left) - rank(right) ||
      left.id - right.id ||
      (left.kind === right.kind ? 0 : left.kind === 'start' ? -1 : 1)
  );
  const result: ParagraphContent[] = [];
  let cursor = 0;
  let boundaryIndex = 0;
  const emit = (offset: number): void => {
    while (boundaryIndex < sorted.length && sorted[boundaryIndex].offset <= offset) {
      result.push(makeMarker(sorted[boundaryIndex++]));
    }
  };

  emit(0);
  for (const child of content) {
    const end = cursor + paragraphContentLength(child);
    let item: ParagraphContent | null = child;
    while (item && boundaryIndex < sorted.length && sorted[boundaryIndex].offset < end) {
      const offset = sorted[boundaryIndex].offset;
      const parts = splitContent(item, offset - cursor);
      if (!parts) break;
      if (parts[0]) result.push(parts[0]);
      cursor += parts[2];
      emit(offset);
      item = parts[1];
    }
    const inside: CommentBoundary[] = [];
    while (boundaryIndex < sorted.length && sorted[boundaryIndex].offset < end) {
      inside.push(sorted[boundaryIndex++]);
    }
    for (const boundary of inside) if (boundary.kind === 'start') result.push(makeMarker(boundary));
    if (item) result.push(item);
    for (const boundary of inside) if (boundary.kind === 'end') result.push(makeMarker(boundary));
    cursor = end;
    emit(cursor);
  }
  emit(Number.POSITIVE_INFINITY);
  return result;
}

/** What `item` holds of its own, and whether a place in it is one between its story units. */
function innerContent(item: ParagraphContent): { inner: readonly ParagraphContent[]; splits: boolean } {
  if (item.type === 'hyperlink') return { inner: (item.structuredChildren ?? item.children) as ParagraphContent[], splits: true };
  if (isTrackedWrapper(item)) return { inner: item.content as ParagraphContent[], splits: true };
  if (item.type === 'simpleField' || item.type === 'inlineSdt') return { inner: item.content as ParagraphContent[], splits: false };
  return { inner: item.type === 'complexField' ? [...item.fieldCode, ...item.fieldResult] : [], splits: false };
}

type FlowBreak = Extract<RunContent, { type: 'break' }>;

/** The page and column breaks of `content` in order, each with how many story units stand before it. @internal */
export function flowBreaks(content: readonly ParagraphContent[]): Array<{ entry: FlowBreak; at: number }> {
  const found: Array<{ entry: FlowBreak; at: number }> = [];
  let units = 0;
  for (const item of content) {
    if (item.type === 'run') {
      for (const entry of item.content) {
        if (isFlowBreak(entry)) found.push({ entry, at: units });
        units += runContentLength(entry);
      }
      continue;
    }
    const { inner, splits } = innerContent(item);
    for (const { entry, at } of flowBreaks(inner)) found.push({ entry, at: units + (splits ? at : 0) });
    units += paragraphContentLength(item);
  }
  return found;
}

type PlacedBreak = { kind: FlowBreak['breakType']; at: number };

/** `content` with `breaks` behind that many of its story units, inside the link or tracked change that holds both sides. */
function putFlowBreaks(content: readonly ParagraphContent[], breaks: readonly PlacedBreak[]): ParagraphContent[] {
  const around = new Set(breaks);
  let units = 0;
  const filled = content.map((item): ParagraphContent => {
    const from = units;
    units += paragraphContentLength(item);
    const { inner, splits } = innerContent(item);
    const inside = splits ? breaks.filter(({ at }) => at > from && at < units) : [];
    if (inside.length === 0) return item;
    for (const entry of inside) around.delete(entry);
    const held = putFlowBreaks(inner, inside.map(({ kind, at }) => ({ kind, at: at - from })));
    return item.type === 'hyperlink' ? linkPart(item, held as HyperlinkContent[])! : { ...item, content: held } as ParagraphContent;
  });
  const left = [...around];
  return insertBoundaries(
    filled,
    left.map(({ at }, id) => ({ id, kind: 'start', offset: at })),
    ({ id }) => ({ type: 'run', content: [{ type: 'break', breakType: left[id]!.kind }] })
  );
}

/** `content` without the breaks in `goes`, and with those of `comes` in their places. @internal */
export function withFlowBreaks(
  content: ParagraphContent[], goes: ReadonlySet<FlowBreak>, comes: readonly PlacedBreak[]
): ParagraphContent[] {
  const less = <T extends ParagraphContent>(items: readonly T[]) => items.flatMap((item): T[] => {
    if (!flowBreaks([item]).some(({ entry }) => goes.has(entry))) return [item];
    if (item.type === 'run') {
      const left = item.content.filter((entry) => !isFlowBreak(entry) || !goes.has(entry));
      return left.length > 0 ? [{ ...item, content: left }] : [];
    }
    if (item.type === 'hyperlink') {
      const link = linkPart(item, less((item.structuredChildren ?? item.children) as ParagraphContent[]) as HyperlinkContent[]);
      return link ? [link as T] : [];
    }
    if (item.type === 'complexField') return [{ ...item, fieldCode: less(item.fieldCode), fieldResult: less(item.fieldResult) }];
    return [{ ...item, content: less(innerContent(item).inner) } as T];
  });
  return putFlowBreaks(goes.size > 0 ? less(content) : content, comes);
}

function bookmarkBoundaries(properties: Attrs): BookmarkBoundary[] {
  if (!Array.isArray(properties.bookmarks)) return [];
  const result: CommentBoundary[] = [];
  for (const raw of properties.bookmarks) {
    const bookmark = asObject(raw);
    const id = asFiniteNumber(bookmark?.id);
    if (!bookmark || id === undefined) continue;
    const offset = asFiniteNumber(bookmark.offset) ?? 0;
    const metadata = {
      name: asString(bookmark.name),
      colFirst: asFiniteNumber(bookmark.colFirst),
      colLast: asFiniteNumber(bookmark.colLast),
    };
    if (bookmark.kind === 'start') result.push({ id, kind: 'start', offset, ...metadata });
    else if (bookmark.kind === 'end') result.push({ id, kind: 'end', offset, ...metadata });
    else {
      result.push({ id, kind: 'start', offset: 0, ...metadata });
      result.push({ id, kind: 'end', offset: Number.MAX_SAFE_INTEGER, ...metadata });
    }
  }
  return result;
}

/** Whether `key` holds the box an opaque drawing shows: a save writes the drawing's XML, never the box. */
const isShownBox = (record: Record<string, unknown>, key: string): boolean =>
  key === 'textBox' && record.type === 'opaqueDrawing';

/** The saved paragraphs nested in inline content, such as text-box paragraphs, in document order. */
function nestedParagraphs(value: unknown, found: Record<string, unknown>[] = []): Record<string, unknown>[] {
  if (Array.isArray(value)) {
    for (const item of value) nestedParagraphs(item, found);
  } else if (value !== null && typeof value === 'object') {
    const record = value as Record<string, unknown>;
    if (record.type === 'paragraph') found.push(record);
    for (const [key, child] of Object.entries(record)) if (!isShownBox(record, key)) nestedParagraphs(child, found);
  }
  return found;
}

/**
 * Gives nested paragraphs the source occurrences their base counterparts
 * carry, so a save applies IDs prepared for them; only when the paragraph
 * still holds the same number of nested paragraphs.
 */
function restoreNestedOrdinals(content: ParagraphContent[], base: readonly ParagraphContent[]): void {
  const sources = nestedParagraphs(base);
  if (!sources.some((paragraph) => typeof paragraph.sourceOrdinal === 'number')) return;
  const targets = nestedParagraphs(content);
  if (targets.length !== sources.length) return;
  targets.forEach((target, index) => {
    const ordinal = sources[index]!.sourceOrdinal;
    if (typeof ordinal === 'number') target.sourceOrdinal = ordinal;
  });
}

const KEPT_WORD_INLINE = /^\s*<(?:w:|mc:AlternateContent(?=[\s/>]))/;

const EMPTY_INLINE = /^\s*<[^\s/>]+(?:[^>"']|"[^"]*"|'[^']*')*?\/>\s*$/;

/** The story units a base paragraph's raw inline seeded as. */
function baseRawInlineUnits(raw: RawXml): number {
  return KEPT_WORD_INLINE.test(raw.xml) && !EMPTY_INLINE.test(raw.xml) ? 1 : 0;
}

/** Puts each foreign inline element of the base paragraph back at its offset: foreign markup seeds as nothing. */
function restoreForeignInlines(content: ParagraphContent[], base: Paragraph | undefined): ParagraphContent[] {
  if (!base) return content;
  const length = content.reduce((sum, child) => sum + paragraphContentLength(child), 0);
  const fields = content.filter((child): child is ComplexField => child.type === 'complexField');
  const hasProjectedFields = fields.some(field => projectedFieldLengths.has(field));
  const boundaries: CommentBoundary[] = [];
  let offset = 0;
  for (const [index, child] of base.content.entries()) {
    if (hasProjectedFields && child.type === 'complexField') {
      const match = fields.findIndex(field => field.instruction === child.instruction);
      const field = match < 0 ? undefined : fields.splice(match, 1)[0];
      offset += (field && projectedFieldLengths.get(field)?.seeded) ?? paragraphContentLength(child);
    } else if (child.type !== 'rawXml') {
      offset += seededLength(child);
    } else if (KEPT_WORD_INLINE.test(child.xml)) {
      offset += baseRawInlineUnits(child);
    } else {
      boundaries.push({ id: index, kind: 'start', offset: Math.min(offset, length) });
    }
  }
  return insertBoundaries(content, boundaries, (boundary) => base.content[boundary.id]!);
}

/** Gives each kept inline element written back from its embed the source occurrence its base counterpart carries. */
function restoreRawInlineOrdinals(content: ParagraphContent[], base: readonly ParagraphContent[]): void {
  const ordinals = new Map<string, number>();
  for (const child of base) {
    if (child.type === 'rawXml' && child.sourceOrdinal !== undefined && !ordinals.has(child.xml)) {
      ordinals.set(child.xml, child.sourceOrdinal);
    }
  }
  if (ordinals.size === 0) return;
  for (const child of content) {
    if (child.type !== 'rawXml') continue;
    const ordinal = ordinals.get(child.xml);
    if (ordinal !== undefined) child.sourceOrdinal = ordinal;
  }
}

function paragraphAttrs(properties: Attrs): ParagraphSaveAttrs {
  const attrs = { ...PARAGRAPH_ATTR_DEFAULTS, ...properties } as Attrs;
  attrs.styleId = properties.pStyle ?? null;
  attrs._sectionProperties = properties.sectPr ?? null;
  delete attrs.pStyle;
  delete attrs.sectPr;
  return attrs as ParagraphSaveAttrs;
}

/**
 * The runs of `content` with the story units each seeds as, and one boundary per other node: a
 * kept `w:` element holding content seeds one unit outside a hyperlink, as the seeds count it.
 */
function sourceRuns(content: readonly ParagraphContent[], intoFields = false, linked = false): OriginalRunBoundary[] {
  return content.flatMap((child): OriginalRunBoundary[] => {
    if (child.type === 'run') {
      return [{
        text: child.content.map((entry) => {
          if (entry.type === 'text') return entry.text;
          if (entry.type === 'symbol') return entry.char;
          if (entry.type === 'tab') return '\t';
          if (entry.type === 'softHyphen') return '\u00ad';
          if (entry.type === 'noBreakHyphen') return '\u2011';
          return '\ufffc'.repeat(runContentLength(entry));
        }).join(''),
        formatting: child.formatting,
      }];
    }
    if (child.type === 'hyperlink') {
      return linkUnits(child).flatMap(unit =>
        unit.shown ? [{ text: '\ufffc', formatting: unit.shown.formatting }]
          : isPlainLinkChild(unit.child) ? sourceRuns([unit.child], intoFields, true) : []);
    }
    if (isTrackedWrapper(child) || child.type === 'inlineSdt' || (intoFields && child.type === 'simpleField')) {
      return sourceRuns(child.content as ParagraphContent[], intoFields, linked);
    }
    const units = child.type === 'rawXml' && !linked ? baseRawInlineUnits(child) : paragraphContentLength(child);
    return [{ text: '\ufffc'.repeat(units) }];
  });
}

/** A midpoint of the shortest edit path, in UTF-16 units. */
function editMidpoint(original: string, current: string): [number, number] | null {
  const distanceLimit = Math.ceil((original.length + current.length) / 2);
  const offset = distanceLimit + 1;
  const forward = new Int32Array(2 * distanceLimit + 3).fill(-1);
  const backward = new Int32Array(forward.length).fill(-1);
  forward[offset + 1] = 0;
  backward[offset + 1] = 0;
  const delta = original.length - current.length;
  const odd = delta % 2 !== 0;
  let forwardStart = 0;
  let forwardEnd = 0;
  let backwardStart = 0;
  let backwardEnd = 0;
  for (let distance = 0; distance <= distanceLimit; distance += 1) {
    for (let diagonal = -distance + forwardStart; diagonal <= distance - forwardEnd; diagonal += 2) {
      const index = offset + diagonal;
      let x = diagonal === -distance ||
        (diagonal !== distance && forward[index - 1]! < forward[index + 1]!)
        ? forward[index + 1]! : forward[index - 1]! + 1;
      let y = x - diagonal;
      while (x < original.length && y < current.length && original[x] === current[y]) {
        x += 1;
        y += 1;
      }
      forward[index] = x;
      if (x > original.length) forwardEnd += 2;
      else if (y > current.length) forwardStart += 2;
      else if (odd && backward[offset + delta - diagonal]! >= 0 &&
        x >= original.length - backward[offset + delta - diagonal]!) return [x, y];
    }
    for (let diagonal = -distance + backwardStart; diagonal <= distance - backwardEnd; diagonal += 2) {
      const index = offset + diagonal;
      let x = diagonal === -distance ||
        (diagonal !== distance && backward[index - 1]! < backward[index + 1]!)
        ? backward[index + 1]! : backward[index - 1]! + 1;
      let y = x - diagonal;
      while (x < original.length && y < current.length &&
        original[original.length - x - 1] === current[current.length - y - 1]) {
        x += 1;
        y += 1;
      }
      backward[index] = x;
      if (x > original.length) backwardEnd += 2;
      else if (y > current.length) backwardStart += 2;
      else if (!odd && forward[offset + delta - diagonal]! >= 0 &&
        forward[offset + delta - diagonal]! >= original.length - x) {
        const start = forward[offset + delta - diagonal]!;
        return [start, start - delta + diagonal];
      }
    }
  }
  return null;
}

interface SourceTextMatch {
  original: number;
  current: number;
  length: number;
}

function sourceTextMatches(original: string, current: string): SourceTextMatch[] {
  const matches: SourceTextMatch[] = [];
  const visit = (before: string, after: string, sourceOffset: number, liveOffset: number): void => {
    let prefix = 0;
    while (prefix < Math.min(before.length, after.length) && before[prefix] === after[prefix]) prefix += 1;
    if (prefix > 0) matches.push({ original: sourceOffset, current: liveOffset, length: prefix });
    let suffix = 0;
    while (suffix < Math.min(before.length, after.length) - prefix &&
      before[before.length - suffix - 1] === after[after.length - suffix - 1]) suffix += 1;
    const oldMiddle = before.slice(prefix, before.length - suffix);
    const newMiddle = after.slice(prefix, after.length - suffix);
    if (oldMiddle.length > 0 && newMiddle.length > 0) {
      const split = editMidpoint(oldMiddle, newMiddle);
      if (split && (split[0] > 0 || split[1] > 0) &&
        (split[0] < oldMiddle.length || split[1] < newMiddle.length)) {
        visit(oldMiddle.slice(0, split[0]), newMiddle.slice(0, split[1]), sourceOffset + prefix, liveOffset + prefix);
        visit(oldMiddle.slice(split[0]), newMiddle.slice(split[1]), sourceOffset + prefix + split[0], liveOffset + prefix + split[1]);
      }
    }
    if (suffix > 0) matches.push({
      original: sourceOffset + before.length - suffix,
      current: liveOffset + after.length - suffix,
      length: suffix,
    });
  };
  visit(original, current, 0, 0);
  return matches;
}

function preserveSourceRunFormatting(
  items: InlineItem[], sources: OriginalRunBoundary[], coalesce = false
): InlineItem[] {
  if (sources.length === 0) {
    return items;
  }
  const original = sources.map((source) => source.text).join('');
  const current = items.map((item) => item.kind === 'text' ? item.text
    : item.embedKind === 'tab' ? '\t' : '\ufffc').join('');
  const matches = sourceTextMatches(original, current);
  const matched = (offset: number): number => {
    if (offset === 0) return 0;
    let sourceEnd = 0;
    let liveEnd = 0;
    for (const match of matches) {
      if (offset < match.original) return offset === sourceEnd ? liveEnd : match.current;
      if (offset <= match.original + match.length) return match.current + offset - match.original;
      sourceEnd = match.original + match.length;
      liveEnd = match.current + match.length;
    }
    return offset === sourceEnd ? liveEnd : current.length;
  };
  const mapped = (offset: number): number => besideEmoji(current, matched(offset));
  let sourceOffset = 0;
  const mappedSources = sources.map((source, index) => {
    const start = mapped(sourceOffset);
    sourceOffset += source.text.length;
    const end = index + 1 === sources.length ? current.length : mapped(sourceOffset);
    return {
      start, end, index, formatting: source.formatting,
      changed: current.slice(start, end) !== source.text,
    };
  });
  const spans = mappedSources.map((span, index) => {
    let previous = index - 1;
    while (previous >= 0) {
      const skipped = mappedSources[previous]!;
      if (skipped.end > skipped.start || !skipped.changed) break;
      previous--;
    }
    return { ...span, previous };
  }).filter((span) => span.end > span.start);
  let offset = 0;
  return items.flatMap((item): InlineItem[] => {
    const end = offset + (item.kind === 'text' ? item.text.length : 1);
    const slices: InlineItem[] = [];
    while (offset < end) {
      const span = spans.find((span) => span.start <= offset && offset < span.end);
      const next = Math.min(end, span?.end ?? end);
      const source = Object.fromEntries(SOURCE_RUN_PROPERTIES
        .filter((key) => span?.formatting?.[key] !== undefined)
        .map((key) => [key, span!.formatting![key]]));
      const attributes = { ...item.attributes, _sourceRunFormatting: source };
      slices.push(item.kind === 'text'
        ? {
          ...item, text: item.text.slice(item.text.length - (end - offset), item.text.length - (end - next)), attributes,
          ...(coalesce && span ? { sourceRun: {
            index: span.index, previous: span.previous, changed: span.changed,
          } } : {}),
        }
        : { ...item, attributes });
      offset = next;
    }
    return slices;
  });
}

function restoreLineBreaks(content: ParagraphContent[], base: Paragraph | undefined): void {
  if (!base) return;
  const source = paragraphChartRuns(base.content);
  const target = paragraphChartRuns(content);
  const text = (runs: Run[]) => sourceRuns(runs).map(run => run.text).join('');
  const matches = sourceTextMatches(text(source), text(target));
  const breaks = new Map<number, RunContent>();
  let offset = 0;
  for (const run of source) {
    for (const entry of run.content) {
      if (entry.type === 'break' && runContentLength(entry) === 1) {
        const match = matches.find(match => match.original <= offset && offset < match.original + match.length);
        if (match) breaks.set(match.current + offset - match.original, entry);
      }
      offset += runContentLength(entry);
    }
  }
  offset = 0;
  for (const run of target) {
    run.content = run.content.map(entry => {
      const original = breaks.get(offset);
      offset += runContentLength(entry);
      return entry.type === 'break' && runContentLength(entry) === 1 && original ? { ...original } : entry;
    });
  }
}

function paragraphFromStory(
  paraId: string,
  properties: Attrs,
  items: InlineItem[],
  commentBoundaries: CommentBoundary[],
  rawMarks: RawMarkBoundary[],
  baseParagraph: Paragraph | undefined,
  liveBreaks: LiveParagraphBreaks,
  recovery: ChartRecovery,
  format: RunFormatter,
  revisionIds?: RevisionIds,
  inherited?: ParagraphFormatting,
  stands: (revisionId: string) => boolean = () => false
): Paragraph {
  const attrs = paragraphAttrs(properties);
  if (baseParagraph && attrs._originalFormatting) {
    const original = attrs._originalFormatting;
    attrs._originalFormatting = {
      ...original,
      runProperties: original.runProperties || baseParagraph.formatting?.runProperties ? {
        ...original.runProperties,
        fontFamily: baseParagraph.formatting?.runProperties?.fontFamily,
        language: baseParagraph.formatting?.runProperties?.language,
      } : undefined,
    };
  }
  if (properties.language !== undefined) {
    const original = attrs._originalFormatting ?? {};
    attrs._originalFormatting = { ...original, runProperties: {
      ...original.runProperties,
      language: liveLanguage(original.runProperties?.language, properties.language),
    } };
  }
  const sources = baseParagraph ? sourceRuns(baseParagraph.content)
    : Array.isArray(attrs._originalRunBoundaries) ? attrs._originalRunBoundaries as OriginalRunBoundary[]
      : attrs._originalFormatting?.runProperties ? [{
        text: items.map(item => item.kind === 'text' ? item.text : '\ufffc').join(''),
        formatting: {
          fontFamily: attrs._originalFormatting.runProperties.fontFamily,
          language: attrs._originalFormatting.runProperties.language,
        },
      }] : [];
  const coalesce = !!baseParagraph && baseParagraph.content.every(child =>
    child.type === 'run' && child.content.every(entry => entry.type === 'text') && !child.propertyChanges?.length
  ) && items.every(item => item.kind === 'text' &&
    !item.attributes.hyperlink && !item.attributes.ins && !item.attributes.del && !item.attributes.rPrChange
  ) && sources.map(source => source.text).join('') !== items.map(item => item.kind === 'text' ? item.text : '').join('');
  let content = buildParagraphContent(preserveSourceRunFormatting(items, sources, coalesce), recovery, format, revisionIds);
  markResolvedFields(content, baseParagraph);
  content = restoreOriginalRuns(
    content,
    items,
    Array.isArray(attrs._originalRunBoundaries)
      ? (attrs._originalRunBoundaries as OriginalRunBoundary[])
      : undefined,
    baseParagraph,
    liveBreaks
  );
  const holdsKeptElement = rawMarks.length > 0 ||
    items.some(item => item.kind === 'embed' && item.embedKind === RAW_INLINE_KIND) ||
    (baseParagraph !== undefined && holdsKeptWordInline(baseParagraph.content));
  if (holdsKeptElement || leavesItsBreak(baseParagraph, content, stands)) content = withLiveLeadingPage(content, liveBreaks);
  restoreLineBreaks(content, baseParagraph);
  content = restoreForeignInlines(content, baseParagraph);
  content = insertBoundaries(content, rawMarks, (boundary) => ({
    type: 'rawXml',
    xml: (boundary as RawMarkBoundary).xml,
  }));
  if (baseParagraph) {
    restoreRawInlineOrdinals(content, baseParagraph.content);
    restoreNestedOrdinals(content, baseParagraph.content);
    restoreTextBoxBookmarks(content, baseParagraph.content);
  }
  content = insertBoundaries(content, commentBoundaries);

  const bookmarks = bookmarkBoundaries(properties).map((boundary) => ({
    ...boundary,
    offset:
      boundary.offset === Number.MAX_SAFE_INTEGER
        ? content.reduce((sum, child) => sum + paragraphContentLength(child), 0)
        : boundary.offset,
  }));
  if (bookmarks.length > 0) {
    content = insertBoundaries(content, bookmarks, (rawBoundary) => {
      const boundary = rawBoundary as BookmarkBoundary;
      return boundary.kind === 'start'
        ? {
            type: 'bookmarkStart',
            id: boundary.id,
            name: boundary.name || '',
            ...(boundary.colFirst !== undefined ? { colFirst: boundary.colFirst } : {}),
            ...(boundary.colLast !== undefined ? { colLast: boundary.colLast } : {}),
            position: { offset: boundary.offset },
          }
        : { type: 'bookmarkEnd', id: boundary.id, position: { offset: boundary.offset } };
    });
  }

  content = withPageReferenceRuns(content);

  const paragraph: Paragraph = {
    type: 'paragraph',
    paraId: paraId || undefined,
    textId: baseParagraph?.textId,
    ...(baseParagraph?.extraAttributes ? { extraAttributes: baseParagraph.extraAttributes } : {}),
    ...(baseParagraph?.paraIdAttribute ? { paraIdAttribute: baseParagraph.paraIdAttribute } : {}),
    formatting: paragraphAttrsToFormatting(attrs, inherited),
    content,
  };
  if (baseParagraph?.renderedPageBreakBefore) paragraph.renderedPageBreakBefore = true;

  const pPrIns = trackedInfo(properties.pPrIns, true);
  const pPrDel = trackedInfo(properties.pPrDel, true);
  if (pPrIns) paragraph.pPrIns = pPrIns;
  if (pPrDel) paragraph.pPrDel = pPrDel;
  if (Array.isArray(properties.pPrChange) && properties.pPrChange.length > 0) {
    paragraph.propertyChanges = propertyChanges(properties.pPrChange).map(withClearedTabStops) as Paragraph['propertyChanges'];
  }
  if (properties.sectPr) {
    paragraph.sectionProperties = properties.sectPr as Paragraph['sectionProperties'];
  } else if (properties.sectionBreakType) {
    paragraph.sectionProperties = {
      sectionStart: properties.sectionBreakType as NonNullable<
        Paragraph['sectionProperties']
      >['sectionStart'],
    };
  }
  return paragraph;
}

/**
 * Lifts a `w:tblBorders` back out of the per-cell edges seeding pushed down:
 * outer sides come from the cells owning the table's boundary, `insideH`/
 * `insideV` from an interior edge. Sides no cell authors stay absent.
 */
function inferTableBorders(rows: TableRow[]): TableBorders | undefined {
  const firstRow = rows[0]?.cells;
  const lastRow = rows[rows.length - 1]?.cells;
  const corner = firstRow?.[0]?.formatting?.borders;
  if (!firstRow || !lastRow || !corner) return undefined;
  const borders: TableBorders = {
    top: corner.top,
    left: corner.left,
    bottom: lastRow[0]?.formatting?.borders?.bottom,
    right: firstRow[firstRow.length - 1]?.formatting?.borders?.right,
    insideH: rows.length > 1 ? corner.bottom : undefined,
    insideV: firstRow.length > 1 ? corner.right : undefined,
  };
  const authored = Object.entries(borders).filter(([, value]) => value !== undefined);
  return authored.length > 0 ? (Object.fromEntries(authored) as TableBorders) : undefined;
}

function normalizeVMergeRuns(rows: TableRow[]): void {
  const columns = new Map<number, Array<{ rowIndex: number; cell: TableCell }>>();
  rows.forEach((row, rowIndex) => {
    let column = row.formatting?.gridBefore ?? 0;
    for (const cell of row.cells) {
      const start = column;
      column += cell.formatting?.gridSpan ?? 1;
      if (cell.formatting?.vMerge) {
        const entries = columns.get(start) ?? [];
        entries.push({ rowIndex, cell });
        columns.set(start, entries);
      }
    }
  });

  const clear = (cell: TableCell): void => {
    if (!cell.formatting) return;
    delete cell.formatting.vMerge;
    if (Object.keys(cell.formatting).length === 0) cell.formatting = undefined;
  };

  for (const entries of columns.values()) {
    let start: TableCell | null = null;
    let length = 0;
    let lastRow = -1;
    const close = (): void => {
      if (start && length < 2) clear(start);
      start = null;
      length = 0;
    };
    for (const entry of entries) {
      const marker = entry.cell.formatting?.vMerge;
      if (marker === 'restart') {
        close();
        start = entry.cell;
        length = 1;
        lastRow = entry.rowIndex;
      } else if (marker === 'continue') {
        if (start && entry.rowIndex === lastRow + 1) {
          length += 1;
          lastRow = entry.rowIndex;
        } else {
          close();
          clear(entry.cell);
        }
      }
    }
    close();
  }
}

function tableCellFromPayload(context: SaveContext, payload: TableCellPayload): TableCell {
  const attrs = context.cellAttrs(payload);
  const content =
    payload.story && context.storyIds.has(payload.story)
      ? context.storyToBlocks(payload.story)
      : [];
  const cell: TableCell = {
    type: 'tableCell',
    formatting: tableCellAttrsToFormatting(attrs),
    content,
  };
  const marker = attrs.cellMarker;
  if (marker) {
    const info = trackedInfo(marker.info, true) ?? { id: 0, author: 'Unknown' };
    if (marker.kind === 'ins') cell.structuralChange = { type: 'tableCellInsertion', info };
    else if (marker.kind === 'del') cell.structuralChange = { type: 'tableCellDeletion', info };
    else {
      cell.structuralChange = {
        type: 'tableCellMerge',
        info,
        ...(marker.vMerge ? { vMerge: marker.vMerge } : {}),
        ...(marker.vMergeOrig ? { vMergeOrig: marker.vMergeOrig } : {}),
      };
    }
  }
  if (Array.isArray(attrs.tcPrChange) && attrs.tcPrChange.length > 0) {
    cell.propertyChanges = attrs.tcPrChange;
  }
  return cell;
}

function tableFromPayload(context: SaveContext, payload: TablePayload): Table {
  const rowPayloads = Array.isArray(payload.rows) ? payload.rows : [];
  const occupied: boolean[][] = [];
  const anchors: Array<{
    row: number;
    col: number;
    rowspan: number;
    colspan: number;
    cell: TableCell;
    story?: string;
  }> = [];
  let totalColumns = 0;
  const untouched = new Set<string>();
  const crossed = new Set<string>();

  rowPayloads.forEach((row, rowIndex) => {
    let column = tableRowGrid(row.trPr).before;
    for (const cellPayload of Array.isArray(row.cells) ? row.cells : []) {
      while (occupied[rowIndex]?.[column]) column += 1;
      const tcPr = cellPayload.tcPr ?? {};
      const rowspan = asFiniteNumber(tcPr.rowspan) || 1;
      const colspan = asFiniteNumber(tcPr.colspan) || 1;
      anchors.push({
        row: rowIndex,
        col: column,
        rowspan,
        colspan,
        cell: tableCellFromPayload(context, cellPayload),
        story: asString(cellPayload.story),
      });
      if (rowspan > 1 && cellPayload.story && context.keepsBorders(cellPayload)) untouched.add(cellPayload.story);
      else if (rowspan > 1 && cellPayload.story && context.keepsSides(cellPayload)) crossed.add(cellPayload.story);
      for (let r = rowIndex; r < rowIndex + rowspan; r += 1) {
        occupied[r] ??= [];
        for (let c = column; c < column + colspan; c += 1) occupied[r][c] = true;
      }
      column += colspan;
      totalColumns = Math.max(totalColumns, column);
    }
  });

  const byStart = new Map(anchors.map((anchor) => [`${anchor.row}-${anchor.col}`, anchor]));
  const byCovered = new Map<string, (typeof anchors)[number]>();
  for (const anchor of anchors) {
    for (let row = anchor.row; row < anchor.row + anchor.rowspan; row += 1) {
      for (let col = anchor.col; col < anchor.col + anchor.colspan; col += 1) {
        byCovered.set(`${row}-${col}`, anchor);
      }
    }
  }

  const cellStories: TableCellSource[][] = [];
  const rows: TableRow[] = rowPayloads.map((rowPayload, rowIndex) => {
    const cells: TableCell[] = [];
    const stories: TableCellSource[] = [];
    cellStories.push(stories);
    for (let col = tableRowGrid(rowPayload.trPr).before; col < totalColumns; ) {
      const anchor = byStart.get(`${rowIndex}-${col}`);
      if (anchor) {
        const formatting = { ...(anchor.cell.formatting ?? {}) };
        if (anchor.colspan > 1) formatting.gridSpan = anchor.colspan;
        else delete formatting.gridSpan;
        if (anchor.rowspan > 1) formatting.vMerge = 'restart';
        else if (formatting.vMerge !== 'restart' && formatting.vMerge !== 'continue') {
          delete formatting.vMerge;
        }
        cells.push({
          ...anchor.cell,
          formatting: Object.keys(formatting).length > 0 ? formatting : undefined,
        });
        stories.push(anchor.story);
        col += anchor.colspan;
        continue;
      }
      const covering = byCovered.get(`${rowIndex}-${col}`);
      if (!covering) {
        col += 1;
        continue;
      }
      const formatting = { ...(covering.cell.formatting ?? {}) };
      if (covering.colspan > 1) formatting.gridSpan = covering.colspan;
      else delete formatting.gridSpan;
      formatting.vMerge = 'continue';
      cells.push({ ...covering.cell, content: [], formatting });
      stories.push(covering.story === undefined ? undefined : { covering: covering.story, rowOffset: rowIndex - covering.row });
      col += covering.colspan;
    }

    const attrs = { ...TABLE_ROW_ATTR_DEFAULTS, ...(rowPayload.trPr ?? {}) } as TableRowSaveAttrs;
    const row: TableRow = {
      type: 'tableRow',
      ...(attrs._extraAttributes ? { extraAttributes: attrs._extraAttributes } : {}),
      formatting: tableRowAttrsToFormatting(attrs),
      cells,
    };
    const ins = trackedInfo(attrs.trIns, true);
    const del = trackedInfo(attrs.trDel, true);
    if (ins) {
      row.structuralChange = { type: 'tableRowInsertion', info: ins };
      if (del) row.structuralDeletion = del;
    } else if (del) row.structuralChange = { type: 'tableRowDeletion', info: del };
    if (Array.isArray(attrs.trPrChange) && attrs.trPrChange.length > 0) {
      row.propertyChanges = attrs.trPrChange;
    }
    return row;
  });

  const prefixHint = rowPayloads.flatMap((row) => Array.isArray(row.cells) ? row.cells : [])
    .map((cell) => (asString(cell.tcPr?._sourceCellStory) ?? asString(cell.story))?.match(/^(.*:t\d+):r\d+c\d+(?:~\d+)?$/)?.[1])
    .find((prefix) => prefix !== undefined);
  const origin = matchSourceCells(context, cellStories, prefixHint);
  if (origin && cellStories.some((row) => row.some((entry) => typeof entry === 'object'))) {
    const opened = projectedBlocks.get(origin.source)?.openedTable ?? origin.source;
    context.openedTables.set(payload, opened);
    const covered = opened === origin.source ? origin : matchSourceCells(context, cellStories, prefixHint, opened);
    if (covered) restoreCoveredCells(rows, cellStories, covered, untouched, crossed);
  }
  normalizeVMergeRuns(rows);
  const grid = Array.isArray(payload.grid)
    ? payload.grid.filter((width): width is number => typeof width === 'number')
    : [];
  const attrs = {
    ...TABLE_ATTR_DEFAULTS,
    ...(payload.tblPr ?? {}),
    columnWidths: grid.length > 0 ? grid : undefined,
  } as TableSaveAttrs;
  context.applyTableBaseline(payload, attrs);
  let formatting = tableAttrsToFormatting(attrs);
  if (!formatting?.borders && !attrs._originalFormatting) {
    const borders = inferTableBorders(rows);
    if (borders) formatting = { ...(formatting ?? {}), borders };
  }
  const table: Table = {
    type: 'table',
    columnWidths: attrs.columnWidths || undefined,
    formatting,
    rows,
  };
  if (Array.isArray(attrs.tblPrChange) && attrs.tblPrChange.length > 0) {
    table.propertyChanges = attrs.tblPrChange;
  }
  if (origin) restoreTableBookmarks(table, origin);
  projectedTableCells.set(table, cellStories);
  return table;
}

/** Baseline cells whose source turns `w:noWrap` off, which the shared document does not say. */
const noWrapOffCells = new WeakSet<YrsTableInheritance['rows'][number][number]>();

function noteNoWrapOff(table: Table, baseline: YrsTableInheritance): void {
  if (!table.rows.some((row) => row.cells.some((cell) => cell.formatting?.noWrap === false))) return;
  const seeded = seededCellIndices(table);
  baseline.rows.forEach((row, rowIndex) => row.forEach((cell, ordinal) => {
    const index = seeded[rowIndex]?.[ordinal];
    if (index !== undefined && table.rows[rowIndex]?.cells[index]?.formatting?.noWrap === false) noWrapOffCells.add(cell);
  }));
}

/** The source cell's borders without the diagonals that a cell added beside it does not have. */
function withoutLostDiagonals(
  source: TableCellSaveAttrs['borders'],
  current: TableCellSaveAttrs['borders']
): TableCellSaveAttrs['borders'] {
  if (!source) return source;
  const kept = { ...source };
  if (!current?.tl2br) delete kept.tl2br;
  if (!current?.tr2bl) delete kept.tr2bl;
  return Object.keys(kept).length > 0 ? kept : undefined;
}

/** A projected cell's source: its own story, or the anchor story and row offset of the vertical merge it continues. */
type TableCellSource = string | { covering: string; rowOffset: number } | undefined;

/** The cell sources of each projected table, so a later save that takes this projection as its base maps cells by story rather than position. */
const projectedTableCells = new WeakMap<Table, ReadonlyArray<ReadonlyArray<TableCellSource>>>();

function tableCellKey(entry: TableCellSource): string | undefined {
  return typeof entry === 'string' ? entry : entry ? `${entry.covering}#${entry.rowOffset}` : undefined;
}

/** Where each cell story (or continuation `anchor#offset`) of a base table sits in it. */
function baseTableCells(table: Table, prefix: string): Map<string, { row: number; cell: number }> {
  const cells = new Map<string, { row: number; cell: number }>();
  const recorded = projectedTableCells.get(table);
  if (recorded) {
    recorded.forEach((row, rowIndex) => row.forEach((entry, cellIndex) => {
      const key = tableCellKey(entry);
      if (key !== undefined && !cells.has(key)) cells.set(key, { row: rowIndex, cell: cellIndex });
    }));
    return cells;
  }
  const seeded = seededCellIndices(table);
  const spans = new Map<number, { story: string; row: number }>();
  table.rows.forEach((row, rowIndex) => {
    const starts = gridStarts(row);
    row.cells.forEach((cell, cellIndex) => {
      const ordinal = seeded[rowIndex]!.indexOf(cellIndex);
      const column = starts[cellIndex]!;
      if (ordinal >= 0) {
        const story = `${prefix}:r${rowIndex}c${ordinal}`;
        cells.set(story, { row: rowIndex, cell: cellIndex });
        if (cell.formatting?.vMerge === 'restart') spans.set(column, { story, row: rowIndex });
        else spans.delete(column);
        return;
      }
      const anchor = spans.get(column);
      if (anchor) cells.set(`${anchor.story}#${rowIndex - anchor.row}`, { row: rowIndex, cell: cellIndex });
    });
  });
  return cells;
}

function gridStarts(row: TableRow): number[] {
  let column = row.formatting?.gridBefore ?? 0;
  return row.cells.map((cell) => {
    const start = column;
    column += cell.formatting?.gridSpan ?? 1;
    return start;
  });
}

const SOURCE_CELL_STORY = /^(.*:t\d+):r(\d+)c(\d+)$/;

function rowCellBookmarks(row: TableRow): string[] {
  return [...row.cells.flatMap((cell) => cell.leadingBookmarks ?? []), ...(row.trailingBookmarks ?? [])];
}

function tableHasBookmarks(table: Table): boolean {
  return (table.trailingBookmarks?.length ?? 0) > 0
    || table.rows.some((row) => (row.leadingBookmarks?.length ?? 0) > 0 || rowCellBookmarks(row).length > 0);
}

/** A stand-in block for a row or cell; `scan` exposes the boundaries already inside it to the collapse rules. */
function bookmarkMarker(key: string, scan?: readonly BlockContent[]): Paragraph {
  return { type: 'paragraph', paraId: key, content: [], ...(scan ? { scan } : {}) } as unknown as Paragraph;
}

function distributeBookmarks<T>(
  restored: readonly BlockContent[],
  items: readonly T[],
  leading: (item: T, xml: string) => void,
  trailing: (xml: string) => void
): void {
  let index = 0;
  for (const block of restored) {
    if (isRawXml(block)) {
      if (index < items.length) leading(items[index]!, block.xml);
      else trailing(block.xml);
    } else {
      index += 1;
    }
  }
}

interface SourceCells {
  prefix: string;
  source: Table;
  /** Where each cell story sits in the source table. */
  located: Map<string, { row: number; cell: number }>;
  /** The source row of each projected row, and all of them. */
  rowKeys: Array<number | undefined>;
  seen: Set<number>;
  /** The source cell of each projected cell, merge continuations included. */
  cells: Array<Array<{ row: number; cell: number } | undefined>>;
}

/** Matches a projected table to the table it was opened from, where a merge continuation or a bookmark boundary needs it. */
function matchSourceCells(
  context: SaveContext,
  cellStories: ReadonlyArray<ReadonlyArray<TableCellSource>>,
  prefixHint: string | undefined,
  opened?: Table
): SourceCells | undefined {
  const parse = (story: string) => {
    const match = SOURCE_CELL_STORY.exec(story);
    return match ? { prefix: match[1]!, row: Number(match[2]), ordinal: Number(match[3]) } : undefined;
  };
  const prefix = prefixHint ?? cellStories.flat().map((entry) =>
    typeof entry === 'string' ? parse(entry)?.prefix : entry ? parse(entry.covering)?.prefix : undefined)
    .find((candidate) => candidate !== undefined);
  const source = prefix === undefined ? undefined : opened ?? context.sourceTable(prefix);
  if (!source || (!tableHasBookmarks(source) && !cellStories.some((row) => row.some((entry) => typeof entry === 'object')))) return undefined;
  const located = baseTableCells(source, prefix!);
  const starts = source.rows.map(gridStarts);
  const continues = (row: number, cell: number) => source.rows[row]?.cells[cell]?.formatting?.vMerge === 'continue';
  const resolved = cellStories.map((row) => row.map((entry) => {
    if (entry === undefined) return undefined;
    if (typeof entry === 'string') {
      const at = located.get(entry);
      return at ? { direct: true as const, row: at.row, cell: at.cell } : undefined;
    }
    const anchor = located.get(entry.covering);
    return anchor
      ? { direct: false as const, row: anchor.row + entry.rowOffset, column: starts[anchor.row]![anchor.cell]! }
      : undefined;
  }));
  const seen = new Set<number>();
  const rowKeys: Array<number | undefined> = resolved.map((row) => {
    const rows = new Set(row.flatMap((cell) => cell?.direct ? [cell.row] : []));
    const sourceRow = rows.size === 1 ? [...rows][0]! : undefined;
    if (sourceRow === undefined || seen.has(sourceRow)) return undefined;
    seen.add(sourceRow);
    return sourceRow;
  });
  resolved.forEach((row, index) => {
    if (rowKeys[index] !== undefined || row.some((cell) => cell?.direct)) return;
    const rows = new Set(row.flatMap((cell) => cell && !cell.direct
      && continues(cell.row, starts[cell.row]?.indexOf(cell.column) ?? -1) ? [cell.row] : []));
    const sourceRow = rows.size === 1 ? [...rows][0]! : undefined;
    if (sourceRow === undefined || seen.has(sourceRow)) return;
    seen.add(sourceRow);
    rowKeys[index] = sourceRow;
  });
  const cells = resolved.map((row, index) => row.map((cell) => {
    if (!cell) return undefined;
    if (cell.direct) return { row: cell.row, cell: cell.cell };
    const sourceRow = rowKeys[index];
    const covered = sourceRow === undefined ? -1 : starts[sourceRow]?.indexOf(cell.column) ?? -1;
    return covered >= 0 && continues(sourceRow!, covered) ? { row: sourceRow!, cell: covered } : undefined;
  }));
  return { prefix: prefix!, source, located, rowKeys, seen, cells };
}

/** The keys of `after` that differ from `before`, with `undefined` for those it no longer has. */
function changedKeys<T extends object>(before: T | undefined, after: T | undefined): Partial<T> {
  const keys = Object.keys({ ...before, ...after }) as Array<keyof T>;
  return Object.fromEntries(keys.filter((key) => !sameJson(before?.[key], after?.[key])).map((key) => [key, after?.[key]])) as Partial<T>;
}

const trackedChanges = ({ propertyChanges, structuralChange }: TableCell) => ({ propertyChanges, structuralChange });

type CellBorders = NonNullable<TableCell['formatting']>['borders'];

/** The sides of `own` with the diagonals of `current`. */
function withDiagonalsOf(current: CellBorders, own: CellBorders): CellBorders {
  const { tl2br: _tl2br, tr2bl: _tr2bl, ...sides } = own ?? {};
  const { tl2br, tr2bl } = current ?? {};
  const borders = { ...sides, ...(tl2br && { tl2br }), ...(tr2bl && { tr2bl }) };
  return Object.keys(borders).length > 0 ? borders : undefined;
}

/** Whether a cell holds nothing but empty paragraphs without a tracked change. */
const isBlank = ({ content }: TableCell): boolean => content.every((block) => block.type === 'paragraph' &&
  block.content.length === 0 && !block.propertyChanges?.length && !block.pPrIns && !block.pPrDel);

/**
 * Whether a row without a cell of its own from the source is row `sourceRow` there, and was covered whole there too: by
 * its `w14:paraId`, else, since such a row cannot go alone, where the merge has as many rows as there. A row that is only
 * now covered whole would not stay merged with a look of its own. One with a new cell is not covered whole.
 */
function isSourceRow(rows: readonly TableRow[], rowIndex: number, source: Table, sourceRow: number, sameCount: boolean): boolean {
  const id = (row: TableRow | undefined) => row?.extraAttributes?.find(({ name }) => name === 'w14:paraId')?.value;
  const known = id(source.rows[sourceRow]);
  const isWhole = (row: TableRow) => row.cells.every(({ formatting }) => formatting?.vMerge === 'continue');
  return known !== undefined ? known === id(rows[rowIndex]) && (isWhole(source.rows[sourceRow]!) || !isWhole(rows[rowIndex]!))
    : sameCount && isWhole(source.rows[sourceRow]!);
}

/**
 * Gives each continuation of a vertical merge the settings and empty paragraphs it had in the source, with what changed
 * on the merged cell since. A row added since, and a cell the same one did not cover there, keep the copy of the merged cell.
 * The borders of the source count only while the table has the cells and the merged cell the borders it was opened with.
 * Where only its diagonals changed (`crossed`), each cell keeps its own sides and takes those diagonals.
 */
function restoreCoveredCells(
  rows: readonly TableRow[],
  cellStories: ReadonlyArray<ReadonlyArray<TableCellSource>>,
  origin: SourceCells,
  untouched: ReadonlySet<string>,
  crossed: ReadonlySet<string>
): void {
  const { source, located, cells } = origin;
  const columns = rows.map(gridStarts);
  const spans = new Map<string, number>();
  for (const entry of cellStories.flat()) {
    if (typeof entry === 'object') spans.set(entry.covering, (spans.get(entry.covering) ?? 1) + 1);
  }
  const isAsOpened = rows.length === source.rows.length && cells.every((row, rowIndex) =>
    row.length === source.rows[rowIndex]!.cells.length && row.every((at, cellIndex) => at?.row === rowIndex && at.cell === cellIndex));
  if (isAsOpened) cellStories.forEach((row, rowIndex) => row.forEach((entry, cellIndex) => {
    if (typeof entry !== 'string' || !crossed.has(entry)) return;
    const cell = rows[rowIndex]!.cells[cellIndex]!;
    const borders = withDiagonalsOf(cell.formatting?.borders, source.rows[rowIndex]!.cells[cellIndex]!.formatting?.borders);
    rows[rowIndex]!.cells[cellIndex] = { ...cell, formatting: { ...cell.formatting, borders } };
  }));
  const isNew = (rowIndex: number, cellIndex: number) =>
    typeof cellStories[rowIndex]![cellIndex] === 'string' && !cells[rowIndex]![cellIndex];
  const hasSourceCell = cellStories.map((row, rowIndex) =>
    row.some((entry, cellIndex) => typeof entry === 'string' && !isNew(rowIndex, cellIndex)));
  const isNewColumn = (column: number) => cellStories.some((row, rowIndex) => hasSourceCell[rowIndex] &&
    row.some((_, cellIndex) => columns[rowIndex]![cellIndex] === column && isNew(rowIndex, cellIndex)));
  cellStories.forEach((row, rowIndex) => {
    const known = hasSourceCell[rowIndex]!;
    if (!known && row.some((_, cellIndex) => isNew(rowIndex, cellIndex) && !isNewColumn(columns[rowIndex]![cellIndex]!))) return;
    row.forEach((entry, cellIndex) => {
      if (typeof entry !== 'object') return;
      const at = cells[rowIndex]![cellIndex];
      const owner = located.get(entry.covering);
      if (!at || !owner || located.get(`${entry.covering}#${at.row - owner.row}`)?.cell !== at.cell) return;
      const span = spans.get(entry.covering)!;
      const sameSpan = located.has(`${entry.covering}#${span - 1}`) && !located.has(`${entry.covering}#${span}`);
      const own = source.rows[at.row]!.cells[at.cell]!;
      const before = source.rows[owner.row]!.cells[owner.cell]!;
      const merged = rows[rowIndex]!.cells[cellIndex]!;
      if (!known && !isSourceRow(rows, rowIndex, source, at.row, sameSpan)) {
        // Only a cell without a tracked change of its own lets a row that is covered whole stay merged.
        const changed = changedKeys(trackedChanges(before), trackedChanges(merged));
        rows[rowIndex]!.cells[cellIndex] = { ...merged, propertyChanges: undefined, structuralChange: undefined, ...changed };
        return;
      }
      const borders = isAsOpened && untouched.has(entry.covering) ? own.formatting?.borders
        : isAsOpened && crossed.has(entry.covering) ? withDiagonalsOf(merged.formatting?.borders, own.formatting?.borders)
        : merged.formatting?.borders;
      rows[rowIndex]!.cells[cellIndex] = {
        ...own,
        leadingBookmarks: merged.leadingBookmarks,
        content: isBlank(own) ? own.content : [],
        ...changedKeys(trackedChanges(before), trackedChanges(merged)),
        formatting: {
          ...own.formatting,
          ...changedKeys(before.formatting, merged.formatting),
          borders,
          gridSpan: merged.formatting?.gridSpan,
          vMerge: 'continue',
        },
      };
    });
  });
}

/** Puts the source table's row and cell bookmark boundaries back on the projected table, collapsing those of removed rows and cells. */
function restoreTableBookmarks(table: Table, { prefix, source, rowKeys, seen, cells: sources }: SourceCells): void {
  if (!tableHasBookmarks(source)) return;
  const contentOf = (rows: readonly TableRow[]) => projectedBookmarkPositions(rows.flatMap((row) => row.cells.flatMap((cell) => cell.content)));
  const sourceContent = contentOf(source.rows);
  const projectedContent = contentOf(table.rows);
  const orphaned = (xml: string): boolean => {
    const marker = rawBlockBookmark(xml);
    if (marker?.id === undefined) return false;
    const partner = marker.kind === 'start' ? 'end' : 'start';
    return sourceContent.get(marker.id)?.[partner] !== undefined && projectedContent.get(marker.id)?.[partner] === undefined;
  };
  const raw = (xml: string): BlockContent[] => orphaned(xml) ? [] : [{ type: 'rawXml', xml }];
  const projected = table.rows.map((row, index) => bookmarkMarker(
    rowKeys[index] === undefined ? `N${index}` : `R${rowKeys[index]}`, row.cells.flatMap((cell) => cell.content)));
  const placed = projectedBookmarkPositions(projected);
  const promoted = new Set<string>();
  rowKeys.forEach((sourceIndex, index) => {
    if (sourceIndex === undefined) return;
    for (const xml of rowCellBookmarks(source.rows[sourceIndex]!)) {
      const marker = rawBlockBookmark(xml);
      if (marker?.id === undefined) continue;
      const partner = placed.get(marker.id)?.[marker.kind === 'start' ? 'end' : 'start'];
      if (partner !== undefined && (marker.kind === 'start' ? partner < index + 0.5 : partner > index + 0.5)) promoted.add(xml);
    }
  });
  const base: BlockContent[] = [];
  source.rows.forEach((row, index) => {
    for (const xml of row.leadingBookmarks ?? []) base.push(...raw(xml));
    for (const xml of rowCellBookmarks(row)) if (!seen.has(index) || promoted.has(xml)) base.push(...raw(xml));
    base.push(bookmarkMarker(`R${index}`));
  });
  for (const xml of source.trailingBookmarks ?? []) base.push(...raw(xml));
  delete table.trailingBookmarks;
  for (const row of table.rows) {
    delete row.leadingBookmarks;
    delete row.trailingBookmarks;
    for (const cell of row.cells) delete cell.leadingBookmarks;
  }
  distributeBookmarks(
    restoreBlockBookmarks(projected, base, `${prefix}:rows`),
    table.rows,
    (row, xml) => (row.leadingBookmarks ??= []).push(xml),
    (xml) => (table.trailingBookmarks ??= []).push(xml)
  );
  table.rows.forEach((row, index) => {
    const sourceIndex = rowKeys[index];
    if (sourceIndex === undefined) return;
    const sourceRow = source.rows[sourceIndex]!;
    if (rowCellBookmarks(sourceRow).length === 0) return;
    const cellBase: BlockContent[] = [];
    const kept = (xml: string) => promoted.has(xml) ? [] : raw(xml);
    sourceRow.cells.forEach((cell, cellIndex) => {
      for (const xml of cell.leadingBookmarks ?? []) cellBase.push(...kept(xml));
      cellBase.push(bookmarkMarker(`C${cellIndex}`));
    });
    for (const xml of sourceRow.trailingBookmarks ?? []) cellBase.push(...kept(xml));
    const cellProjected = row.cells.map((cell, cellIndex) => {
      const key = sources[index]![cellIndex];
      return bookmarkMarker(key && key.row === sourceIndex ? `C${key.cell}` : `N${cellIndex}`, cell.content);
    });
    distributeBookmarks(
      restoreBlockBookmarks(cellProjected, cellBase, `${prefix}:r${sourceIndex}`),
      row.cells,
      (cell, xml) => (cell.leadingBookmarks ??= []).push(xml),
      (xml) => (row.trailingBookmarks ??= []).push(xml)
    );
  });
}

function pageBreakParagraph(): Paragraph {
  return {
    type: 'paragraph',
    content: [{ type: 'run', content: [{ type: 'break', breakType: 'page' }] }],
  };
}

/** A note number mark run, or a tracked-change wrapper holding only those. */
function isNoteMark(content: ParagraphContent): boolean {
  if (
    content.type === 'insertion' ||
    content.type === 'deletion' ||
    content.type === 'moveFrom' ||
    content.type === 'moveTo'
  ) {
    return content.content.length > 0 && content.content.every(isNoteMark);
  }
  return (
    content.type === 'run' &&
    content.content.length > 0 &&
    content.content.every(
      (entry) => entry.type === 'footnoteRefMark' || entry.type === 'endnoteRefMark'
    )
  );
}

/** The number marks a tracked change opens with, the text of the note behind them. */
function openingNoteMarks(change: TrackedWrapper): ParagraphContent[] {
  const content = change.content as ParagraphContent[];
  const end = content.findIndex((child) => !isNoteMark(child));
  return content.slice(0, end < 0 ? content.length : end);
}

/** `content` with the number marks back in its first tracked change when that is still `source`, which opened with them. */
function withTrackedNoteMarks(content: ParagraphContent[], source: ParagraphContent | undefined): ParagraphContent[] {
  const first = content[0];
  if (!isTrackedWrapper(source) || !isTrackedWrapper(first) || first.type !== source.type) return content;
  if ((['id', 'author', 'date'] as const).some((key) => (first.info[key] ?? null) !== (source.info[key] ?? null))) return content;
  const marks = openingNoteMarks(source);
  return marks.length === 0
    ? content
    : [{ ...first, content: [...marks, ...first.content] } as ParagraphContent, ...content.slice(1)];
}

function hasNoteMark(blocks: readonly BlockContent[]): boolean {
  return blocks.some((block) => block.type === 'paragraph' && block.content.some((child) =>
    isNoteMark(child) || (isTrackedWrapper(child) && openingNoteMarks(child).length > 0)
  ));
}

/**
 * Reinstates the `w:footnoteRef` / `w:endnoteRef` number mark on a projected
 * note. The mark carries no story unit, so an edit that invalidates the run
 * boundary cache would otherwise drop it; the source note is the only record.
 */
function restoreNoteMarks(
  projected: BlockContent[],
  base: readonly BlockContent[],
  storyId: string
): BlockContent[] {
  if (hasNoteMark(projected)) return projected;
  const source = base.find((block) => block.type === 'paragraph');
  const opening = source?.content ?? [];
  const end = opening.findIndex((child) => !isNoteMark(child));
  const marks = opening.slice(0, end < 0 ? opening.length : end);
  const index = projected.findIndex((block) => block.type === 'paragraph');
  if (index < 0) return projected;
  const target = projected[index] as Paragraph;
  const sameParagraph = source !== undefined && projectedSessionKey(target) === baseSessionKey(source, storyId, 0);
  const content = marks.length > 0 ? [...marks, ...target.content]
    : sameParagraph ? withTrackedNoteMarks(target.content, opening[0]) : target.content;
  if (content === target.content) return projected;
  const restored = [...projected];
  restored[index] = cloneProjectedParagraph(target, { content });
  return restored;
}

/** The number mark of a note added in this session. */
function addedNoteMark(document: Document, type: 'footnote' | 'endnote'): Paragraph {
  const footnote = type === 'footnote';
  const named = document.package.styles?.styles.find(style => style.name?.toLowerCase() === `${type} reference`)?.styleId;
  return { type: 'paragraph', content: [{ type: 'run', formatting: { styleId: named ?? (footnote ? 'FootnoteReference' : 'EndnoteReference') },
    content: [{ type: footnote ? 'footnoteRefMark' : 'endnoteRefMark' }] }] };
}

/**
 * The session key of a base paragraph, the `index`th of its story: the key a projection recorded,
 * else the key seeding gives a source paragraph (its `paraId` unless an earlier paragraph holds
 * it, else its story position).
 */
function baseSessionKey(paragraph: Paragraph, storyId: string, index: number): string {
  return projectedSessionKey(paragraph) ??
    ((!paragraph.repeatedParaId && paragraph.paraId) || `${storyId}:p${index}`);
}

/** Base paragraphs by session key. */
function collectBaseParagraphs(
  stories: ReadonlyMap<string, readonly BlockContent[]>
): Map<string, Paragraph> {
  const paragraphs = new Map<string, Paragraph>();
  for (const [storyId, blocks] of stories) {
    let index = 0;
    for (const block of blocks) {
      if (block.type !== 'paragraph') continue;
      const key = baseSessionKey(block, storyId, index);
      index += 1;
      if (!paragraphs.has(key)) paragraphs.set(key, block);
    }
  }
  return paragraphs;
}

function collectBaseStories(
  session: YrsSession,
  document: Document
): Map<string, readonly BlockContent[]> {
  const stories = new Map<string, readonly BlockContent[]>();
  const visit = (storyId: string, blocks: readonly BlockContent[]): void => {
    if (stories.has(storyId)) return;
    stories.set(storyId, blocks);
    let tableIndex = 0;
    let sdtIndex = 0;
    for (const block of blocks) {
      if (block.type === 'blockSdt') {
        visit(`${storyId}:sdt${sdtIndex++}`, block.content);
        continue;
      }
      if (block.type !== 'table') continue;
      const currentTableIndex = tableIndex++;
      const recorded = projectedTableCells.get(block);
      if (recorded) {
        recorded.forEach((row, rowIndex) => row.forEach((entry, cellIndex) => {
          if (typeof entry === 'string') visit(entry, block.rows[rowIndex]!.cells[cellIndex]!.content);
        }));
        continue;
      }
      seededCellIndices(block).forEach((cells, rowIndex) => {
        cells.forEach((cellIndex, ordinal) => {
          visit(`${storyId}:t${currentTableIndex}:r${rowIndex}c${ordinal}`, block.rows[rowIndex]!.cells[cellIndex]!.content);
        });
      });
    }
  };

  visit('body', document.package.document.content);
  for (const [rId, part] of document.package.headers ?? []) {
    visit(headerFooterStory(session, rId), part.content);
  }
  for (const [rId, part] of document.package.footers ?? []) {
    visit(headerFooterStory(session, rId), part.content);
  }
  for (const note of document.package.footnotes ?? []) visit(`fn:${note.id}`, note.content);
  for (const note of document.package.endnotes ?? []) visit(`en:${note.id}`, note.content);
  return stories;
}

function commentRanges(
  session: YrsSession,
  comments: readonly Comment[] | undefined,
  sessionIds: ReadonlyMap<number, string> | undefined
): Map<string, Array<{ id: number; start: number; end: number }>> {
  const byStory = new Map<string, Array<{ id: number; start: number; end: number }>>();
  for (const comment of comments ?? []) {
    let anchors: ReturnType<YrsSession['resolveComment']>;
    try {
      anchors = session.resolveComment(sessionIds?.get(comment.id) ?? String(comment.id));
    } catch {
      continue;
    }
    const storyGroups = new Map<string, typeof anchors>();
    for (const anchor of anchors) {
      const group = storyGroups.get(anchor.story) ?? [];
      group.push(anchor);
      storyGroups.set(anchor.story, group);
    }
    for (const [story, group] of storyGroups) {
      if (group.length === 0) continue;
      const start = Math.min(...group.map((anchor) => anchor.start));
      const end = Math.max(...group.map((anchor) => anchor.end));
      const ranges = byStory.get(story) ?? [];
      ranges.push({ id: comment.id, start, end });
      byStory.set(story, ranges);
    }
  }
  return byStory;
}

const openedCrossings = new WeakMap<object, ReadonlyMap<number, CrossingComment>>();

/**
 * The comments crossing stories in the document `session` was opened from, scanned once per
 * opened document; for a session seeded without one, in `base`, scanned once per base document.
 */
function openedCrossingComments(session: YrsSession, base: Document): ReadonlyMap<number, CrossingComment> {
  const opened = sessionMaterializedSource(session);
  const key: object = opened ?? base;
  let crossing = openedCrossings.get(key);
  if (!crossing) {
    crossing = crossStoryComments(session, opened ?? base);
    openedCrossings.set(key, crossing);
  }
  return crossing;
}

/** Whether `story` is `root` or one of the stories nested in it. */
const withinStory = (story: string, root: string): boolean => story === root || story.startsWith(`${root}:`);

/** Chart placements recoverable from the base document, keyed per story, and the footnotes its file does not have. */
interface ChartRecovery {
  addedNotes: ReadonlySet<number>;
  drawingFor(rId: string | undefined, path: string | undefined): string | undefined;
  unrecoverable(rId: string | undefined, path: string | undefined): void;
  warn(message: string): void;
}

function collectChartDrawings(blocks: readonly BlockContent[], into: Map<string, string>): void {
  for (const block of blocks) {
    if (block.type === 'paragraph') {
      for (const run of paragraphChartRuns(block.content)) {
        for (const content of run.content) {
          if (content.type !== 'chart' || !content.chart.drawingXml) continue;
          if (content.chart.rId !== undefined) {
            const key = `rId:${content.chart.rId}`;
            if (!into.has(key)) into.set(key, content.chart.drawingXml);
          }
          if (content.chart.path !== undefined) {
            const key = `path:${content.chart.path}`;
            if (!into.has(key)) into.set(key, content.chart.drawingXml);
          }
        }
      }
    } else if (block.type === 'table') {
      for (const row of block.rows) for (const cell of row.cells) collectChartDrawings(cell.content, into);
    } else if (block.type === 'blockSdt') {
      collectChartDrawings(block.content, into);
    }
  }
}

/** The runs of `content`; with `copies`, also those a link or a field keeps a second time. */
function paragraphChartRuns(content: readonly ParagraphContent[], copies = false): Run[] {
  const runs: Run[] = [];
  const visitInline = (child: ParagraphContent | HyperlinkContent): void => {
    if (child.type === 'run') runs.push(child);
    else if (child.type === 'hyperlink') {
      for (const inline of child.structuredChildren ?? child.children) visitInline(inline);
      if (copies && child.structuredChildren) for (const inline of child.children) visitInline(inline);
    } else if (child.type === 'inlineSdt') {
      for (const inline of child.content) visitInline(inline);
    } else if (child.type === 'simpleField') {
      for (const run of child.content) if (run.type === 'run') runs.push(run);
    } else if (child.type === 'complexField') {
      for (const run of [...child.fieldCode, ...child.fieldResult]) runs.push(run);
      if (!copies) return;
      for (const part of [child.structuredCode, child.structuredResult, child.fieldTree?.code, child.fieldTree?.result]) {
        for (const inline of part?.inline ?? []) visitInline(inline);
      }
    } else if (
      child.type === 'insertion' || child.type === 'deletion' ||
      child.type === 'moveFrom' || child.type === 'moveTo'
    ) {
      for (const inline of child.content) visitInline(inline as ParagraphContent);
    }
  };
  for (const child of content) visitInline(child);
  return runs;
}

function isBlockBookmark(block: BlockContent): boolean {
  return isRawXml(block) && /^<w:bookmark(?:Start|End)(?=[\s/>]|$)/.test(block.xml.trimStart());
}

function containsBookmark(blocks: readonly BlockContent[]): boolean {
  return blocks.some(block => {
    if (isBlockBookmark(block)) return true;
    if (block.type === 'blockSdt') return containsBookmark(block.content);
    if (block.type === 'table') return tableHasBookmarks(block) || block.rows.some(row => row.cells.some(cell => containsBookmark(cell.content)));
    return false;
  });
}

export function assertCommentBookmarkReplacement(blocks: readonly BlockContent[]): void {
  if (blocks.some(block =>
    block.type === 'blockSdt' ? containsBookmark(block.content)
      : block.type === 'table' && containsBookmark([block])
  )) throw new Error('Cannot replace comment body with bookmarks in nested blocks');
}

type BookmarkKind = 'start' | 'end';
const WORD_NAMESPACE = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function rawBlockBookmark(xml: string): { kind: BookmarkKind; id?: string } | undefined {
  xml = xml.trimStart();
  const kind = /^<w:bookmark(Start|End)(?=[\s/>]|$)/.exec(xml)?.[1];
  if (!kind) return undefined;
  const decoded = (value: string): string => value.replace(/&#(?:x([0-9a-fA-F]+)|([0-9]+));|&(amp|lt|gt|quot|apos);/g, (entity, hex, decimal, named) => {
    if (named) return ({ amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" } as Record<string, string>)[named] ?? entity;
    const code = Number.parseInt(hex ?? decimal, hex === undefined ? 10 : 16);
    return code <= 0x10ffff ? String.fromCodePoint(code) : entity;
  });
  const tag = /^<[^<>"']*(?:"[^"]*"[^<>"']*|'[^']*'[^<>"']*)*>/.exec(xml)?.[0];
  if (!tag) throw new Error('Invalid block bookmark');
  const attributes = [...tag.matchAll(/([^\s=<>/]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)]
    .map(attribute => [attribute[1]!, decoded(attribute[2] ?? attribute[3]!)] as const);
  const namespaces = new Map([['w', WORD_NAMESPACE], ['xml', 'http://www.w3.org/XML/1998/namespace']]);
  for (const [name, value] of attributes) {
    if (name.startsWith('xmlns:')) namespaces.set(name.slice(6), value);
  }
  let value: string | undefined;
  for (const [name, attribute] of attributes) {
    const [prefix, local] = name.split(':');
    if (prefix === 'xmlns' || (local !== 'id' && local !== 'name')) continue;
    const namespace = namespaces.get(prefix!);
    if (namespace === undefined) throw new Error(`Unbound block bookmark attribute ${name}`);
    if (namespace !== WORD_NAMESPACE || local !== 'id') continue;
    if (value !== undefined) throw new Error('Duplicate block bookmark id');
    value = attribute;
  }
  const id = value === undefined ? undefined
    : Number.isSafeInteger(Number(value)) ? String(Number(value)) : value;
  return { kind: kind === 'Start' ? 'start' : 'end', id };
}

function storyBlockKeys(blocks: readonly BlockContent[], storyId: string): Array<string | undefined> {
  let paragraph = 0;
  let table = 0;
  let sdt = 0;
  return blocks.map((block) => {
    const memo = projectedBlocks.get(block);
    if (block.type === 'paragraph') {
      const key = memo?.sessionKey ?? ((!block.repeatedParaId && block.paraId) || `${storyId}:p${paragraph}`);
      paragraph += 1;
      return `P${key}`;
    }
    if (block.type === 'table') {
      const key = memo?.tableSourcePrefix ?? `${storyId}:t${table}`;
      table += 1;
      return `T${key}`;
    }
    if (block.type === 'blockSdt') {
      const key = memo?.key ?? `S${storyId}:sdt${sdt}`;
      sdt += 1;
      return key;
    }
    return undefined;
  });
}

function projectedBookmarkPositions(blocks: readonly BlockContent[]): Map<string, Partial<Record<BookmarkKind, number>>> {
  const positions = new Map<string, Partial<Record<BookmarkKind, number>>>();
  const visited = new WeakSet<object>();
  const visit = (value: unknown, position: number): void => {
    if (value === null || typeof value !== 'object' || visited.has(value)) return;
    visited.add(value);
    if (Array.isArray(value)) {
      for (const child of value) visit(child, position);
      return;
    }
    const record = value as Record<string, unknown>;
    const marker = record.type === 'rawXml' && typeof record.xml === 'string'
      ? rawBlockBookmark(record.xml)
      : record.type === 'bookmarkStart' || record.type === 'bookmarkEnd'
        ? { kind: record.type === 'bookmarkStart' ? 'start' as const : 'end' as const, id: String(record.id) }
        : undefined;
    if (marker?.id !== undefined) {
      let pair = positions.get(marker.id);
      if (!pair) positions.set(marker.id, pair = {});
      pair[marker.kind] ??= position;
      return;
    }
    for (const key of ['leadingBookmarks', 'trailingBookmarks']) {
      const fragments = record[key];
      if (!Array.isArray(fragments)) continue;
      for (const xml of fragments) {
        const boundary = typeof xml === 'string' ? rawBlockBookmark(xml) : undefined;
        if (boundary?.id === undefined) continue;
        let pair = positions.get(boundary.id);
        if (!pair) positions.set(boundary.id, pair = {});
        pair[boundary.kind] ??= position;
      }
    }
    for (const child of Object.values(record)) visit(child, position);
  };
  blocks.forEach((block, index) => visit(block, index + 0.5));
  return positions;
}

interface BlockBookmarkPlacement {
  block: BlockContent;
  index: number;
  position: number;
  omit?: boolean;
  following?: BlockContent;
}

export function restoreBlockBookmarks(
  projected: BlockContent[],
  base: readonly BlockContent[],
  storyId: string
): BlockContent[] {
  if (!base.some(isBlockBookmark)) return projected;
  const keys = storyBlockKeys(base, storyId);
  const live = new Map<string, number>();
  storyBlockKeys(projected, storyId).forEach((key, index) => {
    if (key !== undefined) live.set(key, index);
  });
  const nextPositions = new Array<number | undefined>(base.length);
  let next: number | undefined;
  for (let index = base.length - 1; index >= 0; index -= 1) {
    nextPositions[index] = next;
    const key = keys[index];
    const position = key === undefined ? undefined : live.get(key);
    if (position !== undefined) next = position;
  }
  const present = projectedBookmarkPositions(projected);
  const pairs = new Map<string, Partial<Record<BookmarkKind, BlockBookmarkPlacement>>>();
  const boundaries: BlockBookmarkPlacement[] = [];
  let previous: number | undefined;
  for (let index = 0; index < base.length; index += 1) {
    const block = base[index]!;
    const marker = isRawXml(block) ? rawBlockBookmark(block.xml) : undefined;
    if (marker) {
      const id = marker.id ?? `\0${index}`;
      let pair = pairs.get(id);
      if (!pair) pairs.set(id, pair = {});
      if (pair[marker.kind]) throw new Error(`Duplicate block bookmark ${marker.kind} for id ${id}`);
      const boundary = {
        block, index,
        position: nextPositions[index] ?? (previous === undefined ? 0 : previous + 1),
        omit: present.get(id)?.[marker.kind] !== undefined,
      };
      pair[marker.kind] = boundary;
      boundaries.push(boundary);
    }
    const key = keys[index];
    const position = key === undefined ? undefined : live.get(key);
    if (position !== undefined) previous = position;
  }
  for (const [id, pair] of pairs) {
    const { start, end } = pair;
    const existing = present.get(id);
    if (start && !start.omit && existing?.end !== undefined) {
      start.position = Math.min(start.position, Math.floor(existing.end));
    }
    if (end && !end.omit && existing?.start !== undefined) {
      end.position = Math.max(end.position, Math.ceil(existing.start));
    }
    if (start && end && !start.omit && !end.omit && (
      end.position < start.position || (end.position === start.position && end.index < start.index)
    )) {
      start.following = end.block;
      end.omit = true;
    }
  }
  const insertions = new Map<number, BlockContent[]>();
  for (const boundary of boundaries) {
    if (boundary.omit) continue;
    let bucket = insertions.get(boundary.position);
    if (!bucket) insertions.set(boundary.position, bucket = []);
    bucket.push(boundary.block);
    if (boundary.following) bucket.push(boundary.following);
  }
  const restored: BlockContent[] = [];
  for (let index = 0; index <= projected.length; index += 1) {
    for (const block of insertions.get(index) ?? []) restored.push(block);
    if (index < projected.length) restored.push(projected[index]!);
  }
  return restored;
}

function restoreTextBoxBookmarks(content: ParagraphContent[], base: readonly ParagraphContent[]): void {
  const bodies = (value: unknown): Map<string, Array<{ content: BlockContent[] }>> => {
    const found = new Map<string, Array<{ content: BlockContent[] }>>();
    const visit = (value: unknown): void => {
      if (Array.isArray(value)) {
        for (const child of value) visit(child);
      } else if (value !== null && typeof value === 'object') {
        const record = value as Record<string, unknown>;
        const body = asObject(record.textBody);
        if (body && Array.isArray(body.content)) {
          const id = typeof record.id === 'string' ? record.id : String(found.size);
          const copies = found.get(id) ?? [];
          copies.push(body as { content: BlockContent[] });
          found.set(id, copies);
        }
        for (const [key, child] of Object.entries(record)) {
          if (key !== 'drawingModel' && !isShownBox(record, key)) visit(child);
        }
      }
    };
    visit(value);
    return found;
  };
  const sources = bodies(base);
  for (const [id, copies] of bodies(content)) {
    copies.forEach((body, index) => {
      const source = sources.get(id)?.[index];
      if (source) body.content = restoreBlockBookmarks(body.content, source.content, `txbx:${id}`);
    });
  }
}

function restoreRawBlocks(projected: BlockContent[], base: readonly BlockContent[], storyId: string): BlockContent[] {
  projected = restoreBlockBookmarks(projected, base, storyId);
  let offset = 0;
  for (let index = 0; index < base.length; index += 1) {
    const block = base[index]!;
    if (!isRawXml(block) || isBlockBookmark(block)) continue;
    const following = base.slice(index + 1).find((candidate) =>
      candidate.type === 'paragraph' && candidate.paraId && projected.some((entry) =>
        entry.type === 'paragraph' && entry.paraId === candidate.paraId));
    const anchor = following?.type === 'paragraph'
      ? projected.findIndex((entry) => entry.type === 'paragraph' && entry.paraId === following.paraId)
      : -1;
    const position = anchor >= 0 ? anchor : Math.min(index + offset, projected.length);
    projected.splice(position, 0, block);
    offset = Math.max(0, position - index);
  }
  return projected;
}

/** Story blocks a complex field's code and result span after its paragraph. */
interface FieldBlockSpan {
  code: number;
  result: number;
}

function spansParagraphs(field: ComplexField): boolean {
  return [field.structuredCode, field.structuredResult].some(
    (part) => part?.blockCount != null || part?.blocks != null
  );
}

/** Editable runs preceding the page reference of an unlinked spanning TOC. @internal */
export function unlinkedTocEntryRuns(field: ComplexField): Run[] | undefined {
  const code = field.structuredCode;
  const result = field.structuredResult;
  if (field.fieldType !== 'TOC' || code?.blockCount != null || code?.blocks != null ||
      (result?.blockCount == null && result?.blocks == null)) return undefined;
  const inline = result?.inline;
  if (!Array.isArray(inline)) return undefined;
  const page = inline.at(-1);
  if (page?.type !== 'complexField' || page.fieldType !== 'PAGEREF' || spansParagraphs(page)) return undefined;
  const label = inline.slice(0, -1);
  if (label.every((child): child is Run => child?.type === 'run' &&
      child.content.every(item => item.type === 'text' || item.type === 'tab')) &&
      label.at(-1)?.content.at(-1)?.type === 'tab') return label;
  return undefined;
}

/**
 * The page reference whose runs start `children` of a hyperlink: as a field, the run its result
 * shows, and how many runs it takes. One whose result is more than text of one look stays text.
 * @internal
 */
export function linkedPageReference(
  children: readonly HyperlinkContent[],
  start = 0
): { field: ComplexField; shown: Run; runs: number } | undefined {
  let code = '';
  let stage = '';
  let fldLock = false;
  let dirty = false;
  const result: Run[] = [];
  for (let index = start; index < children.length; index += 1) {
    const run = children[index];
    if (run.type !== 'run' || run.propertyChanges?.length || run.directionScopes?.length) return undefined;
    for (const item of run.content) {
      if (stage === '' && item.type === 'fieldChar' && item.charType === 'begin' && !item.formData) {
        stage = 'begin';
        fldLock = item.fldLock === true;
        dirty = item.dirty === true;
      } else if (stage === 'begin' && item.type === 'instrText') code += item.text;
      else if (stage === 'begin' && item.type === 'fieldChar' && item.charType === 'separate') stage = 'separate';
      else if (stage === 'separate' && item.type === 'text' && item.text) {
        if (result.at(-1) !== run) result.push(run);
      } else if (stage === 'separate' && item.type === 'fieldChar' && item.charType === 'end') stage = 'end';
      else return undefined;
    }
    if (stage === '') return undefined;
    if (stage !== 'end') continue;
    const shown = result[0];
    if (!shown || !/^\s*\\?PAGEREF(?![a-z0-9])/i.test(code) ||
      result.some(run => !sameJson(run.formatting, shown.formatting))) return undefined;
    const text = result.flatMap(run => run.content.flatMap(item => item.type === 'text' ? [item.text] : [])).join('');
    return {
      field: {
        type: 'complexField', instruction: code.trim(), fieldType: 'PAGEREF', fieldCode: [],
        fieldResult: [{
          type: 'run', content: [{ type: 'text', text }],
          ...(shown.formatting ? { formatting: shown.formatting } : {}),
        }],
        fieldTree: { version: 1, displayMode: 'result' },
        ...(fldLock ? { fldLock } : {}),
        ...(dirty ? { dirty } : {}),
      },
      shown,
      runs: index - start + 1,
    };
  }
  return undefined;
}

/** Whether a field embed's payload holds a complex field spanning paragraphs. */
function payloadSpansParagraphs(payload: Attrs): boolean {
  const data = payload.fieldData;
  if (typeof data !== 'string' || !data.includes('"block')) return false;
  try {
    const field = JSON.parse(data) as ComplexField | null;
    return field?.type === 'complexField' && spansParagraphs(field);
  } catch {
    return false;
  }
}

/** How many story blocks a structured code or result spans: its count, or its copies. */
function parsedBlockCount(content: StructuredFieldContent | undefined): number {
  return content?.blockCount ?? content?.blocks?.length ?? 0;
}

/**
 * The story blocks a spanning field's code and result span in `blocks`, the projected story its
 * paragraph sits at `owner` in, with `keys` its block ids. While the blocks its embed recorded
 * at seed time (`fieldSpanBlocks`) still follow its paragraph in order with nothing between
 * them, or it recorded none, this is the parsed span. Otherwise it is the blocks up to the last
 * of the leading recorded blocks that still do. Raw blocks count as they did when parsed.
 */
function keptSpan(
  field: ComplexField,
  payload: Attrs | undefined,
  owner: number,
  blocks: readonly BlockContent[],
  keys: ReadonlyArray<string | undefined>
): FieldBlockSpan {
  const code = parsedBlockCount(field.structuredCode);
  const result = parsedBlockCount(field.structuredResult);
  const recorded = payload?.fieldSpanBlocks;
  if (!Array.isArray(recorded)) return { code, result };
  let index = owner + 1;
  let end = owner;
  for (const id of recorded) {
    while (index < blocks.length && isRawXml(blocks[index]!)) index += 1;
    if (index >= blocks.length || keys[index] !== id) {
      const kept = end - owner;
      return { code: Math.min(code, kept), result: Math.max(0, kept - code) };
    }
    end = index;
    index += 1;
  }
  return { code, result };
}

/**
 * Structured code or result counting `count` story blocks, its copies of them dropped. A part
 * that spans paragraphs keeps a count, zero included, so it is written as a spanning part.
 */
function countedPart(content: StructuredFieldContent | undefined, count: number): StructuredFieldContent | undefined {
  if (content?.blockCount == null && content?.blocks == null && count === 0) return content;
  const next: StructuredFieldContent = { ...content };
  delete next.blocks;
  next.blockCount = count;
  return next;
}

/** `field` counting the story blocks of `span`. */
function withBlockCounts(field: ComplexField, span: FieldBlockSpan): ComplexField {
  const { code, result } = span;
  const counts = (content: StructuredFieldContent | undefined, count: number): boolean =>
    content?.blocks === undefined && (content?.blockCount ?? 0) === count;
  if (counts(field.structuredCode, code) && counts(field.structuredResult, result)) return field;
  const next: ComplexField = { ...field };
  const structuredCode = countedPart(field.structuredCode, code);
  const structuredResult = countedPart(field.structuredResult, result);
  if (structuredCode === undefined) delete next.structuredCode;
  else next.structuredCode = structuredCode;
  if (structuredResult === undefined) delete next.structuredResult;
  else next.structuredResult = structuredResult;
  if (field.fieldTree) {
    next.fieldTree = { ...field.fieldTree };
    if (field.fieldTree.code) next.fieldTree.code = structuredCode;
    if (field.fieldTree.result) next.fieldTree.result = structuredResult;
  }
  const lengths = projectedFieldLengths.get(field);
  if (lengths) projectedFieldLengths.set(next, lengths);
  return next;
}

/** The complex fields spanning paragraphs in `content`, tracked ones included, in order. */
function spanningFields(content: readonly ParagraphContent[]): ComplexField[] {
  return content.flatMap((item) =>
    item.type === 'complexField' && spansParagraphs(item)
      ? [item]
      : isTrackedWrapper(item)
        ? spanningFields(item.content as ParagraphContent[])
        : []
  );
}

/** `content` with each field `replacements` names replaced, or `content` when none is. */
function replaceFields(
  content: ParagraphContent[],
  replacements: ReadonlyMap<ComplexField, ComplexField>
): ParagraphContent[] {
  let changed = false;
  const next = content.map((item): ParagraphContent => {
    let replaced: ParagraphContent = item;
    if (item.type === 'complexField') replaced = replacements.get(item) ?? item;
    else if (isTrackedWrapper(item)) {
      const inner = replaceFields(item.content as ParagraphContent[], replacements);
      if (inner !== item.content) replaced = { ...item, content: inner } as ParagraphContent;
    }
    if (replaced !== item) changed = true;
    return replaced;
  });
  return changed ? next : content;
}

function pageReferenceTabs(children: readonly HyperlinkContent[]): number[] | undefined {
  let offset = 0;
  const tabs: number[] = [];
  for (const child of children) {
    if (child.type !== 'run') return undefined;
    for (const item of child.content) {
      if (item.type === 'fieldChar' || item.type === 'instrText') return undefined;
      offset += runContentLength(item);
      if (item.type === 'tab') tabs.push(offset);
    }
  }
  return tabs;
}

/** The text of `content` without suggested insertions; anything but text and tabs reads as U+FFFC. */
function textAsOpened(content: readonly ParagraphContent[]): string {
  return content.map(child => {
    if (child.type === 'hyperlink') return textAsOpened(child.structuredChildren ?? child.children);
    if (child.type === 'deletion' || child.type === 'moveFrom') return textAsOpened(child.content as ParagraphContent[]);
    if (child.type === 'insertion' || child.type === 'moveTo') return '';
    if (child.type !== 'run') return '\uFFFC';
    return child.content.map(item => item.type === 'tab' ? '\t' : item.type === 'text' ? item.text : '\uFFFC').join('');
  }).join('');
}

/**
 * `parts` of the projected link read as `source`, which tracked changes may have split, with what
 * only `source` holds. Its page reference goes back while the last link still has the whole number.
 */
function restoredLinkParts(parts: FieldInlineContent[], source: Hyperlink, spanning: boolean): FieldInlineContent[] {
  const target = ({ href, anchor }: Hyperlink) => href || `#${anchor}`;
  const whole = parts.length === 1 && parts[0]!.type === 'hyperlink';
  const isPart = (part: ParagraphContent): part is Hyperlink =>
    part.type === 'hyperlink' && (whole || target(part) === target(source));
  const restored = (part: ParagraphContent): ParagraphContent => {
    if (isTrackedWrapper(part)) {
      return { ...part, content: (part.content as ParagraphContent[]).map(restored) } as ParagraphContent;
    }
    return isPart(part) ? { ...source, ...part, structuredChildren: part.structuredChildren } : part;
  };
  const links = parts.map(restored) as FieldInlineContent[];
  const at = links.map(isPart).lastIndexOf(true);
  const linked = links.every(part => isPart(part) || isTrackedWrapper(part) || !textAsOpened([part]).includes('\t'));
  const paged = paragraphChartRuns(links).some(run => run.content.some(item => item.type === 'fieldChar'));
  if (spanning && linked && at >= 0 && !paged && textAsOpened(links.slice(at + 1)) === '') {
    links[at] = restorePageReference(links[at] as Hyperlink, source, textAsOpened(links.slice(0, at)));
  }
  return links;
}

/** `link` with the page reference of `source` around its number; `earlier` is the text of the parts before it. */
function restorePageReference(link: Hyperlink, source: Hyperlink, earlier = ''): Hyperlink {
  if (link.children.some(child => child.type === 'run' && child.content.some(item => item.type === 'fieldChar'))) return link;
  const live = (link.structuredChildren ?? link.children).map((child): HyperlinkContent => {
    if (child.type !== 'run' || !child.content.some(item => item.type === 'text' && item.text.includes('\t'))) return child;
    return { ...child, content: child.content.flatMap((item): RunContent[] => {
      if (item.type !== 'text' || !item.text.includes('\t')) return [item];
      return item.text.split(/(\t)/).filter(Boolean).map(text =>
        text === '\t' ? { type: 'tab' } : { ...item, text }
      );
    }) };
  });
  const children = source.structuredChildren ?? source.children;
  const start = children.findIndex(child => child.type === 'run' &&
    child.content.some(item => item.type === 'fieldChar'));
  if (start < 1) return link;
  const markers = children.slice(start).flatMap((child): Run[] => {
    if (child.type !== 'run') return [];
    const [first, ...rest] = child.content;
    if (first?.type === 'fieldChar' && first.charType === 'separate' &&
      rest.length > 0 && rest.every(item => item.type === 'text')) {
      return [{ ...child, content: [first] }];
    }
    return child.content.length > 0 &&
      child.content.every(item => item.type === 'fieldChar' || item.type === 'instrText') ? [child] : [];
  });
  const types = markers.flatMap(run => run.content.flatMap(item => item.type === 'fieldChar' ? [item.charType] : []));
  const instruction = markers.flatMap(run => run.content.flatMap(item => item.type === 'instrText' ? [item.text] : [])).join('');
  const label = children.slice(0, start);
  const labelTabs = pageReferenceTabs(label);
  const tabs = pageReferenceTabs(live);
  const separator = tabs?.at(-1) ?? (tabs && earlier.endsWith('\t') ? 0 : undefined);
  const length = live.reduce((sum, child) => sum + linkChildLength(child), 0);
  const numbered = textAsOpened(children.slice(start)).replaceAll('\uFFFC', '') !== '';
  if (
    separator === undefined || (numbered && separator >= length) ||
    (tabs?.length ?? 0) + earlier.split('\t').length - 1 !== labelTabs?.length ||
    labelTabs?.at(-1) !== label.reduce((sum, child) => sum + linkChildLength(child), 0) ||
    types.join(',') !== 'begin,separate,end' || !/^\s*PAGEREF\b/i.test(instruction) ||
    children[start] !== markers[0] || children.at(-1) !== markers.at(-1) ||
    !markers.at(-1)!.content.every(item => item.type === 'fieldChar' && item.charType === 'end')
  ) return link;
  const restored = insertBoundaries(live, markers.map((_, id) => ({
    id, kind: 'start', offset: id === markers.length - 1 ? length : separator,
  })), boundary => markers[boundary.id]!);
  return linkPart(link, restored as HyperlinkContent[])!;
}

function restoreSpanningPageReferences(
  blocks: BlockContent[], base: readonly BlockContent[], storyId: string,
): BlockContent[] {
  const liveKeys = storyBlockKeys(blocks, storyId);
  const live = new Map(liveKeys.map((key, index) => [key, blocks[index]!]));
  const keys = storyBlockKeys(base, storyId);
  const sources = new Map<string, Paragraph>();
  let end = -1;
  for (const [index, block] of base.entries()) {
    const key = keys[index];
    if (key === undefined || block.type !== 'paragraph') continue;
    const current = live.get(key);
    if (current?.type !== 'paragraph') continue;
    for (const field of spanningFields(block.content)) {
      if (current.content.some(child => child.type === 'complexField' &&
        projectedFieldLengths.has(child) && spansParagraphs(child) && child.instruction === field.instruction)) {
        end = Math.max(end, index + parsedBlockCount(field.structuredCode) + parsedBlockCount(field.structuredResult));
      }
    }
    if (index <= end && current !== block) sources.set(key, block);
  }
  if (sources.size === 0) return blocks;
  return blocks.map((block, index) => {
    const source = sources.get(liveKeys[index] ?? '');
    if (!source || block.type !== 'paragraph') return block;
    const links = source.content.filter((child): child is Hyperlink => child.type === 'hyperlink');
    const content = block.content.map(child => {
      if (child.type !== 'hyperlink') return child;
      const index = links.findIndex(link => link.anchor
        ? link.anchor === child.anchor
        : link.href === child.href && link.rId === child.rId);
      const source = index < 0 ? undefined : links.splice(index, 1)[0];
      return source ? restorePageReference(child, source) : child;
    });
    return content.some((child, index) => child !== block.content[index])
      ? cloneProjectedParagraph(block, { content }) : block;
  });
}

/**
 * `blocks` with each complex field spanning paragraphs counting the story blocks it still spans
 * in this projection, read from `payloads`, each paragraph's spanning field embeds by session
 * key.
 */
function withKeptBlockCounts(
  blocks: BlockContent[],
  storyId: string,
  payloads: ReadonlyMap<string, Attrs[]>
): BlockContent[] {
  if (payloads.size === 0) return blocks;
  const keys = storyBlockKeys(blocks, storyId).map((key) => key?.slice(1));
  let changed = false;
  const next = blocks.map((block, owner) => {
    const key = keys[owner];
    const embeds = key === undefined ? undefined : payloads.get(key);
    if (embeds === undefined || block.type !== 'paragraph') return block;
    const fields = spanningFields(block.content);
    const replacements = new Map(
      fields.map((field, index) => {
        const payload = fields.length === embeds.length ? embeds[index] : undefined;
        return [field, withBlockCounts(field, keptSpan(field, payload, owner, blocks, keys))] as const;
      })
    );
    const content = replaceFields(block.content, replacements);
    if (content === block.content) return block;
    changed = true;
    return cloneProjectedParagraph(block, { content });
  });
  return changed ? next : blocks;
}

/** A projected block plus a fingerprint of the story inputs it was built from. */
interface ProjectedBlockMemo {
  tableBaseline?: YrsTableInheritance;
  tableSourcePrefix?: string;
  /** Whether the table is one of the opened file, which `tableSourcePrefix` then names. */
  isOpenedTable?: boolean;
  /** The table in the opened file, also after saves whose projection became the base. */
  openedTable?: Table;
  /** Bucket key for locating same-container candidates (first cell story / child story). */
  key?: string;
  /** Snapshot of the raw story inputs the block was built from. */
  inputs?: readonly unknown[];
  /** Container cell/child content arrays in payload order (tables, block SDTs). */
  children?: readonly BlockContent[][];
  /** Session key of the pilcrow a paragraph was projected from. */
  sessionKey?: string;
  /** The breaks of a projected paragraph that seeding moves behind it as block embeds. */
  trailing?: readonly BlockBreakKind[];
  sourceRuns?: OriginalRunBoundary[];
  opened?: OpenedBreaks;
}

interface ProjectedStory {
  commentsKey: string;
  blocks: BlockContent[];
}

/** Per-session projection reuse state shared across `yrsToDocument` calls. */
interface SessionProjectionMemo {
  /** An op without story scope ran; every story counts dirty except `clean` ones. */
  wholesale: boolean;
  clean: Set<string>;
  dirty: Set<string>;
  stories: Map<string, ProjectedStory>;
  /** The story each nested story was last projected inside. */
  parents: Map<string, string>;
}

const projectedBlocks = new WeakMap<BlockContent, ProjectedBlockMemo>();

function cloneProjectedParagraph(
  paragraph: Paragraph,
  changes: Partial<Paragraph> = {},
  identity: Paragraph = paragraph
): Paragraph {
  const clone: Paragraph = { ...paragraph, ...changes };
  const memo = projectedBlocks.get(identity);
  if (memo?.sessionKey) {
    projectedBlocks.set(clone, { sessionKey: memo.sessionKey, sourceRuns: memo.sourceRuns, opened: memo.opened });
  }
  return clone;
}

/** The session key of the pilcrow a projected paragraph was built from. @internal */
export function projectedSessionKey(paragraph: Paragraph): string | undefined {
  return projectedBlocks.get(paragraph)?.sessionKey;
}

/**
 * A content-control value's display blocks, each paragraph taking the Word
 * paragraph ID and session key of the child paragraph it replaces in order.
 */
function carryParagraphIdentities(
  replacement: BlockContent[],
  replaced: readonly BlockContent[]
): BlockContent[] {
  const previous = replaced.filter((block): block is Paragraph => block.type === 'paragraph');
  let index = 0;
  return replacement.map((block) => {
    if (block.type !== 'paragraph') return block;
    const source = previous[index++];
    if (!source?.paraId) return block;
    return cloneProjectedParagraph(block, { paraId: source.paraId }, source);
  });
}

/**
 * `blocks` with paragraphs of their own, in table cells too, each still the
 * session paragraph it was projected from: a save edits these, not the
 * projection the next one reuses. @internal
 */
export function ownProjectedParagraphs(blocks: readonly BlockContent[]): BlockContent[] {
  return blocks.map((block) => {
    if (block.type === 'paragraph') {
      return cloneProjectedParagraph(block);
    }
    if (block.type !== 'table') return block;
    const own: Table = {
      ...block,
      rows: block.rows.map((row) => ({
        ...row,
        cells: row.cells.map((cell) => ({ ...cell, content: ownProjectedParagraphs(cell.content) })),
      })),
    };
    const prior = projectedBlocks.get(block);
    if (prior) {
      projectedBlocks.set(own, {
        tableBaseline: prior.tableBaseline,
        tableSourcePrefix: prior.tableSourcePrefix,
        isOpenedTable: prior.isOpenedTable,
        openedTable: prior.openedTable,
      });
    }
    return own;
  });
}
const sessionProjectionMemos = new WeakMap<YrsSession, SessionProjectionMemo>();

function sessionProjectionMemo(session: YrsSession): SessionProjectionMemo {
  let memo = sessionProjectionMemos.get(session);
  if (!memo) {
    memo = {
      wholesale: true,
      clean: new Set(),
      dirty: new Set(),
      stories: new Map(),
      parents: new Map(),
    };
    sessionProjectionMemos.set(session, memo);
  }
  return memo;
}

/** Structural equality over JSON-shaped story inputs — allocation-free sig check. */
function sameJson(a: unknown, b: unknown): boolean {
  if (a === b) return true;
  if (Array.isArray(a) && Array.isArray(b)) {
    return a.length === b.length && a.every((entry, index) => sameJson(entry, b[index]));
  }
  const left = asObject(a);
  const right = asObject(b);
  if (!left || !right) return false;
  const keys = Object.keys(left);
  return (
    keys.length === Object.keys(right).length &&
    keys.every((key) => key in right && sameJson(left[key], right[key]))
  );
}

const NESTED_STORY_ID = /^(.*?)(?::t\d+:r\d+c\d+(?:~\d+)?|:sdt\d+)$/;

interface SourceIndentScan {
  styles: Set<string>;
  parts: Set<string>;
}

const sourceIndentScans = new WeakMap<ArrayBuffer, SourceIndentScan | null>();
const legacyZeroIndentBaseline: ParagraphFormatting = { indentLeft: 0, indentRight: 0 };

function readSourceIndentScan(buffer: ArrayBuffer | undefined): SourceIndentScan | null {
  if (!buffer) return null;
  const cached = sourceIndentScans.get(buffer);
  if (cached !== undefined) return cached;
  const parts = new Set<string>();
  let xml: string | null;
  try {
    const container = readDocxContainer(buffer);
    const hasUnparsedDirectIndents = container.paths().some((part) => {
      if (!part.endsWith('.xml') || part === 'word/styles.xml' || part === 'word/numbering.xml') {
        return false;
      }
      const text = container.text(part);
      if (text === null || /<(?:[\w.-]+:)?ind(?=\s)[^<>]*\s(?:[\w.-]+:)?(?:startChars|endChars)\s*=/.test(text)) {
        return true;
      }
      parts.add(part);
      return false;
    });
    xml = hasUnparsedDirectIndents ? null : container.text('word/styles.xml');
  } catch {
    xml = null;
  }
  if (!xml) {
    sourceIndentScans.set(buffer, null);
    return null;
  }

  const styles = new Set<string>();
  const parents: string[] = [];
  let styleId = '';
  for (const [, close, name, attributes, empty] of xml.matchAll(
    /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<(\/?)(?:[\w.-]+:)?([\w.-]+)((?:\s+[\w.:-]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>/g
  )) {
    if (!name) continue;
    if (close) {
      parents.pop();
      continue;
    }
    if (name === 'style' && parents.length === 1 && parents[0] === 'styles') {
      styleId = styleIndentAttribute(attributes ?? '', 'styleId') ?? '';
    }
    if (name === 'bidi' || (name === 'ind' && /\s+(?:[\w.-]+:)?(?:start|end|[\w.-]+Chars)\s*=/.test(attributes ?? ''))) {
      const path = parents.join('/');
      if (path === 'styles/style/pPr' && styleId) styles.add(styleId);
      if (path === 'styles/docDefaults/pPrDefault/pPr') styles.add('');
    }
    if (!empty) parents.push(name);
  }
  const scan = { styles, parts };
  sourceIndentScans.set(buffer, scan);
  return scan;
}

function styleIndentAttribute(attributes: string, name: string): string | undefined {
  const match = [...attributes.matchAll(/\s+(?:[\w.-]+:)?([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)]
    .find(([, local]) => local === name);
  return (match?.[2] ?? match?.[3])?.replace(/&(amp|apos|gt|lt|quot|#\d+|#x[\da-fA-F]+);/g, (entity, value: string) => {
    if (!value.startsWith('#')) {
      return ({ amp: '&', apos: "'", gt: '>', lt: '<', quot: '"' } as Record<string, string>)[value] ?? entity;
    }
    const code = value.startsWith('#x') ? Number.parseInt(value.slice(2), 16) : Number(value.slice(1));
    return code <= 0x10ffff ? String.fromCodePoint(code) : entity;
  });
}

/** Page and column breaks the layout gives a block of their own, ahead of a paragraph. */
const isBlockBreak = (item: InlineItem): boolean =>
  item.kind === 'embed' && blockBreakKind(item.embedKind) !== null;

type BlockBreakKind = 'page' | 'column';

function blockBreakKind(embedKind: string): BlockBreakKind | null {
  return embedKind === 'pageBreak' ? 'page' : embedKind === 'columnBreak' ? 'column' : null;
}

type FlowToken = BlockBreakKind | 'visible';

/** Whether the session being written holds the fields inside tracked changes. */
let fieldsInChanges = false;

/** Fields out of a resolved change, whose breaks were not laid out when the change was read. */
const resolvedFields = new WeakSet<ParagraphContent>();

function markResolvedFields(content: readonly ParagraphContent[], source: Paragraph | undefined): void {
  const plain = (source?.content ?? []).filter(isField);
  const held = (source?.content ?? []).flatMap(child => isTrackedWrapper(child) ? (child.content as ParagraphContent[]).filter(isField) : [])
    .concat(plain.filter(field => resolvedFields.has(field)));
  if (held.length === 0) return;
  const outside = plain.filter(field => !resolvedFields.has(field));
  const shown = (field: SimpleField | ComplexField) => field.type === 'simpleField' ? field.content : field.fieldResult;
  for (const child of content) {
    if (!isField(child)) continue;
    const same = (field: SimpleField | ComplexField) => field.type === child.type &&
      field.instruction === child.instruction && sameJson(shown(field), shown(child));
    if (held.some(same) && !outside.some(same)) resolvedFields.add(child);
  }
}

function runFlowTokens(run: Run, tokens: FlowToken[]): void {
  for (const content of run.content) {
    if (content.type === 'break' && (content.breakType === 'page' || content.breakType === 'column')) {
      tokens.push(content.breakType);
    } else if (content.type !== 'text' || content.text.length > 0) tokens.push('visible');
  }
}

/** The page and column breaks of `content` and what stands between them, in order. @internal */
export function flowTokens(content: readonly ParagraphContent[], tokens: FlowToken[] = []): FlowToken[] {
  for (const item of content) {
    if (item.type === 'run') runFlowTokens(item, tokens);
    else if (resolvedFields.has(item)) tokens.push('visible');
    else if (item.type === 'hyperlink') {
      for (const child of item.children) if (child.type === 'run') runFlowTokens(child, tokens);
    } else if (item.type === 'simpleField') {
      for (const child of item.content) if (child.type === 'run') runFlowTokens(child, tokens);
    } else if (item.type === 'complexField') {
      for (const child of [...item.fieldCode, ...item.fieldResult]) runFlowTokens(child, tokens);
    } else if (item.type === 'inlineSdt') flowTokens(item.content as ParagraphContent[], tokens);
    else if (item.type === 'insertion' || item.type === 'deletion' || item.type === 'moveFrom' || item.type === 'moveTo') {
      for (const child of item.content) {
        if (isField(child)) {
          if (fieldsInChanges) tokens.push('visible');
        } else if (child.type !== 'hyperlink' && child.type !== 'inlineSdt') flowTokens([child as ParagraphContent], tokens);
      }
    } else if (item.type === 'mathEquation') tokens.push('visible');
  }
  return tokens;
}

function leadingBlockBreaks(paragraph: Paragraph): BlockBreakKind[] {
  const tokens = flowTokens(paragraph.content);
  if (!tokens.includes('visible')) return tokens.slice(0, tokens.lastIndexOf('column') + 1) as BlockBreakKind[];
  return tokens[0] === 'column' ? ['column'] : [];
}

/** The breaks of `paragraph` that seeding moves behind it as block embeds, in order. */
function trailingBlockBreaks(paragraph: Paragraph): BlockBreakKind[] {
  const tokens = flowTokens(paragraph.content);
  if (!tokens.includes('visible')) return tokens.slice(tokens.lastIndexOf('column') + 1) as BlockBreakKind[];
  const trailing: BlockBreakKind[] = [];
  let leading = false;
  let visible = false;
  for (const token of tokens) {
    if (token === 'visible') visible = true;
    else if (visible || leading) trailing.push(token);
    else leading = true;
  }
  return trailing;
}

/** Stories a committed op touched; `all` invalidates the whole session. */
export function noteYrsStoriesDirty(
  session: YrsSession,
  stories: 'all' | string | Iterable<string>
): void {
  const memo = sessionProjectionMemo(session);
  if (stories === 'all') {
    memo.wholesale = true;
    memo.clean.clear();
    memo.dirty.clear();
    memo.stories.clear();
    memo.parents.clear();
    return;
  }
  const queue = typeof stories === 'string' ? [stories] : [...stories];
  const queued = new Set(queue);
  for (let index = 0; index < queue.length; index += 1) {
    const story = queue[index]!;
    memo.dirty.add(story);
    memo.clean.delete(story);
    memo.stories.delete(story);
    const parent = memo.parents.get(story) ?? NESTED_STORY_ID.exec(story)?.[1];
    if (parent && !queued.has(parent)) {
      queued.add(parent);
      queue.push(parent);
    }
  }
}

const EMPTY_BLOCKS: BlockContent[] = [];

/** A Yrs item, with the bytes that follow it in an encoded sticky position. */
interface StickyItem {
  client: number;
  clock: number;
  rest: Uint8Array;
}

/** The item a sticky position is held by: a zero, client and clock, each of variable length. */
function stickyItem({ encoded }: YrsStickyPosition): StickyItem | undefined {
  let at = 0;
  const next = (): number => {
    let value = 0;
    for (let scale = 1; at < encoded.length; scale *= 128) {
      const byte = encoded[at++]!;
      value += (byte & 127) * scale;
      if (byte < 128) return value;
    }
    return NaN;
  };
  return next() === 0 ? { client: next(), clock: next(), rest: encoded.slice(at) } : undefined;
}

/** The end of an encoded sticky position that holds to the unit in front of it. */
const BEHIND = Uint8Array.of(65);

function encodedItem({ client, clock, rest }: StickyItem): Uint8Array {
  const bytes = [0];
  for (let value of [client, clock]) {
    for (; value > 127; value = Math.floor(value / 128)) bytes.push((value % 128) + 128);
    bytes.push(value);
  }
  return Uint8Array.from([...bytes, ...rest]);
}

class SaveContext {
  readonly storyIds: Set<string>;
  readonly warnings: string[] = [];
  private readonly baseParagraphs: Map<string, Paragraph>;
  private readonly referenceRuns = new Map<number, Run>();
  private readonly commentParents = new Map<number, number>();
  private readonly hasCommentReferenceStyle: boolean;
  private readonly baseStories: Map<string, readonly BlockContent[]>;
  private readonly baseChartDrawings = new Map<string, Map<string, string>>();
  private readonly comments: Map<string, Array<{ id: number; start: number; end: number }>>;
  private readonly base: Document;
  private readonly addedNotes: ReadonlySet<number>;
  private crossing: ReadonlyMap<number, CrossingComment> | undefined;
  /** Per comment, whether this save writes its source range across stories whole. */
  private readonly whole = new Map<number, boolean>();
  private readonly liveSegments = new Map<string, YrsStorySegment[]>();
  private readonly savedComments: Set<number>;
  /** The comments with a listed reply whose range marks are taken from the comment's own. */
  private readonly repliedWithoutRange: Set<number>;
  /** Per story, the comment ranges of it and of the stories nested in it, which key its blocks. */
  private readonly subtreeComments = new Map<string, Map<string, unknown>>();
  private rawMarks: Map<string, YrsRawMark[]> | null = null;
  private readonly memo: SessionProjectionMemo;
  private readonly styles: StyleResolver;
  private readonly syntheticDefaults: boolean;
  private readonly inherited = new Map<string, ParagraphFormatting | undefined>();
  private readonly complexStyleIndents = new Map<string, boolean>();
  private readonly styleDefinitions: Document['package']['styles'];
  private runInheritance: YrsRunInheritance | null = null;
  private readonly inheritedRuns = new Map<string, TextFormatting>();
  private readonly sourceTables = new Map<string, Table>();

  sourceTable(prefix: string): Table | undefined {
    return this.sourceTables.get(prefix);
  }
  private readonly tableBaselines = new Map<Table, YrsTableInheritance>();
  private readonly payloadBaselines = new WeakMap<TablePayload, YrsTableInheritance>();
  /** The prefix that the cell stories of a table of the opened file have. */
  private readonly openedPrefixes = new WeakMap<TablePayload, string>();
  /** The opened table of each payload with merged rows. */
  readonly openedTables = new WeakMap<TablePayload, Table>();
  private readonly sourceCells = new Map<string, YrsTableInheritance['rows'][number][number]>();
  private readonly cellParagraphs = new Map<string, ParagraphFormatting | undefined>();
  private readonly cellRuns = new Map<string, TextFormatting | undefined>();

  constructor(
    private readonly session: YrsSession,
    base: Document,
    commentIds?: ReadonlyMap<number, string>,
    private readonly revisionIds?: RevisionIds,
    private readonly fallback: ReadonlySet<number> = new Set()
  ) {
    this.storyIds = new Set(session.storyIds());
    this.baseStories = collectBaseStories(session, base);
    const heldPrefixes = new Set<string>();
    for (const [storyId, blocks] of this.baseStories) {
      let tableIndex = 0;
      for (const block of blocks) {
        if (block.type !== 'table') continue;
        const prior = projectedBlocks.get(block);
        const prefix = prior?.tableSourcePrefix ?? `${storyId}:t${tableIndex}`;
        // A table told by its place may have the prefix of an opened one, which keeps it.
        if (prior?.isOpenedTable) heldPrefixes.add(prefix);
        if (prior?.isOpenedTable || !heldPrefixes.has(prefix)) this.sourceTables.set(prefix, block);
        tableIndex += 1;
      }
      const scoped = new Map<string, string>();
      collectChartDrawings(blocks, scoped);
      if (scoped.size > 0) this.baseChartDrawings.set(storyId, scoped);
    }
    this.baseParagraphs = collectBaseParagraphs(this.baseStories);
    for (const paragraph of this.baseParagraphs.values()) {
      for (const run of paragraphChartRuns(paragraph.content)) {
        for (const entry of run.content) {
          if (entry.type === 'commentReference' && entry.id !== undefined) {
            this.referenceRuns.set(entry.id, run);
          }
        }
      }
    }
    for (const comment of base.package.document.comments ?? []) {
      if (comment.parentId !== undefined) this.commentParents.set(comment.id, comment.parentId);
    }
    this.hasCommentReferenceStyle = (base.package.styles?.styles ?? [])
      .some(style => style.styleId === 'CommentReference' && style.type === 'character');
    this.comments = commentRanges(session, base.package.document.comments, commentIds);
    this.base = base;
    this.addedNotes = addedFootnoteIds(base);
    this.savedComments = new Set((base.package.document.comments ?? []).map((comment) => comment.id));
    const ranged = new Set([...this.comments.values()].flatMap((ranges) => ranges.map((range) => range.id)));
    this.repliedWithoutRange = new Set(
      (base.package.document.comments ?? []).flatMap((comment) =>
        comment.parentId != null && !ranged.has(comment.id) ? [comment.parentId] : []
      )
    );
    this.memo = sessionProjectionMemo(session);
    this.styleDefinitions = base.package.styles;
    this.fontScheme = base.package.theme?.fontScheme;
    this.styles = createStyleResolver(base.package.styles);
    const defaultStyle = this.styles.getDefaultParagraphStyle();
    this.syntheticDefaults =
      defaultStyle !== undefined && !(base.package.styles?.styles ?? []).includes(defaultStyle);
    for (const [story, ranges] of this.comments) {
      const seen = new Set<string>();
      for (
        let owner: string | undefined = story;
        owner !== undefined && !seen.has(owner);
        owner = this.memo.parents.get(owner) ?? NESTED_STORY_ID.exec(owner)?.[1]
      ) {
        seen.add(owner);
        const nested = this.subtreeComments.get(owner) ?? new Map<string, unknown>();
        nested.set(story, ranges);
        this.subtreeComments.set(owner, nested);
      }
    }
  }

  /** The kept empty inline elements of `storyId`, by offset and source order. */
  /** The text of a paragraph now, and the row of the units it was opened with, which ends at the unit of its `mark`. */
  private openedRow(text: string, mark: YrsLoc, items: readonly InlineItem[]) {
    const now = items.map((item) => item.kind === 'text' ? item.text : isBlockBreak(item) ? '' : '\uFFFC').join('');
    const item = (at: YrsLoc) => stickyItem(this.session.encodeStickyPosition(at));
    const end = item(mark);
    if (!end || end.clock <= text.length) return undefined;
    /** Where the item of the row numbered `clock` stands now. */
    const placed = (clock: number): YrsLoc | undefined => {
      const at = this.session.resolveStickyPosition({ story: mark.story, encoded: encodedItem({ ...end, clock }) });
      const found = at && item(at);
      return found?.client === end.client && found.clock === clock ? at! : undefined;
    };
    return { now, hoisted: mark.offset - now.length, end, item, placed };
  }

  /**
   * Where the breaks of `opened` stand now, by the ids of the units beside them: opening numbers
   * the units of a paragraph, its mark and the breaks behind it in one row. `stamps` are the marks
   * of the live breaks behind it. Undefined unless every live break is one from opening, which at
   * the end of the story takes that none is gone, and `partial` when only the breaks the story
   * does not hold have a clear place.
   */
  private breakPlaces(
    { text, breaks }: OpenedBreaks,
    mark: YrsLoc,
    behind: string | undefined,
    items: readonly InlineItem[],
    live: LiveParagraphBreaks,
    stamps: readonly Attrs[],
    lengths: ReadonlyMap<string, number>
  ): LiveParagraphBreaks['places'] {
    const { story, paraId } = mark;
    const row = this.openedRow(text, mark, items);
    if (!row) return undefined;
    const { now, hoisted, end, item, placed } = row;
    const outside = (clock: number): boolean =>
      !this.session.resolveStickyPosition({ story, encoded: encodedItem({ ...end, clock }) });
    // In front of the row and of its hoisted breaks stands the mark of the paragraph before, or nothing of
    // this story. Otherwise the row is not as long as `text`, or `mark` is that of a paragraph this one was joined to.
    for (let before = 1; ; before += 1) {
      const front = placed(end.clock - text.length - before);
      if (!front && outside(end.clock - text.length - before) && !outside(end.clock - text.length)) break;
      if (!front || front.offset !== (front.paraId === paraId ? hoisted - before : lengths.get(front.paraId))) return undefined;
      if (front.paraId !== paraId) break;
    }
    const seen = breaks.filter(({ unseen }) => !unseen);
    const leading = text !== '' && seen[0]?.type === 'page' && seen[0].offset === 0 ? 1 : 0;
    if (live.leadingPage && leading === 0) return undefined;
    /** The live breaks with their marks. */
    const kept = new Map<OpenedBreaks['breaks'][number], Attrs | undefined>();
    if (live.leadingPage) kept.set(seen[0]!, undefined);
    let last = leading - 1;
    if (behind === undefined && live.trailing.length > 0 && live.trailing.length !== seen.length - leading) return undefined;
    for (const [offset, kind] of live.trailing.entries()) {
      const found: StickyItem | undefined = behind === undefined ? { ...end, clock: end.clock + 1 + offset } : item({ story, paraId: behind, offset });
      const index = found?.client === end.client ? leading + found.clock - end.clock - 1 : -1;
      if (seen[index]?.type !== kind || index <= last) return undefined;
      kept.set(seen[index]!, stamps[offset]);
      last = index;
    }
    /** The offset in the paragraph now of the opened unit nearest to `index` before `stop` that is still in it. */
    const unit = (index: number, stop: number): number | undefined => {
      for (const step = index < stop ? 1 : -1; index !== stop; index += step) {
        const at = placed(end.clock - text.length + index);
        if (at?.paraId === paraId && now[at.offset - hoisted] === text[index]) return at.offset - hoisted;
      }
      return undefined;
    };
    const places: BreakPlace[] = [];
    let partial = false;
    for (const entry of breaks) {
      const { offset, type, unseen } = entry;
      if (unseen ? (unit(offset - 1, unseen.from - 1) ?? unit(offset, unseen.to)) === undefined : partial || !kept.has(entry)) continue;
      const inside = entry.holders.findIndex((holder) => holder.type === 'control');
      const control = inside < 0 ? undefined : unit(offset, offset + 1);
      const before = unit(offset - 1, -1);
      const after = unit(offset, text.length);
      // The story holds a break that closed its paragraph behind it: words typed at the end stand in front.
      let at = leading === 1 && entry === seen[0] && inside < 0 ? 0 : offset === text.length ? now.length : after ?? (before ?? -1) + 1;
      // Words typed between the units beside a break, or a change that went with all its text, leave no clear place.
      const parted = offset > 0 && offset < text.length && [unit(offset - 1, offset - 2), unit(offset, offset + 1)];
      let clear = !parted || parted.includes(undefined) || parted[1] === parted[0]! + 1;
      const holders: BreakPlace['holders'] = [];
      for (const [index, holder] of entry.holders.entries()) {
        if (inside >= 0 && index >= inside) {
          if (control !== undefined) holders.push(holder);
        } else if (holder.type !== 'change') holders.push(holder);
        else {
          const { from, to, change } = holder;
          const front = offset > from ? unit(Math.min(offset, to) - 1, from - 1) : undefined;
          const behind = offset < to ? unit(Math.max(offset, from), to) : undefined;
          const beside = (inside >= 0 ? [control] : [front, behind]).filter((found) => found !== undefined);
          if (from === to || beside.length > 0) holders.push({ ...holder, beside });
          else clear &&= Array.from({ length: to - from }, (_, index) => placed(end.clock - text.length + from + index)).some(Boolean);
          // A moved break belongs inside the range marks of its move.
          if (inside < 0 && change.type.startsWith('move')) at = behind ?? (front === undefined ? at : front + 1);
        }
      }
      if (inside < 0 && !unseen && !clear) {
        partial = true;
        continue;
      }
      const stamp = kept.get(entry);
      for (const [key, kind, type, move] of [
        ['ins', 'insertion', 'insertion', 'moveTo'], ['del', 'deletion', 'deletion', 'moveFrom'],
      ] as const) {
        const info = trackedInfo(stamp?.[key], false, mappedRevisionId(stamp?.[key], kind, this.revisionIds));
        if (!info || holders.some((holder) => holder.type === 'change' && (holder.change.type === type || holder.change.type === move))) continue;
        const holder: BreakHolder = {
          type: 'change', change: { type: asObject(stamp?.[key])?.isMovePair === true ? move : type, info }, from: 0, to: 0,
        };
        // A link holds no change here: the change goes around it.
        const link = holders.findIndex((entry) => entry.type === 'link');
        if (link < 0) holders.push(holder);
        else holders.splice(link, 0, holder);
      }
      places.push({ at, type, holders, unseen: unseen !== undefined });
    }
    const placeable = partial ? places.filter((place) => place.unseen) : places;
    return placeable.length > 0 ? { units: now.length, breaks: placeable, partial } : undefined;
  }

  /**
   * `breakPlaces` for a paragraph whose breaks are in no change, link or control. Undefined unless
   * every break is the one from opening with a unit still beside it.
   */
  private ordinaryBreakPlaces(
    { text, breaks }: OpenedBreaks,
    mark: YrsLoc,
    behind: string | undefined,
    items: readonly InlineItem[],
    live: LiveParagraphBreaks,
    lengths: ReadonlyMap<string, number>
  ): LiveParagraphBreaks['places'] {
    const { story, paraId } = mark;
    const leading = live.leadingPage ? 1 : 0;
    const row = this.openedRow(text, mark, items);
    if (!row || breaks.length !== leading + live.trailing.length) return undefined;
    const { now, hoisted, end, item, placed } = row;
    const same = (found: StickyItem | undefined, client: number, clock: number) =>
      found?.client === client && found.clock === clock;
    if (leading === 1 && (breaks[0]!.type !== 'page' || breaks[0]!.offset > 0)) return undefined;
    for (const [offset, kind] of live.trailing.entries()) {
      const own = { ...end, clock: end.clock + 1 + offset };
      if (breaks[leading + offset]!.type !== kind || behind === undefined || !same(item({ story, paraId: behind, offset }), own.client, own.clock)) return undefined;
      // A deleted break can still be the first at the place of the one that came for it.
      const at = this.session.resolveStickyPosition({ story, encoded: encodedItem({ ...own, rest: BEHIND }) });
      if (at?.offset !== offset + 1) return undefined;
    }
    /** Where the item stands, and whether it is not deleted: a deleted one keeps its place, and has no side behind it. */
    const standing = (found: StickyItem): { at: YrsLoc; live: boolean } | undefined => {
      const [front, back] = [end.rest, BEHIND].map((rest) =>
        this.session.resolveStickyPosition({ story, encoded: encodedItem({ ...found, rest }) }));
      return front && back ? { at: front, live: back.offset > front.offset } : undefined;
    };
    /** Where an opened unit stands in the paragraph. One that undo brought back is not told from those beside it. */
    const stand = (index: number): { at: number; live: boolean } | undefined => {
      const clock = end.clock - text.length + index;
      const unit = standing({ ...end, clock });
      if (unit?.at.paraId !== paraId) return undefined;
      const there = unit.live ? item(unit.at) : undefined;
      if (there && !same(there, end.client, clock) && standing(there)?.live !== false) return undefined;
      return { at: unit.at.offset - hoisted, live: unit.live };
    };
    // In front of the row and of its hoisted breaks stands the mark of the paragraph before. Otherwise the
    // row is not as long as `text`, or `mark` is that of a paragraph this one was joined to.
    const inStory = (clock: number) => clock >= 0 && this.session.resolveStickyPosition({ story, encoded: encodedItem({ ...end, clock }) }) !== null;
    for (let before = 1; ; before += 1) {
      const first = end.clock - text.length - before;
      // The row of the first paragraph opens its story.
      if (lengths.keys().next().value === paraId && inStory(first + 1) && !inStory(first)) break;
      const front = placed(first);
      if (!front || front.offset !== (front.paraId === paraId ? hoisted - before : lengths.get(front.paraId))) return undefined;
      if (front.paraId !== paraId) break;
    }
    // A line that reads as it did, with its breaks between the units they were between, is not asked for more:
    // asking for a unit walks the document.
    if (now === text && text !== '' && breaks.every(({ offset }) => {
      if (offset === 0 || offset === text.length) return true;
      const back = { ...end, clock: end.clock - text.length + offset };
      const [front, behind] = [{ ...back, clock: back.clock - 1 }, back].map((found) =>
        this.session.resolveStickyPosition({ story, encoded: encodedItem({ ...found, rest: BEHIND }) }));
      return front?.paraId === paraId && front.offset === hoisted + offset && behind?.offset === front.offset + 1 &&
        same(item(front), back.client, back.clock);
    })) return { units: now.length, breaks: breaks.map(({ offset, type }) => ({ at: offset, type, holders: [], unseen: false })), partial: false, ordinary: { clear: true } };
    const struck = (at: number): boolean => {
      let end = 0;
      const holder = items.find((entry) => (end += entry.kind === 'text' ? entry.text.length : isBlockBreak(entry) ? 0 : 1) > at);
      return holder?.attributes.del !== undefined && holder.attributes.del !== null;
    };
    /** Whether an opened unit from `index` on still stands; not asked for more than a line of deleted ones. */
    const standsBehind = (index: number): boolean => {
      for (let next = index; next < Math.min(text.length, index + 80); next += 1) if (stand(next)?.live) return true;
      return false;
    };
    let clear = true;
    const places: BreakPlace[] = [];
    for (const [index, { offset, type }] of breaks.entries()) {
      const first = index === 0 && leading === 1;
      const closing = offset === text.length;
      if (text === '') return undefined;
      // The story holds a break that closed its paragraph behind it: words typed at the end stand in front.
      let at = closing && !first ? now.length : 0;
      if (offset > 0 && !closing) {
        const [front, back] = [stand(offset - 1), stand(offset)];
        if (!front || !back) return undefined;
        const close = front.at + (front.live ? 1 : 0);
        if (front.live && !struck(front.at)) {
          // Text typed at a break stands behind it, unless nothing else is left there.
          if (!back.live && close < now.length && !standsBehind(offset + 1)) return undefined;
          at = close;
        } else {
          // New text here can be typed behind the break, or replace the unit in front of it.
          if (!back.live) return undefined;
          at = back.at;
          clear &&= close === back.at;
        }
      }
      places.push({ at, type, holders: [], unseen: false });
    }
    return { units: now.length, breaks: places, partial: false, ordinary: { clear } };
  }

  private storyRawMarks(storyId: string): readonly YrsRawMark[] {
    if (!this.rawMarks) {
      this.rawMarks = new Map();
      for (const mark of this.session.resolveRawMarks()) {
        const marks = this.rawMarks.get(mark.story) ?? [];
        marks.push(mark);
        this.rawMarks.set(mark.story, marks);
      }
    }
    return this.rawMarks.get(storyId) ?? [];
  }

  private storyIsClean(storyId: string): boolean {
    return this.memo.wholesale
      ? this.memo.clean.has(storyId)
      : !this.memo.dirty.has(storyId);
  }

  /** The source comments crossing stories; no scan when the document lists no comment. */
  private crossingComments(): ReadonlyMap<number, CrossingComment> {
    return (this.crossing ??=
      this.savedComments.size > 0 ? openedCrossingComments(this.session, this.base) : new Map());
  }

  private segmentsOf(story: string): YrsStorySegment[] {
    let segments = this.liveSegments.get(story);
    if (!segments) {
      segments = this.session.storySegments(story);
      this.liveSegments.set(story, segments);
    }
    return segments;
  }

  /**
   * Whether this save writes the source range of `id` across stories whole: its start, its end
   * before its reference in the far story, and the reference. Otherwise the range is written as
   * the session holds it, cut at the end of the paragraph it starts in. Decided once per projection.
   */
  private writesWhole(id: number): boolean {
    let whole = this.whole.get(id);
    if (whole === undefined) {
      const source = this.crossingComments().get(id);
      whole =
        source !== undefined &&
        !this.fallback.has(id) &&
        this.startLive(id, source) &&
        this.farStoryLive(source) &&
        this.referenceLive(id, source) &&
        this.savedComments.has(id) &&
        !this.repliedWithoutRange.has(id);
      this.whole.set(id, whole);
    }
    return whole;
  }

  /** The comments this projection writes across stories, each with the root story it starts in. */
  writtenWhole(): Map<number, string> {
    const written = new Map<number, string>();
    for (const [id, whole] of this.whole) {
      const source = this.crossing?.get(id);
      if (whole && source) written.set(id, source.start.part);
    }
    return written;
  }

  /** The start is live: ranged by the session in its source story alone, or in a live drawing. */
  private startLive(id: number, { start }: CrossingComment): boolean {
    const stories = [...this.comments].flatMap(([story, ranges]) =>
      ranges.some((range) => range.id === id) ? [story] : []
    );
    if (start.carried) return stories.length === 0 && this.carriedLive(start.story, id, ['start']);
    return stories.length === 1 && stories[0] === start.story;
  }

  /** The story the source end was found in is live. */
  private farStoryLive({ end }: CrossingComment): boolean {
    return this.storyIds.has(end.story);
  }

  /**
   * The reference is live where the end goes: exactly one reference run of the comment in the far
   * story and none in the story it starts in, or the live drawing carrying both end and reference.
   */
  private referenceLive(id: number, { start, end }: CrossingComment): boolean {
    if (end.carried) return this.carriedLive(end.story, id, ['end', 'reference']);
    const references = (story: string): number =>
      this.segmentsOf(story).filter((segment) =>
        segment.kind === 'embed' &&
        segment.payload.modelKind === 'commentReference' &&
        Number(segment.payload.commentId) === id
      ).length;
    return references(end.story) === 1 && (start.story === end.story || references(start.story) === 0);
  }

  private carriedLive(story: string, id: number, kinds: CommentMarkKind[]): boolean {
    return this.storyIds.has(story) && this.segmentsOf(story).some((segment) =>
      segment.kind === 'embed' && kinds.every((kind) => holdsCommentMark(segment.payload, kind, id))
    );
  }

  /**
   * Of the comments crossing into or out of `storyId` or a story nested in it, the ones written
   * whole: those whose session end in this story is not written, and those whose end goes before
   * their reference here.
   */
  private crossingIn(storyId: string): { key: string; heldOpen: Set<number>; endsHere: Set<number> } {
    const heldOpen = new Set<number>();
    const endsHere = new Set<number>();
    const whole: number[] = [];
    for (const [id, { start, end }] of this.crossingComments()) {
      if (!withinStory(start.story, storyId) && !withinStory(end.story, storyId)) continue;
      if (!this.writesWhole(id)) continue;
      whole.push(id);
      if (!start.carried && start.story === storyId) heldOpen.add(id);
      if (!end.carried && end.story === storyId) endsHere.add(id);
    }
    return { key: whole.length > 0 ? `|whole:${whole.join(',')}` : '', heldOpen, endsHere };
  }

  sectionChanged(paraId: string, properties: Paragraph['sectionProperties']): boolean {
    return !sectionPropertiesEqual(this.baseParagraphs.get(paraId)?.sectionProperties, properties);
  }

  private inheritance(): YrsRunInheritance {
    return (this.runInheritance ??= this.session.runInheritance(this.styleDefinitions));
  }

  private prepareTable(payload: TablePayload, parent: string): void {
    const cells = (Array.isArray(payload.rows) ? payload.rows : [])
      .flatMap((row) => Array.isArray(row.cells) ? row.cells : []);
    // The story of a cell that an edit added ends in `~` and the client.
    const opened = cells.map((cell) => asString(cell.story)?.match(/^(.*:t\d+):r\d+c\d+$/)?.[1]).find((prefix) => prefix !== undefined);
    if (opened !== undefined) this.openedPrefixes.set(payload, opened);
    let source: { prefix: string; table: Table } | undefined;
    const candidates = payload.tblPr?._originalFormatting ? cells : [];
    for (const cell of candidates) {
      const story = asString(cell.tcPr?._sourceCellStory) ?? asString(cell.story);
      const prefix = story?.match(/^(.*:t\d+):r\d+c\d+(?:~\d+)?$/)?.[1];
      const table = prefix ? this.sourceTables.get(prefix) : undefined;
      if (prefix && table) {
        source = { prefix, table };
        break;
      }
    }
    if (source) {
      let baseline = this.tableBaselines.get(source.table);
      if (!baseline) {
        baseline = projectedBlocks.get(source.table)?.tableBaseline;
        if (!baseline) {
          baseline = this.inheritance().tableAttributes(source.table);
          noteNoWrapOff(source.table, baseline);
        }
        this.tableBaselines.set(source.table, baseline);
      }
      this.payloadBaselines.set(payload, baseline);
      const prefix = source.prefix;
      const recorded = projectedBlocks.get(source.table)?.tableBaseline
        ? undefined
        : projectedTableCells.get(source.table);
      if (recorded) {
        const seeded = seededCellIndices(source.table);
        recorded.forEach((row, rowIndex) => row.forEach((entry, cellIndex) => {
          const cell = baseline!.rows[rowIndex]?.[seeded[rowIndex]?.indexOf(cellIndex) ?? -1];
          if (typeof entry === 'string' && cell) this.sourceCells.set(entry, cell);
        }));
      } else {
        baseline.rows.forEach((row, rowIndex) => {
          row.forEach((cell, cellIndex) => {
            this.sourceCells.set(`${prefix}:r${rowIndex}c${cellIndex}`, cell);
          });
        });
      }
    }
    // A new grid has a style but no look and no source cells: its paragraphs inherit from the style.
    const { _originalFormatting: original, look, styleId } = payload.tblPr ?? {};
    const grid = original || look || !asString(styleId) ? [] : this.inheritance().tableAttributes({
      type: 'table', formatting: { styleId: asString(styleId) },
      columnWidths: payload.grid?.filter((width): width is number => typeof width === 'number'),
      rows: (payload.rows ?? []).map((row) => ({
        type: 'tableRow', cells: (row.cells ?? []).map(() => ({ type: 'tableCell', content: [] })),
      })),
    }).rows.flat();
    for (const [index, cell] of cells.entries()) {
      if (typeof cell.story !== 'string') continue;
      this.memo.parents.set(cell.story, parent);
      const source = asString(cell.tcPr?._sourceCellStory) ?? cell.story;
      this.cellParagraphs.set(cell.story, this.sourceCells.get(source)?.paragraphFormatting ?? grid[index]?.paragraphFormatting ?? undefined);
      this.cellRuns.set(cell.story, this.sourceCells.get(source)?.runFormatting ?? undefined);
    }
  }

  /** Which opened table `payload` is. One added since is told by its place, as its first cell has it. */
  tableOrigin(payload: TablePayload, firstStory: string | undefined): Pick<ProjectedBlockMemo, 'tableSourcePrefix' | 'isOpenedTable'> {
    const opened = this.openedPrefixes.get(payload);
    return opened !== undefined ? { tableSourcePrefix: opened, isOpenedTable: true }
      : { tableSourcePrefix: firstStory?.match(/^(.*:t\d+):r\d+c\d+(?:~\d+)?$/)?.[1] };
  }

  applyTableBaseline(payload: TablePayload, attrs: TableSaveAttrs): void {
    const baseline = this.payloadBaselines.get(payload);
    if (baseline) {
      attrs._originalResolvedMargins = baseline.attributes.cellMargins as TableSaveAttrs['cellMargins'];
    }
  }

  /** Whether a cell still has the borders it was opened with. */
  keepsBorders(payload: TableCellPayload): boolean {
    const { borders, _originalResolvedBorders } = this.cellAttrs(payload);
    return sameValue(borders ?? null, _originalResolvedBorders ?? null);
  }

  /** Whether a cell still has the borders it was opened with, diagonals aside. */
  keepsSides(payload: TableCellPayload): boolean {
    const attrs = this.cellAttrs(payload);
    const sides = (of: TableCellSaveAttrs['borders'] | null) => ({ ...of, tl2br: undefined, tr2bl: undefined });
    return '_originalResolvedBorders' in attrs &&
      Object.keys(changedKeys(sides(attrs._originalResolvedBorders), sides(attrs.borders))).length === 0;
  }

  cellAttrs(payload: TableCellPayload): TableCellSaveAttrs {
    const attrs = {
      ...TABLE_CELL_ATTR_DEFAULTS,
      ...(payload.tcPr ?? {}),
    } as unknown as TableCellSaveAttrs;
    const origin = asString(payload.tcPr?._sourceCellStory);
    const source = origin ?? asString(payload.story);
    const baseline = source !== undefined ? this.sourceCells.get(source) : undefined;
    if (baseline) {
      attrs._originalResolvedBorders = baseline.attributes.borders as TableCellSaveAttrs['borders'];
      attrs._originalResolvedMargins = baseline.attributes.margins as TableCellSaveAttrs['margins'];
      const original = asObject(baseline.attributes._originalFormatting);
      const stored = asObject(attrs._originalFormatting);
      // A cell added beside a source cell stores no more than its own no-wrap.
      if (origin && original && Object.keys(stored ?? {}).every((key) => key === 'noWrap')) {
        const formatting = { ...original, ...stored };
        delete formatting.gridSpan;
        delete formatting.vMerge;
        attrs._originalFormatting = formatting as TableCellSaveAttrs['_originalFormatting'];
      }
      // Opening a file stores a no-wrap in every cell, so a cell without one was cleared since.
      if (noWrapOffCells.has(baseline) && payload.tcPr?.noWrap === false) {
        attrs._originalFormatting = { ...attrs._originalFormatting, noWrap: false };
      }
      if (origin) {
        attrs._originalResolvedBorders = withoutLostDiagonals(attrs._originalResolvedBorders, attrs.borders);
        const authored = attrs._originalFormatting;
        if (authored?.borders) {
          attrs._originalFormatting = { ...authored, borders: withoutLostDiagonals(authored.borders, attrs.borders) };
        }
      }
    }
    return attrs;
  }

  private cellContents(payload: TablePayload, parent: string): BlockContent[][] {
    const contents: BlockContent[][] = [];
    for (const row of Array.isArray(payload.rows) ? payload.rows : []) {
      for (const cell of Array.isArray(row.cells) ? row.cells : []) {
        if (cell.story !== undefined) this.memo.parents.set(cell.story, parent);
        contents.push(
          cell.story !== undefined && this.storyIds.has(cell.story)
            ? this.storyToBlocks(cell.story)
            : EMPTY_BLOCKS
        );
      }
    }
    return contents;
  }

  private restoreCommentReferences(paragraph: Paragraph): void {
    const held = new Set<number>();
    for (const run of paragraphChartRuns(paragraph.content, true)) {
      for (const entry of run.content) {
        if (entry.type !== 'commentReference' || entry.id === undefined) continue;
        held.add(entry.id);
        const source = this.referenceRuns.get(entry.id);
        if (source) {
          run.formatting = source.formatting;
          run.propertyChanges = source.propertyChanges;
        }
      }
    }
    paragraph.content = paragraph.content.flatMap((child): ParagraphContent[] => {
      if (child.type !== 'commentRangeEnd' || held.has(child.id)) return [child];
      const parent = this.commentParents.get(child.id);
      if (parent === undefined) return [child];
      const seen = new Set<number>([child.id]);
      let id: number | undefined = parent;
      let source: Run | undefined;
      while (id !== undefined && !seen.has(id)) {
        seen.add(id);
        source = this.referenceRuns.get(id);
        if (source) break;
        id = this.commentParents.get(id);
      }
      const formatting = this.hasCommentReferenceStyle
        ? { ...source?.formatting, styleId: 'CommentReference' }
        : source?.formatting;
      held.add(child.id);
      return [child, {
        type: 'run',
        formatting,
        content: [{ type: 'commentReference', id: child.id }],
      }];
    });
  }

  private sourceParagraphPart(storyId: string): string | undefined {
    if (storyId === 'body') return 'word/document.xml';
    if (storyId.startsWith('fn:')) return 'word/footnotes.xml';
    if (storyId.startsWith('en:')) return 'word/endnotes.xml';
    if (storyId.startsWith('hf:')) {
      const relationship = this.base.package.relationships?.get(storyId.slice(3));
      if (relationship?.target && relationship.targetMode !== 'External') {
        return headerFooterFilename(relationship.target);
      }
    }
    return undefined;
  }

  private hasComplexStyleIndent(styleId: string, source: Set<string>): boolean {
    const cached = this.complexStyleIndents.get(styleId);
    if (cached !== undefined) return cached;

    let complex = source.has('');
    const visited = new Set<string>();
    let style = (styleId ? this.styles.getStyle(styleId) : undefined)
      ?? this.styles.getDefaultParagraphStyle();
    while (style && !complex && !visited.has(style.styleId)) {
      visited.add(style.styleId);
      complex = source.has(style.styleId);
      style = style.basedOn ? this.styles.getStyle(style.basedOn) : undefined;
    }
    this.complexStyleIndents.set(styleId, complex);
    return complex;
  }

  private inheritedFormatting(
    storyId: string,
    properties: Attrs,
    baseParagraph: Paragraph | undefined
  ): ParagraphFormatting | undefined {
    const container = this.syntheticDefaults ? storyId : storyId.replace(/(?::sdt\d+)+$/, '');
    const baselineStoryId = this.cellParagraphs.has(container) || !NESTED_STORY_ID.test(container)
      ? container
      : storyId;
    const cell = this.cellParagraphs.has(baselineStoryId);
    const nested = !cell && baselineStoryId === storyId && NESTED_STORY_ID.test(storyId);
    const numbered = properties.numPr != null;
    const legacyIndent = cell || numbered || properties.listNumFmt != null;
    if (this.syntheticDefaults && !cell && !nested) {
      return legacyIndent ? legacyZeroIndentBaseline : undefined;
    }
    const style = typeof properties.pStyle === 'string' ? properties.pStyle : '';
    const tableFormatting = this.cellParagraphs.get(baselineStoryId);
    const key = cell
      ? JSON.stringify([style, tableFormatting, numbered])
      : JSON.stringify([style, numbered, nested]);
    if (!this.inherited.has(key)) {
      const resolved = cell
        ? this.inheritance().paragraphFormatting(style || null, tableFormatting)
        : this.styles.resolveParagraphStyle(style || null).paragraphFormatting;
      if (resolved === undefined) {
        this.inherited.set(key, undefined);
      } else if (!numbered && resolved.numPr != null) {
        this.inherited.set(key, legacyZeroIndentBaseline);
      } else if (numbered || nested) {
        const formatting: ParagraphFormatting = {};
        if (resolved.autoSpaceDE !== undefined) formatting.autoSpaceDE = resolved.autoSpaceDE;
        if (resolved.autoSpaceDN !== undefined) formatting.autoSpaceDN = resolved.autoSpaceDN;
        if (resolved.adjustRightInd !== undefined) {
          formatting.adjustRightInd = resolved.adjustRightInd;
        }
        this.inherited.set(key, formatting);
      } else {
        this.inherited.set(key, resolved);
      }
    }
    const formatting = this.inherited.get(key);
    if (properties.indentLeft == null && properties.indentRight == null) return formatting;
    if (legacyIndent) {
      return { ...formatting, ...legacyZeroIndentBaseline };
    }
    const part = baseParagraph && this.sourceParagraphPart(container);
    const source = part ? readSourceIndentScan(this.base.originalBuffer) : null;
    if (!part || !source || !source.parts.has(part)) {
      return { ...formatting, ...legacyZeroIndentBaseline };
    }
    if (
      formatting &&
      (formatting.indentLeft !== undefined || formatting.indentRight !== undefined) &&
      (properties.bidi != null || this.hasComplexStyleIndent(style, source.styles))
    ) {
      return {
        ...formatting,
        indentLeft: formatting.indentLeft === 0 ? 0 : undefined,
        indentRight: formatting.indentRight === 0 ? 0 : undefined,
      };
    }
    return formatting;
  }

  private copiedParagraphProperties(story: string, properties: Attrs, items: InlineItem[], preceding: readonly Paragraph[]): Attrs {
    const original = asObject(properties._originalFormatting);
    if (!properties.numPr || !asObject(asObject(original?.runProperties)?.fontFamily) ||
      Array.isArray(properties._originalRunBoundaries)) return properties;
    const fontsKey = (fonts: TextFormatting['fontFamily']) =>
      ([['ascii', 'asciiTheme'], ['hAnsi', 'hAnsiTheme'], ['eastAsia', 'eastAsiaTheme'], ['cs', 'csTheme']] as const)
        .map(([name, ref]) => canonicalFontPair(fonts, name, ref, this.fontScheme));
    const key = (formatting: ParagraphFormatting): string => {
      const copy: Attrs = { ...formatting };
      delete copy.pageBreakBefore;
      delete copy.frame;
      if (formatting.runProperties) copy.runProperties = {
        ...formatting.runProperties,
        fontFamily: fontsKey(formatting.runProperties.fontFamily),
      };
      return stableStringify(JSON.parse(JSON.stringify(copy)));
    };
    const possible: Array<{ paragraph: Paragraph; run: TextFormatting; mark: TextFormatting | undefined; matches: boolean }> = [];
    for (const paragraph of this.baseStories.get(story) ?? []) {
      if (paragraph.type !== 'paragraph') continue;
      if (key(paragraph.formatting ?? {}) !== key(original as ParagraphFormatting)) continue;
      const run = sourceRuns(paragraph.content, true).filter(run => run.text.length > 0).at(-1);
      if (!run) continue;
      const inherited = this.inheritedRun(typeof properties.pStyle === 'string' ? properties.pStyle : null,
        run.formatting?.styleId ?? null, this.cellRuns.get(story));
      const expected = run.formatting?.fontFamily ? mergeFontFamily(inherited.fontFamily, run.formatting.fontFamily) : inherited.fontFamily;
      possible.push({
        paragraph,
        run: { fontFamily: run.formatting?.fontFamily, language: run.formatting?.language },
        mark: paragraph.formatting?.runProperties,
        matches: items.some(item => {
          const formatting = directFormatting(item.attributes);
          const live = asObject(item.attributes.language);
          return sameJson(fontsKey(formatting.fontFamily), fontsKey(expected)) &&
            (!live || Object.entries(run.formatting?.language ?? {}).every(([slot, value]) => live[slot] === value));
        }),
      });
    }
    const matching = possible.filter(candidate => candidate.matches);
    const candidates = matching.length ? matching : possible;
    let candidate: (typeof candidates)[number] | undefined;
    for (let index = preceding.length - 1; index >= 0; index -= 1) {
      candidate = candidates.find(candidate => candidate.paragraph === preceding[index]);
      if (candidate) break;
    }
    if (!candidate) {
      const first = candidates[0];
      if (!first || candidates.some(other => !sameJson(other.run, first.run) || !sameJson(other.mark, first.mark))) {
        return properties;
      }
      candidate = first;
    }
    const formatting = candidate.run;
    if (properties.language === undefined) {
      const inheritedLanguage = {
        ...this.styles.resolveParagraphStyle(
          typeof properties.pStyle === 'string' ? properties.pStyle : null,
          undefined,
          this.cellRuns.get(story)
        ).runFormatting?.language,
        ...asObject(asObject(properties.defaultTextFormatting)?.language),
      };
      for (const item of items) {
        const live = asObject(item.attributes.language);
        if (!live) continue;
        const language = { ...live };
        for (const slot of ['latin', 'eastAsia', 'bidi'] as const) {
          if (formatting.language?.[slot] === undefined && typeof language[slot] === 'string' &&
            language[slot] === inheritedLanguage?.[slot]) delete language[slot];
        }
        item.attributes = { ...item.attributes, language };
      }
    }
    const marks = asObject(original!.runProperties);
    const sourceMark = candidate.mark;
    return {
      ...properties,
      _originalFormatting: { ...original, runProperties: marks ? {
        ...marks, fontFamily: sourceMark?.fontFamily, language: sourceMark?.language,
      } : undefined },
      _originalRunBoundaries: [{
        text: items.map(item => item.kind === 'text' ? item.text : '\ufffc').join(''), formatting,
      }],
    };
  }

  private readonly fontScheme: ThemeFontScheme | undefined;

  /**
   * How the runs of a paragraph with pilcrow `properties` save: relative to
   * what seeding merged into their marks under the styles the package saves.
   */
  private runFormatter(story: string, properties: Attrs): RunFormatter {
    const paragraphStyle = typeof properties.pStyle === 'string' ? properties.pStyle : null;
    return (attributes) =>
      relativeFormatting(
        attributes,
        this.inheritedRun(
          paragraphStyle,
          asString(asObject(attributes.runStyle)?.styleId) || null,
          this.cellRuns.get(story),
          attributes.underline == null
        ),
        this.fontScheme
      );
  }

  private inheritedRun(
    paragraphStyle: string | null,
    runStyle: string | null,
    tableRun: TextFormatting | undefined,
    includeStyleUnderline = false
  ): TextFormatting {
    const keepStyleUnderline = runStyle !== null && includeStyleUnderline;
    const key = JSON.stringify([paragraphStyle, runStyle, tableRun, keepStyleUnderline]);
    let inherited = this.inheritedRuns.get(key);
    if (inherited === undefined) {
      const inheritance = this.inheritance();
      inherited = attrsToTextFormatting(inheritance.attributes(paragraphStyle, runStyle, tableRun), keepStyleUnderline);
      this.inheritedRuns.set(key, inherited);
    }
    return inherited;
  }

  dispose(): void {
    this.runInheritance?.dispose();
    this.runInheritance = null;
  }

  recovery(storyId: string): ChartRecovery {
    const scoped = this.baseChartDrawings.get(storyId);
    return {
      addedNotes: this.addedNotes,
      drawingFor: (rId, path) =>
        (rId !== undefined ? scoped?.get(`rId:${rId}`) : undefined) ??
        (path !== undefined ? scoped?.get(`path:${path}`) : undefined),
      unrecoverable: (rId, path) => {
        const identity = rId !== undefined ? ` (rId ${rId})` : path !== undefined ? ` (path ${path})` : '';
        this.warnings.push(
          `chart run carries no drawing to replay${identity}; keeping the run out of the output`
        );
      },
      warn: (message) => {
        this.warnings.push(message);
      },
    };
  }

  storyToBlocks(storyId: string): BlockContent[] {
    const baseBlocks = this.baseStories.get(storyId);
    const storyComments = this.comments.get(storyId) ?? [];
    const crossing = this.crossingIn(storyId);
    const farEnds: Array<{ id: number; offset: number }> = [];
    const nestedComments = this.subtreeComments.get(storyId);
    const cut = this.fallback.size > 0;
    const commentsKey =
      (nestedComments ? stableStringify(Object.fromEntries(nestedComments)) : '') +
      crossing.key +
      (cut ? `|cut:${[...this.fallback].sort((a, b) => a - b).join(',')}` : '');
    const priorStory = this.memo.stories.get(storyId);
    // Nested stories are mapped positionally, so a different array means
    // drift, not divergence — mutation paths mark them dirty anyway. A root
    // story on a different array is genuine divergence and forces a fresh
    // projection. A projection that cuts comments reuses no story.
    if (
      !cut &&
      priorStory !== undefined &&
      priorStory.commentsKey === commentsKey &&
      this.storyIsClean(storyId) &&
      (NESTED_STORY_ID.test(storyId) ||
        baseBlocks === undefined ||
        baseBlocks === priorStory.blocks)
    ) {
      return priorStory.blocks;
    }
    const blocks: BlockContent[] = [];
    const paragraphIds = this.session.storyParagraphIds(storyId);
    const segments = this.session.storySegments(storyId);
    const trailingByParagraph = new Map<string, BlockBreakKind[]>();
    const breakStamps = new Map<string, Attrs[]>();
    const behindBreaks = new Map<string, string>();
    const lengths = new Map<string, number>();
    let length = 0;
    let broken: string | undefined;
    const spanningEmbeds = new Map<string, Attrs[]>();
    let hasSpanningFieldProjection = false;
    let paragraphSpanning: Attrs[] = [];
    let closing: string | undefined;
    for (const segment of segments) {
      if (segment.kind === 'pilcrow') {
        if (broken !== undefined) behindBreaks.set(broken, segment.paraId);
        broken = undefined;
        lengths.set(segment.paraId, length);
        length = 0;
        closing = segment.paraId;
        trailingByParagraph.set(closing, []);
        breakStamps.set(closing, []);
        if (paragraphSpanning.length > 0) spanningEmbeds.set(segment.paraId, paragraphSpanning);
        paragraphSpanning = [];
      } else {
        length += segment.kind === 'text' ? segment.text.length : 1;
        if (segment.kind === 'embed' && segment.embedKind === 'field' && payloadSpansParagraphs(segment.payload)) {
          paragraphSpanning.push(segment.payload);
          if (segment.payload.spanningFieldProjection !== undefined) hasSpanningFieldProjection = true;
        }
        const kind = segment.kind === 'embed' ? blockBreakKind(segment.embedKind) : null;
        if (kind && closing !== undefined) {
          trailingByParagraph.get(closing)!.push(kind);
          breakStamps.get(closing)!.push(segment.attributes);
          broken = closing;
        } else closing = undefined;
      }
    }
    let items: InlineItem[] = [];
    let paragraphStart = 0;
    let inlineStart = 0;
    let paragraphIndex = 0;
    const precedingBaseParagraphs: Paragraph[] = [];
    /** The last base paragraph while no break stands behind it. */
    let unbroken: Paragraph | undefined;
    let storyOffset = 0;
    let candidatesByKey: Map<string, BlockContent[]> | null = null;

    const candidatesFor = (key: string): BlockContent[] => {
      if (!candidatesByKey) {
        candidatesByKey = new Map();
        for (const block of baseBlocks ?? []) {
          const blockKey = projectedBlocks.get(block)?.key;
          if (blockKey === undefined) continue;
          const bucket = candidatesByKey.get(blockKey);
          if (bucket) bucket.push(block);
          else candidatesByKey.set(blockKey, [block]);
        }
      }
      return candidatesByKey.get(key) ?? [];
    };

    const reuseContainer = (
      key: string,
      inputs: readonly unknown[],
      children: readonly BlockContent[][]
    ): BlockContent | undefined =>
      candidatesFor(key).find((block) => {
        const memo = projectedBlocks.get(block);
        return (
          memo?.inputs !== undefined &&
          memo.children !== undefined &&
          sameJson(memo.inputs, inputs) &&
          memo.children.length === children.length &&
          memo.children.every((child, index) => child === children[index])
        );
      });

    const paragraphCommentBoundaries = (end: number): CommentBoundary[] => {
      const boundaries: CommentBoundary[] = [];
      for (const range of storyComments) {
        if (range.start >= paragraphStart && range.start <= end) {
          const offset = Math.max(0, range.start - inlineStart);
          boundaries.push({ id: range.id, kind: 'start', offset });
        }
        if (range.end >= paragraphStart && range.end <= end && !crossing.heldOpen.has(range.id)) {
          boundaries.push({ id: range.id, kind: 'end', offset: Math.max(0, range.end - inlineStart) });
        }
      }
      for (const far of farEnds) {
        if (far.offset >= paragraphStart && far.offset <= end) {
          boundaries.push({ id: far.id, kind: 'end', offset: Math.max(0, far.offset - inlineStart) });
        }
      }
      return boundaries;
    };

    const storyRawMarks = this.storyRawMarks(storyId);
    const rawMarksInOrder = storyRawMarks.every(
      (mark, index) => index === 0 || storyRawMarks[index - 1]!.offset <= mark.offset
    );
    let rawMarkCursor = 0;
    const paragraphRawMarks = (end: number): RawMarkBoundary[] => {
      let selected: readonly YrsRawMark[];
      if (rawMarksInOrder) {
        if (rawMarkCursor > 0 && storyRawMarks[rawMarkCursor - 1]!.offset >= paragraphStart) rawMarkCursor = 0;
        while (rawMarkCursor < storyRawMarks.length && storyRawMarks[rawMarkCursor]!.offset < paragraphStart) {
          rawMarkCursor += 1;
        }
        let last = rawMarkCursor;
        while (last < storyRawMarks.length && storyRawMarks[last]!.offset <= end) last += 1;
        selected = storyRawMarks.slice(rawMarkCursor, last);
      } else {
        selected = storyRawMarks.filter((mark) => mark.offset >= paragraphStart && mark.offset <= end);
      }
      return selected.map((mark) => ({
        id: mark.ordinal,
        kind: 'start' as const,
        offset: Math.max(0, mark.offset - inlineStart),
        xml: mark.xml,
      }));
    };

    const pushText = (text: string, attributes: Attrs): void => {
      let cursor = 0;
      for (let index = 0; index < text.length; index += 1) {
        if (text[index] !== '\t') continue;
        if (index > cursor)
          items.push({ kind: 'text', text: text.slice(cursor, index), attributes });
        items.push({ kind: 'embed', embedKind: 'tab', payload: {}, attributes });
        cursor = index + 1;
      }
      if (cursor < text.length) items.push({ kind: 'text', text: text.slice(cursor), attributes });
    };

    // Block breaks the previous paragraph's own content carries, and those only the stream does.
    let witnesses: BlockBreakKind[] = [];
    let breaks: BlockBreakKind[] = [];
    for (const segment of segments) {
      engineProgressTick();
      if (segment.kind === 'text') {
        pushText(segment.text, segment.attributes);
        storyOffset += segment.text.length;
        witnesses = [];
        continue;
      }
      if (segment.kind === 'pilcrow') {
        const liveTrailing = trailingByParagraph.get(segment.paraId)!;
        const savedParaId = paragraphIds[paragraphIndex] ?? '';
        const baseParagraph = this.baseParagraphs.get(segment.paraId);
        if (baseParagraph) precedingBaseParagraphs.push(baseParagraph);
        const boundaries = paragraphCommentBoundaries(storyOffset);
        const rawMarks = paragraphRawMarks(storyOffset);
        const source = sourceBreakBoundaries(baseParagraph);
        const sourceRuns = source.some(boundary => boundary.breaks?.length) ? source : undefined;
        const liveBreaks: LiveParagraphBreaks = {
          leading: breaks, trailing: liveTrailing, leadingPage: segment.properties.pageBreakBeforeRun === true,
        };
        const stamps = breakStamps.get(segment.paraId)!;
        // A split leaves the mark of a paragraph, with the breaks behind it, to a half that has no base.
        unbroken = baseParagraph ?? unbroken;
        let opened = openedBreaks(unbroken);
        if (opened) {
          const mark = { story: storyId, paraId: segment.paraId, offset: storyOffset - paragraphStart };
          const behindId = behindBreaks.get(segment.paraId);
          const ordinary = baseParagraph && opened.breaks.every(({ holders }) => holders.length === 0) && !stamps.some(({ ins, del }) => ins || del);
          liveBreaks.places = ordinary
            ? this.ordinaryBreakPlaces(opened, mark, behindId, items, liveBreaks, lengths)
            : this.breakPlaces(opened, mark, behindId, items, liveBreaks, stamps, lengths);
          const { places } = liveBreaks;
          if (!baseParagraph && !places) opened = undefined;
          // The next paragraph can stay as its source, without the breaks behind this one.
          if (!baseParagraph && (!places || places.partial) && liveTrailing.length > 0) {
            const units = items.reduce((sum, item) => sum + (item.kind === 'text' ? item.text.length : isBlockBreak(item) ? 0 : 1), 0);
            const behind = liveTrailing.map((type): BreakPlace => ({ at: units, type, holders: [], unseen: false }));
            liveBreaks.places = { units, partial: false, breaks: [...(places?.breaks ?? []), ...behind] };
          }
        }
        if (liveTrailing.length > 0) unbroken = undefined;
        const inputs = [
          segment.paraId,
          savedParaId,
          segment.properties,
          segment.attributes,
          items,
          boundaries,
          breaks,
          liveTrailing,
          sourceRuns,
          rawMarks,
          liveBreaks.places,
        ] as const;
        const priorMemo =
          baseParagraph !== undefined ? projectedBlocks.get(baseParagraph) : undefined;
        let paragraph: Paragraph;
        if (
          baseParagraph !== undefined &&
          priorMemo?.inputs !== undefined &&
          sameJson(priorMemo.inputs, inputs)
        ) {
          paragraph = baseParagraph;
          witnesses = [...(priorMemo.trailing ?? trailingBlockBreaks(baseParagraph))];
        } else {
          // Projection mutates `item.payload`; pin the pre-mutation inputs.
          const snapshot = inputs.map((input, index) =>
            index === 4 ? (input as InlineItem[]).map((item) => ({ ...item })) : input
          );
          paragraph = markCreatedListParagraph(paragraphFromStory(
            savedParaId,
            baseParagraph ? segment.properties : this.copiedParagraphProperties(storyId, segment.properties, items, precedingBaseParagraphs),
            items,
            boundaries,
            rawMarks,
            baseParagraph,
            liveBreaks,
            this.recovery(storyId),
            this.runFormatter(storyId, segment.properties),
            this.revisionIds,
            this.inheritedFormatting(storyId, segment.properties, baseParagraph),
            revisionId => this.session.listRevisions().some(revision => revision.revisionId === revisionId)
          ), segment.properties);
          this.restoreCommentReferences(paragraph);
          const trailing = trailingBlockBreaks(paragraph);
          const leading = leadingBlockBreaks(paragraph);
          const consumed = leading.every((kind, index) => kind === breaks[index]) ? leading.length : 0;
          const pending = breaks.slice(consumed);
          if (pending.length) {
            paragraph = cloneProjectedParagraph(paragraph, {
              content: [
                ...pending.map((breakType): ParagraphContent => ({
                  type: 'run', content: [{ type: 'break', breakType }],
                })),
                ...paragraph.content,
              ],
            });
          }
          projectedBlocks.set(paragraph, { inputs: snapshot, sessionKey: segment.paraId, trailing, sourceRuns, opened });
          witnesses = [...trailing];
        }
        blocks.push(paragraph);
        items = [];
        breaks = [];
        paragraphIndex += 1;
        storyOffset += 1;
        paragraphStart = storyOffset;
        inlineStart = storyOffset;
        continue;
      }

      if (segment.embedKind === 'table') {
        if (isUnavailableTablePayload(segment.payload)) throw tableUnavailableError();
        const payload = segment.payload as TablePayload;
        this.prepareTable(payload, storyId);
        const inputs = [segment.attributes, payload] as const;
        const firstCell = Array.isArray(payload.rows) ? payload.rows[0]?.cells?.[0] : undefined;
        const key = `T${firstCell?.story ?? ''}`;
        const contents =
          candidatesFor(key).length > 0 ? this.cellContents(payload, storyId) : undefined;
        const reused =
          contents !== undefined
            ? (reuseContainer(key, inputs, contents) as Table | undefined)
            : undefined;
        let table: Table;
        if (reused) {
          table = reused;
        } else {
          table = tableFromPayload(this, payload);
          projectedBlocks.set(table, {
            key,
            inputs,
            tableBaseline: this.payloadBaselines.get(payload),
            openedTable: this.openedTables.get(payload),
            ...this.tableOrigin(payload, asString(firstCell?.story)),
            children: contents ?? this.cellContents(payload, storyId),
          });
        }
        blocks.push(table);
      } else if (segment.embedKind === 'blockSdt') {
        const childStory = asString(segment.payload.story);
        if (childStory) this.memo.parents.set(childStory, storyId);
        const childContent =
          childStory && this.storyIds.has(childStory)
            ? this.storyToBlocks(childStory)
            : EMPTY_BLOCKS;
        const inputs = [segment.attributes, segment.payload] as const;
        const reused = reuseContainer(`S${childStory ?? ''}`, inputs, [childContent]);
        if (reused) {
          blocks.push(reused);
        } else {
          let properties = sdtAttrsToProps(segment.payload);
          let content = childContent;
          const authoredValue = contentControlValue(segment.payload.value);
          if (authoredValue) {
            try {
              const applied = applyContentControlValue(properties, authoredValue);
              properties = applied.properties;
              content = carryParagraphIdentities(applied.content, childContent);
            } catch {
              // Retain the child story if the authored value is invalid.
            }
          }
          const block: BlockContent = {
            type: 'blockSdt',
            properties,
            content: content === EMPTY_BLOCKS ? [] : content,
          };
          // Rebind the child's entry to the embedded array for the next projection.
          if (content !== childContent && childStory !== undefined) {
            const childEntry = this.memo.stories.get(childStory);
            if (childEntry) childEntry.blocks = block.content;
          }
          projectedBlocks.set(block, {
            key: `S${childStory ?? ''}`,
            inputs,
            children: [block.content],
          });
          blocks.push(block);
        }
      } else if (segment.embedKind === 'opaque') {
        const blob = asObject(segment.payload.blob);
        if (blob?.type === 'pageBreak') blocks.push(pageBreakParagraph());
        else {
          // Carry a same-position base block while block SDTs stay opaque.
          const baseBlock = baseBlocks?.[blocks.length];
          if (blob?.type === 'blockSdt' && baseBlock?.type === 'blockSdt') {
            blocks.push(baseBlock);
          }
          // Standalone text-box blobs do not have a one-to-one base block (the
          // base model stores them inside paragraph runs), so they remain the
          // documented opaque carry gap.
        }
      } else {
        const referenced = segment.payload.modelKind === 'commentReference' ? Number(segment.payload.commentId) : NaN;
        if (crossing.endsHere.has(referenced)) farEnds.push({ id: referenced, offset: storyOffset });
        items.push(segment as EmbedItem);
      }
      const kind = blockBreakKind(segment.embedKind);
      if (!kind) witnesses = [];
      else if (witnesses.includes(kind)) witnesses.splice(witnesses.indexOf(kind), 1);
      else breaks.push(kind);
      storyOffset += 1;
      if (items.every(isBlockBreak)) inlineStart = storyOffset;
    }

    const pendingBreaks = breaks.map((breakType): ParagraphContent => ({
      type: 'run', content: [{ type: 'break', breakType }],
    }));
    // Defensive recovery for malformed/legacy stories without a final pilcrow.
    if (items.length > 0) {
      const trailing = withPageReferenceRuns(buildParagraphContent(
        items,
        this.recovery(storyId),
        directFormatting,
        this.revisionIds
      ));
      if (trailing.length > 0) {
        blocks.push({ type: 'paragraph', content: breaks.length ? [...pendingBreaks, ...trailing] : trailing });
        breaks = [];
      }
    }
    if (breaks.length > 0) {
      let index = blocks.length - 1;
      while (index >= 0 && blocks[index]!.type !== 'paragraph') index -= 1;
      const previous = blocks[index];
      if (previous?.type === 'paragraph') {
        blocks[index] = cloneProjectedParagraph(previous, {
          content: [...previous.content, ...pendingBreaks],
        });
      } else {
        blocks.push({ type: 'paragraph', content: pendingBreaks });
      }
    }
    const restored = restoreRawBlocks(blocks, baseBlocks ?? [], storyId);
    const projected = withKeptBlockCounts(
      baseBlocks && hasSpanningFieldProjection ? restoreSpanningPageReferences(restored, baseBlocks, storyId) : restored,
      storyId,
      spanningEmbeds
    );
    this.memo.stories.set(storyId, { commentsKey, blocks: projected });
    this.memo.dirty.delete(storyId);
    this.memo.clean.add(storyId);
    return projected;
  }
}

/**
 * Rebuild all yrs-owned editable stories into the serializer-facing Document
 * while preserving every package part the editor does not own.
 */
export interface YrsToDocumentOptions {
  /**
   * Root stories to project. Omit to rebuild every editable story. A `body`
   * projection includes its nested table/content-control stories.
   */
  storyIds?: ReadonlySet<string>;
  /**
   * The session comment id of each comment in `base` whose OOXML id is not
   * that id, such as one added with {@link YrsSession.addComment}. @internal
   */
  commentIds?: ReadonlyMap<number, string>;
}

export function yrsToDocument(
  session: YrsSession,
  base: Document,
  options: YrsToDocumentOptions = {}
): Document {
  return projectDocument(session, base, options);
}

/**
 * {@link yrsToDocument} of the body alone, writing each session revision with the serialized
 * ids `revisionIds` gives its deletion and insertion.
 */
export function yrsBodyToDocumentWithRevisionIds(
  session: YrsSession,
  base: Document,
  revisionIds: ReadonlyMap<string, RevisionNumbers>
): Document {
  return projectDocument(session, base, { storyIds: new Set(['body']) }, revisionIds);
}

function projectDocument(
  session: YrsSession,
  base: Document,
  options: YrsToDocumentOptions,
  revisionIds?: RevisionIds
): Document {
  const scanned = refuseUnavailableTables(session, base);
  const previous = projectedMedia;
  const outer = fieldsInChanges;
  projectedMedia = (token) => session.mediaDataUrl?.(token) ?? null;
  fieldsInChanges = fieldsInChangesSessions.has(session);
  let context: SaveContext | undefined;
  try {
    context = new SaveContext(session, base, options.commentIds, revisionIds, crossingFallback(session));
    const projected = projectStories(context, session, base, options);
    markGated(session, projected, scanned);
    noteWrittenWhole(projected, context.writtenWhole());
    return projected;
  } finally {
    context?.dispose();
    projectedMedia = previous;
    fieldsInChanges = outer;
  }
}

function withHostSectionChanges(authored: SectionProperties, source: SectionProperties, host: SectionProperties): SectionProperties {
  const merged: Record<string, unknown> = { ...authored };
  for (const key of new Set([...Object.keys(source), ...Object.keys(host)])) {
    const field = key as keyof SectionProperties;
    if (sectionPropertiesEqual(host[field], source[field]) || !sectionPropertiesEqual(authored[field], source[field])) continue;
    if (host[field] === undefined) delete merged[key];
    else merged[key] = host[field];
  }
  return merged as SectionProperties;
}

function projectStories(
  context: SaveContext,
  session: YrsSession,
  base: Document,
  options: YrsToDocumentOptions
): Document {
  const shouldProject = (storyId: string): boolean =>
    options.storyIds === undefined || options.storyIds.has(storyId);
  const bodyContent = context.storyIds.has('body') && shouldProject('body')
    ? context.storyToBlocks('body')
    : base.package.document.content;

  const selectedHeaderFooterStories = new Set(
    [...(base.package.headers?.keys() ?? []), ...(base.package.footers?.keys() ?? [])]
      .filter((rId) => shouldProject(`hf:${rId}`))
      .map((rId) => headerFooterStory(session, rId))
  );
  const shouldProjectHeaderFooter = (storyId: string): boolean =>
    shouldProject(storyId) || selectedHeaderFooterStories.has(storyId);

  const headerFooterContents = new Map<string, BlockContent[]>();
  const projectHeaderFooter = (storyId: string): BlockContent[] => {
    let content = headerFooterContents.get(storyId);
    if (!content) {
      content = context.storyToBlocks(storyId);
      headerFooterContents.set(storyId, content);
    }
    return content;
  };

  const canonicalFor = (rId: string, storyId: string): string | undefined =>
    storyId === `hf:${rId}` ? undefined : storyId.slice(3);
  const projectHeaderFooters = (
    entries: Map<string, HeaderFooter> | undefined
  ): Map<string, HeaderFooter> | undefined => {
    if (!entries) return entries;
    const routes = [...entries].map(
      ([rId, part]) => [rId, part, headerFooterStory(session, rId)] as const
    );
    const project =
      options.storyIds === undefined ||
      routes.some(([, , storyId]) => shouldProjectHeaderFooter(storyId));
    const remark = routes.some(
      ([rId, part, storyId]) => headerFooterAliasOf(part) !== canonicalFor(rId, storyId)
    );
    if (!project && !remark) return entries;
    return new Map(
      routes.map(([rId, part, storyId]) => {
        const canonical = canonicalFor(rId, storyId);
        const next =
          context.storyIds.has(storyId) && shouldProjectHeaderFooter(storyId)
            ? { ...part, content: projectHeaderFooter(storyId) }
            : headerFooterAliasOf(part) === canonical
              ? part
              : { ...part };
        if (canonical !== undefined) markHeaderFooterAlias(next, canonical);
        return [rId, next];
      })
    );
  };
  const headers = projectHeaderFooters(base.package.headers);
  const footers = projectHeaderFooters(base.package.footers);

  const projectNotes = <T extends Footnote | Endnote>(
    notes: T[] | undefined,
    prefix: string
  ): T[] | undefined => {
    const shouldProjectNotes =
      options.storyIds === undefined ||
      notes?.some((note) => shouldProject(`${prefix}${note.id}`));
    if (!shouldProjectNotes) return notes;
    return notes?.map((note) => {
      const storyId = `${prefix}${note.id}`;
      return context.storyIds.has(storyId) && shouldProject(storyId)
        ? {
            ...note,
            content: restoreNoteMarks(context.storyToBlocks(storyId),
              note.content.length ? note.content : [addedNoteMark(base, note.type)], storyId),
            verbatimXml: undefined,
          }
        : note;
    });
  };
  const footnotes = projectNotes(base.package.footnotes, 'fn:');
  const endnotes = projectNotes(base.package.endnotes, 'en:');
  const commentBodies = base.package.document.comments?.some(comment => containsBookmark(comment.blockContent ?? []))
    ? new Map(session.listComments().map(comment => [comment.id, comment.body])) : undefined;
  const comments = commentBodies && base.package.document.comments?.map(comment => {
    if (!containsBookmark(comment.blockContent ?? [])) return comment;
    const body = commentBodies.get(String(comment.id));
    if (!Array.isArray(body) || !body.every(block =>
      block && ['paragraph', 'table', 'blockSdt', 'rawXml'].includes(block.type)
    ) || sameJson(body, comment.blockContent ?? comment.content)) return comment;
    assertCommentBookmarkReplacement(comment.blockContent ?? comment.content);
    const blockContent = restoreBlockBookmarks(body, comment.blockContent ?? comment.content, `comment:${comment.id}`);
    return {
      ...comment,
      content: blockContent.filter((block): block is Paragraph => block.type === 'paragraph'),
      blockContent,
    };
  });

  const sourcePackage = sessionSourcePackage(session);
  const liveSections = sourcePackage && shouldProject('body') ? session.listSections?.() ?? [] : [];
  const sourceFinal = sourcePackage ? (JSON.parse(sourcePackage.keys.metadata) as Document['package']['document']).finalSectionProperties : undefined;
  const finalSectionChanges = liveSections.length > 0 && !sectionPropertiesEqual(sourceFinal ?? {}, liveSections.at(-1)!.authored);
  const sectionChanges = finalSectionChanges || liveSections.slice(0, -1).some(section =>
    context.sectionChanged(section.closingParagraphId, section.authored)
  );
  const projectedSections = sectionChanges ? (() => {
    let start = 0;
    return liveSections.map(section => {
      const end = section.closingParagraphId === 'final' ? bodyContent.length : bodyContent.findIndex(block => block.type === 'paragraph' && projectedSessionKey(block) === section.closingParagraphId) + 1;
      const content = bodyContent.slice(start, end);
      start = end;
      return { id: section.closingParagraphId, properties: section.resolved, content };
    });
  })() : undefined;

  return {
    ...base,
    ...(context.warnings.length > 0
      ? { warnings: [...(base.warnings ?? []), ...context.warnings] }
      : {}),
    package: {
      ...base.package,
      document: {
        ...base.package.document,
        content: bodyContent,
        ...(comments ? { comments } : {}),
        ...(sectionChanges ? { sections: projectedSections } : {}),
        ...(finalSectionChanges ? { finalSectionProperties: withHostSectionChanges(liveSections.at(-1)!.authored, sourceFinal ?? {}, base.package.document.finalSectionProperties ?? {}) } : {}),
      },
      ...(headers ? { headers } : {}),
      ...(footers ? { footers } : {}),
      ...(footnotes ? { footnotes } : {}),
      ...(endnotes ? { endnotes } : {}),
    },
  };
}
