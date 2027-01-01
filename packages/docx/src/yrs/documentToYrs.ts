/** Direct Document-to-yrs load projection. */

/* eslint-disable max-lines -- the complete load projection is intentionally co-located */

import { isRawXml } from '../types/content/rawXml';
import { hasTrackedControlContent } from '../utils/trackedControlContent';
import { readModelSaveDirectory, readModelSaveMember } from '../docx/modelSave';
import { parseRelationshipsXmlWithRust } from '../docx/rustParseFacade';
import { isWrapNone } from '../docx/wrapTypes';
import { sdtPropsToAttrs } from '../types/sdtAttributes';
import { createStyleResolver, type StyleResolver } from '../styles';
import type {
  BlockContent,
  CellMargins,
  Chart,
  ComplexField,
  Document,
  Hyperlink,
  Image,
  InlineSdt,
  MathEquation,
  Paragraph,
  ParagraphFormatting,
  ParagraphContent,
  Run,
  RunContent,
  Shape,
  SimpleField,
  SdtProperties,
  StructuredFieldContent,
  Table,
  TableBorders,
  TableCell,
  TableCellFormatting,
  TableRow,
  TextFormatting,
  Theme,
  TrackedChangeInfo,
} from '../types/document';
import { ensureHexPrefix, resolveColorToHex } from '../utils/colorResolver';
import { resolveThemeFont } from '../utils/fontResolver';
import { cascadeTabStops } from '../utils/paragraphFormattingMerge';
import { mergeStyleRunFormatting, mergeTextFormatting } from '../utils/textFormattingMerge';
import {
  cellOuterEdges,
  tableCellParagraphFormatting,
  tableCellRunFormatting,
  tableCellStyleProperties,
  tableColumnCount,
  leftRightBorders,
} from './tableParagraphFormatting';
import type { Style } from '../types/styles';
import type { YrsOpeningOptions, YrsRawOp, YrsSession } from './index';
import { RAW_INLINE_KIND, linkedPageReference, noteYrsStoriesDirty, unlinkedTocEntryRuns } from './yrsToDocument';
import { calculateRowSpans, type RowSpanInfo } from './tableRowSpans';
import { recoverGroupedStorySeeds } from './groupedStorySeed';
import { resolvedRelationshipTarget } from './listDefinitionSave';
import { fieldsInChangesSessions } from './fieldsInChanges';
import { sessionMaterializedSource } from './sessionInternals';
import { residentEngine } from '../wasm/residentEngine';
import {
  blockSdtAttrsToPayload,
  blockSdtStoryId,
  dropNulls,
  footnoteStoryId,
  endnoteStoryId,
  headerFooterStoryId,
  paraAttrsToPpr,
  tableAttrsToGrid,
  tableAttrsToTblPr,
  tableCellAttrsToTcPr,
  tableCellStoryId,
  tableRowAttrsToTrPr,
  type YrsAttrs,
} from './storyAttributes';

type Attrs = Record<string, unknown>;

/**
 * Aggregate cap, in xml bytes, for opaque drawing payloads copied into yrs
 * state while seeding. Opaque markup replays verbatim through raw ops and
 * yrs map values, so uncapped documents multiply memory once per layer.
 * Both seeders enforce this constant and refuse over-budget documents
 * instead of silently dropping content.
 */
export const OPAQUE_SEED_BUDGET_BYTES = 8 * 1024 * 1024;

const OPAQUE_SEED_BUDGET_MESSAGE = 'opaque drawing seed budget exceeded';

export class OpaqueSeedBudgetError extends Error {
  readonly total: number;
  readonly budget = OPAQUE_SEED_BUDGET_BYTES;
  constructor(total: number) {
    super(`${OPAQUE_SEED_BUDGET_MESSAGE} (${total} bytes of opaque xml, budget ${OPAQUE_SEED_BUDGET_BYTES} bytes)`);
    this.name = 'OpaqueSeedBudgetError';
    this.total = total;
  }
}

export function normalizeSeedError(error: unknown): unknown {
  if (error instanceof OpaqueSeedBudgetError) return error;
  const message =
    typeof error === 'string' ? error : error instanceof Error ? error.message : undefined;
  if (message?.startsWith(OPAQUE_SEED_BUDGET_MESSAGE)) {
    const total = /(\d+) bytes of opaque xml/.exec(message)?.[1];
    return new OpaqueSeedBudgetError(total === undefined ? 0 : Number(total));
  }
  return error;
}

const textEncoder = new TextEncoder();

function opaqueXmlBytes(value: unknown): number {
  if (typeof value === 'string') return 0;
  if (Array.isArray(value)) return value.reduce<number>((sum, entry) => sum + opaqueXmlBytes(entry), 0);
  if (value instanceof Map) {
    let sum = 0;
    for (const entry of value.values()) sum += opaqueXmlBytes(entry);
    return sum;
  }
  if (value && typeof value === 'object') {
    const record = value as Record<string, unknown>;
    const own =
      record.type === 'opaqueDrawing' && typeof record.xml === 'string'
        ? textEncoder.encode(record.xml).length
        : 0;
    return own + Object.values(record).reduce<number>((sum, entry) => sum + opaqueXmlBytes(entry), 0);
  }
  return 0;
}

export function assertOpaqueSeedBudget(document: Document): void {
  const total = opaqueXmlBytes(document);
  if (total > OPAQUE_SEED_BUDGET_BYTES) throw new OpaqueSeedBudgetError(total);
}

interface MarkDescriptor {
  name: string;
  /** Complete schema attrs, including non-null defaults. */
  attrs: Attrs;
}

interface TextUnit {
  kind: 'text';
  text: string;
  attrs: YrsAttrs;
  /** Node width, used only for bookmark offsets. */
  pmSize: number;
  marks: MarkDescriptor[];
}

interface EmbedUnit {
  kind: 'embed';
  embedKind: string;
  payload: Attrs;
  attrs: YrsAttrs;
  pmSize: number;
  marks: MarkDescriptor[];
}

type InlineUnit = TextUnit | EmbedUnit;

interface CommentMark {
  unit: number;
  start: boolean;
  id: number;
}

/** A kept inline element written without content, before the unit at `unit`. */
interface RawMark {
  unit: number;
  assoc: 'after' | 'before';
  xml: string;
}

interface StoryPlan {
  storyId: string;
  units: InlineUnit[];
  commentMarks: CommentMark[];
  rawMarks: RawMark[];
  commentCoverage: Map<number, Array<[number, number]>>;
}

/** Keeps a kept empty inline element by one sticky anchor; only seeding writes it. */
interface RawMarkOp {
  op: 'setRawMark';
  id: string;
  at: number;
  assoc: RawMark['assoc'];
  ordinal: number;
  xml: string;
}

const EMPTY_ELEMENT = /^\s*<([^\s/>]+)(?:[^>"']|"[^"]*"|'[^']*')*?\/>\s*$/;

const KEPT_WORD_INLINE = /^\s*<(?:w:|mc:AlternateContent(?=[\s/>]))/;

/**
 * The side a kept inline element's anchor sticks to when it is written without content: the unit
 * before it for an element whose name ends in `End`, the unit after it otherwise. Null for an
 * element holding content, which seeds as one {@link RAW_INLINE_KIND} embed.
 */
function rawMarkAssoc(xml: string): RawMark['assoc'] | null {
  const name = EMPTY_ELEMENT.exec(xml)?.[1];
  if (name === undefined) return null;
  return name.endsWith('End') ? 'before' : 'after';
}

interface StoryOptions {
  includePageBreaks: boolean;
  appendBodyTail: boolean;
  seedComments: boolean;
  extraRunFormatting?: TextFormatting;
  tableParagraphFormatting?: ParagraphFormatting;
}

interface ProjectedCell {
  paragraphFormatting?: ParagraphFormatting;
  attrs: Attrs;
  content: BlockContent[];
  extraRunFormatting?: TextFormatting;
}

interface ProjectedRow {
  attrs: Attrs;
  cells: ProjectedCell[];
}

interface ProjectedTable {
  attrs: Attrs;
  rows: ProjectedRow[];
}

interface LoweringContext {
  styleResolver: StyleResolver | null;
  theme: Theme | null;
  plans: StoryPlan[];
  compatibilityMode: number;
  opaqueSequences: string[];
}

function compatibilityModeFromDocument(document: Document): number {
  const mode = document.package.settings?.compatibilityFlags?.compatibilityMode;
  return typeof mode === 'number' && Number.isFinite(mode) ? Math.trunc(mode) : 12;
}

const MAIN_PART = 'word/document.xml';

function hasStandardMainPart(buffer: ArrayBuffer | undefined): boolean {
  if (!buffer?.byteLength) return false;
  try {
    const parts = readModelSaveDirectory(buffer, 5_000);
    if (!parts) return false;
    const members = new Set<string>();
    const rootPath = '_rels/.rels';
    let root;
    for (const [name, member] of parts) {
      const path = name.replace(/\\/g, '/');
      if (path.endsWith('/')) continue;
      if (member.duplicate || path.startsWith('/') || (path.charCodeAt(0) < 128 && path[1] === ':')) return false;
      const segments = path.split('/').filter(segment => segment && segment !== '.');
      const normalized = segments.join('/');
      const key = normalized.toLowerCase();
      if (!normalized || segments.includes('..') || members.has(key)) return false;
      members.add(key);
      if (normalized === rootPath) root = member;
    }
    if (!members.has(MAIN_PART)) return false;
    if (!root) return true;
    const limit = 1024 * 1024;
    if (root.compressedSize > limit || root.uncompressedSize > limit) return false;
    const bytes = readModelSaveMember(new DataView(buffer), root);
    if (!bytes) return false;
    const xml = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    for (const rel of parseRelationshipsXmlWithRust(xml, rootPath).values()) {
      if (
        rel.type !== 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' &&
        rel.type !== 'http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument'
      ) continue;
      if (rel.targetMode === 'External') return false;
      const main = resolvedRelationshipTarget(rootPath, rel.target);
      return main.toLowerCase() === MAIN_PART;
    }
    return true;
  } catch {
    return false;
  }
}

function cellEdgeContextualSpacing(document: Document, resolver: StyleResolver | null) {
  const { settings, styles, relationships } = document.package;
  const flags = settings?.compatibilityFlags;
  if (!resolver || !styles?.styles || !relationships) return null;
  if (flags?.allowSpaceOfSameStyleInTable !== false) return null;
  if (!Number.isFinite(flags.compatibilityMode) || flags.compatibilityMode === 12) return null;
  const defaults = styles.styles.filter(
    style => style.type === 'paragraph' && style.default === true && resolver.getStyle(style.styleId) === style
  );
  if (defaults.length !== 1 || defaults[0].name !== 'Normal') return null;
  let hasSettings = false;
  let hasStyles = false;
  for (const rel of relationships.values()) {
    if (rel.targetMode === 'External') continue;
    try {
      const target = resolvedRelationshipTarget(MAIN_PART, rel.target).toLowerCase();
      hasSettings ||= target === 'word/settings.xml';
      hasStyles ||= target === 'word/styles.xml';
    } catch {
      continue;
    }
    if (hasSettings && hasStyles) break;
  }
  if (!hasSettings || !hasStyles || !hasStandardMainPart(document.originalBuffer)) return null;
  const { styleId } = defaults[0];
  const inherited = resolver.resolveParagraphStyle(styleId).paragraphFormatting?.contextualSpacing === true
    || styles.styles.some(style =>
      style.type === 'table' && resolver.getStyle(style.styleId) === style &&
      (style.pPr?.contextualSpacing || style.tblStylePr?.some(part => part.pPr?.contextualSpacing))
    );
  return { styleId, inherited };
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

function stableStringify(value: unknown): string {
  if (value === null || value === undefined) return 'null';
  if (Array.isArray(value)) return `[${value.map(stableStringify).join(',')}]`;
  if (typeof value === 'object') {
    const object = value as Attrs;
    return `{${Object.keys(object)
      .sort()
      .map((key) => `${JSON.stringify(key)}:${stableStringify(object[key])}`)
      .join(',')}}`;
  }
  return JSON.stringify(value);
}

function resolveTextFormatting(
  formatting: TextFormatting | undefined,
  styleResolver: StyleResolver | null
): TextFormatting | undefined {
  if (!formatting || !styleResolver) return formatting;
  const styleFormatting = styleResolver.resolveRunStyle(formatting.styleId);
  return styleFormatting ? mergeTextFormatting(styleFormatting, formatting) : formatting;
}

function formattingToMarks(formatting: TextFormatting | undefined): MarkDescriptor[] {
  if (!formatting) return [];
  const marks: MarkDescriptor[] = [];
  const add = (name: string, attrs: Attrs = {}) => marks.push({ name, attrs });

  if (formatting.bold) add('bold');
  if (formatting.italic) add('italic');
  if (formatting.underline && formatting.underline.style !== 'none') {
    add('underline', {
      style: formatting.underline.style,
      color: formatting.underline.color ?? null,
    });
  }
  if (formatting.strike || formatting.doubleStrike) {
    add('strike', { double: formatting.doubleStrike || false });
  }
  if (formatting.color && !formatting.color.auto) {
    add('textColor', {
      rgb: formatting.color.rgb ?? null,
      themeColor: formatting.color.themeColor ?? null,
      themeTint: formatting.color.themeTint ?? null,
      themeShade: formatting.color.themeShade ?? null,
    });
  }

  const shadingFill = formatting.shading?.fill;
  const shadingHighlight =
    (!formatting.shading?.pattern || formatting.shading.pattern === 'clear') &&
    shadingFill?.rgb &&
    !shadingFill.auto
      ? ensureHexPrefix(shadingFill.rgb)
      : undefined;
  const highlight =
    formatting.highlight && formatting.highlight !== 'none'
      ? formatting.highlight
      : shadingHighlight;
  if (highlight) add('highlight', { color: highlight });

  if (formatting.fontSize != null || formatting.fontSizeCs != null) {
    add('fontSize', {
      size: formatting.fontSize ?? null,
      sizeCs: formatting.fontSizeCs ?? null,
    });
  }
  if (formatting.fontFamily) {
    add('fontFamily', {
      ascii: formatting.fontFamily.ascii ?? null,
      hAnsi: formatting.fontFamily.hAnsi ?? null,
      eastAsia: formatting.fontFamily.eastAsia ?? null,
      cs: formatting.fontFamily.cs ?? null,
      asciiTheme: formatting.fontFamily.asciiTheme ?? null,
      hAnsiTheme: formatting.fontFamily.hAnsiTheme ?? null,
      eastAsiaTheme: formatting.fontFamily.eastAsiaTheme ?? null,
      csTheme: formatting.fontFamily.csTheme ?? null,
    });
  }
  if (formatting.vertAlign === 'superscript') add('superscript');
  else if (formatting.vertAlign === 'subscript') add('subscript');
  if (formatting.allCaps) add('allCaps');
  if (formatting.smallCaps) add('smallCaps');
  if (
    formatting.spacing != null ||
    formatting.position != null ||
    formatting.scale != null ||
    formatting.kerning != null
  ) {
    add('characterSpacing', {
      spacing: formatting.spacing ?? null,
      position: formatting.position ?? null,
      scale: formatting.scale ?? null,
      kerning: formatting.kerning ?? null,
    });
  }
  if (formatting.emboss) add('emboss');
  if (formatting.ligatures != null || formatting.contextualAlternates != null) {
    add('typography', {
      ligatures: formatting.ligatures ?? null,
      contextualAlternates: formatting.contextualAlternates ?? null,
    });
  }
  if (formatting.imprint) add('imprint');
  if (formatting.shadow) add('textShadow');
  if (formatting.emphasisMark && formatting.emphasisMark !== 'none') {
    add('emphasisMark', { type: formatting.emphasisMark });
  }
  if (formatting.outline) add('textOutline');
  if (formatting.hidden) add('hidden');
  if (formatting.rtl) add('rtl');
  // Document-grid opt-out (w:snapToGrid, default on): only an authored off
  // becomes a mark, mirroring how the layout bridge reads it.
  if (formatting.snapToGrid === false) marks.push({ name: 'snapToGrid', attrs: {} });
  if (formatting.effect && formatting.effect !== 'none') {
    add('textEffect', { effect: formatting.effect });
  }
  if (formatting.modernEffects) {
    add('modernTextEffects', { effects: formatting.modernEffects });
  }
  if (formatting.styleId) add('runStyle', { styleId: formatting.styleId });
  return marks;
}

function marksToYrsAttrs(marks: readonly MarkDescriptor[]): YrsAttrs {
  const attrs: YrsAttrs = {};
  for (const mark of marks) {
    if (mark.name === 'comment' || mark.name === 'footnoteRef') continue;
    if (BOOLEAN_MARKS.has(mark.name)) {
      attrs[mark.name] = true;
    } else if (mark.name === 'snapToGrid') {
      attrs.snapToGrid = false;
    } else if (mark.name === 'rPrChange') {
      attrs.rPrChange = mark.attrs.changes;
    } else if (mark.name === 'highlight') {
      attrs.highlight = mark.attrs.color;
    } else if (mark.name === 'directionScopes') {
      attrs.directionScopes = mark.attrs.scopes;
    } else if (mark.name === 'insertion' || mark.name === 'deletion') {
      attrs[mark.name === 'insertion' ? 'ins' : 'del'] = dropNulls({
        id: mark.attrs.revisionId,
        author: mark.attrs.author,
        date: mark.attrs.date,
        isMovePair: mark.attrs.isMovePair === true ? true : undefined,
      });
    } else {
      attrs[mark.name] = dropNulls(mark.attrs);
    }
  }
  return attrs;
}

const SORTED_KEY_MARKS = new Set(['rPrChange', 'directionScopes']);

function marksKey(marks: readonly MarkDescriptor[]): string {
  return marks
    .filter((mark) => mark.name !== 'hyperlink' && mark.name !== 'comment')
    .map((mark) => `${mark.name}:${SORTED_KEY_MARKS.has(mark.name) ? stableStringify(mark.attrs) : JSON.stringify(mark.attrs)}`)
    .sort()
    .join('|');
}

function withMark(marks: readonly MarkDescriptor[], mark: MarkDescriptor): MarkDescriptor[] {
  return [...marks.filter((candidate) => candidate.name !== mark.name), mark];
}

function textUnit(text: string, marks: readonly MarkDescriptor[]): TextUnit {
  return {
    kind: 'text',
    text,
    attrs: marksToYrsAttrs(marks),
    pmSize: text.length,
    marks: [...marks],
  };
}

function embedUnit(
  embedKind: string,
  payload: Attrs,
  marks: readonly MarkDescriptor[] = [],
  pmSize = 1
): EmbedUnit {
  return {
    kind: 'embed',
    embedKind,
    payload,
    attrs: marksToYrsAttrs(marks),
    pmSize,
    marks: [...marks],
  };
}

function runMarks(
  run: Run,
  styleFormatting: TextFormatting | undefined,
  styleResolver: StyleResolver | null
): MarkDescriptor[] {
  const runStyleFormatting = run.formatting?.styleId
    ? styleResolver?.getRunStyleOwnProperties(run.formatting.styleId)
    : undefined;
  const marks = formattingToMarks(
    mergeTextFormatting(mergeStyleRunFormatting(styleFormatting, runStyleFormatting), run.formatting)
  );
  const styleId = run.formatting?.styleId;
  const styleName = styleId ? styleResolver?.getStyle(styleId)?.name : undefined;
  if ([styleId, styleName].some((name) => /^(?:Followed)?Hyperlink$/i.test(name ?? ''))) {
    for (const [property, name] of [['color', 'textColor'], ['underline', 'underline']] as const) {
      if (run.formatting?.[property] === undefined && runStyleFormatting?.[property] !== undefined) {
        const mark = marks.find((mark) => mark.name === name);
        if (mark) mark.attrs.inheritedHyperlink = true;
      }
    }
  }
  if (run.propertyChanges?.length) {
    const changes = run.propertyChanges.map(change => {
      const previousStyle = change.previousFormatting?.styleId
        ? styleResolver?.getRunStyleOwnProperties(change.previousFormatting.styleId) : undefined;
      const previous = mergeTextFormatting(mergeStyleRunFormatting(styleFormatting, previousStyle), change.previousFormatting);
      return { ...change, previousAttributes: marksToYrsAttrs(formattingToMarks(previous)) };
    });
    marks.push({ name: 'rPrChange', attrs: { changes } });
  }
  if (run.directionScopes?.length) {
    marks.push({ name: 'directionScopes', attrs: { scopes: run.directionScopes } });
  }
  return marks;
}

/** EMU to px, unrounded and in the native seed's operation order, so both seeds hash alike. */
function emuPixels(emu: number): number {
  return (emu / 914400) * 96;
}

function imagePayload(image: Image): Attrs {
  const width = image.size?.width ? emuPixels(image.size.width) : undefined;
  const height = image.size?.height ? emuPixels(image.size.height) : undefined;
  const wrapType = image.wrap.type;
  const wrapText = image.wrap.wrapText;
  const hAlign = image.position?.horizontal?.alignment;
  let cssFloat: 'left' | 'right' | 'none' | undefined;
  if (wrapType === 'inline' || wrapType === 'topAndBottom') cssFloat = 'none';
  else if (wrapType === 'square' || wrapType === 'tight' || wrapType === 'through') {
    if (wrapText === 'left') cssFloat = 'right';
    else if (wrapText === 'right') cssFloat = 'left';
    else if (hAlign === 'left' || hAlign === 'right') cssFloat = hAlign;
    else cssFloat = 'none';
  } else cssFloat = 'none';

  const displayMode =
    wrapType === 'inline'
      ? 'inline'
      : wrapType === 'topAndBottom'
        ? 'block'
        : isWrapNone(wrapType) || (cssFloat && cssFloat !== 'none')
          ? 'float'
          : 'block';
  const transforms: string[] = [];
  if (image.transform?.rotation) transforms.push(`rotate(${image.transform.rotation}deg)`);
  if (image.transform?.flipH) transforms.push('scaleX(-1)');
  if (image.transform?.flipV) transforms.push('scaleY(-1)');

  let borderWidth: number | undefined;
  let borderColor: string | undefined;
  let borderStyle: string | undefined;
  if (image.outline?.width) {
    borderWidth = Math.round((image.outline.width / 914400) * 96 * 100) / 100;
    if (image.outline.color?.rgb) borderColor = `#${image.outline.color.rgb}`;
    const styles: Record<string, string> = {
      solid: 'solid',
      dot: 'dotted',
      dash: 'dashed',
      lgDash: 'dashed',
      dashDot: 'dashed',
      lgDashDot: 'dashed',
      lgDashDotDot: 'dashed',
      sysDot: 'dotted',
      sysDash: 'dashed',
      sysDashDot: 'dashed',
      sysDashDotDot: 'dashed',
    };
    borderStyle = image.outline.style ? styles[image.outline.style] || 'solid' : 'solid';
  }

  return dropNulls({
    src: image.src || '',
    alt: image.alt ?? null,
    title: image.title ?? null,
    width: width ?? null,
    height: height ?? null,
    rId: image.rId ?? null,
    wrapType,
    displayMode,
    cssFloat: cssFloat ?? null,
    transform: transforms.length > 0 ? transforms.join(' ') : null,
    distTop: image.wrap.distT != null ? emuPixels(image.wrap.distT) : null,
    distBottom: image.wrap.distB != null ? emuPixels(image.wrap.distB) : null,
    distLeft: image.wrap.distL != null ? emuPixels(image.wrap.distL) : null,
    distRight: image.wrap.distR != null ? emuPixels(image.wrap.distR) : null,
    position: image.position
      ? {
          relativeHeight: image.position.relativeHeight,
          behindDoc: image.position.behindDoc,
          horizontal: image.position.horizontal
            ? {
                relativeTo: image.position.horizontal.relativeTo,
                posOffset: image.position.horizontal.posOffset,
                align: image.position.horizontal.alignment,
              }
            : undefined,
          vertical: image.position.vertical
            ? {
                relativeTo: image.position.vertical.relativeTo,
                posOffset: image.position.vertical.posOffset,
                align: image.position.vertical.alignment,
              }
            : undefined,
        }
      : null,
    borderWidth: borderWidth ?? null,
    borderColor: borderColor ?? null,
    borderColorValue: image.outline?.color ?? null,
    borderStyle: borderStyle ?? null,
    wrapText: wrapText ?? null,
    hlinkHref: image.hlinkHref ?? null,
    cropTop: image.crop?.top ?? null,
    cropRight: image.crop?.right ?? null,
    cropBottom: image.crop?.bottom ?? null,
    cropLeft: image.crop?.left ?? null,
    shapeType: image.shapeType ?? null,
    opacity: image.opacity ?? null,
    effectExtentTop: image.padding?.top != null ? emuPixels(image.padding.top) : null,
    effectExtentBottom: image.padding?.bottom != null ? emuPixels(image.padding.bottom) : null,
    effectExtentLeft: image.padding?.left != null ? emuPixels(image.padding.left) : null,
    effectExtentRight: image.padding?.right != null ? emuPixels(image.padding.right) : null,
    layoutInCell: image.layoutInCell ?? null,
    noChangeAspect: image.noChangeAspect ?? null,
    allowOverlap: image.allowOverlap ?? null,
    horizontalRule: image.horizontalRule ?? null,
  }) as Attrs;
}

/** Leaves out the source paragraph ordinals the native seed never writes into display JSON. */
function withoutSourceOrdinal(key: string, value: unknown): unknown {
  return key === 'sourceOrdinal' ? undefined : value;
}

/** Leaves each `noWrap` out that is off, and the formatting and changes that held nothing else. */
function dropNoWrapOff(value: unknown): void {
  if (!value || typeof value !== 'object') return;
  const holder = value as Record<string, unknown>;
  for (const [key, entry] of Object.entries(holder)) {
    if (key === 'noWrap' && entry === false) {
      delete holder[key];
      continue;
    }
    if (!entry || typeof entry !== 'object' || Object.keys(entry).length === 0) continue;
    dropNoWrapOff(entry);
    if (Array.isArray(entry)) {
      holder[key] = entry.filter((item) => item?.type !== 'tableCellPropertyChange' || item.previousFormatting || item.currentFormatting);
    }
    if (Object.keys(holder[key] as object).length === 0) delete holder[key];
  }
}

/** Display JSON as every version stores it: without a `w:noWrap` that is off. */
function storedJson(json: string): string {
  if (!json.includes('"noWrap":false')) return json;
  const value: unknown = JSON.parse(json);
  dropNoWrapOff(value);
  return JSON.stringify(value);
}

function shapePayload(shape: Shape): Attrs {
  return { shapeJson: storedJson(JSON.stringify(shape)) };
}

function chartPayload(chart: Chart): Attrs {
  return dropNulls({
    chartJson: JSON.stringify(chart),
    chartType: chart.chartType ?? null,
    title: chart.title ?? null,
    width: chart.size?.width ? emuPixels(chart.size.width) : 320,
    height: chart.size?.height ? emuPixels(chart.size.height) : 220,
    rId: chart.rId ?? null,
    path: chart.path ?? null,
  }) as Attrs;
}

function flatFieldResult(field: SimpleField | ComplexField): readonly (Run | Hyperlink)[] {
  return field.type === 'simpleField' ? field.content : field.fieldResult;
}

function fieldResultFormatting(
  field: SimpleField | ComplexField,
  runs: readonly ParagraphContent[]
): TextFormatting | undefined {
  return firstFieldRunFormatting(runs) ?? (field.type === 'complexField' ? field.formatting : undefined);
}

function firstFieldRunFormatting(runs: readonly ParagraphContent[]): TextFormatting | undefined {
  if (Array.isArray(runs)) {
    for (const child of runs) {
      if (child?.type === 'run' && child.formatting) return child.formatting;
    }
  }
}

function cachedRunTexts(run: Run): string[] {
  if (!Array.isArray(run.content)) return [];
  return run.content.flatMap((content) => content?.type === 'text' ? [content.text] : []);
}

function styleChainContains(
  styleResolver: StyleResolver,
  styleId: string | undefined,
  ancestorId: string
): boolean {
  const seen = new Set<string>();
  while (styleId && !seen.has(styleId)) {
    if (styleId === ancestorId) return true;
    seen.add(styleId);
    styleId = styleResolver.getStyle(styleId)?.basedOn;
  }
  return false;
}

type CachedResultScope = 'owner' | 'ownerHyperlink' | 'ownerSimpleField' | 'container' | 'nested';
type CachedOwnerRun = { texts: string[]; text: string };

function cachedResultFragments(
  field: SimpleField | ComplexField,
  ownerRuns: readonly CachedOwnerRun[],
  styleFormatting: TextFormatting | undefined,
  styleResolver: StyleResolver | null,
  projected: boolean
): string[] | undefined {
  const inline = field.structuredResult?.inline;
  if (!Array.isArray(inline)) return undefined;
  const defaultCharacter = styleResolver?.getDefaultCharacterStyle();
  const defaultRun = defaultCharacter?.rPr
    ? mergeStyleRunFormatting(styleFormatting, defaultCharacter.rPr)
    : styleFormatting;
  const flattenedComplexResult = !projected && field.type === 'complexField';
  const fragments: string[] = [];
  let hasNestedResult = false;
  let ownerIndex = 0;
  const takeOwnerRun = (run: Run): CachedOwnerRun | undefined => {
    const expected = ownerRuns[ownerIndex];
    if (!expected) return undefined;
    const texts = cachedRunTexts(run);
    if (texts.length !== expected.texts.length || !texts.every((text, index) => text === expected.texts[index])) return undefined;
    ownerIndex++;
    return expected;
  };
  const pending: { node: ParagraphContent; scope: CachedResultScope }[] = [];
  const push = (children: readonly ParagraphContent[], scope: CachedResultScope) => {
    if (!Array.isArray(children)) return;
    for (let index = children.length - 1; index >= 0; index--) {
      const node = children[index];
      if (node) pending.push({ node, scope });
    }
  };
  push(inline, 'owner');
  while (pending.length > 0) {
    const { node, scope } = pending.pop()!;
    switch (node.type) {
      case 'run': {
        if (scope === 'container') break;
        const ownerRun = scope === 'nested' ? undefined : takeOwnerRun(node);
        if (ownerRun) {
          fragments.push(ownerRun.text);
        } else if (scope === 'nested' || scope === 'ownerSimpleField') {
          const styleId = node.formatting?.styleId;
          const style = styleResolver?.getRunStyleOwnProperties(styleId);
          const inherited = styleResolver && defaultCharacter
            && style?.hidden === true
            && styleChainContains(styleResolver, styleId, defaultCharacter.styleId)
            ? styleFormatting
            : defaultRun;
          const effective = mergeTextFormatting(
            mergeStyleRunFormatting(inherited, style),
            node.formatting
          );
          if (effective?.hidden === true) break;
          for (const text of cachedRunTexts(node)) {
            if (typeof text === 'string') fragments.push(text);
          }
        }
        break;
      }
      case 'complexField':
      case 'simpleField': {
        const ownerSimpleField = scope === 'owner' && node.type === 'simpleField';
        if (projected && ownerSimpleField) break;
        hasNestedResult = true;
        const resultScope = flattenedComplexResult && ownerSimpleField ? 'ownerSimpleField' : 'nested';
        const result = node.structuredResult?.inline;
        const flat = flatFieldResult(node);
        if (Array.isArray(result)) push(result, resultScope);
        else if (Array.isArray(flat)) push(flat.filter((child) => child?.type === 'run'), resultScope);
        break;
      }
      case 'inlineSdt':
        push(node.content, scope === 'nested' || scope === 'ownerSimpleField' ? 'nested' : 'container');
        break;
      case 'hyperlink': {
        const children = node.structuredChildren ?? node.children;
        if (projected && scope === 'owner') {
          if (Array.isArray(children)) {
            push(
              children.filter((child) => child?.type === 'inlineSdt' && !hasTrackedControlContent(child)),
              'container'
            );
          }
          break;
        }
        const childScope = flattenedComplexResult && scope === 'owner' ? 'ownerHyperlink' : 'container';
        push(children, scope === 'nested' || scope === 'ownerSimpleField' ? 'nested' : childScope);
        break;
      }
    }
  }
  return hasNestedResult ? fragments.concat(ownerRuns.slice(ownerIndex).map((run) => run.text)) : undefined;
}

function fieldPayload(
  field: SimpleField | ComplexField,
  styleFormatting: TextFormatting | undefined,
  styleResolver: StyleResolver | null,
  projected = false
): {
  payload: Attrs;
  marks: MarkDescriptor[];
} {
  const runs = projected
    ? (field.type === 'complexField' && unlinkedTocEntryRuns(field) ? [] : field.structuredResult?.inline ?? [])
    : flatFieldResult(field);
  const ownerRuns = Array.isArray(runs)
    ? runs.flatMap((child) => {
        if (child?.type !== 'run') return [];
        const texts = cachedRunTexts(child);
        return [{ texts, text: texts.reduce((text, value) => text + value, '') }];
      })
    : [];
  const cachedText = ownerRuns.map((run) => run.text).join('');
  const fragments = cachedResultFragments(field, ownerRuns, styleFormatting, styleResolver, projected);
  const displayText = fragments?.join('') ?? cachedText;
  const formatting = fieldResultFormatting(field, runs);
  const displayMode = field.fieldTree?.displayMode ?? 'result';
  return {
    payload: {
      fieldType: field.fieldType,
      instruction: field.instruction,
      displayText,
      fieldKind: field.type === 'simpleField' ? 'simple' : 'complex',
      fldLock: field.fldLock ?? false,
      dirty: field.dirty ?? false,
      displayMode,
      hasCachedResult: cachedText.length > 0,
      fieldData: storedJson(JSON.stringify(field)),
      modelKind: 'field',
    },
    marks: formattingToMarks(mergeTextFormatting(styleFormatting, formatting)),
  };
}

function nestedSequenceNames(model: SimpleField | ComplexField | Image | Shape | Chart | BlockContent): string[] {
  const names = new Set<string>();
  const pending: Array<[unknown, boolean]> = [[model, false]];
  while (pending.length > 0) {
    const [value, scannedHyperlink] = pending.pop()!;
    if (Array.isArray(value)) {
      for (let index = value.length - 1; index >= 0; index--) {
        pending.push([value[index], scannedHyperlink]);
      }
    } else if (value !== null && typeof value === 'object') {
      const node = value as Attrs;
      if (
        value !== model &&
        (node.type === 'complexField' || node.type === 'simpleField') &&
        typeof node.instruction === 'string'
      ) {
        const name = sequenceName(node.instruction);
        if (name !== undefined) names.add(name);
      }
      if (node.type === 'hyperlink' && !scannedHyperlink) {
        for (const name of hyperlinkSequenceNames(value as Hyperlink)) names.add(name);
      }
      const insideScannedHyperlink = scannedHyperlink || node.type === 'hyperlink';
      for (const key of Object.keys(node).sort().reverse()) {
        pending.push([node[key], insideScannedHyperlink]);
      }
    }
  }
  return [...names];
}

function hyperlinkSequenceNames(hyperlink: Hyperlink): string[] {
  const pending: ParagraphContent[] = [hyperlink];
  const instructions: Array<string | undefined> = [];
  const names: string[] = [];
  const push = (children: readonly ParagraphContent[] | undefined): void => {
    if (!Array.isArray(children)) return;
    for (let index = children.length - 1; index >= 0; index--) pending.push(children[index]);
  };
  while (pending.length > 0) {
    const node = pending.pop()!;
    if (!node) continue;
    if (
      (node.type === 'simpleField' || node.type === 'complexField') &&
      typeof node.instruction === 'string'
    ) {
      const name = sequenceName(node.instruction);
      if (name !== undefined) names.push(name);
    }
    switch (node.type) {
      case 'hyperlink':
        push(node.structuredChildren ?? node.children);
        break;
      case 'inlineSdt':
      case 'insertion':
      case 'deletion':
      case 'moveFrom':
      case 'moveTo':
        push(node.content);
        break;
      case 'simpleField':
        push(node.structuredResult?.inline ?? node.fieldTree?.result?.inline ?? node.content);
        break;
      case 'complexField':
        push(node.structuredResult?.inline ?? node.fieldTree?.result?.inline ?? node.fieldResult);
        push(node.structuredCode?.inline ?? node.fieldTree?.code?.inline ?? node.fieldCode);
        break;
      case 'run':
        if (!Array.isArray(node.content)) break;
        for (const content of node.content) {
          if (!content) continue;
          let instruction: string | undefined;
          if (content.type === 'fieldChar') {
            if (content.charType === 'begin') instructions.push('');
            else if (content.charType === 'separate' && instructions.length > 0) {
              instruction = instructions[instructions.length - 1];
              instructions[instructions.length - 1] = undefined;
            } else if (content.charType === 'end') instruction = instructions.pop();
          } else if (content.type === 'instrText') {
            const index = instructions.length - 1;
            if (instructions[index] !== undefined) {
              instructions[index] += typeof content.text === 'string' ? content.text : '';
            }
          }
          const name = instruction === undefined ? undefined : sequenceName(instruction);
          if (name !== undefined) names.push(name);
        }
        break;
    }
  }
  return names;
}

function sequenceName(instruction: string): string | undefined {
  const tokens = instruction.matchAll(/"([^"]*)(?:"|$)|([^\p{White_Space}]+)/gu);
  const first = tokens.next().value;
  const second = tokens.next().value;
  const kind = first?.[1] ?? first?.[2];
  const name = second?.[1] ?? second?.[2];
  if (!kind || !/^[sS][eE][qQ]$/.test(kind) || name === undefined || name.startsWith('\\')) return undefined;
  return name.toLowerCase();
}

function mathPayload(math: MathEquation): Attrs {
  return {
    display: math.display,
    ommlXml: math.ommlXml,
    plainText: math.plainText || '',
  };
}

function hyperlinkMark(hyperlink: Hyperlink): MarkDescriptor {
  return {
    name: 'hyperlink',
    attrs: {
      href: hyperlink.href || (hyperlink.anchor ? `#${hyperlink.anchor}` : ''),
      tooltip: hyperlink.tooltip ?? null,
      rId: hyperlink.rId ?? null,
      ...(typeof hyperlink.history === 'boolean' ? { history: hyperlink.history } : {}),
    },
  };
}

function fieldToUnits(
  value: SimpleField | ComplexField,
  styleFormatting: TextFormatting | undefined,
  styleResolver: StyleResolver | null,
  projectionId: number,
  opaqueSequences: string[]
): InlineUnit[] {
  if (value.type !== 'complexField') {
    opaqueSequences.push(...nestedSequenceNames(value));
    const field = fieldPayload(value, styleFormatting, styleResolver);
    return [embedUnit('field', field.payload, field.marks)];
  }
  const result = value.structuredResult?.inline;
  const code = value.structuredCode?.inline;
  const resultChildren = Array.isArray(result) ? result : [];
  const codeChildren = Array.isArray(code) ? code : [];
  const entryRuns = unlinkedTocEntryRuns(value)?.length ?? 0;
  const projectedChildren = [
    ...codeChildren.map((child, index) => ({ child, index: -index - 1 })),
    ...resultChildren.map((child, index) => ({ child, index })),
  ];
  const units: InlineUnit[] = [];
  const children: Attrs[] = [];
  projectedChildren.forEach(({ child, index }) => {
    let projected: InlineUnit[];
    if (child?.type === 'run' && index >= 0 && index < entryRuns) {
      projected = runToUnits(child, styleFormatting, styleResolver, opaqueSequences);
    } else if (child?.type === 'hyperlink') {
      opaqueSequences.push(...hyperlinkSequenceNames(child));
      projected = hyperlinkToUnits(child, styleFormatting, styleResolver, opaqueSequences);
    } else if (child?.type === 'simpleField') {
      opaqueSequences.push(...nestedSequenceNames(child));
      const nested = fieldPayload(child, styleFormatting, styleResolver);
      projected = [embedUnit('field', nested.payload, nested.marks)];
    } else {
      return;
    }
    children.push({ index, items: projected.map((unit) => unit.kind === 'text'
      ? { kind: 'text', text: unit.text, attributes: unit.attrs }
      : { kind: 'embed', embedKind: unit.embedKind, payload: unit.payload, attributes: unit.attrs }) });
    for (const unit of projected) unit.attrs = { ...unit.attrs, fieldResult: { id: projectionId, index } };
    units.push(...projected);
  });
  const sequenceSource = children.length > 0 && sequenceName(value.instruction ?? '') === undefined
    ? { ...value, fieldResult: resultChildren.filter((child): child is Run => child?.type === 'run') }
    : value;
  opaqueSequences.push(...nestedSequenceNames(sequenceSource));
  const field = fieldPayload(
    value,
    styleFormatting,
    styleResolver,
    children.length > 0
  );
  if (children.length > 0) field.payload.resultProjection = { id: projectionId, children };
  const codeBlocks = partBlockCount(value.structuredCode);
  const resultBlocks = partBlockCount(value.structuredResult);
  if (typeof codeBlocks === 'number' || typeof resultBlocks === 'number') {
    field.payload.spanningFieldProjection = entryRuns > 0 ? 'unlinkedToc' : 'standard';
  }
  units.push(embedUnit('field', field.payload, field.marks));
  return units;
}

function noteRefUnit(
  id: number,
  noteType: 'footnote' | 'endnote',
  marks: readonly MarkDescriptor[]
): EmbedUnit {
  const noteMark: MarkDescriptor = {
    name: 'footnoteRef',
    attrs: { id: String(id), noteType },
  };
  const allMarks = [...marks, noteMark];
  return embedUnit(
    'noteRef',
    noteType === 'endnote' ? { endnoteRefId: id } : { footnoteRefId: id },
    allMarks
  );
}

/** The tracked insertion or deletion a drawing keeps from its run. */
function trackedMarks(marks: readonly MarkDescriptor[]): MarkDescriptor[] {
  return marks.filter((mark) => mark.name === 'insertion' || mark.name === 'deletion' || mark.name === 'hyperlink');
}

function drawingMarks(marks: readonly MarkDescriptor[]): MarkDescriptor[] {
  return marks.filter((mark) =>
    mark.name === 'hidden' || mark.name === 'insertion' || mark.name === 'deletion' || mark.name === 'hyperlink'
  );
}

function runContentToUnits(
  content: RunContent,
  marks: readonly MarkDescriptor[],
  opaqueSequences: string[]
): InlineUnit[] {
  if (
    (content.type === 'drawing' || content.type === 'shape' || content.type === 'chart') &&
    marks.some((mark) => mark.name === 'hidden')
  ) {
    const model = content.type === 'drawing' ? content.image
      : content.type === 'shape' ? content.shape : content.chart;
    opaqueSequences.push(...nestedSequenceNames(model));
  }
  switch (content.type) {
    case 'text':
      return content.text ? [textUnit(content.text, marks)] : [];
    case 'tab':
      return [textUnit('\t', marks)];
    case 'break':
      return content.breakType === undefined || content.breakType === 'textWrapping'
        ? [embedUnit('break', {}, marks)]
        : [];
    case 'softHyphen':
      return [textUnit('\u00ad', marks)];
    case 'noBreakHyphen':
      return [textUnit('\u2011', marks)];
    case 'symbol': {
      const codePoint = Number.parseInt(content.char, 16);
      if (!Number.isInteger(codePoint) || codePoint < 0 || codePoint > 0x10ffff) return [];
      const symbolMark: MarkDescriptor = {
        name: 'fontFamily',
        attrs: {
          ascii: content.font || null,
          hAnsi: content.font || null,
          eastAsia: content.font || null,
          cs: content.font || null,
          asciiTheme: null,
          hAnsiTheme: null,
          eastAsiaTheme: null,
          csTheme: null,
        },
      };
      return [textUnit(String.fromCodePoint(codePoint), withMark(marks, symbolMark))];
    }
    case 'commentReference':
      return [
        embedUnit('field', {
          fieldType: 'COMMENT',
          instruction: '',
          displayText: '',
          fieldKind: 'simple',
          fldLock: false,
          dirty: false,
          displayMode: 'result',
          hasCachedResult: false,
          modelKind: 'commentReference',
          ...(content.id !== undefined ? { commentId: content.id } : {}),
        }, marks.filter((mark) => mark.name === 'insertion' || mark.name === 'deletion')),
      ];
    case 'drawing':
      return [embedUnit('image', { ...imagePayload(content.image), ...(content.drawing ? { docPr: content.drawing } : {}) }, trackedMarks(marks))];
    case 'horizontalRule':
      return [embedUnit('horizontalRule', { rule: content.rule }, marks)];
    case 'shape':
      return [embedUnit('shape', { ...shapePayload(content.shape), ...(content.drawing ? { docPr: content.drawing } : {}) }, content.shape.drawingRunXml || content.shape.drawingXml ? drawingMarks(marks) : trackedMarks(marks))];
    case 'chart':
      return [embedUnit('chart', { ...chartPayload(content.chart), ...(content.drawing ? { docPr: content.drawing } : {}) }, trackedMarks(marks))];
    case 'opaqueDrawing':
      return [embedUnit('opaqueDrawing', {
        kind: content.kind,
        xml: content.xml,
        ...(content.preview ? { preview: imagePayload(content.preview) } : {}),
        ...(content.previews?.length ? { previews: content.previews.map(imagePayload) } : {}),
        ...(content.textBox ? { textBoxJson: storedJson(JSON.stringify(content.textBox, withoutSourceOrdinal)) } : {}),
        ...(content.drawing ? { docPr: content.drawing } : {}),
      }, drawingMarks(marks))];
    case 'footnoteRef':
      return [noteRefUnit(content.id, 'footnote', marks)];
    case 'endnoteRef':
      return [noteRefUnit(content.id, 'endnote', marks)];
    default:
      return [];
  }
}

function runToUnits(
  run: Run,
  styleFormatting: TextFormatting | undefined,
  styleResolver: StyleResolver | null,
  opaqueSequences: string[],
  extraMarks: readonly MarkDescriptor[] = []
): InlineUnit[] {
  const marks = [...runMarks(run, styleFormatting, styleResolver), ...extraMarks];
  return run.content.flatMap((content) => replayedRunContentToUnits(run, content, marks, opaqueSequences));
}

function replayedRunContentToUnits(
  run: Run,
  content: RunContent,
  marks: readonly MarkDescriptor[],
  opaqueSequences: string[]
): InlineUnit[] {
  const units = runContentToUnits(content, marks, opaqueSequences);
  if ((content.type === 'shape' && content.shape.drawingRunXml) ||
    (content.type === 'opaqueDrawing' && content.kind === 'drawingRun')) {
    for (const unit of units) {
      if (unit.kind === 'embed') unit.payload.sourceRun = {
        formatting: run.formatting ?? {},
        attributes: { ...unit.attrs },
        propertyChanges: run.propertyChanges ?? null,
      };
    }
  }
  return units;
}

/** JSON with sorted keys, as the engine writes a value that is not in the file as such. */
function sortedJson(value: unknown): string {
  return JSON.stringify(value, (_key, entry: unknown) =>
    entry && typeof entry === 'object' && !Array.isArray(entry)
      ? Object.fromEntries(Object.entries(entry).sort(([a], [b]) => (a < b ? -1 : 1)))
      : entry
  );
}

function hyperlinkToUnits(
  hyperlink: Hyperlink,
  styleFormatting: TextFormatting | undefined,
  styleResolver: StyleResolver | null,
  opaqueSequences: string[],
  extraMarks: readonly MarkDescriptor[] = []
): InlineUnit[] {
  const units: InlineUnit[] = [];
  const link = hyperlinkMark(hyperlink);
  const children = hyperlink.structuredChildren ?? hyperlink.children;
  let covered = 0;
  for (const [index, child] of children.entries()) {
    if (index < covered) continue;
    const reference = linkedPageReference(children, index);
    if (reference) {
      covered = index + reference.runs;
      const payload = {
        ...fieldPayload(reference.field, styleFormatting, styleResolver).payload,
        displayText: cachedRunTexts(reference.field.fieldResult[0]).join(''),
        hasCachedResult: true,
        fieldData: sortedJson(reference.field),
        linkRuns: sortedJson(children.slice(index, covered)),
      };
      const marks = [...runMarks(reference.shown, styleFormatting, styleResolver), ...extraMarks, link];
      units.push(embedUnit('field', payload, marks));
      continue;
    }
    if (child.type === 'run') {
      const marks = [...runMarks(child, styleFormatting, styleResolver), ...extraMarks, link];
      for (const content of child.content) units.push(...replayedRunContentToUnits(child, content, marks, opaqueSequences));
    } else if (child.type === 'simpleField' || child.type === 'complexField') {
      opaqueSequences.push(...nestedSequenceNames(child));
      const field = fieldPayload(child, styleFormatting, styleResolver);
      units.push(embedUnit('field', field.payload, [...field.marks, ...extraMarks, link]));
    } else if (child.type === 'mathEquation') {
      units.push(embedUnit('math', mathPayload(child), [...extraMarks, link]));
    } else if (child.type === 'inlineSdt' && (
      extraMarks.some((mark) => mark.name === 'insertion' || mark.name === 'deletion') ||
      hasTrackedControlContent(child)
    )) {
      units.push(embedUnit(
        'sdt', sdtPayload(child, styleFormatting, styleResolver, opaqueSequences), [...extraMarks, link], 2
      ));
    }
  }
  return units;
}

function trackedMark(
  info: TrackedChangeInfo,
  kind: 'insertion' | 'deletion',
  isMovePair: boolean
): MarkDescriptor {
  return {
    name: kind,
    attrs: {
      revisionId: info.id,
      author: info.author,
      date: info.date ?? null,
      isMovePair,
    },
  };
}

/** Whether the session being seeded holds the fields inside tracked changes; one that others can join reads its source without them. */
let fieldsInChanges = false;

function seedsFieldInChange(child: { type: string }): boolean {
  return fieldsInChanges && (child.type === 'simpleField' || child.type === 'complexField');
}

function trackedToUnits(
  content: Extract<ParagraphContent, { type: 'insertion' | 'deletion' | 'moveFrom' | 'moveTo' }>,
  styleFormatting: TextFormatting | undefined,
  styleResolver: StyleResolver | null,
  opaqueSequences: string[],
  inControl = false
): InlineUnit[] {
  const kind = content.type === 'insertion' || content.type === 'moveTo' ? 'insertion' : 'deletion';
  const mark = trackedMark(
    content.info,
    kind,
    content.type === 'moveFrom' || content.type === 'moveTo'
  );
  const units: InlineUnit[] = [];
  for (const child of content.content) {
    if (child.type === 'run') {
      units.push(...runToUnits(child, styleFormatting, styleResolver, opaqueSequences, [mark]));
    } else if (child.type === 'hyperlink') {
      if (content.type !== 'deletion') opaqueSequences.push(...hyperlinkSequenceNames(child));
      const linked = hyperlinkToUnits(child, styleFormatting, styleResolver, opaqueSequences, [mark]);
      units.push(...linked);
    } else if (inControl || child.type === 'inlineSdt' || seedsFieldInChange(child) || hasTrackedControlContent(child)) {
      const nested = inlineContainerUnits(child, styleFormatting, styleResolver, opaqueSequences, inControl);
      const attrs = marksToYrsAttrs([mark]);
      units.push(...nested.map((unit) => ({
        ...unit,
        attrs: { ...attrs, ...unit.attrs },
        marks: unit.marks.some((nested) => nested.name === mark.name) ? unit.marks : [...unit.marks, mark],
      })));
    }
  }
  return units;
}

function inlineContainerUnits(
  child: InlineSdt['content'][number],
  styleFormatting: TextFormatting | undefined,
  styleResolver: StyleResolver | null,
  opaqueSequences: string[],
  inControl: boolean
): InlineUnit[] {
  if (child.type === 'run') return runToUnits(child, styleFormatting, styleResolver, opaqueSequences);
  if (child.type === 'hyperlink') {
    opaqueSequences.push(...hyperlinkSequenceNames(child));
    return hyperlinkToUnits(child, styleFormatting, styleResolver, opaqueSequences);
  }
  if (child.type === 'simpleField' || child.type === 'complexField') {
    opaqueSequences.push(...nestedSequenceNames(child));
    const field = fieldPayload(child, styleFormatting, styleResolver);
    return [embedUnit('field', field.payload, field.marks)];
  }
  if (child.type === 'inlineSdt') {
    return [embedUnit('sdt', sdtPayload(child, styleFormatting, styleResolver, opaqueSequences), [], 2)];
  }
  if (child.type === 'mathEquation') return [embedUnit('math', mathPayload(child))];
  return trackedToUnits(child, styleFormatting, styleResolver, opaqueSequences, inControl);
}

function sdtPayload(
  sdt: InlineSdt,
  styleFormatting: TextFormatting | undefined,
  styleResolver: StyleResolver | null,
  opaqueSequences: string[]
): Attrs {
  const content: Array<
    | { kind: 'text'; text: string; attrs: YrsAttrs }
    | { kind: 'tab'; attrs: YrsAttrs }
    | { kind: string; payload: Attrs; attrs: YrsAttrs }
  > = [];
  const append = (unit: InlineUnit): void => {
    if (unit.kind === 'text') {
      const kind = unit.text === '\t' ? 'tab' : 'text';
      if (kind === 'tab') {
        content.push({ kind: 'tab', attrs: unit.attrs });
        return;
      }
      const previous = content[content.length - 1];
      if (
        previous &&
        'text' in previous &&
        stableStringify(previous.attrs) === stableStringify(unit.attrs)
      ) {
        previous.text += unit.text;
      } else {
        content.push({ kind: 'text', text: unit.text, attrs: unit.attrs });
      }
      return;
    }
    content.push({ kind: unit.embedKind, payload: unit.payload, attrs: unit.attrs });
  };

  for (const child of sdt.content) {
    if (child.type === 'run') {
      runToUnits(child, styleFormatting, styleResolver, opaqueSequences).forEach(append);
    } else if (child.type === 'hyperlink') {
      opaqueSequences.push(...hyperlinkSequenceNames(child));
      hyperlinkToUnits(child, styleFormatting, styleResolver, opaqueSequences).forEach(append);
    } else if (child.type === 'simpleField' || child.type === 'complexField') {
      opaqueSequences.push(...nestedSequenceNames(child));
      const field = fieldPayload(child, styleFormatting, styleResolver);
      append(embedUnit('field', field.payload, field.marks));
    } else if (child.type === 'inlineSdt') {
      append(embedUnit('sdt', sdtPayload(child, styleFormatting, styleResolver, opaqueSequences)));
    } else if (child.type === 'mathEquation') {
      append(embedUnit('math', mathPayload(child)));
    } else {
      trackedToUnits(child, styleFormatting, styleResolver, opaqueSequences, true).forEach(append);
    }
  }
  return dropNulls({
    ...sdtPropsToAttrs(sdt.properties),
    propertiesJson: JSON.stringify(sdt.properties),
    content,
  }) as Attrs;
}

function paragraphStyleFormatting(
  paragraph: Paragraph,
  styleResolver: StyleResolver | null,
  extraRunFormatting?: TextFormatting
): TextFormatting | undefined {
  const styleFormatting = styleResolver
    ? styleResolver.resolveParagraphStyle(paragraph.formatting?.styleId, undefined, extraRunFormatting).runFormatting
    : undefined;
  return styleResolver ? styleFormatting : extraRunFormatting;
}

/**
 * Note number marks carry no story unit, so the run boundary cache is the only
 * place a saved paragraph can learn they were there.
 */
function noteRefMarkTypes(run: Run): string[] {
  const marks: string[] = [];
  for (const content of run.content) {
    if (content.type === 'footnoteRefMark') marks.push('footnote');
    else if (content.type === 'endnoteRefMark') marks.push('endnote');
  }
  return marks;
}

function unitsText(units: readonly InlineUnit[]): string {
  return units
    .map((unit) => {
      if (unit.kind === 'text') return unit.text;
      const id = unit.payload.footnoteRefId ?? unit.payload.endnoteRefId;
      return String(id ?? '');
    })
    .join('');
}

/**
 * `w:br w:type="page"|"column"`, which the story carries as a block embed
 * beside the paragraph instead of as an inline unit.
 */
function flowBreakType(content: RunContent): 'page' | 'column' | null {
  if (content.type !== 'break') return null;
  return content.breakType === 'page' || content.breakType === 'column' ? content.breakType : null;
}

/**
 * Where a run's flow breaks sit in its text. They occupy no story unit, so
 * the save projection rebuilds them from these offsets.
 */
function flowBreakOffsets(run: Run): Array<{ offset: number; type: 'page' | 'column' }> {
  if (!run.content.some((content) => flowBreakType(content) !== null)) return [];
  const breaks: Array<{ offset: number; type: 'page' | 'column' }> = [];
  let offset = 0;
  for (const content of run.content) {
    const type = flowBreakType(content);
    if (type !== null) {
      breaks.push({ offset, type });
      continue;
    }
    offset += unitsText(runContentToUnits(content, [], [])).length;
  }
  return breaks;
}

function runBoundary(
  run: Run,
  styleFormatting: TextFormatting | undefined,
  styleResolver: StyleResolver | null
): Attrs | null {
  const units = runToUnits(run, styleFormatting, styleResolver, []);
  if (units.some((unit) => unit.kind !== 'text' && unit.embedKind !== 'noteRef')) return null;
  const keys = units.map((unit) => marksKey(unit.marks));
  if (keys.some((key) => key !== keys[0])) return null;
  const marks = noteRefMarkTypes(run);
  const breaks = flowBreakOffsets(run);
  const key = keys[0];
  const text = unitsText(units);
  const storyText = units.map((unit) => unit.kind === 'text' ? unit.text : '\uFFFC').join('');
  return {
    text,
    ...(storyText !== text ? { storyText } : {}),
    ...(marks.length > 0 ? { noteMarks: marks } : {}),
    ...(breaks.length > 0 ? { breaks } : {}),
    ...(key !== undefined ? { marksKey: key } : {}),
    ...(run.formatting ? { formatting: run.formatting } : {}),
    ...(run.propertyChanges ? { propertyChanges: run.propertyChanges } : {}),
  };
}

function paragraphAttrs(
  paragraph: Paragraph,
  styleResolver: StyleResolver | null,
  units: readonly InlineUnit[],
  runBoundaries: Attrs[] | undefined,
  tableParagraphFormatting?: ParagraphFormatting,
  tableRunFormatting?: TextFormatting
): Attrs {
  const formatting = paragraph.formatting;
  const styleId = formatting?.styleId;
  const cancelsStyleIndents =
    formatting?.numPr?.numId === 0 &&
    formatting.numPrFromStyle == null &&
    !!formatting.styleId &&
    styleResolver?.getStyle(formatting.styleId)?.type === 'paragraph';
  const listIndent = cancelsStyleIndents ? undefined : paragraph.listRendering;
  const directFirst = formatting?.indentFirstLine === 0 ? undefined : formatting?.indentFirstLine;
  const firstLine = directFirst ?? listIndent?.indentFirstLine ?? formatting?.indentFirstLine;
  const hanging = directFirst === undefined && listIndent?.indentFirstLine !== undefined
    ? listIndent.hangingIndent
    : formatting?.hangingIndent ?? listIndent?.hangingIndent;
  const attrs: Attrs = {
    paraId: paragraph.paraId ?? null,
    textId: paragraph.textId ?? null,
    styleId: styleId ?? null,
    numPr: formatting?.numPr ?? null,
    numPrFromStyle: formatting?.numPrFromStyle ?? null,
    listNumFmt: paragraph.listRendering?.numFmt ?? null,
    listIsBullet: paragraph.listRendering?.isBullet ?? null,
    listMarker: paragraph.listRendering?.marker ?? null,
    listMarkerHidden: paragraph.listRendering?.markerHidden || null,
    listMarkerFontFamily: paragraph.listRendering?.markerFontFamily || null,
    listMarkerFontSize: paragraph.listRendering?.markerFontSize || null,
    listMarkerBold: paragraph.listRendering?.markerBold ?? null,
    listMarkerItalic: paragraph.listRendering?.markerItalic ?? null,
    listMarkerColor: paragraph.listRendering?.markerColor ?? null,
    listMarkerSuffix: paragraph.listRendering?.markerSuffix || null,
    listLevelNumFmts: paragraph.listRendering?.levelNumFmts || null,
    listAbstractNumId: paragraph.listRendering?.abstractNumId ?? null,
    listStartOverride: paragraph.listRendering?.startOverride ?? null,
    _originalFormatting: formatting ?? null,
    ...(formatting?.cnfStyle ? { cnfStyle: formatting.cnfStyle } : {}),
  };

  if (formatting?.frame) attrs.hasSourceContent = true;
  if (styleResolver) {
    const resolved = styleResolver.resolveParagraphStyle(styleId, tableParagraphFormatting, tableRunFormatting);
    const stylePpr = resolved.paragraphFormatting;
    if (stylePpr?.frame) attrs.hasSourceContent = true;
    attrs.alignment = formatting?.alignment ?? stylePpr?.alignment ?? null;
    attrs.spaceBefore = formatting?.spaceBefore ?? stylePpr?.spaceBefore ?? null;
    attrs.spaceAfter = formatting?.spaceAfter ?? stylePpr?.spaceAfter ?? null;
    attrs.spaceBeforeLines = formatting?.spaceBeforeLines ?? stylePpr?.spaceBeforeLines ?? null;
    attrs.spaceAfterLines = formatting?.spaceAfterLines ?? stylePpr?.spaceAfterLines ?? null;
    attrs.beforeAutospacing = formatting?.beforeAutospacing ?? stylePpr?.beforeAutospacing ?? null;
    attrs.afterAutospacing = formatting?.afterAutospacing ?? stylePpr?.afterAutospacing ?? null;
    attrs.lineSpacing = formatting?.lineSpacing ?? stylePpr?.lineSpacing ?? null;
    attrs.lineSpacingRule = formatting?.lineSpacingRule ?? stylePpr?.lineSpacingRule ?? null;
    attrs.spacingExplicit = formatting?.spacingExplicit || null;
    const paragraphStyle = cancelsStyleIndents
      ? styleResolver.getStyle(styleId!)
      : undefined;
    const styleIndents = paragraphStyle?.pPr;
    const inheritedLeft = styleIndents?.indentLeft != null ? 0 : stylePpr?.indentLeft;
    attrs.indentLeft = formatting?.indentLeft ?? listIndent?.indentLeft ?? inheritedLeft ?? null;
    attrs.indentRight = formatting?.indentRight ?? stylePpr?.indentRight ?? null;
    const numberingRemoved =
      formatting?.numPr?.numId === 0 && stylePpr?.numPr && stylePpr.numPr.numId !== 0;
    const inheritedFirstIndent = numberingRemoved ? undefined : stylePpr;
    const cancelsFirst = styleIndents?.indentFirstLine != null;
    const inheritedFirst = cancelsFirst ? 0 : inheritedFirstIndent?.indentFirstLine;
    const inheritedHanging = cancelsFirst ? undefined : inheritedFirstIndent?.hangingIndent;
    attrs.indentFirstLine = firstLine ?? inheritedFirst ?? null;
    attrs.hangingIndent = cancelsStyleIndents
      ? (firstLine != null ? hanging : inheritedHanging) ?? false
      : hanging ?? inheritedHanging ?? false;
    attrs.borders = formatting?.borders ?? stylePpr?.borders ?? null;
    attrs.shading = formatting?.shading ?? stylePpr?.shading ?? null;
    attrs.tabs = formatting?.tabs ? cascadeTabStops(stylePpr?.tabs, formatting.tabs) : stylePpr?.tabs ?? null;
    attrs.pageBreakBefore = formatting?.pageBreakBefore ?? stylePpr?.pageBreakBefore ?? null;
    attrs.keepNext = formatting?.keepNext ?? stylePpr?.keepNext ?? null;
    attrs.keepLines = formatting?.keepLines ?? stylePpr?.keepLines ?? null;
    attrs.widowControl = formatting?.widowControl ?? stylePpr?.widowControl ?? null;
    attrs.contextualSpacing = formatting?.contextualSpacing ?? stylePpr?.contextualSpacing ?? null;
    attrs.snapToGrid = formatting?.snapToGrid ?? stylePpr?.snapToGrid ?? null;
    attrs.autoSpaceDE = formatting?.autoSpaceDE ?? stylePpr?.autoSpaceDE ?? null;
    attrs.autoSpaceDN = formatting?.autoSpaceDN ?? stylePpr?.autoSpaceDN ?? null;
    attrs.adjustRightInd = formatting?.adjustRightInd ?? stylePpr?.adjustRightInd ?? null;
    attrs.outlineLevel = formatting?.outlineLevel ?? stylePpr?.outlineLevel ?? null;
    attrs.bidi = formatting?.bidi ?? stylePpr?.bidi ?? null;

    const defaultChar = styleResolver.getDefaultCharacterStyle()?.rPr;
    const styleRpr = defaultChar
      ? mergeStyleRunFormatting(resolved.runFormatting, defaultChar)
      : resolved.runFormatting;
    attrs.defaultTextFormatting =
      mergeTextFormatting(
        styleRpr,
        resolveTextFormatting(formatting?.runProperties, styleResolver)
      ) ?? null;
    if (!formatting?.numPr && stylePpr?.numPr && stylePpr.numPr.numId !== 0) {
      attrs.numPr = stylePpr.numPr;
      attrs.numPrFromStyle = stylePpr.numPr;
    }
  } else {
    attrs.alignment = formatting?.alignment ?? null;
    attrs.spaceBefore = formatting?.spaceBefore ?? null;
    attrs.spaceAfter = formatting?.spaceAfter ?? null;
    attrs.spaceBeforeLines = formatting?.spaceBeforeLines ?? null;
    attrs.spaceAfterLines = formatting?.spaceAfterLines ?? null;
    attrs.beforeAutospacing = formatting?.beforeAutospacing ?? null;
    attrs.afterAutospacing = formatting?.afterAutospacing ?? null;
    attrs.lineSpacing = formatting?.lineSpacing ?? null;
    attrs.lineSpacingRule = formatting?.lineSpacingRule ?? null;
    attrs.spacingExplicit = formatting?.spacingExplicit || null;
    attrs.indentLeft = formatting?.indentLeft ?? listIndent?.indentLeft ?? null;
    attrs.indentRight = formatting?.indentRight ?? null;
    attrs.indentFirstLine =
      firstLine ?? null;
    attrs.hangingIndent =
      hanging ?? false;
    attrs.borders = formatting?.borders ?? null;
    attrs.shading = formatting?.shading ?? null;
    attrs.tabs = formatting?.tabs ?? null;
    attrs.pageBreakBefore = formatting?.pageBreakBefore ?? null;
    attrs.keepNext = formatting?.keepNext ?? null;
    attrs.keepLines = formatting?.keepLines ?? null;
    attrs.widowControl = formatting?.widowControl ?? null;
    attrs.snapToGrid = formatting?.snapToGrid ?? null;
    attrs.autoSpaceDE = formatting?.autoSpaceDE ?? null;
    attrs.autoSpaceDN = formatting?.autoSpaceDN ?? null;
    attrs.adjustRightInd = formatting?.adjustRightInd ?? null;
    attrs.outlineLevel = formatting?.outlineLevel ?? null;
    attrs.bidi = formatting?.bidi ?? null;
    attrs.defaultTextFormatting = formatting?.runProperties ?? null;
  }

  if (paragraph.sectionProperties) {
    attrs._sectionProperties = paragraph.sectionProperties;
    const start = paragraph.sectionProperties.sectionStart;
    if (
      start === 'nextPage' ||
      start === 'continuous' ||
      start === 'oddPage' ||
      start === 'evenPage' ||
      start === 'nextColumn'
    ) {
      attrs.sectionBreakType = start;
    }
  }
  if (paragraph.renderedPageBreakBefore) attrs.renderedPageBreakBefore = true;
  if (paragraphStartsWithPageBreak(paragraph)) attrs.pageBreakBeforeRun = true;
  if (paragraph.pPrIns) {
    attrs.pPrIns = {
      revisionId: paragraph.pPrIns.id,
      author: paragraph.pPrIns.author,
      date: paragraph.pPrIns.date ?? null,
    };
  }
  if (paragraph.pPrDel) {
    attrs.pPrDel = {
      revisionId: paragraph.pPrDel.id,
      author: paragraph.pPrDel.author,
      date: paragraph.pPrDel.date ?? null,
    };
  }
  if (paragraph.propertyChanges?.length) attrs.pPrChange = paragraph.propertyChanges;

  const bookmarks: Attrs[] = [];
  let contentIndex = 0;
  let pmOffset = 0;
  for (const content of paragraph.content) {
    if (content.type === 'bookmarkStart') {
      bookmarks.push({
        id: content.id,
        name: content.name,
        kind: 'start',
        offset: pmOffset,
        ...(content.colFirst !== undefined ? { colFirst: content.colFirst } : {}),
        ...(content.colLast !== undefined ? { colLast: content.colLast } : {}),
      });
    } else if (content.type === 'bookmarkEnd') {
      bookmarks.push({ id: content.id, kind: 'end', offset: pmOffset });
    } else {
      const count = unitsForParagraphContent(content);
      for (let index = 0; index < count; index += 1) {
        pmOffset += units[contentIndex]?.pmSize ?? 0;
        contentIndex += 1;
      }
    }
  }
  if (bookmarks.length > 0) attrs.bookmarks = bookmarks;
  if (runBoundaries?.length) attrs._originalRunBoundaries = runBoundaries;
  return attrs;
}

/* Set by paragraphUnits while paragraphAttrs calculates bookmark offsets. */
const paragraphContentUnitCounts = new WeakMap<object, number>();

function unitsForParagraphContent(content: ParagraphContent): number {
  return paragraphContentUnitCounts.get(content as object) ?? 0;
}

function moveRangeAttribute(name: string, value: string | undefined): string {
  if (value === undefined) return '';
  const escaped = value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;').replaceAll("'", '&apos;');
  return ` w:${name}="${escaped}"`;
}

function paragraphUnits(
  paragraph: Paragraph,
  styleResolver: StyleResolver | null,
  extraRunFormatting?: TextFormatting,
  tableParagraphFormatting?: ParagraphFormatting
): { units: InlineUnit[]; commentMarks: CommentMark[]; rawMarks: RawMark[]; ppr: Attrs; opaqueSequences: string[] } {
  const units: InlineUnit[] = [];
  const opaqueSequences: string[] = [];
  const commentMarks: CommentMark[] = [];
  const rawMarks: RawMark[] = [];
  const moveRangeStarts = new Map<string, number>();
  let boundaries: Attrs[] | undefined = [];
  const styleFormatting = paragraphStyleFormatting(paragraph, styleResolver, extraRunFormatting);

  for (const [contentIndex, content] of paragraph.content.entries()) {
    const start = units.length;
    if (content.type === 'commentRangeStart' || content.type === 'commentRangeEnd') {
      commentMarks.push({ unit: start, start: content.type === 'commentRangeStart', id: content.id });
    } else if (
      content.type === 'moveFromRangeStart' || content.type === 'moveToRangeStart' ||
      content.type === 'moveFromRangeEnd' || content.type === 'moveToRangeEnd'
    ) {
      const range = `${content.type.startsWith('moveFrom')}:${content.id}`;
      let attributes = moveRangeAttribute('id', String(content.id));
      if (content.type === 'moveFromRangeStart' || content.type === 'moveToRangeStart') {
        moveRangeStarts.set(range, start);
        attributes += moveRangeAttribute('author', content.author) + moveRangeAttribute('date', content.date) +
          moveRangeAttribute('name', content.name);
      }
      const assoc = moveRangeStarts.get(range) === start ? 'after' : 'before';
      rawMarks.push({ unit: start, assoc, xml: `<w:${content.type}${attributes}/>` });
    } else if (content.type === 'run') {
      const boundary = runBoundary(content, styleFormatting, styleResolver);
      if (boundary && boundaries) boundaries.push(boundary);
      else boundaries = undefined;
      units.push(...runToUnits(content, styleFormatting, styleResolver, opaqueSequences));
    } else if (content.type === 'hyperlink') {
      boundaries = undefined;
      opaqueSequences.push(...hyperlinkSequenceNames(content));
      const linked = hyperlinkToUnits(content, styleFormatting, styleResolver, opaqueSequences);
      units.push(...linked);
    } else if (content.type === 'simpleField' || content.type === 'complexField') {
      boundaries = undefined;
      units.push(...fieldToUnits(content, styleFormatting, styleResolver, contentIndex, opaqueSequences));
    } else if (content.type === 'inlineSdt') {
      boundaries = undefined;
      units.push(
        embedUnit('sdt', sdtPayload(content, styleFormatting, styleResolver, opaqueSequences), [], 2)
      );
    } else if (
      content.type === 'insertion' ||
      content.type === 'deletion' ||
      content.type === 'moveFrom' ||
      content.type === 'moveTo'
    ) {
      boundaries = undefined;
      units.push(...trackedToUnits(content, styleFormatting, styleResolver, opaqueSequences));
    } else if (content.type === 'mathEquation') {
      boundaries = undefined;
      units.push(embedUnit('math', mathPayload(content)));
    } else if (content.type === 'rawXml') {
      if (KEPT_WORD_INLINE.test(content.xml)) {
        const assoc = rawMarkAssoc(content.xml);
        if (assoc) {
          rawMarks.push({ unit: start, assoc, xml: content.xml });
        } else {
          units.push(embedUnit(RAW_INLINE_KIND, { xml: content.xml }));
          boundaries?.push({ text: '\uFFFC', formatsRun: false });
        }
      }
    } else if (content.type !== 'bookmarkStart' && content.type !== 'bookmarkEnd') {
      boundaries = undefined;
    }
    paragraphContentUnitCounts.set(content as object, units.length - start);
  }
  const attrs = paragraphAttrs(paragraph, styleResolver, units, boundaries, tableParagraphFormatting, extraRunFormatting);
  return { units, commentMarks, rawMarks, ppr: paraAttrsToPpr(attrs), opaqueSequences };
}

type ParagraphToken = 'pageBreak' | 'visible';

function runTokens(run: Run, tokens: ParagraphToken[]): void {
  for (const content of run.content) {
    if (content.type === 'break' && content.breakType === 'page') tokens.push('pageBreak');
    else if (content.type !== 'text' || content.text.length > 0) tokens.push('visible');
  }
}

function inlineTokens(content: readonly ParagraphContent[], tokens: ParagraphToken[]): void {
  for (const item of content) {
    if (item.type === 'run') runTokens(item, tokens);
    else if (item.type === 'hyperlink') {
      for (const child of item.children) if (child.type === 'run') runTokens(child, tokens);
    } else if (item.type === 'simpleField') {
      for (const child of item.content) if (child.type === 'run') runTokens(child, tokens);
    } else if (item.type === 'complexField') {
      for (const child of [...item.fieldCode, ...item.fieldResult]) runTokens(child, tokens);
    } else if (item.type === 'inlineSdt') inlineTokens(item.content as ParagraphContent[], tokens);
    else if (
      item.type === 'insertion' ||
      item.type === 'deletion' ||
      item.type === 'moveFrom' ||
      item.type === 'moveTo'
    ) {
      for (const child of item.content) {
        if (child.type === 'run') runTokens(child, tokens);
        else if (seedsFieldInChange(child)) tokens.push('visible');
      }
    } else if (item.type === 'mathEquation') tokens.push('visible');
  }
}

function paragraphStartsWithPageBreak(paragraph: Paragraph): boolean {
  const tokens: ParagraphToken[] = [];
  inlineTokens(paragraph.content, tokens);
  return tokens[0] === 'pageBreak';
}

function paragraphHasNonLeadingPageBreak(paragraph: Paragraph): boolean {
  const tokens: ParagraphToken[] = [];
  inlineTokens(paragraph.content, tokens);
  let leading = false;
  let visible = false;
  for (const token of tokens) {
    if (token === 'pageBreak') {
      if (visible || leading) return true;
      leading = true;
    } else visible = true;
  }
  return false;
}


function revisionAttrs(info: TrackedChangeInfo): Attrs {
  return { revisionId: info.id, author: info.author, date: info.date ?? null };
}

function cellBorders(
  formatting: TableCellFormatting | undefined,
  namedBorders: TableBorders | undefined,
  styleBorders: TableBorders | undefined,
  bidi: boolean,
  firstRow: boolean,
  lastRow: boolean,
  firstColumn: boolean,
  lastColumn: boolean
): TableBorders | undefined {
  const tableBorders = leftRightBorders(namedBorders, bidi), own = leftRightBorders(formatting?.borders, bidi);
  const inherited = tableBorders
    ? {
        top: firstRow ? tableBorders.top : tableBorders.insideH,
        bottom: lastRow ? tableBorders.bottom : tableBorders.insideH,
        left: firstColumn ? tableBorders.left : tableBorders.insideV,
        right: lastColumn ? tableBorders.right : tableBorders.insideV,
      }
    : undefined;
  return inherited || styleBorders || own
    ? { ...(inherited ?? {}), ...(styleBorders ?? {}), ...(own ?? {}) }
    : undefined;
}

/** A cell's formatting as every version stores it: without a `w:noWrap` that is off, which the save reads from the source. */
function storedCellFormatting(formatting: TableCellFormatting | undefined): TableCellFormatting | null {
  if (formatting?.noWrap !== false) return formatting ?? null;
  const stored = { ...formatting };
  delete stored.noWrap;
  return Object.keys(stored).length > 0 ? stored : null;
}

function storedCellChanges(changes: TableCell['propertyChanges']): NonNullable<TableCell['propertyChanges']> {
  return (changes ?? []).flatMap(({ previousFormatting, currentFormatting, ...change }) => {
    const previous = storedCellFormatting(previousFormatting);
    const current = storedCellFormatting(currentFormatting);
    return previous || current
      ? [{ ...change, ...(previous ? { previousFormatting: previous } : {}), ...(current ? { currentFormatting: current } : {}) }] : [];
  });
}

function projectCell(
  cell: TableCell,
  options: {
    isHeader: boolean;
    rowspan: number;
    gridWidth?: number;
    firstRow: boolean;
    lastRow: boolean;
    firstColumn: boolean;
    lastColumn: boolean;
    tableBorders?: TableBorders;
    styleCell?: Pick<TableCellFormatting, 'shading' | 'borders'>;
    defaultMargins?: { top?: number; bottom?: number; left?: number; right?: number };
    hasRowMargins?: boolean;
    theme: Theme | null;
    tableBidi: boolean;
  }
): ProjectedCell {
  const formatting = cell.formatting;
  const shading = formatting?.shading ?? options.styleCell?.shading;
  const backgroundColor =
    shading?.pattern === 'solid'
      ? (resolveColorToHex(shading.color, options.theme) ?? '000000')
      : resolveColorToHex(shading?.fill, options.theme);
  const width = formatting?.width?.value ?? options.gridWidth;
  const widthType = formatting?.width?.type ?? (options.gridWidth !== undefined ? 'pct' : null);
  const attrs: Attrs = {
    colspan: formatting?.gridSpan ?? 1,
    rowspan: options.rowspan,
    width: width ?? null,
    widthType,
    verticalAlign: formatting?.verticalAlign ?? null,
    backgroundColor: backgroundColor ?? null,
    borders:
      cellBorders(
        formatting,
        options.tableBorders,
        options.styleCell?.borders,
        options.tableBidi,
        options.firstRow,
        options.lastRow,
        options.firstColumn,
        options.lastColumn
      ) ?? null,
    margins: formatting?.margins
      ? {
          top: formatting.margins.top?.value,
          bottom: formatting.margins.bottom?.value,
          left:
            formatting.margins.left?.value ??
            (options.tableBidi ? formatting.margins.end?.value : formatting.margins.start?.value),
          right:
            formatting.margins.right?.value ??
            (options.tableBidi ? formatting.margins.start?.value : formatting.margins.end?.value),
        }
      : options.hasRowMargins
        ? null
        : (options.defaultMargins ?? null),
    textDirection: formatting?.textDirection ?? null,
    noWrap: formatting?.noWrap ?? false,
    _originalFormatting: storedCellFormatting(formatting),
    _originalResolvedFill: backgroundColor ?? null,
  };
  if (cell.structuralChange) {
    const change = cell.structuralChange;
    const info = revisionAttrs(change.info);
    if (change.type === 'tableCellInsertion') attrs.cellMarker = { kind: 'ins', info };
    else if (change.type === 'tableCellDeletion') attrs.cellMarker = { kind: 'del', info };
    else if (change.type === 'tableCellMerge') {
      attrs.cellMarker = {
        kind: 'merge',
        info,
        vMerge: change.vMerge ?? 'cont',
        ...(change.vMergeOrig ? { vMergeOrig: change.vMergeOrig } : {}),
      };
    }
  }
  const changes = storedCellChanges(cell.propertyChanges);
  if (changes.length > 0) attrs.tcPrChange = changes;
  return {
    attrs: tableCellAttrsToTcPr(attrs, options.isHeader),
    content:
      cell.content.length > 0
        ? cell.content
        : [{ type: 'paragraph', content: [] } satisfies Paragraph],
  };
}

function projectRow(
  row: TableRow,
  table: Table,
  rowIndex: number,
  rowSpans: Map<string, RowSpanInfo>,
  tableBorders: TableBorders | undefined,
  defaultMargins: { top?: number; bottom?: number; left?: number; right?: number } | undefined,
  hasRowMargins: boolean,
  theme: Theme | null,
  tableStyle: Style | undefined,
  styleColumns: number
): ProjectedRow {
  const attrs: Attrs = {
    height: row.formatting?.height?.value ?? null,
    heightRule: row.formatting?.heightRule ?? null,
    isHeader: !!row.formatting?.header,
    _originalFormatting: row.formatting ?? null,
  };
  if (row.structuralChange) {
    if (row.structuralChange.type === 'tableRowInsertion') {
      attrs.trIns = revisionAttrs(row.structuralChange.info);
    } else if (row.structuralChange.type === 'tableRowDeletion') {
      attrs.trDel = revisionAttrs(row.structuralChange.info);
    }
  }
  if (row.structuralDeletion && !attrs.trDel) attrs.trDel = revisionAttrs(row.structuralDeletion);
  if (row.propertyChanges?.length) attrs.trPrChange = row.propertyChanges;
  if (row.extraAttributes) attrs._extraAttributes = row.extraAttributes;

  const columnWidths = table.columnWidths;
  const totalWidth = columnWidths?.reduce((sum, width) => sum + width, 0) ?? 0;
  const totalColumns =
    columnWidths?.length ||
    Math.max(
      0,
      ...table.rows.map((candidate) =>
        candidate.cells.reduce((sum, cell) => sum + (cell.formatting?.gridSpan ?? 1), 0)
      )
    );
  let column = 0;
  const cells: ProjectedCell[] = [];
  row.cells.forEach((cell) => {
    const colspan = cell.formatting?.gridSpan ?? 1;
    const startColumn = column;
    const rowSpan = rowSpans.get(`${rowIndex}-${startColumn + (row.formatting?.gridBefore ?? 0)}`);
    let gridWidth: number | undefined;
    if (columnWidths && totalWidth > 0) {
      let cellWidth = 0;
      for (
        let index = 0;
        index < colspan && startColumn + index < columnWidths.length;
        index += 1
      ) {
        cellWidth += columnWidths[startColumn + index];
      }
      gridWidth = Math.round((cellWidth / totalWidth) * 100);
    }
    column += colspan;
    if (rowSpan?.skip) return;
    const outer = cellOuterEdges(table.rows.length, rowIndex, startColumn, column, totalColumns);
    cells.push({
      extraRunFormatting: tableCellRunFormatting(table, tableStyle, rowIndex, startColumn, column, styleColumns),
      paragraphFormatting: tableCellParagraphFormatting(
        table,
        tableStyle,
        rowIndex,
        startColumn,
        column,
        styleColumns
      ),
      ...projectCell(cell, {
        isHeader: rowIndex === 0 && !!table.formatting?.look?.firstRow,
        rowspan: rowSpan?.rowSpan ?? 1,
        gridWidth,
        firstRow: outer[0],
        lastRow: outer[1],
        firstColumn: outer[2],
        lastColumn: outer[3],
        tableBorders,
        styleCell: tableCellStyleProperties(
          table,
          tableStyle,
          rowIndex,
          startColumn,
          column,
          styleColumns,
          rowSpan?.rowSpan ?? 1,
          outer
        ),
        defaultMargins,
        hasRowMargins,
        theme,
        tableBidi: Boolean(table.formatting?.bidi),
      }),
    });
  });
  if (row.cells.length === 0) {
    const outer = cellOuterEdges(table.rows.length, rowIndex, 0, totalColumns, totalColumns);
    cells.push({
      extraRunFormatting: tableCellRunFormatting(table, tableStyle, rowIndex, 0, totalColumns, styleColumns),
      paragraphFormatting: tableCellParagraphFormatting(
        table,
        tableStyle,
        rowIndex,
        0,
        totalColumns,
        styleColumns
      ),
      ...projectCell(
        {
          type: 'tableCell',
          formatting: totalColumns > 1 ? { gridSpan: totalColumns } : undefined,
          content: [{ type: 'paragraph', content: [] }],
        },
        {
          isHeader: rowIndex === 0 && !!table.formatting?.look?.firstRow,
          rowspan: 1,
          gridWidth: totalWidth > 0 ? 100 : undefined,
          firstRow: outer[0],
          lastRow: outer[1],
          firstColumn: outer[2],
          lastColumn: outer[3],
          tableBorders,
          styleCell: tableCellStyleProperties(table, tableStyle, rowIndex, 0, totalColumns, styleColumns, 1, outer),
          defaultMargins,
          hasRowMargins,
          theme,
          tableBidi: Boolean(table.formatting?.bidi),
        }
      ),
    });
  }
  return { attrs: tableRowAttrsToTrPr(attrs), cells };
}

function projectTable(
  table: Table,
  styleResolver: StyleResolver | null,
  theme: Theme | null,
  compatibilityMode: number
): ProjectedTable {
  const defaultStyle = styleResolver?.getDefaultTableStyle();
  const styleId = table.formatting?.styleId;
  const effectiveStyleId = styleId ?? defaultStyle?.styleId;
  const tableStyle = effectiveStyleId ? styleResolver?.getStyle(effectiveStyleId) : undefined;
  const borders =
    table.formatting?.borders ?? tableStyle?.tblPr?.borders ?? defaultStyle?.tblPr?.borders;
  const marginLayers = [
    table.formatting?.cellMargins,
    tableStyle?.tblPr?.cellMargins ?? defaultStyle?.tblPr?.cellMargins,
  ].filter((margins): margins is CellMargins => margins != null);
  const marginSide = (...keys: (keyof CellMargins)[]) => {
    for (const margins of marginLayers) {
      for (const key of keys) {
        const value = margins[key]?.value;
        if (value != null) return value;
      }
    }
    return undefined;
  };
  const [logicalLeft, logicalRight]: (keyof CellMargins)[] = table.formatting?.bidi
    ? ['end', 'start']
    : ['start', 'end'];
  const defaultMargins =
    marginLayers.length > 0
      ? {
          top: marginSide('top'),
          bottom: marginSide('bottom'),
          left: marginSide('left', logicalLeft),
          right: marginSide('right', logicalRight),
        }
      : undefined;
  const hasRowMargins = table.rows.some((row) => row.formatting?.cellMargins != null);
  const basedOnStyleIds: string[] = [];
  const visited = new Set<string>();
  let inherited = tableStyle;
  while (inherited?.basedOn && basedOnStyleIds.length < 32) {
    if (visited.has(inherited.basedOn)) break;
    visited.add(inherited.basedOn);
    basedOnStyleIds.unshift(inherited.basedOn);
    inherited = styleResolver?.getStyle(inherited.basedOn);
  }
  const originalFormatting = {
    ...(table.formatting ?? {}),
    styleCascade: {
      ...(styleId ? { selectedStyleId: styleId } : {}),
      ...(defaultStyle?.styleId ? { defaultStyleId: defaultStyle.styleId } : {}),
      ...(basedOnStyleIds.length > 0 ? { basedOnStyleIds } : {}),
    },
  };
  const attrs: Attrs = {
    styleId: styleId ?? null,
    width: table.formatting?.width?.value ?? null,
    widthType: table.formatting?.width?.type ?? null,
    justification: table.formatting?.justification ?? null,
    columnWidths: table.columnWidths ?? null,
    tableLayout: table.formatting?.layout ?? null,
    floating: table.formatting?.floating ?? null,
    cellMargins: defaultMargins ?? null,
    look: table.formatting?.look ?? null,
    bidi: table.formatting?.bidi || null,
    // Omit the default so pre-existing yrs snapshots (no field) keep matching;
    // the bridge treats an absent mode as 12.
    compatibilityMode: compatibilityMode === 12 ? null : compatibilityMode,
    _originalFormatting: originalFormatting,
  };
  if (table.propertyChanges?.length) attrs.tblPrChange = table.propertyChanges;
  const rowSpans = calculateRowSpans(table);
  const styleColumns = tableColumnCount(table);
  return {
    attrs,
    rows: table.rows.map((row, rowIndex) =>
      projectRow(
        row,
        table,
        rowIndex,
        rowSpans,
        borders,
        defaultMargins,
        hasRowMargins,
        theme,
        tableStyle ?? defaultStyle,
        styleColumns
      )
    ),
  };
}

function blockSdtAttrs(properties: SdtProperties): Attrs {
  return blockSdtAttrsToPayload(sdtPropsToAttrs(properties));
}

function addCommentCoverage(plan: StoryPlan): void {
  const addRange = (id: number, start: number, end: number) => {
    if (end <= start) return;
    const intervals = plan.commentCoverage.get(id)!;
    const previous = intervals[intervals.length - 1];
    if (previous && previous[1] === start) previous[1] = end;
    else intervals.push([start, end]);
  };
  const open: Array<{ id: number; start: number; paragraphEnd?: number }> = [];
  let offset = 0;
  let markIndex = 0;
  for (let unitIndex = 0; unitIndex <= plan.units.length; unitIndex += 1) {
    while (plan.commentMarks[markIndex]?.unit === unitIndex) {
      const mark = plan.commentMarks[markIndex++]!;
      if (mark.start) {
        if (open.some((range) => range.id === mark.id)) continue;
        if (!plan.commentCoverage.has(mark.id)) plan.commentCoverage.set(mark.id, []);
        open.push({ id: mark.id, start: offset });
      } else {
        const index = open.findIndex((range) => range.id === mark.id);
        if (index !== -1) {
          const [range] = open.splice(index, 1);
          addRange(range!.id, range!.start, offset);
        }
      }
    }
    const unit = plan.units[unitIndex];
    if (unit) {
      if (unit.kind === 'embed' && unit.embedKind === 'pilcrow') {
        for (const range of open) range.paragraphEnd ??= offset;
      }
      offset += unit.kind === 'text' ? unit.text.length : 1;
    }
  }
  for (const range of open) addRange(range.id, range.start, range.paragraphEnd ?? offset);
  for (const [id, intervals] of plan.commentCoverage) {
    if (intervals.length === 0) plan.commentCoverage.delete(id);
  }
}

interface BlockCursor {
  paragraph: number;
  table: number;
  sdt: number;
}

/** Hands each block of a story the identity `visitStory` seeds it with. */
function takeBlockId(cursor: BlockCursor, storyId: string, block: BlockContent): string | null {
  if (isRawXml(block)) return null;
  if (block.type === 'paragraph') {
    const index = cursor.paragraph++;
    return (!block.repeatedParaId && block.paraId) || `${storyId}:p${index}`;
  }
  if (block.type === 'table') return `${storyId}:t${cursor.table++}`;
  return blockSdtStoryId(storyId, cursor.sdt++);
}

function numericFieldInstruction(instruction: string): boolean {
  return /^\d+$/.test(instruction.trim());
}

/** A field embed's data when it may span paragraphs. */
function spanningFieldData(unit: InlineUnit): SimpleField | ComplexField | null {
  if (unit.kind !== 'embed' || unit.embedKind !== 'field') return null;
  const data = unit.payload.fieldData;
  if (typeof data !== 'string' || !data.includes('"block')) return null;
  try {
    const parsed = JSON.parse(data) as SimpleField | ComplexField | null;
    return parsed !== null && typeof parsed === 'object' ? parsed : null;
  } catch {
    return null;
  }
}

/**
 * How many story blocks a field's structured code or result spans after the field's paragraph:
 * its count, or the number of copies of those blocks a model holding them carries. Null when it
 * does not span paragraphs, undefined when its count is not a block count.
 */
function partBlockCount(content: StructuredFieldContent | undefined): number | null | undefined {
  const count = content?.blockCount;
  if (count != null) return Number.isSafeInteger(count) && count >= 0 ? count : undefined;
  const copies = content?.blocks;
  return Array.isArray(copies) ? copies.length : null;
}

/**
 * The story blocks a field's structured code and result span after the field's paragraph at
 * `owner`, checked against `blocks`: null when neither spans paragraphs, a count is not a block
 * count, or the span runs past the story.
 */
function fieldSpans(
  field: SimpleField | ComplexField,
  blocks: readonly BlockContent[],
  owner: number
): { code: number; result: number } | null {
  const code = field.type === 'complexField' ? partBlockCount(field.structuredCode) : null;
  const result = partBlockCount(field.structuredResult);
  if (code === undefined || result === undefined || (code === null && result === null)) return null;
  const span = { code: code ?? 0, result: result ?? 0 };
  return owner + 1 + span.code + span.result <= blocks.length ? span : null;
}

/** The sequences of SEQ fields in the story blocks the fields of a paragraph span. */
function spannedSequenceNames(
  units: readonly InlineUnit[],
  blocks: readonly BlockContent[],
  owner: number
): string[] {
  const names: string[] = [];
  for (const unit of units) {
    const parsed = spanningFieldData(unit);
    const span = parsed && fieldSpans(parsed, blocks, owner);
    if (!span) continue;
    for (const block of blocks.slice(owner + 1, owner + 1 + span.code + span.result)) {
      names.push(...nestedSequenceNames(block));
    }
  }
  return names;
}

/** Where the story blocks a suppressed field's cached result spans start, and how many it spans. */
function cachedResultBlocks(
  field: SimpleField | ComplexField,
  blocks: readonly BlockContent[],
  owner: number
): { start: number; count: number } | null {
  const span = fieldSpans(field, blocks, owner);
  if (span === null || span.result === 0) return null;
  const start = owner + 1 + span.code;
  const last = blocks[start + span.result - 1];
  if (!last || isRawXml(last) || last.type !== 'paragraph' || (last.content?.length ?? 0) > 0) return null;
  return { start, count: span.result };
}

/** The kind and instruction of each field a code paragraph's content holds, outermost first, in order. */
function nestedCodeFields(value: unknown, fields: [string, string][] = []): [string, string][] {
  if (Array.isArray(value)) {
    for (const child of value) nestedCodeFields(child, fields);
  } else if (value !== null && typeof value === 'object') {
    const node = value as Attrs;
    if (node.type === 'simpleField' || node.type === 'complexField') {
      fields.push([node.type, typeof node.instruction === 'string' ? node.instruction : '']);
    } else {
      const key = ['structuredChildren', 'children', 'content'].find((name) => name in node);
      if (key !== undefined) nestedCodeFields(node[key], fields);
    }
  }
  return fields;
}

/** Binds each suppressed field to the story blocks its cached result spans. */
function bindFieldResultBlocks(
  units: readonly InlineUnit[],
  storyId: string,
  blocks: readonly BlockContent[],
  owner: number,
  afterOwner: BlockCursor,
  tableIds: Map<number, string>
): void {
  for (const unit of units) {
    if (unit.kind !== 'embed' || unit.embedKind !== 'field') continue;
    const instruction = unit.payload.instruction;
    if (typeof instruction !== 'string' || !numericFieldInstruction(instruction)) continue;
    const parsed = spanningFieldData(unit);
    const span = parsed && cachedResultBlocks(parsed, blocks, owner);
    if (!span) continue;
    const cursor = { ...afterOwner };
    const ids: string[] = [];
    for (let index = owner + 1; index < span.start + span.count; index += 1) {
      const block = blocks[index]!;
      const id = takeBlockId(cursor, storyId, block);
      if (id === null || index < span.start) continue;
      if (block.type === 'table') tableIds.set(index, id);
      ids.push(id);
    }
    if (ids.length > 0) unit.payload.fieldResultBlocks = ids;
  }
}

/** Records, for each spanning field, the ids of the story blocks its span covers, raw blocks aside. */
function recordFieldSpanBlocks(
  units: readonly InlineUnit[],
  storyId: string,
  blocks: readonly BlockContent[],
  owner: number,
  afterOwner: BlockCursor
): void {
  for (const unit of units) {
    const parsed = spanningFieldData(unit);
    const span = parsed && fieldSpans(parsed, blocks, owner);
    if (!span || unit.kind !== 'embed') continue;
    const cursor = { ...afterOwner };
    const ids = blocks
      .slice(owner + 1, owner + 1 + span.code + span.result)
      .flatMap((block) => takeBlockId(cursor, storyId, block) ?? []);
    if (ids.length > 0) unit.payload.fieldSpanBlocks = ids;
  }
}

function opensWithFieldSeparator(block: BlockContent): boolean {
  return (
    !isRawXml(block) &&
    block.type === 'paragraph' &&
    (block.content?.some(
      (content) =>
        content.type === 'run' &&
        content.content.some((item) => item.type === 'fieldChar' && item.charType === 'separate')
    ) ?? false)
  );
}

/** Binds each spanning field's hidden paragraphs, the fields they hold and its join target. */
function bindFieldCodeBlocks(
  units: readonly InlineUnit[],
  storyId: string,
  blocks: readonly BlockContent[],
  owner: number,
  afterOwner: BlockCursor
): void {
  for (const unit of units) {
    const parsed = spanningFieldData(unit);
    const span = parsed && fieldSpans(parsed, blocks, owner);
    if (!span || unit.kind !== 'embed') continue;
    let hidden: number;
    if (span.code === 0) {
      const next = blocks[owner + 1];
      if (span.result === 0 || !next || !opensWithFieldSeparator(next)) continue;
      hidden = 0;
    } else {
      hidden = span.result > 0 ? span.code : span.code - 1;
    }
    if (owner + 1 + hidden + 1 > blocks.length) continue;
    const joined = blocks.slice(owner + 1, owner + 1 + hidden + 1);
    if (joined.some((block) => isRawXml(block) || block.type !== 'paragraph')) continue;
    const cursor = { ...afterOwner };
    const ids: string[] = [];
    for (const block of joined) {
      const id = takeBlockId(cursor, storyId, block);
      if (id !== null) ids.push(id);
    }
    const target = ids.pop();
    if (target === undefined) continue;
    unit.payload.fieldCodeMarks = ids;
    unit.payload.fieldCodeTarget = target;
    unit.payload.fieldCodeFields = joined
      .slice(0, ids.length)
      .map((block) => nestedCodeFields((block as Paragraph).content));
  }
}

function visitStory(
  context: LoweringContext,
  storyId: string,
  sourceBlocks: readonly BlockContent[],
  options: StoryOptions
): void {
  const plan: StoryPlan = {
    storyId,
    units: [],
    commentMarks: [],
    rawMarks: [],
    commentCoverage: new Map(),
  };
  context.plans.push(plan);
  const source = sourceBlocks.length > 0;
  const blocks = source ? [...sourceBlocks] : [{ type: 'paragraph', content: [] } as Paragraph];
  const cursor: BlockCursor = { paragraph: 0, table: 0, sdt: 0 };
  const resultTableIds = new Map<number, string>();
  let lastKind: 'paragraph' | 'table' | 'blockSdt' | null = null;

  for (const [blockIndex, block] of blocks.entries()) {
    if (isRawXml(block)) continue;
    const currentTable = cursor.table;
    const blockId = takeBlockId(cursor, storyId, block);
    if (blockId === null) continue;
    if (block.type === 'paragraph') {
      const paragraph = paragraphUnits(
        block,
        context.styleResolver,
        options.extraRunFormatting,
        options.tableParagraphFormatting
      );
      context.opaqueSequences.push(...paragraph.opaqueSequences);
      context.opaqueSequences.push(...spannedSequenceNames(paragraph.units, blocks, blockIndex));
      bindFieldResultBlocks(
        paragraph.units,
        storyId,
        blocks,
        blockIndex,
        cursor,
        resultTableIds
      );
      bindFieldCodeBlocks(paragraph.units, storyId, blocks, blockIndex, cursor);
      recordFieldSpanBlocks(paragraph.units, storyId, blocks, blockIndex, cursor);
      const unitBase = plan.units.length;
      plan.commentMarks.push(
        ...paragraph.commentMarks.map((mark) => ({ ...mark, unit: unitBase + mark.unit }))
      );
      plan.rawMarks.push(
        ...paragraph.rawMarks.map((mark) => ({ ...mark, unit: unitBase + mark.unit }))
      );
      plan.units.push(...paragraph.units);
      plan.units.push(
        embedUnit('pilcrow', {
          ...paragraph.ppr,
          ...(source && block.paraId ? { sourceParaId: block.paraId } : {}),
          ...(source ? {} : { paraOrigin: 'synthetic' }),
          paraId: blockId,
        })
      );
      if (options.includePageBreaks && paragraphHasNonLeadingPageBreak(block)) {
        plan.units.push(embedUnit('pageBreak', {}));
      }
      lastKind = 'paragraph';
      continue;
    }
    if (block.type === 'table') {
      const table = projectTable(
        block,
        context.styleResolver,
        context.theme,
        context.compatibilityMode
      );
      const rows = table.rows.map((row, rowIndex) => ({
        trPr: row.attrs,
        cells: row.cells.map((cell, cellIndex) => ({
          tcPr: cell.attrs,
          story: tableCellStoryId(storyId, currentTable, rowIndex, cellIndex),
        })),
      }));
      const resultTableId = resultTableIds.get(blockIndex);
      plan.units.push(
        embedUnit('table', {
          tblPr: tableAttrsToTblPr(table.attrs),
          grid: tableAttrsToGrid(table.attrs),
          rows,
          ...(resultTableId === undefined ? {} : { blockId: resultTableId }),
        })
      );
      table.rows.forEach((row, rowIndex) => {
        row.cells.forEach((cell, cellIndex) => {
          visitStory(
            context,
            tableCellStoryId(storyId, currentTable, rowIndex, cellIndex),
            cell.content,
            {
              includePageBreaks: false,
              appendBodyTail: false,
              seedComments: options.seedComments,
              extraRunFormatting: cell.extraRunFormatting,
              tableParagraphFormatting: cell.paragraphFormatting,
            }
          );
        });
      });
      lastKind = 'table';
      continue;
    }
    const childStory = blockId;
    plan.units.push(
      embedUnit('blockSdt', {
        ...blockSdtAttrs(block.properties),
        story: childStory,
      })
    );
    visitStory(context, childStory, block.content, {
      includePageBreaks: options.includePageBreaks,
      appendBodyTail: false,
      seedComments: options.seedComments,
      tableParagraphFormatting: options.tableParagraphFormatting,
    });
    lastKind = 'blockSdt';
  }

  if (options.appendBodyTail && (lastKind === 'table' || lastKind === 'blockSdt')) {
    plan.units.push(
      embedUnit('pilcrow', {
        hangingIndent: false,
        paraId: `${storyId}:p${cursor.paragraph}`,
        paraOrigin: 'synthetic',
      })
    );
  }
  if (options.seedComments) addCommentCoverage(plan);
}

function unitsToRawOps(units: readonly InlineUnit[]): YrsRawOp[] {
  const ops: YrsRawOp[] = [{ op: 'delete', index: 0, len: 1 }];
  let index = 0;
  let text = '';
  let attrs: YrsAttrs = {};
  let attrsKey = stableStringify(attrs);
  const flush = () => {
    if (!text) return;
    ops.push({ op: 'insert', index, text, attrs });
    index += text.length;
    text = '';
  };
  for (const unit of units) {
    if (unit.kind === 'text') {
      const key = stableStringify(unit.attrs);
      if (text && key !== attrsKey) flush();
      attrs = unit.attrs;
      attrsKey = key;
      text += unit.text;
    } else {
      flush();
      ops.push({
        op: 'insertEmbed',
        index,
        kind: unit.embedKind,
        payload: unit.payload,
        attrs: unit.attrs,
      });
      index += 1;
    }
  }
  flush();
  return ops;
}

function seedPlan(session: YrsSession, plan: StoryPlan): void {
  const ops: Array<YrsRawOp | RawMarkOp> = unitsToRawOps(plan.units);
  for (const [id, ranges] of plan.commentCoverage) {
    ops.push({
      op: 'setComment',
      id: String(id),
      ranges,
      author: '',
      date: '',
      body: null,
    });
  }
  let offset = 0;
  let measured = 0;
  plan.rawMarks.forEach((mark, ordinal) => {
    for (; measured < Math.min(mark.unit, plan.units.length); measured += 1) {
      const unit = plan.units[measured]!;
      offset += unit.kind === 'text' ? unit.text.length : 1;
    }
    ops.push({
      op: 'setRawMark',
      id: `${plan.storyId}#${ordinal}`,
      at: offset,
      assoc: mark.assoc,
      ordinal,
      xml: mark.xml,
    });
  });
  session.applySeedRawOps(plan.storyId, ops as readonly YrsRawOp[]);
}

/** Names the theme fonts for seeding. `textBoxes` says whether a text box holds content, found on the same walk. */
function seedFontNames(document: Document): { restore: () => void; textBoxes: boolean } {
  const restore: Array<() => void> = [];
  let textBoxes = false;
  const hasContent = (box: unknown): boolean => {
    const content = (box as { content?: unknown } | null | undefined)?.content;
    return Array.isArray(content) && content.length > 0;
  };
  const visit = (value: unknown): void => {
    if (!value || typeof value !== 'object' || value instanceof ArrayBuffer || ArrayBuffer.isView(value)) return;
    if (value instanceof Map) {
      for (const child of value.values()) visit(child);
      return;
    }
    const record = value as Record<string, unknown>;
    textBoxes ||= hasContent(record.textBox) ||
      (record.type === 'shape' ? hasContent(record.textBody) : record.type === 'textBox' && hasContent(record));
    if (record.fontFamily && typeof record.fontFamily === 'object') {
      const original = record.fontFamily;
      const fonts = { ...original } as Record<string, unknown>;
      for (const [explicit, reference] of [['ascii', 'asciiTheme'], ['hAnsi', 'hAnsiTheme'], ['eastAsia', 'eastAsiaTheme'], ['cs', 'csTheme']] as const) {
        const referenceName = fonts[reference];
        if (!fonts[explicit] && typeof referenceName === 'string') {
          const name = resolveThemeFont(referenceName, document.package.theme?.fontScheme);
          if (name !== null) fonts[explicit] = name;
        }
      }
      const keys = new Set(['ascii', 'hAnsi', 'eastAsia', 'cs', 'asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'csTheme', 'hint', ...Object.keys(fonts)]);
      record.fontFamily = Object.fromEntries([...keys].filter(key => key in fonts).map(key => [key, fonts[key]]));
      restore.push(() => { record.fontFamily = original; });
    }
    for (const child of Object.values(record)) visit(child);
  };
  visit(document.package);
  return { restore: () => { restore.reverse().forEach(reset => reset()); }, textBoxes };
}

/**
 * Seeds every yrs-owned editable story directly from a parsed Document.
 *
 * Stories are `body`, `hf:{rId}`, `fn:{id}`, `en:{id}`, and recursively generated table
 * cell / block-SDT stories. The target session must not already contain any of
 * those story ids. Seeding starts a new opening; see {@link YrsSession.beginOpening}.
 *
 * @public
 */
export function documentToYrs(
  session: YrsSession,
  document: Document,
  options: YrsOpeningOptions = {}
): void {
  const restoreGroups = recoverGroupedStorySeeds(document, () => sessionMaterializedSource(session));
  const digests = new Map<ComplexField, string | undefined>();
  let restore = () => {};
  const outer = fieldsInChanges;
  fieldsInChanges = fieldsInChangesSessions.has(session);
  try {
    const untouched = untouchedFieldRuns(document);
    const fonts = seedFontNames(document);
    restore = fonts.restore;
    restampFieldRuns(untouched, digests);
    seedDocument(session, document, fonts.textBoxes, options);
  } finally {
    fieldsInChanges = outer;
    for (const [field, digest] of digests) if (field.sourceRunDigest !== digest) field.sourceRunDigest = digest;
    restore();
    restoreGroups();
  }
}

/** The engine's digest of `field`, which the writer compares the field's `sourceRunDigest` with. */
function fieldRunDigest(field: ComplexField): string | undefined {
  const glue = residentEngine()?.glue as { field_run_digest?: (fieldJson: string) => string | null | undefined } | undefined;
  return glue?.field_run_digest?.(JSON.stringify(field)) ?? undefined;
}

/** The complex fields of `document` that carry the run they were read from and still digest to it. */
function untouchedFieldRuns(document: Document): ComplexField[] {
  const fields: ComplexField[] = [];
  const visit = (value: unknown): void => {
    if (!value || typeof value !== 'object' || value instanceof ArrayBuffer || ArrayBuffer.isView(value)) return;
    if (value instanceof Map) {
      for (const child of value.values()) visit(child);
      return;
    }
    const record = value as Record<string, unknown>;
    if (record.type === 'complexField' && typeof record.sourceRunXml === 'string' && typeof record.sourceRunDigest === 'string') {
      const field = record as unknown as ComplexField;
      if (fieldRunDigest(field) === field.sourceRunDigest) fields.push(field);
    }
    for (const child of Object.values(record)) visit(child);
  };
  visit(document.package);
  return fields;
}

/** Sets each field's digest to the digest of the field as it now is, inner fields first, recording each digest it replaces in `originals` first. */
function restampFieldRuns(fields: ComplexField[], originals: Map<ComplexField, string | undefined>): void {
  for (const field of [...fields].reverse()) {
    const digest = fieldRunDigest(field);
    if (digest === undefined || digest === field.sourceRunDigest) continue;
    if (!originals.has(field)) originals.set(field, field.sourceRunDigest);
    field.sourceRunDigest = digest;
  }
}

function seedDocument(
  session: YrsSession,
  document: Document,
  textBoxes: boolean,
  options: YrsOpeningOptions = {}
): void {
  noteYrsStoriesDirty(session, 'all');
  assertOpaqueSeedBudget(document);
  const context: LoweringContext = {
    styleResolver: document.package.styles ? createStyleResolver(document.package.styles) : null,
    theme: document.package.theme ?? null,
    plans: [],
    compatibilityMode: compatibilityModeFromDocument(document),
    opaqueSequences: [],
  };
  visitStory(context, 'body', document.package.document.content, {
    includePageBreaks: true,
    appendBodyTail: true,
    seedComments: true,
  });
  for (const [rId, part] of document.package.headers ?? []) {
    visitStory(context, headerFooterStoryId(rId), part.content, {
      includePageBreaks: false,
      appendBodyTail: false,
      seedComments: true,
    });
  }
  for (const [rId, part] of document.package.footers ?? []) {
    if (context.plans.some((plan) => plan.storyId === headerFooterStoryId(rId))) continue;
    visitStory(context, headerFooterStoryId(rId), part.content, {
      includePageBreaks: false,
      appendBodyTail: false,
      seedComments: true,
    });
  }
  for (const note of document.package.footnotes ?? []) {
    visitStory(context, footnoteStoryId(note.id), note.content, {
      includePageBreaks: false,
      appendBodyTail: false,
      seedComments: true,
    });
  }
  for (const note of document.package.endnotes ?? []) {
    visitStory(context, endnoteStoryId(note.id), note.content, {
      includePageBreaks: false,
      appendBodyTail: false,
      seedComments: true,
    });
  }

  for (const plan of context.plans) session.createStory(plan.storyId, '', 'Normal', 'left');
  for (const plan of context.plans) seedPlan(session, plan);
  const spacing = cellEdgeContextualSpacing(document, context.styleResolver);
  const metadata = {
    opaqueSequences: context.opaqueSequences,
    ...(spacing ? { cellEdgeContextualSpacing: spacing } : {}),
    ...(textBoxes ? { shapeStyles: document.package.styles ?? null } : {}),
  };
  (session.seedOpaqueSequences as (input: readonly string[] | typeof metadata) => void)(metadata);
  session.beginOpening(options.generation);
}
