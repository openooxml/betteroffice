export interface TextStyle {
  bold?: boolean;
  italic?: boolean;
  fontSizePt?: number;
  color?: string;
  fontFamily?: string;
  underline?: string;
  strike?: string;
  spacingPt?: number;
  baselinePct?: number;
}

export type TextStylePatch = TextStyle;

export interface TextStyleSnapshot {
  bold: boolean | null;
  italic: boolean | null;
  fontSizePt: number | null;
  color: string | null;
  fontFamily: string | null;
  underline: string | null;
  strike?: string | null;
  spacingPt?: number | null;
  baselinePct?: number | null;
  /** `a:rPr@kern`: the smallest size, in points, the run is kerned at. */
  kernPt?: number | null;
  /** `a:rPr@cap`: how the run is cased when drawn, never in the stored text. */
  caps?: 'none' | 'small' | 'all' | null;
}

export interface TextRunSnapshot {
  text: string;
  style: TextStyleSnapshot;
}

/** OOXML `a:pPr@algn` token. */
export type ParagraphAlignment = 'l' | 'ctr' | 'r' | 'just';

export type ParagraphNumberScheme = `${'alphaLc' | 'alphaUc' | 'arabic' | 'romanLc' | 'romanUc'}${'ParenBoth' | 'ParenR' | 'Period'}` | 'arabicPlain';

/** A paragraph's list marker; `none` also hides an inherited one. */
export type ParagraphBullet =
  | { type: 'none' }
  | { type: 'character'; value: string }
  /** `startAt` defaults to 1; any other value starts a new list. */
  | { type: 'autoNumber'; scheme: ParagraphNumberScheme; startAt?: number };

export interface ParagraphSnapshot {
  id: string;
  alignment: string | null;
  level: number;
  bulletJson: string | null;
  /** The left margin in EMU an edit gave the paragraph. */
  marginLeft?: number;
  /** The first-line indent in EMU an edit gave the paragraph. */
  indent?: number;
  runs: TextRunSnapshot[];
}

export interface StorySnapshot {
  id: string;
  length: number;
  paragraphs: ParagraphSnapshot[];
}

export interface PptxTextSearchOptions {
  /** Defaults to false. */
  caseSensitive?: boolean;
  /** Maximum matches; unlimited by default. */
  limit?: number;
}

/**
 * A caret position in a story that later edits, undo, redo and remote updates
 * move along with the text. Plain data; `position` is opaque.
 */
export interface PptxCaretAnchor {
  storyId: string;
  position: string;
}

/** Zero-based slide index; story-local UTF-16 offsets. */
export interface PptxTextMatch {
  slideIndex: number;
  slideId: string;
  shapeId: string;
  storyId: string;
  start: number;
  end: number;
  text: string;
}

export type ShapeKind = 'shape' | 'picture' | 'graphicFrame' | 'group';

/** Hue and hue offsets use turns; other values use fractions. */
export type ColorTransform =
  | {
      kind:
        | 'tint' | 'shade'
        | 'hue' | 'hueMod' | 'hueOff'
        | 'sat' | 'satMod' | 'satOff'
        | 'lum' | 'lumMod' | 'lumOff'
        | 'red' | 'redMod' | 'redOff'
        | 'green' | 'greenMod' | 'greenOff'
        | 'blue' | 'blueMod' | 'blueOff'
        | 'alpha' | 'alphaMod' | 'alphaOff';
      value: number;
    }
  | { kind: 'comp' | 'inv' | 'gray' | 'gamma' | 'invGamma' };

export interface ColorValue {
  rgb?: string;
  themeColor?: string;
  themeTint?: string;
  themeShade?: string;
  auto?: boolean;
  luminanceModulation?: number;
  luminanceOffset?: number;
  saturationModulation?: number;
  alpha?: number;
  /** Overrides legacy colour modifiers; legacy alpha applies without an alpha step. */
  transforms?: ColorTransform[];
}

export interface ShapeGradient {
  type: string;
  angle?: number;
  stops: Array<{ position: number; color: ColorValue }>;
}

export interface PatternFill {
  preset: string;
  fg: ColorValue;
  bg: ColorValue;
}

/** An authored fill as the deck stores it. */
export interface ShapeFill {
  type: string;
  color?: ColorValue;
  gradient?: ShapeGradient;
  pattern?: PatternFill;
}

export interface ShapeLineEnd {
  type: string;
  width: string | null;
  length: string | null;
}

/** An authored outline as the deck stores it; `width` is EMU. */
export interface ShapeOutline {
  width?: number;
  color?: ColorValue;
  gradient?: ShapeGradient;
  style?: string;
  cap?: string;
  join?: string;
  headEnd?: ShapeLineEnd;
  tailEnd?: ShapeLineEnd;
}

export type BlipEffect =
  | { type: 'biLevel'; threshold: number }
  | { type: 'grayscale' }
  | { type: 'luminance'; brightness: number; contrast: number }
  | { type: 'duotone'; shadow: ColorValue | null; highlight: ColorValue | null }
  | { type: 'colorChange'; from: ColorValue | null; to: ColorValue | null; useAlpha?: boolean };

export interface ShapeSnapshot {
  id: string;
  sourceId: number;
  kind: ShapeKind;
  name: string;
  /** `p:cNvPr/@title`, the alternative-text title. */
  title?: string;
  /** `p:cNvPr/@descr`, the alternative-text description. */
  description?: string;
  /** True when `p:cNvPr` carries the a16 decorative extension; omitted when false. */
  decorative?: boolean;
  x: number;
  y: number;
  width: number;
  height: number;
  rotationDeg: number;
  flipH: boolean;
  flipV: boolean;
  /** The geometry the shape draws at, present only while it has none of its own. */
  inherited?: InheritedGeometry | null;
  /** The rectangle a group made in this session measures its shapes in. */
  childFrame?: ShapeRect;
  /** Hides this shape and its descendants; omitted when false. */
  hidden?: boolean;
  textBox?: boolean;
  textAnchor?: TextVerticalAnchor;
  autofit?: TextAutofitMode;
  textInsets?: TextInsets;
  aspectRatioLocked?: boolean;
  geometry: string;
  adjustValues: Record<string, number>;
  placeholder: unknown | null;
  fill: ShapeFill | null;
  resolvedFillColor: string | null;
  outline: ShapeOutline | null;
  resolvedOutlineColor: string | null;
  mediaPartPath: string | null;
  /** Image data added to this session, retained across saves. */
  pendingMedia?: { contentType: string; base64: string } | null;
  blipEffects?: BlipEffect[];
  graphic: unknown | null;
  textStories: StorySnapshot[];
  children: ShapeSnapshot[];
}

/** The transform a placeholder takes from its layout or master. */
export interface InheritedGeometry {
  x: number;
  y: number;
  width: number;
  height: number;
  rotationDeg: number;
  flipH: boolean;
  flipV: boolean;
}

/** Stored layout or master settings; omitted boolean attributes default to true and do not gate slide placeholders. */
export interface HeaderFooterSettings {
  slideNumber: boolean;
  footer: boolean;
  date: boolean;
  header: boolean;
}

/** Session shape id and text of the first visible slide placeholder in shape order, including groups; text joins stories with newlines and preserves empty text.
 * Slide number fields use firstSlideNum (default 1) plus deck index, counting hidden slides; fixed text stays unchanged. */
export interface SlideHeaderFooterText {
  shapeId: string;
  text: string;
}

/** Stored date text; field is the first datetime* field type (updates on display), or null for fixed text. */
export interface SlideDateText extends SlideHeaderFooterText {
  field: string | null;
}

/** Visible placeholders from the slide itself, independent of stored settings; missing placeholders are null. */
export interface SlideHeaderFooter {
  footer: SlideHeaderFooterText | null;
  slideNumber: SlideHeaderFooterText | null;
  date: SlideDateText | null;
}

export interface SlideLayoutSnapshot {
  /** Layout settings, falling back to the master; null when neither stores p:hf. */
  headerFooter?: HeaderFooterSettings | null;
  name: string | null;
  type: string | null;
}

export interface SlideSnapshot {
  headerFooter?: SlideHeaderFooter | null;
  title?: string | null;
  /** Left out of the slide show, as `readContent()` reports it, `null` when unknown; other snapshots only say `true`. */
  hidden?: boolean | null;
  /** The visibility an edit gave the slide, where the file has another. */
  hiddenEdit?: boolean;
  layout?: SlideLayoutSnapshot | null;
  id: string;
  sourcePartPath: string | null;
  layoutPartPath: string | null;
  name: string | null;
  /** Speaker notes as plain text; absent when the slide has none. */
  notes?: string;
  /** The slide's own background; absent when it inherits the layout's. */
  background?: ShapeFill;
  /** `true` once an edit changed the background from the one the file declares. */
  backgroundEdited?: boolean;
  /** Absent when the slide has none. */
  transition?: SlideTransition;
  shapes: ShapeSnapshot[];
}

export interface DeckSnapshot {
  widthEmu: number;
  heightEmu: number;
  slides: SlideSnapshot[];
  commentFlavor?: CommentFlavor;
  comments?: CommentSnapshot[];
}

/** Legacy comments or modern threads. */
export type CommentFlavor = 'legacy' | 'modern';

export interface CommentSnapshot {
  id: string;
  slideId: string;
  author: string;
  initials: string;
  text: string;
  created: string | null;
  xEmu: number;
  yEmu: number;
  /** Set on a reply; names the thread root. */
  parentId: string | null;
  resolved: boolean;
}

export interface CommentReceipt {
  commentId: string;
  slideId: string;
  parentId: string | null;
  resolved: boolean;
}

export interface SlideHiddenReceipt {
  slideId: string;
  /** `null` when the deck was stored before slide visibility was read. */
  before: boolean | null;
  after: boolean;
}

export interface SlideReceipt {
  slideId: string;
  fromIndex: number | null;
  toIndex: number | null;
}

export interface ShapeReceipt {
  slideId: string;
  shapeId: string;
  index: number;
}

export interface ShapeZOrderReceipt {
  slideId: string;
  shapeId: string;
  fromIndex: number;
  toIndex: number;
}

export interface ShapeRect {
  x: number;
  y: number;
  width: number;
  height: number;
}

/** The width and height every slide of a deck has, in EMU. */
export interface SlideSize {
  width: number;
  height: number;
}

export interface SlideSizeReceipt {
  before: SlideSize;
  after: SlideSize;
}

/** The way a transition effect moves; defaults to `left`. */
export type SlideTransitionDirection = 'left' | 'up' | 'right' | 'down';

export type SlideTransitionEffect =
  /** No effect, only the advance settings. */
  | { type: 'none' }
  | { type: 'cut' | 'fade'; throughBlack?: boolean }
  | { type: 'push' | 'wipe'; direction?: SlideTransitionDirection }
  /** Defaults to `horizontal` and `out`. */
  | { type: 'split'; orientation?: 'horizontal' | 'vertical'; motion?: 'in' | 'out' }
  /** An effect the file has that is not modeled; it can be kept or replaced, not written. */
  | { type: 'other'; name: string };

/** How a slide replaces the previous one in a slide show. The editor does not play it. */
export interface SlideTransition {
  effect: SlideTransitionEffect;
  /** PowerPoint reads an absent speed as fast. */
  speed?: 'slow' | 'medium' | 'fast';
  /** The exact length, which PowerPoint 2010 and later prefer over `speed`. */
  durationMs?: number;
  /** Defaults to true. */
  advanceOnClick?: boolean;
  /** Moves on by itself after this time on the slide. */
  advanceAfterMs?: number;
}

export interface SlideTransitionReceipt {
  /** The slides whose transition was different. */
  changedSlides: string[];
  after: SlideTransition | null;
}

export interface TransformReceipt {
  slideId: string;
  shapeId: string;
  before: ShapeRect;
  after: ShapeRect;
}

export interface TextReceipt {
  storyId: string;
  start: number;
  end: number;
  text: string;
}

/** Vertical text alignment (`a:bodyPr/@anchor`): top, center or bottom. */
export type TextVerticalAnchor = 't' | 'ctr' | 'b';

export type TextAutofitMode = 'normal' | 'none';

/** Text body margins (`a:bodyPr/@lIns`, `tIns`, `rIns`, `bIns`), in EMU. */
export interface TextInsets {
  left?: number;
  top?: number;
  right?: number;
  bottom?: number;
}

export interface ShapeDraft {
  name: string;
  rect: ShapeRect;
  text: string;
  style: TextStyle;
  textAnchor?: TextVerticalAnchor;
  autofit?: TextAutofitMode;
  textInsets?: TextInsets;
}

export interface ShapePoint {
  x: number;
  y: number;
}

export type PresetLineDash =
  | 'solid'
  | 'dot'
  | 'dash'
  | 'lgDash'
  | 'dashDot'
  | 'lgDashDot'
  | 'lgDashDotDot'
  | 'sysDash'
  | 'sysDot'
  | 'sysDashDot'
  | 'sysDashDotDot';

export type LineEndType = 'none' | 'triangle' | 'stealth' | 'diamond' | 'oval' | 'arrow';
export type LineEndSize = 'sm' | 'med' | 'lg';

export interface StrokeLineEnd {
  type: LineEndType;
  width?: LineEndSize | null;
  length?: LineEndSize | null;
}

export type ConnectorGeometry =
  | 'line'
  | 'straightConnector1'
  | 'bentConnector2'
  | 'bentConnector3'
  | 'bentConnector4'
  | 'bentConnector5'
  | 'curvedConnector2'
  | 'curvedConnector3'
  | 'curvedConnector4'
  | 'curvedConnector5';

/** The side of a box a routed connector leaves or arrives at. */
export type ConnectorSide = 'top' | 'right' | 'bottom' | 'left';

export interface LineDraft {
  name?: string;
  from: ShapePoint;
  to: ShapePoint;
  geometry?: ConnectorGeometry;
  stroke?: ShapeStroke;
  /** With `toSide`, routes a bent connector; the route picks the `bentConnector` preset. */
  fromSide?: ConnectorSide;
  toSide?: ConnectorSide;
  /** How far, in EMU, a route runs past its ends when it has to turn back; at least 2,500. */
  detour?: number;
  /** Bend positions (`adj1` to `adj3`) of a bent connector as fractions of its frame, replacing the computed ones. */
  adjustValues?: Record<string, number>;
}

export interface PresetShapeDraft {
  name: string;
  geometry: string;
  rect: ShapeRect;
  fill?: string | null;
  text?: string;
  style?: TextStyle;
  textAnchor?: TextVerticalAnchor;
}

/**
 * A new table with even column widths and row heights, a header row and banded rows, in the
 * deck's default table style. Its cells start with the story ids
 * `story:{shapeId}:table:{row}:{column}`, counted from zero.
 */
export interface TableDraft {
  /** Defaults to `Table`. */
  name?: string;
  rect: ShapeRect;
  /** 1 to 75, as in PowerPoint. */
  rows: number;
  /** 1 to 75, as in PowerPoint. */
  columns: number;
  /** Cell texts row by row; missing rows and cells stay empty. */
  cells?: string[][];
}

export interface PictureDraft {
  name: string;
  rect: ShapeRect;
  /** The image's MIME type, e.g. `image/png`. */
  contentType: string;
  /** The image bytes, base64-encoded. */
  mediaBase64: string;
}

export interface ShapeStroke {
  color?: string;
  widthPt?: number;
  dash?: PresetLineDash;
  headEnd?: StrokeLineEnd;
  tailEnd?: StrokeLineEnd;
}

export interface ShapeFillReceipt {
  slideId: string;
  shapeId: string;
  before: string | null;
  after: string | null;
}

export interface ShapeStrokeReceipt {
  slideId: string;
  shapeId: string;
  before: ShapeStroke | null;
  after: ShapeStroke | null;
}

export interface UngroupReceipt {
  slideId: string;
  /** The group that is gone. */
  shapeId: string;
  /** Its shapes, now on the slide itself, from back to front. */
  shapeIds: string[];
}

export interface ShapeAdjustReceipt {
  slideId: string;
  shapeId: string;
  before: Record<string, number>;
  after: Record<string, number>;
}

export interface ShapeRotationReceipt {
  slideId: string;
  shapeId: string;
  /** Clockwise degrees. */
  before: number;
  after: number;
}

export interface HistoryResult {
  applied: boolean;
  snapshot: DeckSnapshot;
}

/** Renderer stage latencies of one profiled slide layout, in ms. */
export interface LayoutProfile {
  scopeMs: number;
  layoutMs: number;
  serializeMs: number;
}

export interface ProfiledLayout {
  layout: SlideDisplayList;
  profile: LayoutProfile;
}

/** Boundary stage latencies of one profiled edit, in ms. */
export interface EditProfile {
  parseMs: number;
  applyMs: number;
  serializeMs: number;
}

export interface HistoryProfile {
  undoMs: number;
  snapshotMs: number;
  serializeMs: number;
}

export interface Profiled<T, P = EditProfile> {
  receipt: T;
  profile: P;
}

export interface PptxFontFace {
  family: string;
  bold?: boolean;
  italic?: boolean;
  bytes: Uint8Array;
}

export type GeometryPathCommand =
  | { type: 'move'; x: number; y: number }
  | { type: 'line'; x: number; y: number }
  | { type: 'quad'; cpx: number; cpy: number; x: number; y: number }
  | {
      type: 'cubic';
      cp1x: number;
      cp1y: number;
      cp2x: number;
      cp2y: number;
      x: number;
      y: number;
    }
  | { type: 'close' };

export type Paint =
  | { kind: 'solid'; color: string }
  | {
      kind: 'gradient';
      gradientType: 'linear' | 'radial' | 'rectangular' | 'path';
      angleDeg?: number;
      stops: Array<{ position: number; color: string }>;
    };

export interface StrokeEnd {
  kind: string;
  width: number;
  length: number;
}

export interface Stroke {
  /** Solid colour or first gradient stop. */
  color: string;
  width: number;
  dashed?: boolean;
  dashStyle?: string;
  paint?: Paint;
  join?: 'round' | 'bevel' | 'miter';
  headEnd?: StrokeEnd;
  tailEnd?: StrokeEnd;
}

/** An `a:outerShdw`: a blurred copy of the shape's own path, offset and tinted. */
export interface Shadow {
  paths?: Array<{ path: GeometryPathCommand[]; fill: boolean; stroke?: Stroke }>;
  color: string;
  blur?: number;
  dx?: number;
  dy?: number;
  scaleX?: number;
  scaleY?: number;
}

export interface PrimitiveTransform {
  rotationDeg?: number;
  flipH?: boolean;
  flipV?: boolean;
}

interface PrimitiveBase {
  objectId: number;
  shapeId?: string;
  x: number;
  y: number;
  w: number;
  h: number;
  transform?: PrimitiveTransform;
}

export interface ShapePrimitive extends PrimitiveBase {
  kind: 'shape';
  name: string;
  geometry: string;
  path: GeometryPathCommand[];
  /** A rectangle substitutes for the authored outline or clip. */
  geometryFallback?: boolean;
  clip?: GeometryPathCommand[];
  evenOdd?: boolean;
  adjustValues?: Record<string, number>;
  fill?: Paint;
  stroke?: Stroke;
  shadow?: Shadow;
}

/** An `a:blip` colour transform, colours already resolved to `#rrggbbaa`. */
export type ImageEffect =
  | { kind: 'biLevel'; threshold: number }
  | { kind: 'grayscale' }
  | { kind: 'alpha'; amount: number }
  | { kind: 'luminance'; brightness: number; contrast: number }
  | { kind: 'duotone'; shadow: string; highlight: string }
  | { kind: 'colorChange'; from: string; to: string; useAlpha?: boolean };
export interface ImageCrop {
  left?: number;
  top?: number;
  right?: number;
  bottom?: number;
}

export interface ImagePrimitive extends PrimitiveBase {
  kind: 'image';
  name: string;
  assetId?: string;
  /** Applied to the bitmap in order before it is drawn. */
  effects?: ImageEffect[];
  /** Fraction of the source discarded per edge, from `a:srcRect`. */
  crop?: ImageCrop;
  /** Bitmap destination within the picture frame. */
  destination?: { x: number; y: number; w: number; h: number };
  /** `a:tile`: repeat the picture at its own size, scaled by these fractions. */
  tile?: { scaleX: number; scaleY: number };
  /** Outline the picture is masked to, when its `spPr` gives it one. */
  path?: GeometryPathCommand[];
  /** A rectangle substitutes for the authored mask. */
  geometryFallback?: boolean;
  stroke?: Stroke;
  shadow?: Shadow;
}

export interface CaretStop {
  position: number;
  x: number;
}

export interface PositionedGlyph {
  glyphId: number;
  cluster: number;
  x: number;
  advance: number;
  xOffset: number;
  yOffset: number;
}

export interface PositionedTextRun {
  text: string;
  start: number;
  end: number;
  x: number;
  width: number;
  fontId: number;
  fontFamily: string;
  fontSizePx: number;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike?: string;
  color: string;
  letterSpacingPx?: number;
  baselineOffsetPx?: number;
  /** `false` when layout shaped the run without kerning, below its `kern` threshold; absent when kerned. */
  kerning?: false;
  glyphs: PositionedGlyph[];
}

export interface PositionedTextLine {
  columnOffset?: number;
  x: number;
  y: number;
  width: number;
  height: number;
  baseline: number;
  start: number;
  end: number;
  runs: PositionedTextRun[];
  caretStops: CaretStop[];
}

export interface TextBoxPrimitive extends PrimitiveBase {
  kind: 'textBox';
  storyId?: string;
  placeholderType?: string;
  anchor: 'top' | 'center' | 'bottom';
  paragraphs: Array<{
    align?: 'left' | 'center' | 'right' | 'justify';
    level: number;
    languages?: TextLanguage[];
    links?: TextLink[];
    runs: Array<{
      text: string;
      fontFamily: string;
      fontSizePt: number;
      bold?: boolean;
      italic?: boolean;
      underline?: boolean;
      color: string;
    }>;
  }>;
  lines: PositionedTextLine[];
  overflow?: boolean;
  /** `a:rPr/a:effectLst`: the shadow the box's glyphs are drawn with. */
  textShadow?: Shadow;
}

/** UTF-16 offsets into the paragraph's concatenated run text. */
export interface TextLanguage {
  start: number;
  end: number;
  lang: string;
}

/** UTF-16 offsets into the paragraph's concatenated run text. */
export interface TextLink {
  start: number;
  end: number;
  target: TextLinkTarget;
}

export type TextLinkTarget =
  | { kind: 'url'; href: string }
  | { kind: 'slide'; index: number }
  | { kind: 'jump'; jump: 'next' | 'previous' | 'first' | 'last' };

export interface PlaceholderPrimitive extends PrimitiveBase {
  kind: 'placeholder';
  name: string;
  label?: string;
}

/** A plotted chart. Its parts paint clipped to the chart rectangle, and
 *  `label` is the screen-reader summary of the whole chart. */
export interface ChartPrimitive extends PrimitiveBase {
  kind: 'chart';
  name: string;
  label: string;
  primitives: SlidePrimitive[];
  /** The plotted values as text, for assistive technology, with no categories
   *  or series when the chart caches no points. Older engines and charts over
   *  the size cap leave it out. */
  data?: ChartData;
}

/** What a chart plots: one row per category and one column per series. */
export interface ChartData {
  categories: string[];
  series: ChartDataSeries[];
}

export interface ChartDataSeries {
  name?: string;
  /** Each category's value as the chart's data labels would show it; `null`
   *  where the chart has no number. */
  values: (string | null)[];
}

/** A laid-out table. Its cells paint clipped to the table rectangle, and
 *  `label` is the screen-reader summary of the whole table. */
export interface TablePrimitive extends PrimitiveBase {
  kind: 'table';
  name: string;
  label: string;
  primitives: SlidePrimitive[];
  /** The row and column structure, for assistive technology. Older engines
   *  leave it out. */
  grid?: TableGrid;
}

export interface TableGrid {
  rows: number;
  columns: number;
  /** Cells that start a span, in row then column order; cells merged into
   *  another one are left out. */
  cells: TableGridCell[];
}

export interface TableGridCell {
  row: number;
  column: number;
  rowSpan: number;
  columnSpan: number;
  /** `column` heads its column (the header row), `row` heads its row (the
   *  first column). */
  header?: 'column' | 'row';
  /** The `[start, end)` range of the table's `primitives` that hold the
   *  cell's text. */
  primitives: [number, number];
}

export type SlidePrimitive =
  | ShapePrimitive
  | ImagePrimitive
  | TextBoxPrimitive
  | PlaceholderPrimitive
  | ChartPrimitive
  | TablePrimitive;

/** What `p:cNvPr` says about a shape for assistive technology. */
export interface ShapeAltText {
  title?: string;
  description?: string;
  /** The shape, or a group around it, is marked decorative. */
  decorative?: boolean;
  /** The nearest enclosing group with alternative text, by its key in `altText`. */
  group?: string;
  /** Where the shape starts in `primitives` when what paints it carries no shape id. */
  primitive?: number;
}

export interface SlideDisplayList {
  contractVersion: number;
  width: number;
  height: number;
  background?: Paint;
  primitives: SlidePrimitive[];
  /** Alternative text by shape id, for the shapes that have some. */
  altText?: Record<string, ShapeAltText>;
  /** The shape holding the slide's title placeholder. */
  titleShape?: string;
}

export type HitTestResult =
  | { kind: 'shape'; shapeId: string }
  | { kind: 'text'; shapeId: string; storyId: string; position: number };

export interface UpdateEvent {
  origin: 'local' | 'remote';
  update: Uint8Array;
}

export interface TextParagraphDraft {
  bullet?: boolean;
  alignment?: ParagraphAlignment | 'justLow' | 'dist' | 'thaiDist' | null;
  runs: Array<{ text: string; style?: TextStyle }>;
}

export interface TableReceipt {
  slideId: string;
  shapeId: string;
  rowCount: number;
  columnCount: number;
  newCellRefs: string[];
}
