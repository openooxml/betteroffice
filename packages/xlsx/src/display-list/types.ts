/**
 * TS mirror of the Rust display list.
 *
 * Hand-mirrored from crates/xlsx-render/src/display_list.rs — keep in sync.
 * The renderer front-half (Rust) emits a target-agnostic list of draw commands;
 * a backend (Canvas2D in the browser, tiny-skia on servers) executes them. These
 * types are plain data with no DOM or framework dependency so the same list
 * flows across the wasm boundary as JSON and into either backend unchanged.
 */

/**
 * Axis-aligned rectangle in device-independent pixels.
 */
export interface Rect {
  x: number;
  y: number;
  w: number;
  h: number;
}

/**
 * Horizontal alignment for a text command, matching the spreadsheet cell
 * alignment values the renderer resolves before emitting.
 */
export type TextAlign = 'left' | 'center' | 'right';

/**
 * Fill a solid rectangle — cell backgrounds, selection bands, header fills.
 */
export interface FillRectCmd {
  op: 'fillRect';
  x: number;
  y: number;
  w: number;
  h: number;
  /** css color string (`#rrggbb`, `rgba(...)`), resolved from theme + tint in Rust. */
  color: string;
  clip?: Rect;
}

export type PatternType =
  | 'gray125' | 'gray0625' | 'mediumGray' | 'darkGray' | 'lightGray'
  | 'darkHorizontal' | 'darkVertical' | 'darkDown' | 'darkUp' | 'darkGrid' | 'darkTrellis'
  | 'lightHorizontal' | 'lightVertical' | 'lightDown' | 'lightUp' | 'lightGrid' | 'lightTrellis';

export interface PatternFillCmd {
  op: 'patternFill';
  x: number;
  y: number;
  w: number;
  h: number;
  pattern: PatternType;
  fg: string;
  bg: string;
  originX: number;
  originY: number;
  clip?: Rect;
}

/**
 * Stroke a straight line — gridlines, cell borders, frozen-pane dividers.
 */
export interface LineCmd {
  op: 'line';
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  width: number;
  color: string;
  /**
   * Stroke pattern. Absent/`undefined` is solid; `'dashed'`/`'dotted'` apply a
   * dash pattern; `'double'` draws two thin parallel passes offset by ±. Skip-
   * serialized at its default in Rust, so a solid line omits the field.
   */
  style?: 'dashed' | 'dotted' | 'double' | 'mediumDashed' | 'dashDot' | 'mediumDashDot'
    | 'dashDotDot' | 'mediumDashDotDot' | 'slantDashDot';
  /**
   * Rail width of a `'double'` line: two rails this wide on the outer edges of
   * `width`. Absent, painters keep the legacy rails derived from `width`.
   */
  rail?: number;
  clip?: Rect;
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

export interface PathStroke {
  color: string;
  width: number;
}

export interface PathCmd {
  op: 'path';
  commands: GeometryPathCommand[];
  fill: string;
  stroke?: PathStroke;
  clip?: Rect;
}

/**
 * Wrapped cell text: the painter breaks the run into lines no wider than
 * `width` and steps their baselines by `lineHeight`, the block anchored by
 * `valign` on the single-line baseline `y`. `maxLines` is the most lines the
 * cell keeps, from its whole row or merged area: the painter paints at most
 * that many and aligns them as a block of their own. A list without it paints
 * every line.
 */
export interface TextWrap {
  width: number;
  lineHeight: number;
  valign: 'top' | 'center' | 'bottom';
  maxLines?: number;
}

/**
 * A span of a text command's text in a font of its own. `start` and `end`
 * count UTF-16 code units, half-open; the runs of a command are sorted and do
 * not overlap. A property left out takes the command's own, and text no run
 * covers paints in the command's font.
 */
export interface TextRun {
  start: number;
  end: number;
  fontFamily?: string;
  /** Font size in points. */
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  underlineStyle?: 'single' | 'double' | 'singleAccounting' | 'doubleAccounting';
  strike?: boolean;
  /** resolved font color (`#rrggbb`). */
  color?: string;
  baseline?: 'superscript' | 'subscript';
  /**
   * The level of the run's writing direction (UAX #9), odd from right to left. Set on every run of a text with a
   * right-to-left character, and then the runs cover all of it.
   */
  bidiLevel?: number;
}

/**
 * Paint a text run clipped to the cell box: `clip` is the cell rect and
 * `align` places the run within it. A run without `wrap` is one line.
 */
export interface TextCmd {
  op: 'text';
  x: number;
  y: number;
  text: string;
  /** Font size in points. */
  fontSize: number;
  /** resolved font color (`#rrggbb`); a number-format color prefix wins upstream. */
  color: string;
  /** clip rectangle; the backend saves/clips/restores around the fill. */
  clip?: Rect;
  align?: TextAlign;
  /**
   * Font style facets resolved from the cell's style. All skip-serialized at
   * `false` in Rust, so an unstyled run omits them; treat absent as `false`.
   */
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  /** The kind of `underline` when it is not single. */
  underlineStyle?: 'double' | 'singleAccounting' | 'doubleAccounting';
  strike?: boolean;
  highlight?: string;
  dashedUnderline?: boolean;
  /** css/font family from the style font; the backend falls back to its default. */
  fontFamily?: string;
  numberFormat?: NumberFormatLayout;
  /**
   * Preview text that is not the cell's committed value (a proposal ghost's
   * `new` text). Painted normally, but excluded from a11y text recovery.
   */
  ghost?: boolean;
  chart?: boolean;
  rotationDeg?: number;
  rotationBox?: Rect;
  rotationValign?: 'top' | 'center' | 'bottom';
  stacked?: boolean;
  /** whether each line of the text runs from right to left. */
  rtl?: boolean;
  /** the reading order the cell sets; absent when its text decides. */
  readingOrder?: 'ltr' | 'rtl';
  /** the cell sets the side its text stands at; otherwise its value decides. */
  explicitAlign?: true;
  wrap?: TextWrap;
  /** Spans of `text` in fonts of their own; absent when the cell has no source runs, does not paint its stored text as it is, or its row has no room for the runs' layout. */
  runs?: TextRun[];
}

export interface NumberFormatLayout {
  left: number;
  width: number;
  parts: { offset: number; kind: 'padding' | 'fill'; character: string }[];
  general?: number;
  overflow?: boolean;
}

/** Fractions of an image discarded from each edge; absent edges are `0`. */
export interface ImageCrop {
  left?: number;
  top?: number;
  right?: number;
  bottom?: number;
}

/** A picture mirrored, then turned clockwise, about the middle of its rect; absent members are `0` and `false`. */
export interface ImageTurn {
  rotationDeg?: number;
  flipH?: boolean;
  flipV?: boolean;
}

/**
 * A worksheet picture: the image part `assetId` names, its `crop` discarded and
 * the rest stretched over the rect, then turned. The host supplies the image, for example
 * from `XlsxDocument.mediaBytes(assetId)`.
 */
export interface ImageCmd {
  op: 'image';
  x: number;
  y: number;
  w: number;
  h: number;
  assetId: string;
  crop?: ImageCrop;
  turn?: ImageTurn;
  clip?: Rect;
}

/**
 * One draw command; discriminated on `op`.
 */
export type DrawCmd = FillRectCmd | PatternFillCmd | LineCmd | PathCmd | TextCmd | ImageCmd;

/**
 * Grid metadata for the frame: which sheet cells the visible tracks map to and
 * their viewport-local pixel boundaries. `rowOffsets[i]`/`colOffsets[i]` is the
 * leading edge of the i-th visible row/col in device-independent px from the
 * frame origin; both arrays have length `visible count + 1`, the last entry
 * being one-past-end (the trailing edge of the last visible track). The pure
 * hit-test and a11y seams read this to place clicks and mirror the grid without
 * re-deriving geometry.
 *
 * Hand-mirrored from crates/xlsx-render/src/display_list.rs — keep in sync.
 */
export interface GridMeta {
  startRow: number;
  startCol: number;
  /** Leading tracks pinned by a frozen pane; absent when nothing is frozen. */
  frozenRows?: number;
  frozenCols?: number;
  /** Viewport-pixel freeze line on each axis; absent when there is no split. */
  dividerX?: number;
  dividerY?: number;
  hiddenRowSpans?: [number, number][];
  hiddenColSpans?: [number, number][];
  rowIndices?: number[];
  colIndices?: number[];
  rowOffsets: number[];
  colOffsets: number[];
  /**
   * Full track sizes parallel to `rowOffsets`/`colOffsets`: the sheet-px extent
   * of each visible track, independent of scroll and of a frozen pane clipping
   * its leading edge. Absent on lists that predate the field.
   */
  rowSizes?: number[];
  colSizes?: number[];
}

export interface HyperlinkRegion {
  top: number;
  left: number;
  bottom: number;
  right: number;
  externalTarget?: string;
  location?: string;
  tooltip?: string;
}

/**
 * A chart's placement in the frame: the id that addresses it across the wasm
 * boundary, what a screen reader reads, whether the renderer managed to draw
 * it, its full viewport-local rect and the visible part after pane clipping. A
 * chart that degraded to a placeholder still gets a region, so it stays an
 * addressable object on the sheet.
 *
 * Hand-mirrored from crates/xlsx-render/src/display_list.rs — keep in sync.
 */
export interface ChartRegion {
  /**
   * the drawing part and the anchor in it, unique within a sheet. Opaque —
   * never the chart part's path, which two anchors may share.
   */
  id: string;
  label: string;
  /**
   * the chart could not be drawn; a neutral box occupies its rect instead.
   * skip-serialized at `false` in Rust, so treat absent as `false`.
   */
  placeholder?: boolean;
  rect: Rect;
  /** `rect` intersected with the pane band it paints in — the hit area. */
  clip: Rect;
  /** whether the anchor can be repinned; an absolute one cannot. */
  movable: boolean;
  /** whether the anchor can be resized. A two-cell anchor writes both corners back, so it can. */
  resizable: boolean;
  /**
   * Where the chart lies among the frame's charts and pictures, the topmost highest; only in a
   * frame with {@link DisplayList.pictures}.
   */
  order?: number;
}

/**
 * An image on the sheet that an edit can name, placed like a {@link ChartRegion}.
 *
 * Hand-mirrored from crates/xlsx-render/src/display_list.rs — keep in sync.
 */
export interface PictureRegion {
  id: string;
  /** The alternative text, empty when there is none. */
  label: string;
  rect: Rect;
  /** `rect` intersected with the pane band it paints in: the hit area. */
  clip: Rect;
  /** Whether an edit can move it. */
  movable: boolean;
  /** Whether an edit can resize it. */
  resizable: boolean;
  /** The corners of a turned picture in order around it, where they are not those of `rect`, which then lies around them. */
  corners?: [number, number][];
  /** Where it lies among the frame's charts and pictures, the topmost highest. */
  order?: number;
}

/** Former name of {@link ChartRegion}, when it carried the label alone. */
export type ChartA11yAttrs = ChartRegion;

/**
 * A full frame to paint: logical size plus the ordered command stream. `grid`
 * is optional so a synthetic or pre-grid-metadata frame still type-checks; the
 * hit-test and a11y builders treat its absence as "no addressable cells".
 */
export interface DisplayList {
  numberDecimal?: string;
  width: number;
  height: number;
  commands: DrawCmd[];
  grid?: GridMeta;
  hyperlinks?: HyperlinkRegion[];
  charts?: ChartRegion[];
  /** The images on the sheet that an edit can name. */
  pictures?: PictureRegion[];
  /** The cell budget omitted the bottom of this viewport. */
  truncated?: boolean;
  /** Visible cells whose conditional formats this frame left undecided; until a later frame of the same view decides them, each paints its result from before the last direct edit of one cell or recalculation, or no conditional format. */
  conditionalPending?: number;
}
