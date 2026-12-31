import type { YrsLoc } from './index';

/**
 * A shape to insert. Lengths are in EMU: 914400 to the inch, 360000 to the centimetre.
 * @experimental
 */
export interface ShapeDraft {
  preset:
    | 'textBox' | 'line' | 'rect' | 'roundRect' | 'ellipse' | 'triangle' | 'rtTriangle' | 'diamond'
    | 'parallelogram' | 'trapezoid' | 'pentagon' | 'hexagon' | 'octagon' | 'star5' | 'rightArrow'
    | 'leftArrow' | 'upArrow' | 'downArrow' | 'leftRightArrow' | 'upDownArrow' | 'chevron' | 'homePlate';
  width: number;
  height: number;
  /** RGB hex; no fill when left out. */
  fill?: string | null;
  /** A thin black line when left out, none for `null`. */
  outline?: ShapeDraftOutline | null;
  /** Each line becomes a paragraph. A line shape takes no text. */
  text?: string | null;
  /** Makes the shape float; without it the shape sits in the text. */
  position?: ShapeDraftPosition | null;
  /** How text runs around a floating shape; `inFront` when left out. */
  wrap?: 'square' | 'topAndBottom' | 'inFront' | 'behind' | null;
}

/** @experimental */
export interface ShapeDraftOutline {
  /** RGB hex. */
  color?: string | null;
  width?: number | null;
  dash?: 'solid' | 'dash' | 'dot' | 'dashDot' | null;
  /** Arrowheads, for a line only. */
  startArrow?: ShapeDraftArrow | null;
  endArrow?: ShapeDraftArrow | null;
}

/** @experimental */
export type ShapeDraftArrow = 'triangle' | 'stealth' | 'arrow' | 'oval' | 'diamond';

/** @experimental */
export interface ShapeDraftPosition {
  x: number;
  y: number;
  /** What `x` is measured from; the text column when left out. */
  horizontalFrom?: 'column' | 'margin' | 'page' | null;
  /** What `y` is measured from; the paragraph when left out. */
  verticalFrom?: 'paragraph' | 'margin' | 'page' | null;
}

/**
 * What to change on a shape. What is left out stays as it is. Lengths are in EMU.
 * @experimental
 */
export interface DocxShapeChange {
  width?: number;
  height?: number;
  /** Moves the shape, or makes one that sits in the text float; `null` puts it in the text. */
  position?: Partial<ShapeDraftPosition> | null;
  /** For a floating shape only. */
  wrap?: 'square' | 'topAndBottom' | 'inFront' | 'behind';
  /** RGB hex, or `null` for no fill. */
  fill?: string | null;
  /** `null` for no outline. */
  outline?: DocxShapeOutlineChange | null;
}

/** @experimental */
export interface DocxShapeOutlineChange {
  /** RGB hex. */
  color?: string;
  width?: number;
  dash?: 'solid' | 'dash' | 'dot' | 'dashDot';
  /** Arrowheads, for a line only; `null` takes one away. */
  startArrow?: ShapeDraftArrow | null;
  endArrow?: ShapeDraftArrow | null;
}

/**
 * The current values of what a {@link DocxShapeChange} changes. A file can hold values that a
 * change does not take, such as a theme color or a `tight` wrap.
 * @experimental
 */
export interface DocxShapeProperties {
  /** The drawing ID; null for a shape inserted since the file was opened. */
  id: string | null;
  preset: string;
  width: number;
  height: number;
  /** Null when the shape sits in the text. An aligned axis has an alignment and no offset. */
  position: {
    x?: number;
    horizontalAlign?: string;
    horizontalFrom: string;
    y?: number;
    verticalAlign?: string;
    verticalFrom: string;
  } | null;
  wrap: string | null;
  /** RGB hex, a theme color, `gradient`, `pattern` or `picture`, or null for none. */
  fill: string | null;
  outline: {
    color: string | null;
    /** 9525 when the theme sets it. */
    width: number;
    dash: string;
    startArrow: string | null;
    endArrow: string | null;
  } | null;
}

/** A shape by its place in the text, or by its drawing ID. @experimental */
export type DocxShapeTarget = YrsLoc | { id: string };

/**
 * The shape a selection covers exactly; any other selection throws as the engine refuses a shape.
 * @internal
 */
export function selectedShape(anchor: YrsLoc | undefined, focus: YrsLoc | undefined): YrsLoc {
  if (!anchor || !focus || anchor.story !== focus.story || anchor.paraId !== focus.paraId ||
    Math.abs(anchor.offset - focus.offset) !== 1) {
    throw new Error('invalid shape: select one shape or give its id');
  }
  return { story: anchor.story, paraId: anchor.paraId, offset: Math.min(anchor.offset, focus.offset) };
}

/**
 * What the engine reads of a shape or a change of one. JSON would turn a number that is not finite into null.
 * @internal
 */
export function shapeJson(shape: ShapeDraft | DocxShapeChange): string {
  return JSON.stringify(shape, (key, value: unknown) => {
    if (typeof value === 'number' && !Number.isFinite(value)) throw new Error(`invalid shape: ${key} is not a finite number`);
    return value;
  });
}

/**
 * Why the engine refused a shape, or null for any other error. It refuses before any mutation.
 * @internal
 */
export function shapeRefusal(error: unknown): string | null {
  const message = error instanceof Error ? error.message : error;
  return typeof message === 'string' && message.startsWith('invalid shape: ') ? message : null;
}
