import { connectorHit, containsConnector } from '../../../shared/bentConnectorHit';
import type {
  DeckSnapshot,
  ShapeRect,
  ShapeSnapshot,
  SlideDisplayList,
  SlidePrimitive,
  SlideSnapshot,
  TextBoxPrimitive,
} from '@betteroffice/pptx';
import { resizedShapeRect } from '../../../shared/office-session/shapeResize';

export interface SlidePoint {
  x: number;
  y: number;
}

export interface TextPointLocation {
  position: number;
  lineIndex: number;
}

export type HoverTarget = 'text' | 'shape';

export type ResizeHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';

export const RESIZE_HANDLES: readonly ResizeHandle[] = [
  'nw',
  'n',
  'ne',
  'e',
  'se',
  's',
  'sw',
  'w',
];

const BORDER_BAND_SCREEN_PX = 6;
export const MIN_SHAPE_SIZE_EMU = 76_200;

type PrimitiveGeometry = Pick<SlidePrimitive, 'x' | 'y' | 'w' | 'h' | 'transform'>;

/** `f32::to_radians` folds PI/180 to one f32 constant before multiplying. */
const RADIANS_PER_DEGREE = Math.fround(Math.fround(Math.PI) / 180);

export interface FrameBounds {
  x: number;
  y: number;
  width: number;
  height: number;
}

interface ClientRect {
  left: number;
  top: number;
  width: number;
  height: number;
}

export function slidePoint(
  rect: ClientRect,
  frame: Pick<SlideDisplayList, 'width' | 'height'>,
  clientX: number,
  clientY: number
): SlidePoint | null {
  if (
    !Number.isFinite(rect.width) ||
    !Number.isFinite(rect.height) ||
    rect.width <= 0 ||
    rect.height <= 0
  ) {
    return null;
  }
  const x = ((clientX - rect.left) * frame.width) / rect.width;
  const y = ((clientY - rect.top) * frame.height) / rect.height;
  return Number.isFinite(x) && Number.isFinite(y) ? { x, y } : null;
}

export function findShape(shapes: ShapeSnapshot[], shapeId: string): ShapeSnapshot | null {
  for (const shape of shapes) {
    if (shape.id === shapeId) return shape;
    const child = findShape(shape.children, shapeId);
    if (child) return child;
  }
  return null;
}

export function indexShapes(shapes: ShapeSnapshot[]): Map<string, ShapeSnapshot> {
  const index = new Map<string, ShapeSnapshot>();
  const pending = [...shapes];
  while (pending.length > 0) {
    const shape = pending.pop()!;
    index.set(shape.id, shape);
    pending.push(...shape.children);
  }
  return index;
}

export function findTopLevelShape(slide: SlideSnapshot, shapeId: string): ShapeSnapshot | null {
  for (const shape of slide.shapes) {
    if (shape.id === shapeId || findShape(shape.children, shapeId)) return shape;
  }
  return null;
}

export function shapeTargetExists(
  slide: SlideSnapshot | undefined,
  target: { slideId: string; shapeId: string }
): boolean {
  return Boolean(
    slide && slide.id === target.slideId && findShape(slide.shapes, target.shapeId)
  );
}

export function gestureOwnsPointer<T extends { pointerId: number }>(
  gesture: T | null,
  pointerId: number
): gesture is T {
  return gesture?.pointerId === pointerId;
}

const CONNECTOR_GEOMETRIES = new Set<string>([
  'line',
  'straightConnector1',
  'bentConnector2',
  'bentConnector3',
  'bentConnector4',
  'bentConnector5',
  'curvedConnector2',
  'curvedConnector3',
  'curvedConnector4',
  'curvedConnector5',
]);

function isConnectorGeometry(geometry: string | null | undefined): boolean {
  return typeof geometry === 'string' && CONNECTOR_GEOMETRIES.has(geometry);
}

function hasValidShapeSize(width: number, height: number, allowZeroAxis = false): boolean {
  return allowZeroAxis
    ? width >= 0 && height >= 0 && (width > 0 || height > 0)
    : width > 0 && height > 0;
}

/** The rectangle the shape is drawn at: its own, or the one it inherits from
 *  the layout or master while it has none. */
export function effectiveShapeRect(shape: ShapeSnapshot): ShapeRect | null {
  const allowZeroAxis = isConnectorGeometry(shape.geometry);
  if (hasValidShapeSize(shape.width, shape.height, allowZeroAxis)) {
    return { x: shape.x, y: shape.y, width: shape.width, height: shape.height };
  }
  const inherited = shape.inherited;
  if (!inherited || !hasValidShapeSize(inherited.width, inherited.height, allowZeroAxis)) return null;
  return {
    x: inherited.x,
    y: inherited.y,
    width: inherited.width,
    height: inherited.height,
  };
}

export function canMoveShape(shape: ShapeSnapshot): boolean {
  return effectiveShapeRect(shape) !== null;
}

export function canResizeShape(shape: ShapeSnapshot): boolean {
  const degrees = shape.inherited?.rotationDeg ?? shape.rotationDeg;
  const rotation = ((degrees % 360) + 360) % 360;
  const flipH = shape.inherited?.flipH ?? shape.flipH;
  const flipV = shape.inherited?.flipV ?? shape.flipV;
  return canMoveShape(shape) && rotation === 0 && !flipH && !flipV;
}

export function frameBoundsForShape(
  deck: DeckSnapshot,
  frame: SlideDisplayList,
  shape: ShapeSnapshot
): FrameBounds | null {
  const rendered = renderedShapeBounds(frame, shape);
  if (rendered) return rendered;
  const rect = effectiveShapeRect(shape);
  if (!rect || deck.widthEmu <= 0 || deck.heightEmu <= 0) return null;
  return {
    x: (rect.x * frame.width) / deck.widthEmu,
    y: (rect.y * frame.height) / deck.heightEmu,
    width: (rect.width * frame.width) / deck.widthEmu,
    height: (rect.height * frame.height) / deck.heightEmu,
  };
}

/** The bounds of what `frame` draws for `shape` and its descendants; null when it draws nothing. */
export function renderedShapeBounds(
  frame: SlideDisplayList,
  shape: ShapeSnapshot
): FrameBounds | null {
  const shapeIds = new Set<string>();
  collectShapeIds(shape, shapeIds);
  const primitives = frame.primitives.filter(
    (primitive) => primitive.shapeId && shapeIds.has(primitive.shapeId)
  );
  if (primitives.length === 0) return null;
  const bounds = primitives.map((primitive) => {
    let minX = Math.min(primitive.x, primitive.x + primitive.w);
    let maxX = Math.max(primitive.x, primitive.x + primitive.w);
    let minY = Math.min(primitive.y, primitive.y + primitive.h);
    let maxY = Math.max(primitive.y, primitive.y + primitive.h);
    if (primitive.kind === 'shape' && primitive.path.length > 0) {
      const include = (nx: number, ny: number) => {
        if (!Number.isFinite(nx) || !Number.isFinite(ny)) return;
        const px = primitive.x + nx * primitive.w;
        const py = primitive.y + ny * primitive.h;
        if (!Number.isFinite(px) || !Number.isFinite(py)) return;
        minX = Math.min(minX, px);
        maxX = Math.max(maxX, px);
        minY = Math.min(minY, py);
        maxY = Math.max(maxY, py);
      };
      for (const command of primitive.path) {
        if (command.type === 'close') continue;
        if (command.type === 'quad') {
          include(command.cpx, command.cpy);
        } else if (command.type === 'cubic') {
          include(command.cp1x, command.cp1y);
          include(command.cp2x, command.cp2y);
        }
        include(command.x, command.y);
      }
    }
    const cx = primitive.x + primitive.w / 2;
    const cy = primitive.y + primitive.h / 2;
    const angle = ((primitive.transform?.rotationDeg ?? 0) * Math.PI) / 180;
    const cos = Math.cos(angle);
    const sin = Math.sin(angle);
    const sx = primitive.transform?.flipH ? -1 : 1;
    const sy = primitive.transform?.flipV ? -1 : 1;
    const corners = [
      { x: minX, y: minY },
      { x: maxX, y: minY },
      { x: minX, y: maxY },
      { x: maxX, y: maxY },
    ];
    let left = Infinity;
    let top = Infinity;
    let right = -Infinity;
    let bottom = -Infinity;
    for (const corner of corners) {
      const dx = (corner.x - cx) * sx;
      const dy = (corner.y - cy) * sy;
      const x = cx + dx * cos - dy * sin;
      const y = cy + dx * sin + dy * cos;
      left = Math.min(left, x);
      top = Math.min(top, y);
      right = Math.max(right, x);
      bottom = Math.max(bottom, y);
    }
    return { x: left, y: top, width: right - left, height: bottom - top };
  });
  const left = Math.min(...bounds.map((bound) => bound.x));
  const top = Math.min(...bounds.map((bound) => bound.y));
  const right = Math.max(...bounds.map((bound) => bound.x + bound.width));
  const bottom = Math.max(...bounds.map((bound) => bound.y + bound.height));
  return { x: left, y: top, width: right - left, height: bottom - top };
}

export function textPositionAtPoint(
  frame: SlideDisplayList,
  shapeId: string,
  storyId: string,
  point: SlidePoint
): number | null {
  return textLocationAtPoint(frame, shapeId, storyId, point)?.position ?? null;
}

export function textLocationAtPoint(
  frame: SlideDisplayList,
  shapeId: string,
  storyId: string,
  point: SlidePoint
): TextPointLocation | null {
  const textBox = frame.primitives.find(
    (primitive): primitive is TextBoxPrimitive =>
      primitive.kind === 'textBox' &&
      primitive.shapeId === shapeId &&
      primitive.storyId === storyId
  );
  if (!textBox || textBox.lines.length === 0) return null;
  const local = localPoint(textBox, point);
  const columns = hasTextColumns(textBox);
  let lineIndex = 0;
  for (let index = 1; index < textBox.lines.length; index += 1) {
    const candidate = textBox.lines[index];
    const nearest = textBox.lines[lineIndex];
    if (
      textLineDistance(candidate, local, columns) < textLineDistance(nearest, local, columns)
    ) {
      lineIndex = index;
    }
  }
  const line = textBox.lines[lineIndex];
  const firstCaret = line.caretStops[0];
  if (!firstCaret) return { position: line.start, lineIndex };
  const caret = line.caretStops.reduce(
    (nearest, candidate) =>
      Math.abs(candidate.x - local.x) < Math.abs(nearest.x - local.x) ? candidate : nearest,
    firstCaret
  );
  return { position: caret.position, lineIndex };
}

/** Mirrors the engine's `hitTest`, which resolves text only where a caret can
 *  land — an empty story reads as a plain shape in both. */
export function hoverTargetAtPoint(
  frame: SlideDisplayList,
  point: SlidePoint
): HoverTarget | null {
  // wasm-bindgen narrows hitTest's arguments to f32 before the engine sees them
  const at = { x: Math.fround(point.x), y: Math.fround(point.y) };
  for (let index = frame.primitives.length - 1; index >= 0; index -= 1) {
    const primitive = frame.primitives[index];
    if (!primitive.shapeId) continue;
    const local = hitPoint(primitive, at);
    if (!local) continue;
    return primitive.kind === 'textBox' && primitive.storyId && hasCaretNear(primitive, local)
      ? 'text'
      : 'shape';
  }
  return null;
}

/** Undoes the rotate-then-flip the primitive paints with. Mirrors the engine's
 *  `HitRegion::local_point`; the display list is f32, so the arithmetic is too —
 *  an f64 sum puts the far edges up to 1e-5 off, which whole pixels fall into. */
export function localPoint(primitive: PrimitiveGeometry, point: SlidePoint): SlidePoint {
  const transform = primitive.transform;
  if (!transform || (!transform.rotationDeg && !transform.flipH && !transform.flipV)) {
    return point;
  }
  const f32 = Math.fround;
  const centerX = f32(f32(primitive.x) + f32(f32(primitive.w) / 2));
  const centerY = f32(f32(primitive.y) + f32(f32(primitive.h) / 2));
  const angle = f32(f32(transform.rotationDeg ?? 0) * RADIANS_PER_DEGREE);
  const cos = f32(Math.cos(angle));
  const sin = f32(Math.sin(angle));
  const dx = f32(point.x - centerX);
  const dy = f32(point.y - centerY);
  let localX = f32(f32(dx * cos) + f32(dy * sin));
  let localY = f32(f32(dy * cos) - f32(dx * sin));
  if (transform.flipH) localX = -localX;
  if (transform.flipV) localY = -localY;
  return { x: f32(centerX + localX), y: f32(centerY + localY) };
}

/** The far edge of a primitive, as the engine's f32 arithmetic computes it. */
export function farEdge(origin: number, extent: number): number {
  return Math.fround(Math.fround(origin) + Math.fround(extent));
}

/** The local point when it lands on the primitive, else null. Overflowing text
 *  also answers where its glyphs spill past the frame, as the engine's `hit_rect` does. */
function hitPoint(primitive: SlidePrimitive, point: SlidePoint): SlidePoint | null {
  const local = localPoint(primitive, point);
  const connector = primitive.kind === 'shape' ? connectorHit(primitive) : undefined;
  if (connector) return containsConnector(connector, local) ? local : null;
  if (withinRect(primitive, local)) return local;
  return primitive.kind === 'textBox' && primitive.overflow &&
    withinRect(overflowRect(primitive), local)
    ? local
    : null;
}

function withinRect(rect: PrimitiveGeometry, point: SlidePoint): boolean {
  return point.x >= Math.fround(rect.x) &&
    point.x <= farEdge(rect.x, rect.w) &&
    point.y >= Math.fround(rect.y) &&
    point.y <= farEdge(rect.y, rect.h);
}

/** The frame grown to every line and run. Mirrors the engine's `rect_covering_text`. */
function overflowRect(textBox: TextBoxPrimitive): PrimitiveGeometry {
  const f32 = Math.fround;
  let left = f32(textBox.x);
  let right = farEdge(textBox.x, textBox.w);
  let top = f32(textBox.y);
  let bottom = farEdge(textBox.y, textBox.h);
  for (const line of textBox.lines) {
    left = Math.min(left, f32(line.x));
    right = Math.max(right, farEdge(line.x, line.width));
    top = Math.min(top, f32(line.y));
    bottom = Math.max(bottom, farEdge(line.y, line.height));
    for (const run of line.runs) {
      left = Math.min(left, f32(run.x));
      right = Math.max(right, farEdge(run.x, run.width));
    }
  }
  return {
    x: left,
    y: top,
    w: Math.max(f32(right - left), f32(textBox.w)),
    h: Math.max(f32(bottom - top), f32(textBox.h)),
  };
}

function hasTextColumns(textBox: TextBoxPrimitive): boolean {
  return textBox.lines.some((line, index) => index > 0 &&
    (line.columnOffset ?? 0) !== (textBox.lines[index - 1].columnOffset ?? 0));
}

function textLineDistance(line: TextBoxPrimitive['lines'][number], point: SlidePoint, columns: boolean): number {
  const dx = Math.max(line.x - point.x, point.x - line.x - line.width, 0);
  const dy = lineDistance(line.y, line.height, point.y);
  return columns ? dx * dx + dy * dy : dy;
}

function hasCaretNear(textBox: TextBoxPrimitive, point: SlidePoint): boolean {
  if (textBox.lines.length === 0) return false;
  const columns = hasTextColumns(textBox);
  const nearest = textBox.lines.reduce((best, candidate) =>
    textLineDistance(candidate, point, columns) < textLineDistance(best, point, columns)
      ? candidate
      : best
  );
  return nearest.caretStops.length > 0;
}

/** The rectangle the shape is drawn at, shifted by a drag. The editor commits
 *  only its position, through `moveShape`, and the core supplies the rest. */
export function movedShapeRect(
  deck: DeckSnapshot,
  frame: SlideDisplayList,
  shape: ShapeSnapshot,
  delta: SlidePoint
): ShapeRect | null {
  const rect = effectiveShapeRect(shape);
  if (!rect) return null;
  return {
    ...rect,
    x: rect.x + Math.round((delta.x * deck.widthEmu) / frame.width),
    y: rect.y + Math.round((delta.y * deck.heightEmu) / frame.height),
  };
}

export function passedDragThreshold(
  startX: number,
  startY: number,
  clientX: number,
  clientY: number,
  threshold = 4
): boolean {
  return Math.hypot(clientX - startX, clientY - startY) >= threshold;
}

function collectShapeIds(shape: ShapeSnapshot, ids: Set<string>): void {
  ids.add(shape.id);
  for (const child of shape.children) collectShapeIds(child, ids);
}

function lineDistance(y: number, height: number, pointY: number): number {
  if (pointY < y) return y - pointY;
  if (pointY > y + height) return pointY - y - height;
  return 0;
}

/** Where a handle's grip sits on the selection box. */
export function handleAnchor(bounds: FrameBounds, handle: ResizeHandle): SlidePoint {
  const x = handle.includes('w')
    ? bounds.x
    : handle.includes('e')
      ? bounds.x + bounds.width
      : bounds.x + bounds.width / 2;
  const y = handle.startsWith('n')
    ? bounds.y
    : handle.startsWith('s')
      ? bounds.y + bounds.height
      : bounds.y + bounds.height / 2;
  return { x, y };
}

export function resizeCursor(handle: ResizeHandle): string {
  if (handle === 'nw' || handle === 'se') return 'nwse-resize';
  if (handle === 'ne' || handle === 'sw') return 'nesw-resize';
  return handle === 'n' || handle === 's' ? 'ns-resize' : 'ew-resize';
}

/** The selection box a drag of `delta` on `handle` produces. Edges opposite
 *  the handle stay put, and the box never collapses past `minimum`. */
export function resizedBounds(
  bounds: FrameBounds,
  handle: ResizeHandle,
  delta: SlidePoint,
  minimum: number,
  aspectRatioLocked = false
): FrameBounds {
  const zeroWidth = bounds.width === 0 && bounds.height > 0;
  const zeroHeight = bounds.height === 0 && bounds.width > 0;
  if (!zeroWidth && !zeroHeight) {
    return resizedShapeRect(bounds, handle, delta, minimum, aspectRatioLocked);
  }
  let { x, y, width, height } = bounds;
  if (handle.includes('w')) {
    if (zeroWidth) {
      if (delta.x < 0) {
        const dx = Math.min(delta.x, -minimum);
        x += dx;
        width -= dx;
      }
    } else {
      const dx = Math.min(delta.x, width - minimum);
      x += dx;
      width -= dx;
    }
  } else if (handle.includes('e')) {
    if (zeroWidth) {
      if (delta.x > 0) {
        width = Math.max(minimum, delta.x);
      }
    } else {
      width = Math.max(minimum, width + delta.x);
    }
  }
  if (handle.startsWith('n')) {
    if (zeroHeight) {
      if (delta.y < 0) {
        const dy = Math.min(delta.y, -minimum);
        y += dy;
        height -= dy;
      }
    } else {
      const dy = Math.min(delta.y, height - minimum);
      y += dy;
      height -= dy;
    }
  } else if (handle.startsWith('s')) {
    if (zeroHeight) {
      if (delta.y > 0) {
        height = Math.max(minimum, delta.y);
      }
    } else {
      height = Math.max(minimum, height + delta.y);
    }
  }
  return { x, y, width, height };
}

/** The delta a resize commits. The release event's own position wins, so a
 *  move whose render has not landed cannot commit a stale size; `tracked` is
 *  the fallback for a release the canvas cannot resolve to a slide point. */
export function resizeCommitDelta(
  start: SlidePoint,
  tracked: SlidePoint,
  release: SlidePoint | null
): SlidePoint {
  return release ? { x: release.x - start.x, y: release.y - start.y } : tracked;
}

/** The same resize in EMU, ready for `moveShape` and `resizeShape`. */
export function resizedShapeBox(
  deck: DeckSnapshot,
  frame: SlideDisplayList,
  shape: ShapeSnapshot,
  handle: ResizeHandle,
  delta: SlidePoint
): { x: number; y: number; width: number; height: number } | null {
  if (!canResizeShape(shape)) return null;
  const emu = {
    x: Math.round((delta.x * deck.widthEmu) / frame.width),
    y: Math.round((delta.y * deck.heightEmu) / frame.height),
  };
  const rect = effectiveShapeRect(shape);
  if (!rect) return null;
  const box = resizedBounds(rect, handle, emu, MIN_SHAPE_SIZE_EMU, shape.aspectRatioLocked);
  return { x: box.x, y: box.y, width: box.width, height: box.height };
}

export function resizedShapeBounds(
  deck: DeckSnapshot,
  frame: SlideDisplayList,
  shape: ShapeSnapshot,
  handle: ResizeHandle,
  delta: SlidePoint
): FrameBounds | null {
  const box = resizedShapeBox(deck, frame, shape, handle, delta);
  if (!box || deck.widthEmu <= 0 || deck.heightEmu <= 0) return null;
  return {
    x: (box.x * frame.width) / deck.widthEmu,
    y: (box.y * frame.height) / deck.heightEmu,
    width: (box.width * frame.width) / deck.widthEmu,
    height: (box.height * frame.height) / deck.heightEmu,
  };
}

/** What a pointer gesture acts on. This is the engine's hit with one addition:
 *  the band along a text box's edge reads as the shape, so the border grabs the
 *  box while its middle types — the split PowerPoint draws. `hitTest` has no
 *  such band, and `hoverTargetAtPoint` stays an exact mirror of it. */
export function pointerTargetAtPoint(
  frame: SlideDisplayList,
  point: SlidePoint,
  scale = 1
): HoverTarget | null {
  const target = hoverTargetAtPoint(frame, point);
  if (target !== 'text') return target;
  const at = { x: Math.fround(point.x), y: Math.fround(point.y) };
  for (let index = frame.primitives.length - 1; index >= 0; index -= 1) {
    const primitive = frame.primitives[index];
    if (!primitive.shapeId) continue;
    const local = hitPoint(primitive, at);
    if (!local) continue;
    return withinRect(primitive, local) && withinBorderBand(primitive, local, scale)
      ? 'shape'
      : 'text';
  }
  return target;
}

function withinBorderBand(
  primitive: PrimitiveGeometry,
  point: SlidePoint,
  scale: number
): boolean {
  const normalizedScale = Number.isFinite(scale) && scale > 0 ? scale : 1;
  const band = Math.min(
    BORDER_BAND_SCREEN_PX / normalizedScale,
    primitive.w / 3,
    primitive.h / 3
  );
  return (
    point.x - primitive.x <= band ||
    primitive.x + primitive.w - point.x <= band ||
    point.y - primitive.y <= band ||
    primitive.y + primitive.h - point.y <= band
  );
}
