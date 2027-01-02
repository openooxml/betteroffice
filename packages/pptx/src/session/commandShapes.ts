import {
  resizedShapeRect as baseResizedShapeRect,
  type ShapeResizeDelta,
  type ShapeResizeHandle,
  type ShapeResizeRect,
} from '@betteroffice/shared/office-session/shapeResize';
import type { ShapeRect, ShapeSnapshot, SlideSnapshot } from '../types';

export const MIN_SHAPE_SIZE_EMU = 76_200;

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

export function isConnectorGeometry(geometry: string | null | undefined): boolean {
  return typeof geometry === 'string' && CONNECTOR_GEOMETRIES.has(geometry);
}

export function hasValidShapeSize(width: number, height: number, allowZeroAxis = false): boolean {
  return allowZeroAxis
    ? width >= 0 && height >= 0 && (width > 0 || height > 0)
    : width > 0 && height > 0;
}

export function findShape(shapes: ShapeSnapshot[], shapeId: string): ShapeSnapshot | null {
  for (const shape of shapes) {
    if (shape.id === shapeId) return shape;
    const child = findShape(shape.children, shapeId);
    if (child) return child;
  }
  return null;
}

/** The shape a drawn id belongs to. SmartArt draws its parts as `<frame id>:<index>`. */
export function findDrawnShape(shapes: ShapeSnapshot[], shapeId: string): ShapeSnapshot | null {
  if (typeof shapeId !== 'string') return null;
  for (const shape of shapes) {
    if (shape.id === shapeId || shape.kind === 'graphicFrame' && shapeId.startsWith(`${shape.id}:`)) return shape;
    const child = findDrawnShape(shape.children, shapeId);
    if (child) return child;
  }
  return null;
}

export function findTopLevelShape(slide: SlideSnapshot, shapeId: string): ShapeSnapshot | null {
  return slide.shapes.find((shape) => findDrawnShape([shape], shapeId)) ?? null;
}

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

export function resizedShapeRect(
  bounds: ShapeResizeRect,
  handle: ShapeResizeHandle,
  delta: ShapeResizeDelta,
  minimum: number,
  aspectRatioLocked = false
): ShapeResizeRect {
  const zeroWidth = bounds.width === 0 && bounds.height > 0;
  const zeroHeight = bounds.height === 0 && bounds.width > 0;
  if (!zeroWidth && !zeroHeight) {
    return baseResizedShapeRect(bounds, handle, delta, minimum, aspectRatioLocked);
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
