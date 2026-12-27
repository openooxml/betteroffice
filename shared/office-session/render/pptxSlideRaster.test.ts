import { describe, expect, test } from 'bun:test';
import { layerBounds } from './pptxSlideRaster';

describe('slide layer bounds', () => {
  const list = { width: 1280, height: 720, primitives: [] };
  const uTurn = (turn: number) => ({
    kind: 'shape' as const, objectId: 1, x: 200, y: 150, w: 100, h: 100,
    stroke: { width: 2, join: 'round' },
    path: [
      { type: 'move', x: 0, y: 0 },
      { type: 'line', x: turn, y: 0 },
      { type: 'line', x: turn, y: 1 },
      { type: 'line', x: 1, y: 1 },
    ],
  });

  test('cover a connector that turns outside its frame', () => {
    expect(layerBounds(uTurn(2), [], 1, list)).toEqual({ x: 197, y: 147, width: 206, height: 106 });
    expect(layerBounds(uTurn(-1), [], 1, list)).toEqual({ x: 97, y: 147, width: 206, height: 106 });
  });

  test('follow the flip and rotation of the frame', () => {
    const flipped = { ...uTurn(2), transform: { flipH: true } };
    expect(layerBounds(flipped, [], 1, list)).toEqual({ x: 97, y: 147, width: 206, height: 106 });
    const turned = layerBounds({ ...uTurn(2), transform: { rotationDeg: 90 } }, [], 1, list)!;
    expect(turned.y + turned.height).toBeGreaterThanOrEqual(353);
    expect(turned.width).toBeLessThan(110);
  });

  test('cover the control points of curves', () => {
    const curve = { ...uTurn(1), path: [
      { type: 'move', x: 0, y: 0 },
      { type: 'quad', cpx: -0.5, cpy: 0.5, x: 0.5, y: 0.5 },
      { type: 'cubic', cp1x: 1.8, cp1y: -0.4, cp2x: 1.2, cp2y: 1.6, x: 1, y: 1 },
      { type: 'close' },
    ] };
    expect(layerBounds(curve, [], 1, list)).toEqual({ x: 147, y: 107, width: 236, height: 206 });
  });

  test('keep the frame of a shape that stays inside it', () => {
    const { path: _, ...frame } = uTurn(0.5);
    expect(layerBounds(uTurn(0.5), [], 1, list)).toEqual(layerBounds(frame, [], 1, list));
  });
});
