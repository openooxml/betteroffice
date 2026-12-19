import { describe, expect, it } from 'bun:test';
import { layerBounds } from './pptxSlideRaster';
import { hasValidLineDraftNumbers, prepareDirectMutation } from '../../pptxCommandArguments';

describe('pptxSlideRaster layerBounds', () => {
  const list = { width: 1280, height: 720, primitives: [] };

  it('expands layer bounds for a horizontal U-turn connector with adj1 > 1', () => {
    // Frame spans x: [200, 300], y: [150, 300], with adj1 = 2.0 pushing the turn leg to x = 400
    const primitive = {
      kind: 'shape' as const,
      objectId: 1,
      x: 200,
      y: 150,
      w: 100,
      h: 150,
      stroke: { width: 2, join: 'round' },
      path: [
        { type: 'move' as const, x: 0, y: 0 },
        { type: 'line' as const, x: 2, y: 0 },
        { type: 'line' as const, x: 2, y: 1 },
        { type: 'line' as const, x: 1, y: 1 },
      ],
    };
    const bounds = layerBounds(primitive, [], 1, list);
    expect(bounds).not.toBeNull();
    expect(bounds!.x).toBeLessThanOrEqual(200);
    expect(bounds!.x + bounds!.width).toBeGreaterThanOrEqual(403);
    expect(bounds!.y).toBeLessThanOrEqual(150);
    expect(bounds!.y + bounds!.height).toBeGreaterThanOrEqual(303);
  });

  it('expands rotated and flipped U-turn connector bounds before applying transform', () => {
    // Same geometry as hover test: x=100, y=100, w=100, h=100, rot=90, flipH=true, adj1=1.5
    // Local detour leg at x=250 maps to slide y=50, x in [100, 200].
    const primitive = {
      kind: 'shape' as const,
      objectId: 2,
      x: 100,
      y: 100,
      w: 100,
      h: 100,
      transform: { rotationDeg: 90, flipH: true },
      stroke: { width: 8, join: 'round' },
      path: [
        { type: 'move' as const, x: 0, y: 0 },
        { type: 'line' as const, x: 1.5, y: 0 },
        { type: 'line' as const, x: 1.5, y: 1 },
        { type: 'line' as const, x: 1, y: 1 },
      ],
    };
    const bounds = layerBounds(primitive, [], 1, list);
    expect(bounds).not.toBeNull();
    expect(bounds!.y).toBeLessThanOrEqual(44);
    expect(bounds!.y + bounds!.height).toBeGreaterThanOrEqual(206);
    expect(bounds!.x).toBeLessThanOrEqual(94);
    expect(bounds!.x + bounds!.width).toBeGreaterThanOrEqual(206);
  });

  it('expands layer bounds for a back-wrap connector with adj1 < 0 and adj3 > 1', () => {
    // Frame x: [300, 500], y: [200, 400], flipH: true, adj1 = -0.5 -> local x = 200 -> slide x = 600,
    // adj3 = 1.5 -> local x = 600 -> slide x = 200.
    const primitive = {
      kind: 'shape' as const,
      objectId: 3,
      x: 300,
      y: 200,
      w: 200,
      h: 200,
      transform: { flipH: true },
      stroke: { width: 2, join: 'round' },
      path: [
        { type: 'move' as const, x: 0, y: 0 },
        { type: 'line' as const, x: -0.5, y: 0 },
        { type: 'line' as const, x: -0.5, y: 0.5 },
        { type: 'line' as const, x: 1.5, y: 0.5 },
        { type: 'line' as const, x: 1.5, y: 1 },
        { type: 'line' as const, x: 1, y: 1 },
      ],
    };
    const bounds = layerBounds(primitive, [], 1, list);
    expect(bounds).not.toBeNull();
    expect(bounds!.x).toBeLessThanOrEqual(197);
    expect(bounds!.x + bounds!.width).toBeGreaterThanOrEqual(603);
    expect(bounds!.y).toBeLessThanOrEqual(197);
    expect(bounds!.y + bounds!.height).toBeGreaterThanOrEqual(403);
  });

  it('includes quad and cubic control points outside [0, 1] and handles zero-extent axes and non-finite coords', () => {
    const curved = {
      kind: 'shape' as const,
      objectId: 4,
      x: 200,
      y: 200,
      w: 100,
      h: 100,
      stroke: { width: 2, join: 'round' },
      path: [
        { type: 'move' as const, x: 0, y: 0 },
        { type: 'quad' as const, cpx: -0.5, cpy: 0.5, x: 0.5, y: 0.5 },
        { type: 'cubic' as const, cp1x: 1.8, cp1y: -0.4, cp2x: 1.2, cp2y: 1.6, x: 1, y: 1 },
        { type: 'line' as const, x: Number.POSITIVE_INFINITY, y: Number.NaN },
        { type: 'close' as const },
      ],
    };
    const bounds = layerBounds(curved, [], 1, list);
    expect(bounds).not.toBeNull();
    expect(bounds!.x).toBeLessThanOrEqual(150);
    expect(bounds!.x + bounds!.width).toBeGreaterThanOrEqual(380);
    expect(bounds!.y).toBeLessThanOrEqual(160);
    expect(bounds!.y + bounds!.height).toBeGreaterThanOrEqual(360);

    const zeroHeight = {
      kind: 'shape' as const,
      objectId: 5,
      x: 100,
      y: 200,
      w: 150,
      h: 0,
      stroke: { width: 2, join: 'round' },
      path: [
        { type: 'move' as const, x: 0, y: 0 },
        { type: 'line' as const, x: 1.5, y: 0 },
        { type: 'line' as const, x: 1, y: 1 },
      ],
    };
    const flatBounds = layerBounds(zeroHeight, [], 1, list);
    expect(flatBounds).not.toBeNull();
    expect(flatBounds!.x).toBeLessThanOrEqual(100);
    expect(flatBounds!.x + flatBounds!.width).toBeGreaterThanOrEqual(325);
    expect(flatBounds!.height).toBeGreaterThan(0);
  });
});

describe('pptxCommandArguments addLine numeric validation', () => {
  it('rejects non-finite detour and adjustValues before JSON serialization', () => {
    expect(hasValidLineDraftNumbers({ detour: 342_900, adjustValues: { adj1: 1.5 } })).toBe(true);
    expect(hasValidLineDraftNumbers({ detour: Number.NaN })).toBe(false);
    expect(hasValidLineDraftNumbers({ detour: Number.POSITIVE_INFINITY })).toBe(false);
    expect(hasValidLineDraftNumbers({ adjustValues: { adj1: Number.NaN } })).toBe(false);
    expect(hasValidLineDraftNumbers({ adjustValues: { adj1: Number.NEGATIVE_INFINITY } })).toBe(false);

    expect(() =>
      prepareDirectMutation({
        method: 'addLine',
        args: ['slide:0', { from: { x: 0, y: 0 }, to: { x: 100, y: 100 }, detour: Number.NaN }],
      })
    ).toThrow(/finite/);
    expect(() =>
      prepareDirectMutation({
        method: 'addLine',
        args: [
          'slide:0',
          {
            from: { x: 0, y: 0 },
            to: { x: 100, y: 100 },
            adjustValues: { adj1: Number.POSITIVE_INFINITY },
          },
        ],
      })
    ).toThrow(/finite/);
  });
});
