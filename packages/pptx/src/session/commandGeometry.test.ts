import { expect, test } from 'bun:test';
import type { ShapePrimitive, SlideDisplayList } from '../types';
import { hitEditable } from '@betteroffice/shared/pptxEditableHit';
import { hitGeometry, indexGeometry, indexHitGeometry } from './commandGeometry';

function displayListWithEmptyBoxes(): SlideDisplayList {
  return {
    contractVersion: 1,
    width: 960,
    height: 540,
    primitives: [
      {
        kind: 'textBox',
        objectId: 2,
        shapeId: 'shape-body',
        storyId: 'story:shape-body:0',
        placeholderType: 'body',
        x: 64,
        y: 140,
        w: 832,
        h: 350,
        anchor: 'top',
        paragraphs: [{ align: 'left', level: 0, runs: [] }],
        lines: [
          {
            x: 72,
            y: 148,
            width: 0,
            height: 24,
            baseline: 168,
            start: 0,
            end: 0,
            runs: [],
            caretStops: [{ position: 0, x: 72 }],
          },
        ],
        overflow: false,
      },
      {
        kind: 'textBox',
        objectId: 3,
        shapeId: 'shape-decorative',
        storyId: 'story:shape-decorative:0',
        x: 64,
        y: 20,
        w: 300,
        h: 100,
        anchor: 'top',
        paragraphs: [{ align: 'left', level: 0, runs: [] }],
        lines: [
          {
            x: 72,
            y: 28,
            width: 0,
            height: 20,
            baseline: 44,
            start: 0,
            end: 0,
            runs: [],
            caretStops: [{ position: 0, x: 72 }],
          },
        ],
        overflow: false,
      },
    ],
  };
}

test('hitGeometry enters text editing anywhere inside an empty editable placeholder, while border stays shape hit', () => {
  const index = indexHitGeometry(displayListWithEmptyBoxes());

  // Deep inside the empty body placeholder well below line 1 (y=148..172)
  expect(hitGeometry(index, { x: 400, y: 420 }, undefined, 1)).toEqual({
    kind: 'text',
    shapeId: 'shape-body',
    storyId: 'story:shape-body:0',
    position: 0,
    affinity: 'upstream',
  });

  // Edge grab band (within 6px of top border) still selects the shape for moving/deleting
  expect(hitGeometry(index, { x: 400, y: 142 }, undefined, 1)).toEqual({
    kind: 'shape',
    shapeId: 'shape-body',
  });

  // Non-placeholder empty AutoShape below line 1 keeps shape hit semantics
  expect(hitGeometry(index, { x: 200, y: 100 }, undefined, 1)).toEqual({
    kind: 'shape',
    shapeId: 'shape-decorative',
  });
});

test('an edit hits no layout or master artwork, and inherited text as its shape', () => {
  const inherited = displayListWithEmptyBoxes();
  inherited.primitives[0]!.shapeId = 'master:ppt/slideMasters/slideMaster1.xml:0';
  inherited.primitives[1]!.shapeId = 'layout:ppt/slideLayouts/slideLayout1.xml:0';
  const smartArt = displayListWithEmptyBoxes();
  const label = smartArt.primitives.find((primitive) => primitive.kind === 'textBox')!;
  if (label.kind === 'textBox') label.storyId = `inherited:${label.shapeId}`;
  for (const index of [indexHitGeometry, indexGeometry]) {
    for (const point of [{ x: 400, y: 420 }, { x: 200, y: 100 }]) {
      const hit = (hits: Parameters<typeof hitGeometry>[0]) => hitGeometry(hits, point, undefined, 1);
      expect(hit(index(inherited))).not.toBeNull();
      expect(hitEditable(index(inherited), hit)).toBeNull();
    }
    const hit = (hits: Parameters<typeof hitGeometry>[0]) => hitGeometry(hits, { x: 400, y: 420 }, undefined, 1);
    expect(hit(index(smartArt))).toMatchObject({ kind: 'text', storyId: `inherited:${label.shapeId}` });
    expect(hitEditable(index(smartArt), hit)).toEqual({ kind: 'shape', shapeId: label.shapeId! });
  }
});

test('hitGeometry hits stroked horizontal and vertical connectors in full and compact indexes while rejecting off-line points', () => {
  const horizontal: ShapePrimitive = {
    kind: 'shape',
    objectId: 10,
    shapeId: 'line-h',
    name: 'Horizontal Line',
    geometry: 'line',
    x: 100,
    y: 200,
    w: 300,
    h: 0,
    transform: { flipH: true },
    stroke: { color: '#2563EB', width: 2 },
    path: [{ type: 'move', x: 0, y: 0 }, { type: 'line', x: 1, y: 1 }],
  };
  const vertical: ShapePrimitive = {
    kind: 'shape',
    objectId: 11,
    shapeId: 'line-v',
    name: 'Vertical Line',
    geometry: 'straightConnector1',
    x: 500,
    y: 100,
    w: 0,
    h: 250,
    stroke: { color: '#059669', width: 10 },
    path: [{ type: 'move', x: 0, y: 0 }, { type: 'line', x: 1, y: 1 }],
  };
  const flatRect: ShapePrimitive = {
    kind: 'shape',
    objectId: 12,
    shapeId: 'flat-rect',
    name: 'Flat Rect',
    geometry: 'rect',
    x: 100,
    y: 400,
    w: 300,
    h: 0,
    stroke: { color: '#000000', width: 2 },
    path: [{ type: 'move', x: 0, y: 0 }, { type: 'line', x: 1, y: 0 }, { type: 'line', x: 1, y: 1 }, { type: 'close' }],
  };
  const list: SlideDisplayList = {
    contractVersion: 1,
    width: 960,
    height: 540,
    primitives: [horizontal, vertical, flatRect],
  };

  for (const build of [indexGeometry, indexHitGeometry]) {
    const index = build(list);
    // Horizontal line: tolerance = max(3, 2 / 2) = 3px
    expect(hitGeometry(index, { x: 250, y: 200 }, undefined, 1)).toEqual({ kind: 'shape', shapeId: 'line-h' });
    expect(hitGeometry(index, { x: 250, y: 202.5 }, undefined, 1)).toEqual({ kind: 'shape', shapeId: 'line-h' });
    expect(hitGeometry(index, { x: 250, y: 197.5 }, undefined, 1)).toEqual({ kind: 'shape', shapeId: 'line-h' });
    expect(hitGeometry(index, { x: 250, y: 204 }, undefined, 1)).toBeNull();
    expect(hitGeometry(index, { x: 90, y: 200 }, undefined, 1)).toBeNull();

    // Vertical line: tolerance = max(3, 10 / 2) = 5px
    expect(hitGeometry(index, { x: 500, y: 220 }, undefined, 1)).toEqual({ kind: 'shape', shapeId: 'line-v' });
    expect(hitGeometry(index, { x: 504.5, y: 220 }, undefined, 1)).toEqual({ kind: 'shape', shapeId: 'line-v' });
    expect(hitGeometry(index, { x: 506, y: 220 }, undefined, 1)).toBeNull();

    // Non-connector zero-height rect does NOT gain connector stroke tolerance
    expect(hitGeometry(index, { x: 250, y: 402 }, undefined, 1)).toBeNull();
  }
});
