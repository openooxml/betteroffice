import { expect, test } from 'bun:test';
import type { ShapePrimitive, SlideDisplayList } from '../types';
import { hitEditable } from '@betteroffice/shared/pptxEditableHit';
import { letterSpans, letterUnder, staysAtLetter } from '@betteroffice/shared/pptxLineLetters';
import { hitGeometry, indexGeometry, indexHitGeometry, navigateGeometry, selectionGeometry } from './commandGeometry';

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

test('a Hebrew word in an English line is selected, clicked and followed by the caret letter by letter', () => {
  const list = displayListWithEmptyBoxes();
  const box = list.primitives[0]!;
  if (box.kind !== 'textBox') throw new Error('Expected a text box');
  const run = (text: string, start: number, clusters: [cluster: number, x: number][]) => ({
    text, start, end: start + text.length, x: Math.min(...clusters.map(([, x]) => x)), width: clusters.length * 10,
    fontId: 0, fontFamily: 'Arial', fontSizePx: 16, bold: false, italic: false, underline: false, color: '#000000',
    glyphs: clusters.map(([cluster, x]) => ({ glyphId: 1, cluster, x, advance: 10, xOffset: 0, yOffset: 0 })),
  });
  // On the slide: A, then the word from its last letter to its first, then B.
  box.lines[0] = { ...box.lines[0]!, x: 100, width: 40, end: 4,
    runs: [run('A', 0, [[0, 100]]), run('אב', 1, [[1, 120], [2, 110]]), run('B', 3, [[3, 130]])],
    caretStops: [100, 130, 120, 130, 140].map((x, position) => ({ position, x })) };
  const at = { slideId: 's', shapeId: 'shape-body', storyId: 'story:shape-body:0' };
  const drawn = (anchor: number, focus: number, affinity: 'upstream' | 'downstream' = 'downstream') =>
    selectionGeometry(indexGeometry(list), { ...at, anchor, focus, affinity });
  const spans = (anchor: number, focus: number) => drawn(anchor, focus).selectionRects.map(({ x, width }) => [x, x + width]);
  expect(spans(1, 2)).toEqual([[120, 130]]);
  expect(spans(2, 3)).toEqual([[110, 120]]);
  expect(spans(0, 2)).toEqual([[100, 110], [120, 130]]);
  expect(spans(3, 1)).toEqual([[110, 130]]);
  for (const index of [indexGeometry(list), indexHitGeometry(list)]) {
    const clicked = (x: number) => {
      const hit = hitGeometry(index, { x, y: 160 });
      return hit?.kind === 'text' ? [hit.position, hit.affinity] : hit;
    };
    expect([102, 108, 112, 118, 122, 128, 132, 138].map(clicked)).toEqual([
      [0, 'downstream'], [1, 'upstream'], [3, 'upstream'], [2, 'downstream'],
      [2, 'upstream'], [1, 'downstream'], [3, 'downstream'], [4, 'upstream'],
    ]);
  }
  expect(drawn(3, 3).caret?.x).toBe(130);
  expect(drawn(3, 3, 'upstream').caret?.x).toBe(110);
  // The letter a point is on goes with the position, so a double click takes that letter's word.
  const letter = (x: number) => letterUnder.get(hitGeometry(indexHitGeometry(list), { x, y: 160 })!);
  expect([102, 112, 118, 122, 138].map(letter)).toEqual([0, 2, 2, 1, 3]);
  // Up and down start from the caret that is drawn and land beside the letter below it.
  box.lines[1] = { ...box.lines[0]!, y: 180, start: 5, end: 9, runs: [run('AAAA', 5, [[5, 100], [6, 110], [7, 120], [8, 130]])],
    caretStops: [100, 110, 120, 130, 140].map((x, at) => ({ position: 5 + at, x })) };
  const move = (focus: number, affinity: 'upstream' | 'downstream', motion: 'up' | 'down') => {
    const moved = navigateGeometry(indexHitGeometry(list), { ...at, anchor: focus, focus, affinity }, motion, false);
    return moved && [moved.focus, moved.affinity];
  };
  expect(move(1, 'upstream', 'down')).toEqual([6, 'downstream']);
  expect(move(1, 'downstream', 'down')).toEqual([8, 'downstream']);
  expect(move(6, 'downstream', 'up')).toEqual([1, 'upstream']);
  expect(move(1, 'upstream', 'up')).toEqual([1, 'upstream']);
});

test('an Arabic digit is a letter that reads from left to right', () => {
  const list = displayListWithEmptyBoxes();
  const box = list.primitives[0]!;
  if (box.kind !== 'textBox') throw new Error('Expected a text box');
  box.lines[0] = { ...box.lines[0]!, x: 100, width: 10, end: 1, caretStops: [{ position: 0, x: 100 }, { position: 1, x: 110 }],
    runs: [{ text: '\u0661', start: 0, end: 1, x: 100, width: 10, fontId: 0, fontFamily: 'Arial', fontSizePx: 16, bold: false, italic: false,
      underline: false, color: '#000000', glyphs: [{ glyphId: 1, cluster: 0, x: 100, advance: 10, xOffset: 0, yOffset: 0 }] }] };
  const positions = [102, 108].map((x) => {
    const hit = hitGeometry(indexHitGeometry(list), { x, y: 160 });
    return hit?.kind === 'text' && hit.position;
  });
  expect(positions).toEqual([0, 1]);
});

test('the caret stays at a letter just written only beside right-to-left letters', () => {
  expect(staysAtLetter('\u05d1', 'Say now')).toBe(true);
  expect(staysAtLetter('x', '\u05e9\u05dc\u05d5\u05dd')).toBe(true);
  expect(staysAtLetter(' ', '\u05e9\u05dc\u05d5\u05dd')).toBe(false);
  expect(staysAtLetter('\u0661', '\u0661\u0662\u0663')).toBe(false);
  expect(staysAtLetter('x', 'Say now')).toBe(false);
});

test('of two stretches the one with the last letter of the range comes last', () => {
  const letter = (start: number, left: number, rtl: boolean) => ({ start, end: start + 1, left, right: left + 10, rtl });
  const letters = [letter(0, 0, false), letter(1, 30, true), letter(2, 20, true), letter(3, 10, true), letter(4, 40, false)];
  expect(letterSpans(letters, 0, 2).map(({ left, right }) => [left, right])).toEqual([[0, 10], [30, 40]]);
  expect(letterSpans(letters, 2, 5).map(({ left, right }) => [left, right])).toEqual([[10, 30], [40, 50]]);
});
