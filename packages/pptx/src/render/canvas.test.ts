import { describe, expect, test } from 'bun:test';
import type {
  GeometryPathCommand,
  ImageEffect,
  PositionedTextRun,
  ShapePrimitive,
  SlideDisplayList,
  SlidePrimitive,
  Stroke,
  TablePrimitive,
  TextBoxPrimitive,
} from '../types';
import { applyImageEffects, paintSlide, sizeCanvasForSlide } from './canvas';
import { prepareTextFamilies } from './textFamilies';

test('sizes the backing store to cover a slide whose page is a fractional pixel', () => {
  const canvas = { width: 0, height: 0, style: { width: '', height: '' } };
  sizeCanvasForSlide(canvas, { width: 1122.6666, height: 793.3333 }, 150 / 96);
  expect([canvas.width, canvas.height]).toEqual([1755, 1240]);
  sizeCanvasForSlide(canvas, { width: 1280, height: 720 }, 150 / 96);
  expect([canvas.width, canvas.height]).toEqual([2000, 1125]);
});

describe('PPTX canvas replay', () => {
  test('paints shape geometry and positioned text in display-list order', async () => {
    const calls: string[] = [];
    const ctx = new Proxy(
      {
        createLinearGradient: () => ({ addColorStop: () => undefined }),
        createRadialGradient: () => ({ addColorStop: () => undefined }),
        fillText: (text: string) => calls.push(`text:${text}`),
        moveTo: () => calls.push('move'),
        lineTo: () => calls.push('line'),
        fill: () => calls.push('fill'),
        stroke: () => calls.push('stroke'),
      } as Record<string, unknown>,
      {
        get(target, property) {
          if (property in target) return target[property as string];
          return () => undefined;
        },
        set(target, property, value) {
          target[property as string] = value;
          return true;
        },
      }
    ) as unknown as CanvasRenderingContext2D;
    const list: SlideDisplayList = {
      contractVersion: 1,
      width: 320,
      height: 180,
      background: { kind: 'solid', color: '#ffffff' },
      primitives: [
        {
          kind: 'shape',
          objectId: 1,
          shapeId: 'shape:1',
          name: 'Card',
          x: 20,
          y: 20,
          w: 280,
          h: 140,
          geometry: 'rect',
          path: [
            { type: 'move', x: 0, y: 0 },
            { type: 'line', x: 1, y: 0 },
            { type: 'line', x: 1, y: 1 },
            { type: 'close' },
          ],
          fill: { kind: 'solid', color: '#325ee6' },
          stroke: { color: '#10235b', width: 2 },
        },
        {
          kind: 'textBox',
          objectId: 1,
          shapeId: 'shape:1',
          storyId: 'story:1',
          x: 40,
          y: 50,
          w: 240,
          h: 80,
          anchor: 'top',
          paragraphs: [],
          lines: [
            {
              x: 40,
              y: 50,
              width: 60,
              height: 24,
              baseline: 68,
              start: 0,
              end: 5,
              caretStops: [
                { position: 0, x: 40 },
                { position: 5, x: 100 },
              ],
              runs: [
                {
                  text: 'Hello',
                  start: 0,
                  end: 5,
                  x: 40,
                  width: 60,
                  fontId: 1,
                  fontFamily: 'Liberation Sans',
                  fontSizePx: 20,
                  bold: false,
                  italic: false,
                  underline: false,
                  color: '#ffffff',
                  glyphs: [],
                },
              ],
            },
          ],
        },
      ],
    };

    await paintSlide(ctx, list, 2);
    expect(calls).toContain('move');
    expect(calls).toContain('line');
    expect(calls).toContain('fill');
    expect(calls).toContain('stroke');
    expect(calls).toContain('text:Hello');
  });

  test('strokes a gradient outline with a gradient sized to the shape box', async () => {
    const gradients: Array<{ args: number[]; stops: Array<[number, string]> }> = [];
    let strokeStyle: unknown;
    let fillStyle: unknown;
    const objects: unknown[] = [];
    const ctx = new Proxy(
      {
        createLinearGradient: (...args: number[]) => {
          const entry = { args, stops: [] as Array<[number, string]> };
          gradients.push(entry);
          const gradient = {
            addColorStop: (position: number, color: string) => entry.stops.push([position, color]),
          };
          objects.push(gradient);
          return gradient;
        },
      } as Record<string, unknown>,
      {
        get(target, property) {
          if (property in target) return target[property as string];
          return () => undefined;
        },
        set(target, property, value) {
          if (property === 'strokeStyle') strokeStyle = value;
          if (property === 'fillStyle') fillStyle = value;
          target[property as string] = value;
          return true;
        },
      }
    ) as unknown as CanvasRenderingContext2D;
    const list: SlideDisplayList = {
      contractVersion: 1,
      width: 320,
      height: 180,
      primitives: [
        {
          kind: 'shape',
          objectId: 1,
          name: 'Spoke',
          x: 20,
          y: 40,
          w: 200,
          h: 0,
          geometry: 'line',
          path: [
            { type: 'move', x: 0, y: 0 },
            { type: 'line', x: 1, y: 0 },
          ],
          stroke: {
            color: '#c00000',
            width: 3,
            paint: {
              kind: 'gradient',
              gradientType: 'linear',
              angleDeg: 0,
              stops: [
                { position: 0, color: '#c00000' },
                { position: 1, color: '#c2c2c2' },
              ],
            },
          },
        },
      ],
    };

    await paintSlide(ctx, list, 1);
    expect(gradients).toHaveLength(1);
    expect(gradients[0]?.args).toEqual([20, 40, 220, 40]);
    expect(gradients[0]?.stops).toEqual([
      [0, '#c00000'],
      [1, '#c2c2c2'],
    ]);
    expect(strokeStyle).toBe(objects[0]);
    const shape = list.primitives[0];
    if (shape?.kind !== 'shape' || !shape.stroke) throw new Error('shape');
    shape.stroke.tailEnd = { kind: 'triangle', width: 9, length: 9 };
    await paintSlide(ctx, list, 1);
    expect(fillStyle).toBe(objects[2]);
    expect(strokeStyle).toBe(objects[2]);
    list.primitives = [{
      kind: 'image', objectId: 2, name: 'Outline', x: 20, y: 40, w: 200, h: 0,
      stroke: shape.stroke,
    }];
    await paintSlide(ctx, list, 1);
    expect(strokeStyle).toBe(objects[3]);
    expect(gradients[3]?.args).toEqual([20, 40, 220, 40]);
  });

  test('paints chart parts clipped to the chart rectangle', async () => {
    const calls: string[] = [];
    const ctx = new Proxy(
      {
        clip: () => calls.push('clip'),
        fillText: (text: string) => calls.push(`text:${text}`),
        fill: () => calls.push('fill'),
      } as Record<string, unknown>,
      {
        get(target, property) {
          if (property in target) return target[property as string];
          return () => undefined;
        },
        set(target, property, value) {
          target[property as string] = value;
          return true;
        },
      }
    ) as unknown as CanvasRenderingContext2D;
    const list: SlideDisplayList = {
      contractVersion: 1,
      width: 320,
      height: 180,
      primitives: [
        {
          kind: 'chart',
          objectId: 4,
          shapeId: 'slide:0:1',
          name: 'Revenue chart',
          label: 'Revenue, column chart, 2 series, 3 categories',
          x: 10,
          y: 10,
          w: 300,
          h: 160,
          primitives: [
            {
              kind: 'shape',
              objectId: 4,
              name: '',
              x: 20,
              y: 20,
              w: 40,
              h: 100,
              geometry: 'rect',
              path: [
                { type: 'move', x: 0, y: 0 },
                { type: 'line', x: 1, y: 0 },
                { type: 'close' },
              ],
              fill: { kind: 'solid', color: '#6254e7' },
            },
            {
              kind: 'textBox',
              objectId: 4,
              x: 20,
              y: 130,
              w: 60,
              h: 14,
              anchor: 'top',
              paragraphs: [],
              lines: [
                {
                  x: 20,
                  y: 130,
                  width: 20,
                  height: 14,
                  baseline: 141,
                  start: 0,
                  end: 2,
                  caretStops: [],
                  runs: [
                    {
                      text: 'Q1',
                      start: 0,
                      end: 2,
                      x: 20,
                      width: 20,
                      fontId: 1,
                      fontFamily: 'Liberation Sans',
                      fontSizePx: 10,
                      bold: false,
                      italic: false,
                      underline: false,
                      color: '#222222',
                      glyphs: [],
                    },
                  ],
                },
              ],
            },
          ],
        },
      ],
    };

    await paintSlide(ctx, list, 1);
    expect(calls).toContain('clip');
    expect(calls).toContain('fill');
    expect(calls).toContain('text:Q1');
  });

  test('paints justified word starts at the engine caret positions', async () => {
    const calls: Array<{ text: string; x: number }> = [];
    const ctx = new Proxy(
      {
        fillText: (text: string, x: number) => calls.push({ text, x }),
      } as Record<string, unknown>,
      {
        get(target, property) {
          if (property in target) return target[property as string];
          return () => undefined;
        },
        set(target, property, value) {
          target[property as string] = value;
          return true;
        },
      }
    ) as unknown as CanvasRenderingContext2D;
    const caretStops = [
      { position: 0, x: 40 },
      { position: 1, x: 50 },
      { position: 2, x: 60 },
      { position: 3, x: 70 },
      { position: 4, x: 100 },
      { position: 5, x: 110 },
      { position: 6, x: 120 },
      { position: 7, x: 130 },
    ];
    const glyphs = [
      { glyphId: 1, cluster: 0, x: 40, advance: 10, xOffset: 0, yOffset: 68 },
      { glyphId: 2, cluster: 1, x: 50, advance: 10, xOffset: 0, yOffset: 68 },
      { glyphId: 3, cluster: 2, x: 60, advance: 10, xOffset: 0, yOffset: 68 },
      { glyphId: 4, cluster: 3, x: 70, advance: 5, xOffset: 0, yOffset: 68 },
      { glyphId: 5, cluster: 4, x: 100, advance: 10, xOffset: 0, yOffset: 68 },
      { glyphId: 6, cluster: 5, x: 110, advance: 10, xOffset: 0, yOffset: 68 },
      { glyphId: 7, cluster: 6, x: 120, advance: 10, xOffset: 0, yOffset: 68 },
    ];
    const list: SlideDisplayList = {
      contractVersion: 1,
      width: 320,
      height: 180,
      primitives: [
        {
          kind: 'textBox',
          objectId: 1,
          shapeId: 'shape:1',
          storyId: 'story:1',
          x: 40,
          y: 50,
          w: 240,
          h: 80,
          anchor: 'top',
          paragraphs: [],
          lines: [
            {
              x: 40,
              y: 50,
              width: 90,
              height: 24,
              baseline: 68,
              start: 0,
              end: 7,
              caretStops,
              runs: [
                {
                  text: 'one two',
                  start: 0,
                  end: 7,
                  x: 40,
                  width: 90,
                  fontId: 1,
                  fontFamily: 'Liberation Sans',
                  fontSizePx: 20,
                  bold: false,
                  italic: false,
                  underline: false,
                  color: '#ffffff',
                  glyphs,
                },
              ],
            },
          ],
        },
      ],
    };

    await paintSlide(ctx, list, 1);
    const painted = calls.find((call) => call.text === 'two');
    const engine = caretStops.find((stop) => stop.position === 4);
    expect(painted?.x).toBe(engine?.x);
    expect(calls).toEqual([
      { text: 'one ', x: 40 },
      { text: 'two', x: 100 },
    ]);
  });

  test('paints word starts at their layout positions without pen discontinuities', async () => {
    const text = 'We have considered';
    const xs = [40, 51, 59, 63, 73, 82, 91, 99, 103, 113, 123, 133, 143, 153, 163, 173, 183, 193];
    const run: PositionedTextRun = {
      text, start: 12, end: 12 + text.length, x: 40, width: 163, fontId: 1,
      fontFamily: 'Liberation Sans', fontSizePx: 20, bold: false, italic: false,
      underline: false, color: '#000000',
      glyphs: xs.map((x, index) => ({
        glyphId: index + 1, cluster: 12 + index, x,
        advance: (xs[index + 1] ?? 203) - x, xOffset: 0, yOffset: 68,
      })),
    };
    const { calls } = await paintPositionedRun(run);
    expect(calls).toEqual([
      { text: 'We ', x: 40 },
      { text: 'have ', x: 63 },
      { text: 'considered', x: 103 },
    ]);
  });

  test('paints Japanese characters at their layout positions without pen discontinuities', async () => {
    const text = 'データの利活用';
    const xs = [42, 61.5, 81, 100, 119.5, 139, 158];
    const run: PositionedTextRun = {
      text, start: 9, end: 9 + text.length, x: 40, width: 138, fontId: 1,
      fontFamily: 'sans-serif', fontSizePx: 20, bold: false, italic: false,
      underline: false, color: '#000000',
      glyphs: xs.map((x, index) => ({
        glyphId: index + 1, cluster: 9 + index, x,
        advance: (xs[index + 1] ?? 178) - x, xOffset: 0, yOffset: 68,
      })),
    };
    const { calls } = await paintPositionedRun(run);
    expect(calls).toEqual([
      { text: 'デ', x: 42 },
      { text: 'ー', x: 61.5 },
      { text: 'タ', x: 81 },
      { text: 'の', x: 100 },
      { text: '利', x: 119.5 },
      { text: '活', x: 139 },
      { text: '用', x: 158 },
    ]);
  });

  test('paints CJK ranges and supplementary ideographs at their layout positions', async () => {
    const characters = ['。', '㐀', '一', '가', '豈', '！', '\u{20000}', '\u{2ffff}'];
    let cluster = 5;
    const run: PositionedTextRun = {
      text: characters.join(''), start: 5, end: 15, x: 40, width: 160, fontId: 1,
      fontFamily: 'sans-serif', fontSizePx: 20, bold: false, italic: false,
      underline: false, color: '#000000',
      glyphs: characters.map((character, index) => {
        const glyph = {
          glyphId: index + 1, cluster, x: 40 + index * 20, advance: 20,
          xOffset: 0, yOffset: 68,
        };
        cluster += character.length;
        return glyph;
      }),
    };
    const { calls } = await paintPositionedRun(run);
    expect(calls).toEqual(characters.map((text, index) => ({ text, x: 40 + index * 20 })));
  });

  test('keeps Arabic RTL runs and tab-separated pieces whole', async () => {
    const run = syntheticPositionedRun('سلام عالم', [
      [8, 140], [7, 130], [6, 120], [5, 110], [4, 100],
      [3, 90], [2, 80], [1, 70], [0, 60],
    ]);
    expect((await paintPositionedRun(run)).calls).toEqual([{ text: 'سلام عالم', x: 60 }]);
    const pieces = syntheticPositionedRun('سلام\tعالم', [
      [8, 220], [7, 210], [6, 200], [5, 190], [3, 90], [2, 80], [1, 70], [0, 60],
    ]);
    expect((await paintPositionedRun(pieces)).calls).toEqual([
      { text: 'سلام', x: 60 }, { text: 'عالم', x: 190 },
    ]);
  });

  test('keeps Hebrew RTL runs and tab-separated pieces whole', async () => {
    const run = syntheticPositionedRun('שלום עולם', [
      [8, 140], [7, 130], [6, 120], [5, 110], [4, 100],
      [3, 90], [2, 80], [1, 70], [0, 60],
    ]);
    expect((await paintPositionedRun(run)).calls).toEqual([{ text: 'שלום עולם', x: 60 }]);
    const pieces = syntheticPositionedRun('שלום\tעולם', [
      [8, 220], [7, 210], [6, 200], [5, 190], [3, 90], [2, 80], [1, 70], [0, 60],
    ]);
    expect((await paintPositionedRun(pieces)).calls).toEqual([
      { text: 'שלום', x: 60 }, { text: 'עולם', x: 190 },
    ]);
  });

  test('keeps Devanagari conjuncts and vowel signs within their words', async () => {
    const run = syntheticPositionedRun('क्षमा क्षमा', [
      [0, 42, 17], [3, 59, 21], [5, 80, 5], [6, 91, 17], [9, 108, 18],
    ]);
    expect((await paintPositionedRun(run)).calls).toEqual([
      { text: 'क्षमा ', x: 42 }, { text: 'क्षमा', x: 91 },
    ]);
  });

  test('keeps a Thai run without spaces whole', async () => {
    const run = syntheticPositionedRun('ภาษาไทย', [
      [0, 42, 12], [1, 54, 13], [2, 67, 12], [3, 79, 11],
      [4, 90, 12], [5, 102, 13], [6, 115, 10],
    ]);
    expect((await paintPositionedRun(run)).calls).toEqual([{ text: 'ภาษาไทย', x: 42 }]);
  });

  test('keeps a separate combining acute cluster within its Latin word', async () => {
    const run = syntheticPositionedRun('cafe\u0301 noir', [
      [0, 42], [1, 52], [2, 62], [3, 72], [4, 78, 0], [5, 78, 5],
      [6, 95], [7, 105], [8, 115], [9, 125],
    ]);
    expect((await paintPositionedRun(run)).calls).toEqual([
      { text: 'cafe\u0301 ', x: 42 }, { text: 'noir', x: 95 },
    ]);
  });

  test('keeps a separate Japanese voiced mark cluster at its base glyph position', async () => {
    const run = syntheticPositionedRun('か\u3099', [[0, 42, 20], [1, 59, 0]]);
    expect((await paintPositionedRun(run)).calls).toEqual([{ text: 'か\u3099', x: 42 }]);
  });

  test('keeps an emoji ZWJ sequence after a space at its first glyph position', async () => {
    const run = syntheticPositionedRun('Hi \u{1f469}\u200d\u{1f4bb}', [
      [0, 42], [1, 52], [2, 62, 5], [3, 80, 20], [5, 101, 0], [6, 104, 20],
    ]);
    expect((await paintPositionedRun(run)).calls).toEqual([
      { text: 'Hi ', x: 42 }, { text: '\u{1f469}\u200d\u{1f4bb}', x: 80 },
    ]);
  });

  test('keeps Latin ligatures and kerning within a word at its layout start', async () => {
    const run = syntheticPositionedRun('AV office', [
      [0, 42, 9], [1, 51, 12], [2, 63, 5], [3, 80, 11],
      [4, 91, 20], [7, 111, 9], [8, 120, 10],
    ]);
    expect((await paintPositionedRun(run)).calls).toEqual([
      { text: 'AV ', x: 42 }, { text: 'office', x: 80 },
    ]);
  });

  test.each(['\u309a', '\u093e', '\u20dd', '\ufe0f', '\u{e0100}', '\u200c', '\u200d一'])(
    'keeps continuation %s attached across a space boundary',
    async (continuation) => {
      const text = `A ${continuation}`;
      const positions: Array<[number, number, number?]> = [[0, 42], [1, 52, 5], [2, 70, 0]];
      if (continuation === '\u200d一') positions.push([3, 80, 20]);
      const run = syntheticPositionedRun(text, positions);
      expect((await paintPositionedRun(run)).calls).toEqual([{ text, x: 42 }]);
    },
  );

  test('splits after a CJK character so the Latin or digits that follow keep their layout x', async () => {
    const run = syntheticPositionedRun('第1章', [[0, 40, 20], [1, 61], [2, 72, 20]]);
    expect((await paintPositionedRun(run)).calls).toEqual([
      { text: '第', x: 40 }, { text: '1', x: 61 }, { text: '章', x: 72 },
    ]);
  });

  test('starts a word after a no-break space at its layout x', async () => {
    const run = syntheticPositionedRun('100\u00a0km', [
      [0, 40], [1, 50], [2, 60], [3, 70], [4, 82], [5, 92],
    ]);
    expect((await paintPositionedRun(run)).calls).toEqual([
      { text: '100\u00a0', x: 40 }, { text: 'km', x: 82 },
    ]);
  });

  test('keeps right-to-left words laid out in a left-to-right line in one bidi chunk', async () => {
    const run = syntheticPositionedRun('שלום עולם', [
      [8, 40], [7, 50], [6, 60], [5, 70], [4, 80], [3, 90], [2, 100], [1, 110], [0, 120],
    ]);
    expect((await paintPositionedRun(run)).calls).toEqual([{ text: 'שלום עולם', x: 40 }]);
  });

  test('sets blanks and signs at the ends of a right-to-left piece where they are read', async () => {
    const fromTheRight = syntheticPositionedRun('שלום, ', [[0, 90], [1, 80], [2, 70], [3, 60], [4, 50], [5, 40]]);
    expect((await paintPositionedRun(fromTheRight)).calls).toEqual([{ text: '\u200fשלום, \u200f', x: 40 }]);
    const fromTheLeft = syntheticPositionedRun('שנת ', [[3, 40], [2, 50], [1, 60], [0, 70]]);
    expect((await paintPositionedRun(fromTheLeft)).calls).toEqual([{ text: '\u200fשנת \u200f', x: 40 }]);
  });

  test('detects a right-to-left run whose first cluster carries a combining mark', async () => {
    const run = syntheticPositionedRun('\u05d0\u05b8\u05d1', [[0, 60], [0, 60, 0], [2, 50]]);
    expect((await paintPositionedRun(run)).calls).toEqual([{ text: '\u05d0\u05b8\u05d1', x: 50 }]);
  });

  test('keeps a right-to-left run whole when its second cluster opens with a dots glyph', async () => {
    const run = syntheticPositionedRun('\u0648\u062a\u0645', [
      [0, 135, 11], [1, 135, 0], [1, 127, 8], [2, 114, 13],
    ]);
    expect((await paintPositionedRun(run)).calls).toEqual([{ text: '\u0648\u062a\u0645', x: 114 }]);
  });

  test('keeps a right-to-left run whole when its second cluster opens with a point', async () => {
    const run = syntheticPositionedRun('\u05d0\u05d1\u05b8\u05d2', [
      [0, 90], [1, 90, 0], [1, 80], [3, 70],
    ]);
    expect((await paintPositionedRun(run)).calls).toEqual([{ text: '\u05d0\u05d1\u05b8\u05d2', x: 70 }]);
  });

  test('reads a right-to-left run past a zero-width second cluster', async () => {
    const run = syntheticPositionedRun('בָ​אב', [
      [0, 90, 0], [0, 80], [2, 80, 0], [3, 70], [4, 60],
    ]);
    expect((await paintPositionedRun(run)).calls).toEqual([
      { text: 'בָ​אב', x: 60 },
    ]);
    const rounded = syntheticPositionedRun('בָ​אב', [
      [0, 57.912, 0], [0, 47.9119987487793], [2, 47.91200256347656, 0], [3, 37.912], [4, 27.912],
    ]);
    expect((await paintPositionedRun(rounded)).calls).toEqual([
      { text: 'בָ​אב', x: 27.912 },
    ]);
  });

  test('keeps a left-to-right run whose second cluster opens with a zero-width glyph', async () => {
    const run = syntheticPositionedRun('ab', [[0, 40], [1, 50, 0], [1, 50]]);
    run.width = 20;
    expect((await paintPositionedRun(run)).calls).toEqual([{ text: 'ab', x: 40 }]);
  });

  test('scales a word to the width the layout gave it when the browser draws it narrower', async () => {
    const calls: unknown[] = [];
    const state: Record<string, unknown> = {
      measureText: (text: string) => ({ width: text.length * 8 }),
      fillText: (text: string, x: number) => calls.push(['text', text, x]),
      translate: (x: number) => calls.push(['translate', x]),
      scale: (x: number, y: number) => calls.push(['scale', x, y]),
    };
    const run = syntheticPositionedRun('ab cd', [[0, 40], [1, 50], [2, 60], [3, 70], [4, 80]]);
    run.width = 50;
    await paintPositionedRun(run, state);
    expect(calls).toEqual([
      ['translate', 40], ['scale', 1.25, 1], ['text', 'ab ', 0],
      ['translate', 70], ['scale', 1.25, 1], ['text', 'cd', 0],
    ]);
  });

  test('draws a word unscaled when the browser width already matches the layout', async () => {
    const calls: unknown[] = [];
    const state: Record<string, unknown> = {
      measureText: (text: string) => ({ width: text.length * 10 }),
      fillText: (text: string, x: number) => calls.push(['text', text, x]),
      scale: () => calls.push(['scale']),
    };
    const run = syntheticPositionedRun('ab cd', [[0, 40], [1, 50], [2, 60], [3, 70], [4, 80]]);
    run.width = 50;
    await paintPositionedRun(run, state);
    expect(calls).toEqual([['text', 'ab ', 40], ['text', 'cd', 70]]);
  });

  test('positions proportional Japanese kana at table advances without scaling their outlines', async () => {
    for (const family of ['MS UI Gothic', 'MS PGothic', 'ＭＳ Ｐゴシック', 'MS PMincho', 'ＭＳ Ｐ明朝']) {
      const advance = family === 'MS UI Gothic' ? 13.056
        : family.includes('Mincho') || family.includes('明朝') ? 14.128 : 15.056;
      const run = syntheticPositionedRun('ああ中', [
        [0, 40, advance], [1, 40 + advance, advance], [2, 40 + 2 * advance, 16],
      ]);
      run.fontFamily = family;
      run.fontSizePx = 16;
      run.width = 2 * advance + 16;
      const { calls, scales } = await fittedPositionedRun(run, 16);
      expect(calls).toEqual([
        { text: 'あ', x: 40 }, { text: 'あ', x: 40 + advance }, { text: '中', x: 40 + 2 * advance },
      ]);
      expect(scales).toEqual([1, 1, 1]);
    }
  });

  test('paints named family width departures at each glyph position, fitted to the span up to the next', async () => {
    const text = 'Recommendation 6:';
    const run = syntheticPositionedRun(text, Array.from(text, (_, index) => [index, 40 + index * 9, 8]));
    run.fontFamily = 'Corbel';
    run.width = text.length * 9;
    const { calls, scales } = await fittedPositionedRun(run);
    const centered = (character: string) => character === ':';
    expect(calls).toEqual(Array.from(text, (text, index) => ({ text, x: 40 + index * 9 + (centered(text) ? 0.5 : 0) })));
    expect(scales).toEqual(Array.from(text, (text) => (centered(text) ? 1 : 9 / 8)));
  });

  test('splits named width runs only at pen departures and fits each piece within the stretch limits', async () => {
    const run = syntheticPositionedRun('ab cd', [
      [0, 40, 8], [1, 49, 8], [2, 58, 8], [3, 66, 8], [4, 75, 8],
    ]);
    const { calls, scales } = await fittedPositionedRun(run);
    expect(calls).toEqual([
      { text: 'a', x: 40 }, { text: 'b', x: 49 }, { text: ' c', x: 58 }, { text: 'd', x: 75 },
    ]);
    expect(scales).toEqual([9 / 8, 9 / 8, 17 / 16, 1]);
  });

  test('measures and paints a run laid out without kerning with kerning off, then restores it', async () => {
    const seen: string[] = [];
    const state: Record<string, unknown> = {
      fontKerning: 'normal',
      measureText: (text: string) => { seen.push(`measure:${String(state.fontKerning)}`); return { width: text.length * 8 }; },
      fillText: () => { seen.push(`fill:${String(state.fontKerning)}`); },
    };
    const run = syntheticPositionedRun('ab cd', [[0, 40, 8], [1, 49, 8], [2, 58, 8], [3, 66, 8], [4, 75, 8]]);
    run.kerning = false;
    await paintPositionedRun(run, state);
    expect(seen.some((entry) => entry.startsWith('measure:'))).toBe(true);
    expect(seen.some((entry) => entry.startsWith('fill:'))).toBe(true);
    expect(seen.every((entry) => entry.endsWith(':none'))).toBe(true);
    expect(state.fontKerning).toBe('normal');
  });

  test('keeps justified words unscaled at their glyph positions', async () => {
    const run = syntheticPositionedRun('ab cd ef ', [
      [0, 40, 8], [1, 48, 8], [2, 56, 8],
      [3, 70, 8], [4, 78, 8], [5, 86, 8],
      [6, 100, 8], [7, 108, 8], [8, 116, 8],
    ]);
    run.width = 84;
    const { calls, scales } = await fittedPositionedRun(run);
    expect(calls).toEqual([
      { text: 'ab ', x: 40 }, { text: 'cd ', x: 70 }, { text: 'ef ', x: 100 },
    ]);
    expect(scales).toHaveLength(3);
    for (const scale of scales) expect(scale).toBeCloseTo(1, 6);
  });

  test('paints a non-fitted run as before: a last 1 stretches and a squeezed word stays unscaled', async () => {
    const stretched = syntheticPositionedRun('ab 1', [
      [0, 40, 8], [1, 48, 8], [2, 56, 8], [3, 70, 8],
    ]);
    stretched.width = 40;
    expect(await fittedPositionedRun(stretched)).toEqual({
      calls: [{ text: 'ab ', x: 40 }, { text: '1', x: 70 }],
      scales: [1, 1.25],
    });
    const squeezed = syntheticPositionedRun('a\u6f22', [[0, 40, 4.8], [1, 44.8, 8]]);
    squeezed.width = 12.8;
    expect(await fittedPositionedRun(squeezed)).toEqual({
      calls: [{ text: 'a', x: 40 }, { text: '\u6f22', x: 44.8 }],
      scales: [1, 1],
    });
  });

  test('fits the last chunk to the run end', async () => {
    const run = syntheticPositionedRun('ab cd', [
      [0, 40, 8], [1, 48, 8], [2, 56, 8], [3, 64, 8], [4, 72, 8],
    ]);
    run.width = 42;
    const { calls, scales } = await fittedPositionedRun(run);
    expect(calls).toEqual([{ text: 'ab ', x: 40 }, { text: 'cd', x: 64 }]);
    expect(scales).toHaveLength(2);
    expect(scales[0]).toBeCloseTo(1, 6);
    expect(scales[1]).toBeCloseTo((run.x + run.width - 64) / 16, 6);
  });

  test('excludes trailing line whitespace when fitting the last chunk', async () => {
    const run = syntheticPositionedRun('ab ', [[0, 40, 8], [1, 48, 10], [2, 58, 8]]);
    run.width = 30;
    const { calls, scales } = await fittedPositionedRun(run);
    expect(calls).toEqual([{ text: 'ab ', x: 40 }]);
    expect(scales).toHaveLength(1);
    expect(scales[0]).toBeCloseTo(18 / 16, 6);
  });

  test.each([NaN, Infinity, 0, -1, 8])('falls back to advances for an invalid last pen span %s', async (width) => {
    const run = syntheticPositionedRun('ab', [[0, 40, 9], [1, 49, 7]]);
    run.width = width;
    const { calls, scales } = await fittedPositionedRun(run);
    expect(calls).toEqual([{ text: 'ab', x: 40 }]);
    expect(scales).toHaveLength(1);
    expect(scales[0]).toBeCloseTo(1, 6);
  });

  async function fittedPositionedRun(run: PositionedTextRun, naturalAdvance = 8) {
    const calls: Array<{ text: string; x: number }> = [];
    const scales: number[] = [];
    let x = 0;
    let scale = 1;
    const state: Record<string, unknown> = {
      measureText: (text: string) => ({ width: text.length * naturalAdvance }),
      translate: (value: number) => { x = value; },
      scale: (value: number) => { scale = value; },
      restore: () => { x = 0; scale = 1; },
      fillText: (text: string, value: number) => {
        calls.push({ text, x: x + value * scale });
        scales.push(scale);
      },
    };
    await paintPositionedRun(run, state);
    return { calls, scales };
  }

  function syntheticPositionedRun(
    text: string,
    positions: Array<[number, number, number?]>,
  ): PositionedTextRun {
    return {
      text, start: 0, end: text.length, x: 40, width: 240, fontId: 1,
      fontFamily: 'sans-serif', fontSizePx: 20, bold: false, italic: false,
      underline: false, color: '#000000',
      glyphs: positions.map(([cluster, x, advance = 10], index) => ({
        glyphId: index + 1, cluster, x, advance, xOffset: 0, yOffset: 68,
      })),
    };
  }

  test('sets geometric text rendering during a run and restores the previous value', async () => {
    const rendering: unknown[] = [];
    const state: Record<string, unknown> = {
      textRendering: 'optimizeSpeed',
      fillText: () => rendering.push(state.textRendering),
    };
    const run: PositionedTextRun = {
      text: 'plain text', start: 0, end: 10, x: 40, width: 100, fontId: 1,
      fontFamily: 'Liberation Sans', fontSizePx: 20, bold: false, italic: false,
      underline: false, color: '#000000', glyphs: [],
    };
    await paintPositionedRun(run, state);
    expect(rendering).toEqual(['geometricPrecision']);
    expect(state.textRendering).toBe('optimizeSpeed');
    delete state.textRendering;
    await paintPositionedRun(run, state);
    expect(rendering).toEqual(['geometricPrecision', undefined]);
    expect('textRendering' in state).toBe(false);
  });

  async function paintPositionedRun(run: PositionedTextRun, state?: Record<string, unknown>) {
    const calls: Array<{ text: string; x: number }> = [];
    const target: Record<string, unknown> = state ?? {
      fillText: (text: string, x: number) => calls.push({ text, x }),
    };
    const ctx = new Proxy(target, {
      get: (target, key) => target[key as string] ?? (() => undefined),
      set: (target, key, value) => { target[key as string] = value; return true; },
    }) as unknown as CanvasRenderingContext2D;
    await paintSlide(ctx, {
      contractVersion: 1, width: 320, height: 180,
      primitives: [{
        kind: 'textBox', objectId: 1, x: 40, y: 50, w: 240, h: 80,
        anchor: 'top', paragraphs: [], lines: [{
          x: 40, y: 50, width: run.width, height: 24, baseline: 68,
          start: run.start, end: run.end, caretStops: [], runs: [run],
        }],
      }],
    }, 1);
    return { calls };
  }

  test('paints a right-to-left run as one string from its left edge', async () => {
    const calls: Array<{ text: string; x: number }> = [];
    const ctx = new Proxy(
      { fillText: (text: string, x: number) => calls.push({ text, x }) } as Record<string, unknown>,
      {
        get: (target, property) => (property in target ? target[property as string] : () => undefined),
        set: (target, property, value) => {
          target[property as string] = value;
          return true;
        },
      }
    ) as unknown as CanvasRenderingContext2D;
    const glyphs = [0, 1, 2].map((cluster) => ({
      glyphId: cluster + 1,
      cluster,
      x: 60 - 10 * cluster,
      advance: 10,
      xOffset: 0,
      yOffset: 68,
    }));
    await paintSlide(
      ctx,
      {
        contractVersion: 1,
        width: 320,
        height: 180,
        primitives: [
          {
            kind: 'textBox', objectId: 1, shapeId: 'shape:1', storyId: 'story:1',
            x: 40, y: 50, w: 240, h: 80, anchor: 'top', paragraphs: [],
            lines: [
              {
                x: 40, y: 50, width: 30, height: 24, baseline: 68, start: 0, end: 3,
                caretStops: [],
                runs: [
                  {
                    text: '\u05d0\u05d1\u05d2', start: 0, end: 3, x: 40, width: 30, fontId: 1,
                    fontFamily: 'Liberation Sans', fontSizePx: 20, bold: false, italic: false,
                    underline: false, color: '#000000', glyphs,
                  },
                ],
              },
            ],
          },
        ],
      },
      1
    );
    expect(calls).toEqual([{ text: '\u05d0\u05d1\u05d2', x: 40 }]);
  });

  test('paints the text after a leading tab at its tab stop', async () => {
    const calls: Array<{ text: string; x: number }> = [];
    const ctx = new Proxy(
      { fillText: (text: string, x: number) => calls.push({ text, x }) } as Record<string, unknown>,
      {
        get: (target, property) => (property in target ? target[property as string] : () => undefined),
        set: (target, property, value) => {
          target[property as string] = value;
          return true;
        },
      }
    ) as unknown as CanvasRenderingContext2D;
    const glyph = (cluster: number, x: number) => ({
      glyphId: cluster + 1, cluster, x, advance: 10, xOffset: 0, yOffset: 68,
    });
    await paintSlide(
      ctx,
      {
        contractVersion: 1,
        width: 320,
        height: 180,
        primitives: [
          {
            kind: 'textBox', objectId: 1, shapeId: 'shape:1', storyId: 'story:1',
            x: 40, y: 50, w: 240, h: 80, anchor: 'top', paragraphs: [],
            lines: [
              {
                x: 40, y: 50, width: 140, height: 24, baseline: 68, start: 0, end: 3,
                caretStops: [],
                runs: [
                  {
                    text: '\tAB', start: 0, end: 3, x: 40, width: 140, fontId: 1,
                    fontFamily: 'Liberation Sans', fontSizePx: 20, bold: false, italic: false,
                    underline: false, color: '#000000',
                    glyphs: [glyph(1, 136), glyph(2, 146)],
                  },
                ],
              },
            ],
          },
        ],
      },
      1
    );
    expect(calls.find((call) => call.text === 'AB')).toEqual({ text: 'AB', x: 136 });
  });

  test('paints a lone letter after a leading tab at its tab stop', async () => {
    const calls: Array<{ text: string; x: number }> = [];
    const ctx = new Proxy(
      { fillText: (text: string, x: number) => calls.push({ text, x }) } as Record<string, unknown>,
      {
        get: (target, property) => (property in target ? target[property as string] : () => undefined),
        set: (target, property, value) => {
          target[property as string] = value;
          return true;
        },
      }
    ) as unknown as CanvasRenderingContext2D;
    await paintSlide(
      ctx,
      {
        contractVersion: 1,
        width: 320,
        height: 180,
        primitives: [
          {
            kind: 'textBox', objectId: 1, shapeId: 'shape:1', storyId: 'story:1',
            x: 40, y: 50, w: 240, h: 80, anchor: 'top', paragraphs: [],
            lines: [
              {
                x: 40, y: 50, width: 140, height: 24, baseline: 68, start: 0, end: 2,
                caretStops: [],
                runs: [
                  {
                    text: '\tA', start: 0, end: 2, x: 40, width: 106, fontId: 1,
                    fontFamily: 'Liberation Sans', fontSizePx: 20, bold: false, italic: false,
                    underline: false, color: '#000000',
                    glyphs: [{ glyphId: 2, cluster: 1, x: 136, advance: 10, xOffset: 0, yOffset: 68 }],
                  },
                ],
              },
            ],
          },
        ],
      },
      1
    );
    expect(calls.find((call) => call.text === 'A')).toEqual({ text: 'A', x: 136 });
  });

  test('paints each tab-separated piece of a right-to-left run at its own glyphs', async () => {
    const calls: Array<{ text: string; x: number }> = [];
    const ctx = new Proxy(
      { fillText: (text: string, x: number) => calls.push({ text, x }) } as Record<string, unknown>,
      {
        get: (target, property) => (property in target ? target[property as string] : () => undefined),
        set: (target, property, value) => {
          target[property as string] = value;
          return true;
        },
      }
    ) as unknown as CanvasRenderingContext2D;
    const glyph = (cluster: number, x: number) => ({
      glyphId: cluster + 1, cluster, x, advance: 10, xOffset: 0, yOffset: 68,
    });
    await paintSlide(
      ctx,
      {
        contractVersion: 1,
        width: 320,
        height: 180,
        primitives: [
          {
            kind: 'textBox', objectId: 1, shapeId: 'shape:1', storyId: 'story:1',
            x: 40, y: 50, w: 240, h: 80, anchor: 'top', paragraphs: [],
            lines: [
              {
                x: 40, y: 50, width: 120, height: 24, baseline: 68, start: 0, end: 5,
                caretStops: [],
                runs: [
                  {
                    text: '\u05d0\u05d1\t\u05d2\u05d3', start: 0, end: 5, x: 40, width: 120, fontId: 1,
                    fontFamily: 'Liberation Sans', fontSizePx: 20, bold: false, italic: false,
                    underline: false, color: '#000000',
                    glyphs: [glyph(0, 150), glyph(1, 140), glyph(3, 50), glyph(4, 40)],
                  },
                ],
              },
            ],
          },
        ],
      },
      1
    );
    expect(calls).toEqual([
      { text: '\u05d0\u05d1', x: 140 },
      { text: '\u05d2\u05d3', x: 40 },
    ]);
  });
});

type Call = [string, ...number[]];

function recordingContext(calls: Call[]): CanvasRenderingContext2D {
  const round = (value: number): number => Math.round(value * 1e6) / 1e6 || 0;
  const target: Record<string, unknown> = {};
  for (const name of ['beginPath', 'moveTo', 'lineTo', 'closePath', 'fill', 'stroke', 'ellipse', 'rotate']) {
    target[name] = (...args: unknown[]) =>
      calls.push([name, ...args.filter((arg): arg is number => typeof arg === 'number').map(round)]);
  }
  return new Proxy(target, {
    get(record, property) {
      if (property in record) return record[property as string];
      return () => undefined;
    },
    set(record, property, value) {
      record[property as string] = value;
      return true;
    },
  }) as unknown as CanvasRenderingContext2D;
}

async function paintLine(
  line: Pick<ShapePrimitive, 'x' | 'y' | 'w' | 'h' | 'path' | 'stroke' | 'transform'>
): Promise<Call[]> {
  const calls: Call[] = [];
  const list: SlideDisplayList = {
    contractVersion: 1,
    width: 640,
    height: 720,
    primitives: [{ kind: 'shape', objectId: 1, shapeId: 'shape:1', name: 'Line', geometry: 'line', ...line }],
  };
  await paintSlide(recordingContext(calls), list, 1);
  return calls;
}

function afterPathStroke(calls: Call[]): Call[] {
  return calls.slice(calls.findIndex(([name]) => name === 'stroke') + 1);
}

describe('PPTX canvas line ends', () => {
  const straight = {
    x: 10,
    y: 50,
    w: 100,
    h: 0,
    path: [
      { type: 'move' as const, x: 0, y: 0 },
      { type: 'line' as const, x: 1, y: 0 },
    ],
  };

  test('draws each kind at the head, sized by the end width and length', async () => {
    const marks: Record<string, Call[]> = {
      triangle: [
        ['beginPath'],
        ['moveTo', 10, 50],
        ['lineTo', 19, 47],
        ['lineTo', 19, 53],
        ['closePath'],
        ['fill'],
      ],
      stealth: [
        ['beginPath'],
        ['moveTo', 10, 50],
        ['lineTo', 19, 47],
        ['lineTo', 15.4, 50],
        ['lineTo', 19, 53],
        ['closePath'],
        ['fill'],
      ],
      arrow: [['beginPath'], ['moveTo', 19, 47], ['lineTo', 10, 50], ['lineTo', 19, 53], ['stroke']],
      diamond: [
        ['beginPath'],
        ['moveTo', 5.5, 50],
        ['lineTo', 10, 47],
        ['lineTo', 14.5, 50],
        ['lineTo', 10, 53],
        ['closePath'],
        ['fill'],
      ],
      oval: [['beginPath'], ['ellipse', 10, 50, 4.5, 3, 3.141593, 0, 6.283185], ['fill']],
    };
    for (const [kind, expected] of Object.entries(marks)) {
      const calls = await paintLine({
        ...straight,
        stroke: { color: '#ff0000', width: 2, headEnd: { kind, width: 6, length: 9 } },
      });
      expect(afterPathStroke(calls)).toEqual(expected);
    }
  });

  test('paints nothing for missing or unknown ends', async () => {
    const plain = await paintLine({ ...straight, stroke: { color: '#ff0000', width: 2 } });
    expect(afterPathStroke(plain)).toEqual([]);
    const unknown = await paintLine({
      ...straight,
      stroke: {
        color: '#ff0000',
        width: 2,
        headEnd: { kind: 'squiggle', width: 6, length: 9 },
        tailEnd: { kind: 'none', width: 6, length: 9 },
      },
    });
    expect(afterPathStroke(unknown)).toEqual([]);
  });

  test('orients both ends along a rotated diagonal line in its own frame', async () => {
    const calls = await paintLine({
      x: 0,
      y: 0,
      w: 30,
      h: 40,
      path: [
        { type: 'move', x: 0, y: 0 },
        { type: 'line', x: 1, y: 1 },
      ],
      transform: { rotationDeg: 30 },
      stroke: {
        color: '#ff0000',
        width: 2,
        headEnd: { kind: 'triangle', width: 10, length: 5 },
        tailEnd: { kind: 'triangle', width: 10, length: 5 },
      },
    });
    const rotation = calls.findIndex(([name]) => name === 'rotate');
    expect(calls[rotation]).toEqual(['rotate', 0.523599]);
    expect(rotation).toBeLessThan(calls.findIndex(([name]) => name === 'moveTo'));
    expect(afterPathStroke(calls)).toEqual([
      ['beginPath'],
      ['moveTo', 0, 0],
      ['lineTo', 7, 1],
      ['lineTo', -1, 7],
      ['closePath'],
      ['fill'],
      ['beginPath'],
      ['moveTo', 30, 40],
      ['lineTo', 23, 39],
      ['lineTo', 31, 33],
      ['closePath'],
      ['fill'],
    ]);
  });

  test('follows the first and last segments of a bent connector', async () => {
    const calls = await paintLine({
      x: 80,
      y: 480,
      w: 320,
      h: 160,
      path: [
        { type: 'move', x: 0, y: 0 },
        { type: 'line', x: 0.5, y: 0 },
        { type: 'line', x: 0.5, y: 1 },
        { type: 'line', x: 1, y: 1 },
      ],
      stroke: {
        color: '#ff0000',
        width: 2,
        headEnd: { kind: 'triangle', width: 8, length: 12 },
        tailEnd: { kind: 'triangle', width: 8, length: 12 },
      },
    });
    expect(afterPathStroke(calls)).toEqual([
      ['beginPath'],
      ['moveTo', 80, 480],
      ['lineTo', 92, 476],
      ['lineTo', 92, 484],
      ['closePath'],
      ['fill'],
      ['beginPath'],
      ['moveTo', 400, 640],
      ['lineTo', 388, 644],
      ['lineTo', 388, 636],
      ['closePath'],
      ['fill'],
    ]);
  });
  test('uses curve tangents and skips repeated endpoint coordinates', async () => {
    const paths: ShapePrimitive['path'][] = [
      [
        { type: 'move', x: 0, y: 0 },
        { type: 'quad', cpx: 0, cpy: 1, x: 1, y: 1 },
      ],
      [
        { type: 'move', x: 0, y: 0 },
        { type: 'cubic', cp1x: 0, cp1y: 1, cp2x: 0, cp2y: 1, x: 1, y: 1 },
      ],
      [
        { type: 'move', x: 0, y: 0 },
        { type: 'line', x: 0, y: 0 },
        { type: 'line', x: 0, y: 1 },
        { type: 'line', x: 1, y: 1 },
        { type: 'line', x: 1, y: 1 },
      ],
    ];
    for (const path of paths) {
      const calls = await paintLine({
        x: 10,
        y: 50,
        w: 100,
        h: 100,
        path,
        stroke: {
          color: '#ff0000',
          width: 2,
          headEnd: { kind: 'triangle', width: 8, length: 12 },
          tailEnd: { kind: 'triangle', width: 8, length: 12 },
        },
      });
      expect(afterPathStroke(calls)).toEqual([
        ['beginPath'],
        ['moveTo', 10, 50],
        ['lineTo', 14, 62],
        ['lineTo', 6, 62],
        ['closePath'],
        ['fill'],
        ['beginPath'],
        ['moveTo', 110, 150],
        ['lineTo', 98, 154],
        ['lineTo', 98, 146],
        ['closePath'],
        ['fill'],
      ]);
    }
  });

});

describe('PPTX picture cropping', () => {
  function harness() {
    const calls: string[] = [];
    const ctx = new Proxy(
      {
        drawImage: (...args: unknown[]) => calls.push(`draw:${args.slice(1).join(',')}`),
        translate: (...args: unknown[]) => calls.push(`translate:${args.join(',')}`),
        clip: () => calls.push('clip'),
        save: () => calls.push('save'),
        restore: () => calls.push('restore'),
        beginPath: () => calls.push('beginPath'),
        rect: (...args: unknown[]) => calls.push(`rect:${args.join(',')}`),
        moveTo: (...args: unknown[]) => calls.push(`move:${args.join(',')}`),
        lineTo: (...args: unknown[]) => calls.push(`line:${args.join(',')}`),
        bezierCurveTo: (...args: unknown[]) => calls.push(`cubic:${args.join(',')}`),
        closePath: () => calls.push('close'),
        stroke: () => calls.push('stroke'),
      } as Record<string, unknown>,
      {
        get(target, property) {
          if (property in target) return target[property as string];
          return () => undefined;
        },
        set(target, property, value) {
          target[property as string] = value;
          return true;
        },
      }
    ) as unknown as CanvasRenderingContext2D;
    return { calls, ctx };
  }

  function list(image: Record<string, unknown>): SlideDisplayList {
    return {
      contractVersion: 1,
      width: 320,
      height: 180,
      primitives: [
        {
          kind: 'image',
          objectId: 1,
          name: 'Screenshot',
          x: 10,
          y: 20,
          w: 200,
          h: 100,
          assetId: 'ppt/media/image1.png',
          ...image,
        },
      ],
    } as SlideDisplayList;
  }

  const source = { width: 400, height: 300 } as unknown as CanvasImageSource;

  const ellipse: GeometryPathCommand[] = [
    { type: 'move', x: 1, y: 0.5 },
    { type: 'cubic', cp1x: 1, cp1y: 0.75, cp2x: 0.75, cp2y: 1, x: 0.5, y: 1 },
    { type: 'cubic', cp1x: 0.25, cp1y: 1, cp2x: 0, cp2y: 0.75, x: 0, y: 0.5 },
    { type: 'cubic', cp1x: 0, cp1y: 0.25, cp2x: 0.25, cp2y: 0, x: 0.5, y: 0 },
    { type: 'cubic', cp1x: 0.75, cp1y: 0, cp2x: 1, cp2y: 0.25, x: 1, y: 0.5 },
    { type: 'close' },
  ];

  const ellipseOutline = [
    'beginPath',
    'move:210,70',
    'cubic:210,95,160,120,110,120',
    'cubic:60,120,10,95,10,70',
    'cubic:10,45,60,20,110,20',
    'cubic:160,20,210,45,210,70',
    'close',
  ];

  test('a cropped picture with its own outline is clipped and stroked along that outline', async () => {
    const { calls, ctx } = harness();
    await paintSlide(
      ctx,
      list({
        crop: { left: 0.25, top: 0.5, right: 0.25, bottom: 0.25 },
        path: ellipse,
        stroke: { color: '#ff00ff', width: 2 },
      }),
      1,
      1,
      { resolveImage: async () => source }
    );
    expect(calls).toEqual([
      'save',
      'save',
      'save',
      ...ellipseOutline,
      'clip',
      'draw:100,150,200,75,10,20,200,100',
      'restore',
      ...ellipseOutline,
      'stroke',
      'restore',
      'restore',
    ]);
  });

  test('an uncropped picture with its own outline still draws the whole source through it', async () => {
    const { calls, ctx } = harness();
    await paintSlide(ctx, list({ path: ellipse }), 1, 1, { resolveImage: async () => source });
    expect(calls).toEqual([
      'save',
      'save',
      'save',
      ...ellipseOutline,
      'clip',
      'draw:0,0,400,300,10,20,200,100',
      'restore',
      'restore',
      'restore',
    ]);
  });

  test('a picture without its own outline is stroked along its frame', async () => {
    const { calls, ctx } = harness();
    await paintSlide(ctx, list({ stroke: { color: '#10235b', width: 1 } }), 1, 1, {
      resolveImage: async () => source,
    });
    expect(calls).toEqual([
      'save',
      'save',
      'draw:0,0,400,300,10,20,200,100',
      'beginPath',
      'rect:10,20,200,100',
      'stroke',
      'restore',
      'restore',
    ]);
  });

  test('draws only the kept sub-rectangle, masked to the frame', async () => {
    const { calls, ctx } = harness();
    await paintSlide(ctx, list({ crop: { top: 0.1, bottom: 0.2 } }), 1, 1, {
      resolveImage: async () => source,
    });
    expect(calls).toContain('save');
    expect(calls).toContain('clip');
    expect(calls).toContain('restore');
    expect(calls).toContain('draw:0,30,400,210,10,20,200,100');
  });

  test('an outset picture keeps its mask, outline and transform in the original frame', async () => {
    const { calls, ctx } = harness();
    await paintSlide(ctx, list({
      destination: { x: 10, y: 60, w: 200, h: 60 },
      crop: { bottom: 0.4 },
      path: ellipse,
      stroke: { color: '#ff00ff', width: 2 },
      transform: { rotationDeg: 90, flipV: true },
    }), 1, 1, { resolveImage: async () => source });
    expect(calls).toContain('draw:0,0,400,180,10,60,200,60');
    expect(calls.filter((call) => call.startsWith('move:') || call.startsWith('cubic:')))
      .toEqual([...ellipseOutline, ...ellipseOutline].filter((call) => call.startsWith('move:') || call.startsWith('cubic:')));
    expect(calls).toContain('translate:110,70');
    expect(calls).toContain('translate:-110,-70');
  });

  test('an uncropped picture draws the whole source and needs no mask', async () => {
    const { calls, ctx } = harness();
    await paintSlide(ctx, list({}), 1, 1, { resolveImage: async () => source });
    expect(calls).toContain('draw:0,0,400,300,10,20,200,100');
    expect(calls).not.toContain('clip');
  });

  test('a picture the host cannot decode still leaves the rest of the slide painted', async () => {
    const { calls, ctx } = harness();
    const display = {
      contractVersion: 1,
      width: 320,
      height: 180,
      primitives: [
        {
          kind: 'image', objectId: 1, name: 'Metafile', x: 10, y: 20, w: 100, h: 50,
          assetId: 'ppt/media/image1.emf', stroke: { color: '#ff00ff', width: 2 },
        },
        {
          kind: 'image', objectId: 2, name: 'Screenshot', x: 10, y: 90, w: 200, h: 100,
          assetId: 'ppt/media/image2.png',
        },
      ],
    } as SlideDisplayList;
    const attempted: string[] = [];
    await paintSlide(ctx, display, 1, 1, {
      resolveImage: async (assetId) => {
        attempted.push(assetId);
        if (assetId.endsWith('.emf'))
          throw new Error('The source image could not be decoded.');
        return source;
      },
    });
    expect(attempted).toEqual(['ppt/media/image1.emf', 'ppt/media/image2.png']);
    expect(calls).toContain('draw:0,0,400,300,10,90,200,100');
    expect(calls.filter((call) => call.startsWith('draw:'))).toHaveLength(1);
    expect(calls).toContain('rect:10,20,100,50');
    expect(calls).toContain('stroke');
  });

  test('a two-contour mask keeps both contours, so a counter can be punched out', async () => {
    const { calls, ctx } = harness();
    const ring: GeometryPathCommand[] = [
      { type: 'move', x: 0, y: 0 },
      { type: 'line', x: 1, y: 0 },
      { type: 'line', x: 1, y: 1 },
      { type: 'line', x: 0, y: 1 },
      { type: 'close' },
      { type: 'move', x: 0.25, y: 0.25 },
      { type: 'line', x: 0.25, y: 0.75 },
      { type: 'line', x: 0.75, y: 0.75 },
      { type: 'line', x: 0.75, y: 0.25 },
      { type: 'close' },
    ];
    await paintSlide(ctx, list({ path: ring }), 1, 1, { resolveImage: async () => source });
    expect(calls).toEqual([
      'save',
      'save',
      'save',
      'beginPath',
      'move:10,20',
      'line:210,20',
      'line:210,120',
      'line:10,120',
      'close',
      'move:60,45',
      'line:60,95',
      'line:160,95',
      'line:160,45',
      'close',
      'clip',
      'draw:0,0,400,300,10,20,200,100',
      'restore',
      'restore',
      'restore',
    ]);
  });

  test('a crop that keeps nothing draws nothing', async () => {
    const { calls, ctx } = harness();
    await paintSlide(ctx, list({ crop: { left: 0.6, right: 0.6 } }), 1, 1, {
      resolveImage: async () => source,
    });
    expect(calls.some((call) => call.startsWith('draw:'))).toBe(false);
  });
});

describe('PPTX shape shadows', () => {
  function harness(supportsFilters = true) {
    const calls: string[] = [];
    const transforms: number[][] = [];
    const surfaces: number[][] = [];
    const makeContext = (name: string) => {
      const state: Record<string, unknown> = {
        canvas: { width: 480, height: 480 }, filter: supportsFilters ? 'none' : undefined,
        getTransform: () => ({ a: 3, b: 0, c: 0, d: 3, e: 0, f: 0 }),
        setTransform: (...matrix: number[]) => { if (name === 'mask') transforms.push(matrix); },
        fill: () => calls.push(`${name}:fill`),
        stroke: () => calls.push(`${name}:stroke`),
        fillRect: () => calls.push(`${name}:tint:${state.globalCompositeOperation}:${state.fillStyle}`),
        drawImage: (_image: unknown, x: number, y: number) => calls.push(state.shadowColor
          ? `${name}:native:${state.shadowColor},${state.shadowBlur},${state.shadowOffsetX},${state.shadowOffsetY}:${x},${y}`
          : `${name}:shadow:${state.filter}:${x},${y}`),
      };
      const filters: unknown[] = [];
      state.save = () => filters.push(state.filter);
      state.restore = () => { state.filter = filters.pop(); };
      return new Proxy(state, {
        get: (target, key) => target[key as string] ?? (() => undefined),
        set: (target, key, value) => { target[key as string] = value; return true; },
      }) as unknown as CanvasRenderingContext2D;
    };
    const previous = globalThis.OffscreenCanvas;
    Object.defineProperty(globalThis, 'OffscreenCanvas', { configurable: true, writable: true, value: class {
      constructor(public width: number, public height: number) { surfaces.push([width, height]); }
      getContext() { return makeContext('mask'); }
    } });
    return { calls, transforms, surfaces, ctx: makeContext('main'), restore: () => {
      Object.defineProperty(globalThis, 'OffscreenCanvas', { configurable: true, writable: true, value: previous });
    } };
  }

  function list(shadow: ShapePrimitive['shadow']): SlideDisplayList {
    return {
      contractVersion: 1, width: 160, height: 160,
      primitives: [{
        kind: 'shape', objectId: 1, name: 'card', x: 40, y: 40, w: 40, h: 40,
        geometry: 'rect', path: [
          { type: 'move', x: 0, y: 0 }, { type: 'line', x: 1, y: 0 },
          { type: 'line', x: 1, y: 1 }, { type: 'line', x: 0, y: 1 }, { type: 'close' },
        ],
        fill: { kind: 'solid', color: '#4472c480' },
        stroke: { color: '#10235b', width: 2 }, shadow,
      }],
    };
  }

  test('scaled shadows transform both axes and retain scaled outline margins', async () => {
    const { calls, transforms, surfaces, ctx, restore } = harness();
    try {
      await paintSlide(ctx, list({ color: '#00000066', scaleX: 2, scaleY: 0.5, dx: -40, dy: 80 }), 3, 1);
      expect(transforms[0]).toEqual([6, 0, 0, 1.5, -216, -36]);
      expect(surfaces).toEqual([[288, 108]]);
      expect(calls).toContain('main:shadow:blur(0px):96,276');
    } finally { restore(); }
  });

  test('shadow work shares a slide budget, skips before allocation, and resets for each paint', async () => {
    const { calls, surfaces, ctx, restore } = harness();
    try {
      const display = list({ color: '#00000066' });
      const shape = display.primitives[0] as ShapePrimitive;
      shape.stroke = undefined;
      const options = { maxShadowPixels: 120 * 120 };
      await paintSlide(ctx, display, 3, 1, options);
      await paintSlide(ctx, display, 3, 1, options);
      expect(surfaces).toHaveLength(2);
      const many = { ...display, primitives: Array.from({ length: 3 }, () => shape) };
      await expect(paintSlide(ctx, many, 3, 1, options)).resolves.toBeUndefined();
      expect(surfaces).toHaveLength(3);
      expect(calls.filter((call) => call === 'main:fill')).toHaveLength(5);
      const chart = { kind: 'chart', objectId: 9, x: 0, y: 0, w: 160, h: 160, primitives: [shape, shape] };
      await expect(paintSlide(ctx, { ...display, primitives: [chart] } as SlideDisplayList, 3, 1, options)).resolves.toBeUndefined();
      expect(surfaces).toHaveLength(4);
      expect(calls.filter((call) => call === 'main:fill')).toHaveLength(7);
      await expect(paintSlide(ctx, display, 3, 1, { maxShadowPixels: 120 * 120 - 1 })).resolves.toBeUndefined();
      expect(surfaces).toHaveLength(4);
      expect(calls.filter((call) => call === 'main:fill')).toHaveLength(8);
    } finally { restore(); }
  });

  test('a shadow combines fill and outline alpha and scales blur and offset to the device', async () => {
    const { calls, ctx, restore } = harness();
    try {
      await paintSlide(ctx, list({ color: '#00000066', blur: 8, dx: 6, dy: 6 }), 2, 1.5);
      expect(calls).toEqual([
        'mask:fill', 'mask:stroke', 'mask:tint:source-in:#00000066',
        'main:shadow:blur(12px):126,126', 'main:fill', 'main:stroke',
      ]);
      expect(ctx.filter).toBe('none');
    } finally { restore(); }
  });

  test('layered fills share one shadow mask and one budget charge', async () => {
    const { calls, surfaces, ctx, restore } = harness();
    try {
      const display = list({ color: '#00000066' });
      const shape = display.primitives[0] as ShapePrimitive;
      shape.stroke = undefined;
      shape.shadow!.paths = [
        { path: shape.path, fill: true }, { path: shape.path, fill: true },
      ];
      await paintSlide(ctx, display, 3, 1, { maxShadowPixels: 120 * 120 });
      expect(surfaces).toEqual([[120, 120]]);
      expect(calls).toEqual([
        'mask:fill', 'mask:fill', 'mask:tint:source-in:#00000066',
        'main:shadow:blur(0px):120,120', 'main:fill',
      ]);
    } finally { restore(); }
  });

  test('an empty first layer still casts the later open stroke shadow', async () => {
    const { calls, surfaces, ctx, restore } = harness();
    try {
      const display = list({ color: '#00000066' });
      const shape = display.primitives[0] as ShapePrimitive;
      shape.shadow!.paths = [{ path: shape.path.slice(0, 4), fill: false, stroke: shape.stroke }];
      shape.fill = undefined;
      shape.stroke = undefined;
      await paintSlide(ctx, display, 3, 1);
      expect(surfaces).toHaveLength(1);
      expect(calls).toEqual([
        'mask:stroke', 'mask:tint:source-in:#00000066', 'main:shadow:blur(0px):108,108',
      ]);
    } finally { restore(); }
  });

  test('picture layers combine bitmap alpha before tinting their shadow', async () => {
    const { calls, surfaces, ctx, restore } = harness();
    try {
      const shape = list(undefined).primitives[0] as ShapePrimitive;
      const display: SlideDisplayList = {
        contractVersion: 1, width: 160, height: 160,
        primitives: [{
          kind: 'image', objectId: 2, name: 'mark', x: 40, y: 40, w: 40, h: 40,
          assetId: 'mark', shadow: { color: '#00000066', paths: [
            { path: shape.path, fill: true }, { path: shape.path, fill: true },
          ] },
        }],
      };
      await paintSlide(ctx, display, 3, 1, {
        resolveImage: () => ({} as CanvasImageSource), maxShadowPixels: 120 * 120,
      });
      expect(surfaces).toEqual([[120, 120]]);
      expect(calls).toEqual([
        'mask:shadow:none:40,40', 'mask:shadow:none:40,40', 'mask:tint:source-in:#00000066',
        'main:shadow:blur(0px):120,120', 'main:shadow:none:40,40',
      ]);
    } finally { restore(); }
  });

  test('a context without filters paints one shadow from the combined source alpha', async () => {
    const { calls, ctx, restore } = harness(false);
    try {
      await paintSlide(ctx, list({ color: '#00000066', blur: 8, dx: 6, dy: 6 }), 2, 1.5);
      expect(calls).toEqual([
        'mask:fill', 'mask:stroke', 'main:native:#00000066,24,-355,18:481,108',
        'main:fill', 'main:stroke',
      ]);
    } finally { restore(); }
  });

  test('an unshadowed shape leaves the shadow state alone', async () => {
    const { calls, ctx, restore } = harness();
    try {
      await paintSlide(ctx, list(undefined), 1, 1);
      expect(calls).toEqual(['main:fill', 'main:stroke']);
    } finally { restore(); }
  });

  test('a picture casts its shadow from the bitmap it draws, not from its frame', async () => {
    const { calls, surfaces, ctx, restore } = harness();
    try {
      const display: SlideDisplayList = {
        contractVersion: 1, width: 160, height: 160,
        primitives: [{
          kind: 'image', objectId: 2, name: 'mark', x: 40, y: 40, w: 40, h: 40,
          assetId: 'mark', shadow: { color: '#00000066', blur: 8, dx: 6, dy: 6 },
        }],
      };
      await paintSlide(ctx, display, 2, 1.5, { resolveImage: () => ({} as CanvasImageSource) });
      expect(surfaces).toEqual([[120, 120]]);
      expect(calls).toEqual([
        'mask:shadow:none:40,40', 'mask:tint:source-in:#00000066',
        'main:shadow:blur(12px):138,138', 'main:shadow:none:40,40',
      ]);
    } finally { restore(); }
  });

  test('an unresolved picture casts nothing', async () => {
    const { calls, ctx, restore } = harness();
    try {
      const display: SlideDisplayList = {
        contractVersion: 1, width: 160, height: 160,
        primitives: [{
          kind: 'image', objectId: 2, name: 'mark', x: 40, y: 40, w: 40, h: 40,
          assetId: 'mark', shadow: { color: '#00000066', blur: 8, dx: 6, dy: 6 },
        }],
      };
      await paintSlide(ctx, display, 2, 1.5, { resolveImage: () => null });
      expect(calls).toEqual([]);
    } finally { restore(); }
  });

  test('picture shadows draw from the same slide budget as shape shadows', async () => {
    const { calls, surfaces, ctx, restore } = harness();
    try {
      const picture = {
        kind: 'image', objectId: 2, name: 'mark', x: 40, y: 40, w: 40, h: 40,
        assetId: 'mark', shadow: { color: '#00000066' },
      };
      const display = { contractVersion: 1, width: 160, height: 160, primitives: [picture] } as SlideDisplayList;
      const options = { resolveImage: () => ({} as CanvasImageSource), maxShadowPixels: 120 * 120 };
      await paintSlide(ctx, display, 3, 1, options);
      expect(surfaces).toEqual([[120, 120]]);
      const many = { ...display, primitives: Array.from({ length: 3 }, () => picture) } as SlideDisplayList;
      await expect(paintSlide(ctx, many, 3, 1, options)).resolves.toBeUndefined();
      expect(surfaces).toHaveLength(2);
      expect(calls.filter((call) => call === 'main:shadow:none:40,40')).toHaveLength(4);
      await expect(
        paintSlide(ctx, display, 3, 1, { ...options, maxShadowPixels: 120 * 120 - 1 })
      ).resolves.toBeUndefined();
      expect(surfaces).toHaveLength(2);
      expect(calls.filter((call) => call === 'main:shadow:none:40,40')).toHaveLength(5);
    } finally { restore(); }
  });

  test('an unfilled outline casts a shadow even at zero blur and offset', async () => {
    const { calls, ctx, restore } = harness();
    try {
      const display = list({ color: '#00000066' });
      (display.primitives[0] as ShapePrimitive).fill = undefined;
      await paintSlide(ctx, display, 2, 1.5);
      expect(calls).toEqual([
        'mask:stroke', 'mask:tint:source-in:#00000066',
        'main:shadow:blur(0px):108,108', 'main:stroke',
      ]);
    } finally { restore(); }
  });
});

describe('blip colour effects', () => {
  test('biLevel thresholds on Rec. 601 luma and leaves alpha alone', () => {
    const data = new Uint8ClampedArray([0x03, 0xa7, 0xdf, 0x80]);
    applyImageEffects(data, [{ kind: 'biLevel', threshold: 0.5 }]);
    expect([...data]).toEqual([0, 0, 0, 0x80]);

    const light = new Uint8ClampedArray([0x03, 0xa7, 0xdf, 0xff]);
    applyImageEffects(light, [{ kind: 'biLevel', threshold: 0.25 }]);
    expect([...light]).toEqual([255, 255, 255, 0xff]);
  });

  test('duotone interpolates between the two colours by luma', () => {
    const data = new Uint8ClampedArray([0, 0, 0, 0xff, 255, 255, 255, 0xff]);
    applyImageEffects(data, [{ kind: 'duotone', shadow: '#737373ff', highlight: '#ffffffff' }]);
    expect([...data]).toEqual([0x73, 0x73, 0x73, 0xff, 255, 255, 255, 0xff]);
  });

  test('lum maps each channel through the reference ramp', () => {
    const cases: [number[], ImageEffect, number[]][] = [
      [[0, 3, 64, 128], { kind: 'luminance', brightness: 0.7, contrast: -0.7 }, [205, 206, 225, 128]],
      [[167, 223, 255, 64], { kind: 'luminance', brightness: 0.7, contrast: -0.7 }, [255, 255, 255, 64]],
      [[0, 3, 167, 255], { kind: 'luminance', brightness: 0, contrast: -0.5 }, [64, 65, 148, 255]],
      [[0, 3, 167, 255], { kind: 'luminance', brightness: 0.03, contrast: 0.77 }, [0, 0, 255, 255]],
      [[0, 127, 128, 255], { kind: 'luminance', brightness: 0, contrast: 1 }, [0, 0, 128, 255]],
      [[0, 127, 255, 255], { kind: 'luminance', brightness: 0, contrast: -1 }, [127, 128, 129, 255]],
      [[0, 127, 255, 255], { kind: 'luminance', brightness: 1, contrast: 0 }, [255, 255, 255, 255]],
      [[0, 127, 255, 255], { kind: 'luminance', brightness: -1, contrast: -1 }, [0, 0, 0, 255]],
      [[3, 167, 223, 128], { kind: 'luminance', brightness: 0, contrast: 0 }, [3, 167, 223, 128]],
    ];
    for (const [source, effect, expected] of cases) {
      const data = new Uint8ClampedArray(source);
      applyImageEffects(data, [effect]);
      expect([...data]).toEqual(expected);
    }
  });

  test('effects apply in list order', () => {
    const ordered: ImageEffect[] = [
      { kind: 'colorChange', from: '#ffffffff', to: '#ffffff00' },
      { kind: 'duotone', shadow: '#000000ff', highlight: '#ff0000ff' },
    ];
    const data = new Uint8ClampedArray([255, 255, 255, 0xff]);
    applyImageEffects(data, ordered);
    expect(data[3]).toBe(0);

    const reversed = new Uint8ClampedArray([255, 255, 255, 0xff]);
    applyImageEffects(reversed, [...ordered].reverse());
    expect(reversed[3]).toBe(0xff);
  });
});

test('colour changes respect useA and preserve transparent and antialiased pixels', () => {
  for (const useAlpha of [undefined, true, false]) {
    const data = new Uint8ClampedArray([
      255, 255, 255, 255, 255, 255, 255, 128, 255, 255, 255, 0, 255, 254, 255, 255,
    ]);
    applyImageEffects(data, [{ kind: 'colorChange', from: '#ffffffff', to: '#ff000000', useAlpha }]);
    expect([...data]).toEqual(useAlpha === false
      ? [255, 0, 0, 255, 255, 0, 0, 128, 255, 0, 0, 0, 255, 254, 255, 255]
      : [255, 0, 0, 0, 255, 255, 255, 128, 255, 255, 255, 0, 255, 254, 255, 255]);
  }
  const data = new Uint8ClampedArray([3, 167, 223, 128]);
  applyImageEffects(data, [{ kind: 'grayscale' }]);
  expect([...data]).toEqual([124, 124, 124, 128]);
});

test('a duotone endpoint modulates alpha instead of replacing it', () => {
  const data = new Uint8ClampedArray([255, 255, 255, 200, 0, 0, 0, 0]);
  applyImageEffects(data, [{ kind: 'duotone', shadow: '#000000ff', highlight: '#ffffff80' }]);
  // The white pixel takes half the highlight's alpha; the transparent one stays transparent.
  expect([...data]).toEqual([255, 255, 255, 100, 0, 0, 0, 0]);

  const opaque = new Uint8ClampedArray([255, 255, 255, 200]);
  applyImageEffects(opaque, [{ kind: 'duotone', shadow: '#000000', highlight: '#ffffff' }]);
  expect([...opaque]).toEqual([255, 255, 255, 200]);
});

test('picture effects reach canvas before cropping without changing the shared source', async () => {
  const original = globalThis.OffscreenCanvas;
  try {
    for (const failure of [null, 'read', 'context'] as const) {
      // A source of its own per case: a recoloured bitmap is cached against the source it
      // came from, so sharing one here would answer the later cases from the first.
      const source = { width: 4, height: 1, pixels: new Uint8ClampedArray([3, 167, 223, 128]) };
      class Surface {
        pixels = new Uint8ClampedArray();
        constructor(public width: number, public height: number) {}
        getContext() {
          if (failure === 'context') throw new Error('context unavailable');
          return {
            drawImage: () => { this.pixels = source.pixels.slice(); },
            getImageData: () => {
              if (failure === 'read') throw new Error('tainted');
              return { data: this.pixels };
            },
            putImageData: () => {},
          };
        }
      }
      globalThis.OffscreenCanvas = Surface as unknown as typeof OffscreenCanvas;
      const draws: unknown[][] = [];
      const ctx = new Proxy({} as CanvasRenderingContext2D, {
        get: (_, key) => key === 'drawImage' ? (...args: unknown[]) => draws.push(args) : () => {},
        set: () => true,
      });
      await paintSlide(ctx, {
        contractVersion: 1,
        width: 100,
        height: 100,
        primitives: [
          { kind: 'image', objectId: 1, name: 'Effect', x: 10, y: 20, w: 40, h: 10,
            assetId: 'image', crop: { left: 0.25 }, effects: [{ kind: 'biLevel', threshold: 0.25 }] },
          { kind: 'image', objectId: 2, name: 'Control', x: 10, y: 40, w: 40, h: 10, assetId: 'image' },
        ],
      }, 1, 1, { resolveImage: async () => source as unknown as CanvasImageSource });
      expect(draws).toHaveLength(2);
      expect(draws[0].slice(1)).toEqual([1, 0, 3, 1, 10, 20, 40, 10]);
      expect([...(draws[0][0] as typeof source).pixels]).toEqual(
        failure ? [3, 167, 223, 128] : [255, 255, 255, 128]
      );
      expect(draws[1][0]).toBe(source);
      expect([...source.pixels]).toEqual([3, 167, 223, 128]);
    }
  } finally {
    if (original === undefined) Reflect.deleteProperty(globalThis, 'OffscreenCanvas');
    else globalThis.OffscreenCanvas = original;
  }
});

/** Installs a fake OffscreenCanvas that records each surface's size and does no pixel work. */
async function withSurfaces(
  run: (surfaces: { width: number; height: number }[]) => Promise<void>
): Promise<void> {
  const original = globalThis.OffscreenCanvas;
  const surfaces: { width: number; height: number }[] = [];
  class Surface {
    constructor(public width: number, public height: number) {
      surfaces.push({ width, height });
    }
    getContext() {
      return {
        drawImage: () => {},
        getImageData: () => ({ data: new Uint8ClampedArray(4) }),
        putImageData: () => {},
      };
    }
  }
  globalThis.OffscreenCanvas = Surface as unknown as typeof OffscreenCanvas;
  try {
    await run(surfaces);
  } finally {
    if (original === undefined) Reflect.deleteProperty(globalThis, 'OffscreenCanvas');
    else globalThis.OffscreenCanvas = original;
  }
}

/** Paints one picture with `effects` from `source` and returns the canvas's drawImage calls. */
async function paintEffect(source: object, effects: ImageEffect[]): Promise<unknown[][]> {
  const draws: unknown[][] = [];
  const ctx = new Proxy({} as CanvasRenderingContext2D, {
    get: (_, key) => key === 'drawImage' ? (...args: unknown[]) => draws.push(args) : () => {},
    set: () => true,
  });
  await paintSlide(ctx, {
    contractVersion: 1,
    width: 100,
    height: 100,
    primitives: [
      { kind: 'image', objectId: 1, name: 'Effect', x: 10, y: 20, w: 40, h: 10, assetId: 'image', effects },
    ],
  }, 1, 1, { resolveImage: async () => source as unknown as CanvasImageSource });
  return draws;
}

test('a recolouring is reused for the same source and effects and redone for another list', async () => {
  await withSurfaces(async (surfaces) => {
    const source = { width: 4, height: 1 };
    const biLevel: ImageEffect[] = [{ kind: 'biLevel', threshold: 0.25 }];
    const first = await paintEffect(source, biLevel);
    const second = await paintEffect(source, biLevel);
    expect(surfaces).toHaveLength(1);
    expect(first[0][0]).not.toBe(source);
    expect(second[0][0]).toBe(first[0][0]);
    await paintEffect(source, [{ kind: 'grayscale' }]);
    expect(surfaces).toHaveLength(2);
    await paintEffect({ width: 4, height: 1 }, biLevel);
    expect(surfaces).toHaveLength(3);
  });
});

test('an oversized bitmap is recoloured within the pixel cap and drawn back at picture size', async () => {
  await withSurfaces(async (surfaces) => {
    const draws = await paintEffect({ width: 8192, height: 8192 }, [{ kind: 'grayscale' }]);
    expect(surfaces).toEqual([{ width: 5792, height: 5792 }]);
    expect(draws[0].slice(1)).toEqual([0, 0, 5792, 5792, 10, 20, 40, 10]);
    await paintEffect({ width: 8192, height: 4096 }, [{ kind: 'grayscale' }]);
    expect(surfaces[1]).toEqual({ width: 8192, height: 4096 });
  });
});

test('a video frame is recoloured on every paint rather than kept', async () => {
  await withSurfaces(async (surfaces) => {
    const video = { videoWidth: 4, videoHeight: 1 };
    const first = await paintEffect(video, [{ kind: 'grayscale' }]);
    const second = await paintEffect(video, [{ kind: 'grayscale' }]);
    expect(surfaces).toEqual([{ width: 4, height: 1 }, { width: 4, height: 1 }]);
    expect(first[0][0]).not.toBe(video);
    expect(second[0][0]).not.toBe(first[0][0]);
  });
});

test('retained recolourings stay within the pixel budget, dropping the least recently used', async () => {
  await withSurfaces(async (surfaces) => {
    const effects: ImageEffect[] = [{ kind: 'grayscale' }];
    const a = { width: 8192, height: 4096 };
    const b = { width: 8192, height: 4096 };
    const c = { width: 8192, height: 4096 };
    for (const source of [a, b, c]) await paintEffect(source, effects);
    expect(surfaces).toHaveLength(3);
    await paintEffect(b, effects);
    expect(surfaces).toHaveLength(3);
    await paintEffect(a, effects);
    expect(surfaces).toHaveLength(4);
    await paintEffect(b, effects);
    expect(surfaces).toHaveLength(4);
    await paintEffect(c, effects);
    expect(surfaces).toHaveLength(5);
  });
});

describe('PPTX text overflow', () => {
  function harness() {
    const calls: string[] = [];
    const ctx = new Proxy(
      {
        clip: () => calls.push('clip'),
        fillText: (t: string) => calls.push(`text:${t}`),
        rect: () => calls.push('rect'),
      } as Record<string, unknown>,
      {
        get(target, property) {
          if (property in target) return target[property as string];
          return () => undefined;
        },
        set(target, property, value) {
          target[property as string] = value;
          return true;
        },
      }
    ) as unknown as CanvasRenderingContext2D;
    return { calls, ctx };
  }

  function list(overflow: boolean): SlideDisplayList {
    return {
      contractVersion: 1,
      width: 320,
      height: 180,
      primitives: [
        {
          kind: 'textBox',
          objectId: 1,
          x: 10,
          y: 10,
          w: 100,
          h: 20,
          anchor: 'top',
          paragraphs: [],
          overflow,
          lines: [
            {
              x: 10,
              y: 10,
              width: 100,
              height: 40,
              baseline: 30,
              start: 0,
              end: 5,
              caretStops: [],
              runs: [
                {
                  text: 'spill',
                  start: 0,
                  end: 5,
                  x: 10,
                  width: 100,
                  fontId: 0,
                  fontFamily: 'Arial',
                  fontSizePx: 40,
                  bold: false,
                  italic: false,
                  underline: false,
                  color: '#000000',
                  glyphs: [],
                },
              ],
            },
          ],
        },
      ],
    } as unknown as SlideDisplayList;
  }

  test('text taller than its box is not clipped to it', async () => {
    const { calls, ctx } = harness();
    await paintSlide(ctx, list(true), 1, 1, {});
    expect(calls).not.toContain('clip');
    expect(calls).toContain('text:spill');
  });

  test('text that fits is still clipped to its box', async () => {
    const { calls, ctx } = harness();
    await paintSlide(ctx, list(false), 1, 1, {});
    expect(calls).toContain('clip');
  });
});

test('paints script glyphs and underlines at their shifted baselines', async () => {
  const text: [string, number][] = [];
  const underlines: number[] = [];
  const ctx = new Proxy({
    fillText: (value: string, _x: number, y: number) => text.push([value, y]),
    fillRect: (_x: number, y: number) => underlines.push(y),
  } as Record<string, unknown>, {
    get: (target, key) => target[key as string] ?? (() => undefined),
    set: (target, key, value) => { target[key as string] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  const list: SlideDisplayList = {
    contractVersion: 1, width: 200, height: 100,
    primitives: [{
      kind: 'textBox', objectId: 1, x: 0, y: 0, w: 200, h: 100,
      anchor: 'top', paragraphs: [], lines: [{
        x: 10, y: 20, width: 60, height: 50, baseline: 50, start: 0, end: 3,
        caretStops: [], runs: [6, -5, undefined].map((offset, i) => ({
          text: ['up', 'down', 'base'][i], start: i, end: i + 1, x: 10 + i * 20, width: 20,
          fontId: 1, fontFamily: 'Arial', fontSizePx: 10, bold: false, italic: false,
          underline: true, color: '#475467', baselineOffsetPx: offset, glyphs: [],
        })),
      }],
    }],
  };
  await paintSlide(ctx, list, 1);
  expect(text).toEqual([['up', 44], ['down', 55], ['base', 50]]);
  expect(underlines).toHaveLength(3);
  [44.8, 55.8, 50.8].forEach((y, i) => expect(underlines[i]).toBeCloseTo(y));
});

test('clips metafile paths before filling their even-odd holes', async () => {
  const calls: string[] = [];
  const ctx = new Proxy({
    clip: () => calls.push('clip'),
    fill: (rule: string) => calls.push(`fill:${rule}`),
  } as Record<string, unknown>, {
    get: (target, key) => target[key as string] ?? (() => undefined),
    set: (target, key, value) => { target[key as string] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  await paintSlide(ctx, {
    contractVersion: 1, width: 100, height: 100,
    primitives: [{
      kind: 'shape', objectId: 1, name: 'Metafile', geometry: 'custom',
      x: 10, y: 10, w: 80, h: 80, path: [], clip: [], evenOdd: true,
      fill: { kind: 'solid', color: '#ff0000' },
    }, {
      kind: 'shape', objectId: 2, name: 'Ordinary', geometry: 'rect',
      x: 10, y: 10, w: 80, h: 80, path: [],
      fill: { kind: 'solid', color: '#0000ff' },
    }],
  });
  expect(calls).toEqual(['clip', 'fill:evenodd', 'fill:nonzero']);
});
  test('sets the run letter spacing while painting a tracked run', async () => {
    const calls: string[] = [];
    const state: Record<string, unknown> = {
      fillText: (text: string) => calls.push(`text:${text}@${state.letterSpacing}`),
    };
    const ctx = new Proxy(state, {
      get(target, property) {
        if (property in target) return target[property as string];
        return () => undefined;
      },
      set(target, property, value) {
        target[property as string] = value;
        return true;
      },
    }) as unknown as CanvasRenderingContext2D;
    const run = {
      text: 'WIDE',
      start: 0,
      end: 4,
      x: 10,
      width: 80,
      fontId: 1,
      fontFamily: 'Liberation Sans',
      fontSizePx: 20,
      bold: false,
      italic: false,
      underline: false,
      color: '#101828',
      glyphs: [],
    };
    const list: SlideDisplayList = {
      contractVersion: 1,
      width: 320,
      height: 180,
      primitives: [
        {
          kind: 'textBox',
          objectId: 1,
          shapeId: 'shape:1',
          x: 0,
          y: 0,
          w: 320,
          h: 180,
          anchor: 'top',
          paragraphs: [],
          lines: [
            {
              x: 10,
              y: 10,
              width: 80,
              height: 24,
              baseline: 30,
              start: 0,
              end: 4,
              caretStops: [],
              runs: [
                {
                  ...run, text: 'WIDE TEXT', end: 9, letterSpacingPx: 8,
                  glyphs: Array.from({ length: 9 }, (_, cluster) => ({
                    glyphId: cluster + 1, cluster, x: 10 + cluster * 18, advance: 18,
                    xOffset: 0, yOffset: 30,
                  })),
                },
                { ...run, text: 'PLAIN', start: 9, end: 14, letterSpacingPx: 0 },
              ],
            },
          ],
        },
      ],
    };

    await paintSlide(ctx, list, 1);
    expect(calls).toEqual(['text:WIDE @8px', 'text:TEXT@8px', 'text:PLAIN@0px']);
    calls.length = 0;
    state.fillText = (text: string, x: number) => calls.push(`text:${text}@${x}`);
    const box = list.primitives[0] as TextBoxPrimitive;
    box.lines[0].runs = [{
      ...run,
      text: 'Á B',
      end: 4,
      letterSpacingPx: 8,
      glyphs: [
        { glyphId: 1, cluster: 0, x: 10, advance: 10, xOffset: 0, yOffset: 30 },
        { glyphId: 2, cluster: 2, x: 28, advance: 5, xOffset: 0, yOffset: 30 },
        { glyphId: 3, cluster: 3, x: 49, advance: 10, xOffset: 0, yOffset: 30 },
      ],
    }];
    await paintSlide(ctx, list, 1);
    expect(calls).toEqual(['text:Á@10', 'text: @28', 'text:B@49']);
  });

describe('PPTX table container', () => {
  const RECT: GeometryPathCommand[] = [
    { type: 'move', x: 0, y: 0 },
    { type: 'line', x: 1, y: 0 },
    { type: 'line', x: 1, y: 1 },
    { type: 'line', x: 0, y: 1 },
    { type: 'close' },
  ];

  const CELLS: Array<[number, number, string]> = [
    [20, 20, '#1f3864'],
    [90, 20, '#1f3864'],
    [20, 60, '#e8eef7'],
    [90, 60, '#ffffff'],
  ];

  const LABELS: Array<[number, number, string]> = [
    [26, 26, 'Q1'],
    [96, 26, 'Q2'],
    [26, 66, '12'],
    [96, 66, '34'],
  ];

  function cell(x: number, y: number, color: string): SlidePrimitive {
    return {
      kind: 'shape',
      objectId: 1,
      name: 'rect',
      x,
      y,
      w: 70,
      h: 40,
      geometry: 'rect',
      path: RECT,
      fill: { kind: 'solid', color },
    } as SlidePrimitive;
  }

  function border(x: number, y: number): SlidePrimitive {
    return {
      kind: 'shape',
      objectId: 1,
      name: 'rect',
      x,
      y,
      w: 70,
      h: 40,
      geometry: 'rect',
      path: RECT,
      stroke: { color: '#9aa7bd', width: 1 },
    } as SlidePrimitive;
  }

  function label(x: number, y: number, text: string): SlidePrimitive {
    return {
      kind: 'textBox',
      objectId: 2,
      x,
      y,
      w: 60,
      h: 24,
      anchor: 'top',
      paragraphs: [],
      lines: [
        {
          x,
          y,
          width: 40,
          height: 14,
          baseline: y + 12,
          start: 0,
          end: text.length,
          caretStops: [],
          runs: [
            {
              text,
              start: 0,
              end: text.length,
              x,
              width: 40,
              fontId: 1,
              fontFamily: 'Carlito',
              fontSizePx: 12,
              bold: false,
              italic: false,
              underline: false,
              color: '#1b2733',
              glyphs: [],
            },
          ],
        },
      ],
    } as SlidePrimitive;
  }

  /** Must stay in step with `table_children` in crates/pptx-raster/tests/golden.rs. */
  function children(): SlidePrimitive[] {
    return [
      ...CELLS.map(([x, y, color]) => cell(x, y, color)),
      ...CELLS.map(([x, y]) => border(x, y)),
      ...LABELS.map(([x, y, text]) => label(x, y, text)),
      {
        kind: 'shape',
        objectId: 1,
        name: 'rect',
        x: 130,
        y: 90,
        w: 90,
        h: 40,
        geometry: 'rect',
        path: RECT,
        fill: { kind: 'solid', color: '#ef4444' },
      } as SlidePrimitive,
    ];
  }

  function table(primitives: SlidePrimitive[]): TablePrimitive {
    return {
      kind: 'table',
      objectId: 6,
      shapeId: 'table-1',
      name: 'table',
      x: 20,
      y: 20,
      w: 140,
      h: 80,
      label: 'Table, 2 rows, 2 columns',
      primitives,
    };
  }

  function harness(): { calls: string[]; ctx: CanvasRenderingContext2D } {
    const calls: string[] = [];
    const ctx = new Proxy(
      {
        save: () => calls.push('save'),
        restore: () => calls.push('restore'),
        rect: (x: number, y: number, w: number, h: number) => calls.push(`rect:${x},${y},${w},${h}`),
        clip: () => calls.push('clip'),
        fill: () => calls.push('fill'),
        stroke: () => calls.push('stroke'),
        fillText: (text: string) => calls.push(`text:${text}`),
        fillRect: () => calls.push('fillRect'),
        createLinearGradient: () => ({ addColorStop: () => undefined }),
        createRadialGradient: () => ({ addColorStop: () => undefined }),
      } as Record<string, unknown>,
      {
        get(target, property) {
          if (property in target) return target[property as string];
          return () => undefined;
        },
        set(target, property, value) {
          target[property as string] = value;
          return true;
        },
      }
    ) as unknown as CanvasRenderingContext2D;
    return { calls, ctx };
  }

  function slide(primitive: SlidePrimitive): SlideDisplayList {
    return { contractVersion: 2, width: 240, height: 135, primitives: [primitive] };
  }

  test('clips its cells to the table rectangle and paints fills, borders and text', async () => {
    const { calls, ctx } = harness();
    await paintSlide(ctx, slide(table(children())), 1);
    expect(calls).toContain('rect:20,20,140,80');
    expect(calls.indexOf('clip')).toBeLessThan(calls.indexOf('fill'));
    expect(calls.filter((call) => call === 'fill')).toHaveLength(5);
    expect(calls.filter((call) => call === 'stroke')).toHaveLength(4);
    expect(calls).toContain('text:Q1');
    expect(calls).toContain('text:34');
  });

  test('paints a table exactly as it paints the same children under a chart', async () => {
    const primitives = children();
    const asTable = harness();
    await paintSlide(asTable.ctx, slide(table(primitives)), 1);
    const asChart = harness();
    const { kind: _kind, ...rest } = table(primitives);
    await paintSlide(asChart.ctx, slide({ kind: 'chart', ...rest } as SlidePrimitive), 1);
    expect(asTable.calls).toEqual(asChart.calls);
  });

  test('paints nothing for a table with no cells', async () => {
    const { calls, ctx } = harness();
    await paintSlide(ctx, slide(table([])), 1);
    expect(calls.filter((call) => call.startsWith('text:'))).toHaveLength(0);
    expect(calls).not.toContain('fill');
    expect(calls).not.toContain('stroke');
  });

  test('restores every clip it pushes', async () => {
    const { calls, ctx } = harness();
    await paintSlide(ctx, slide(table(children())), 1);
    expect(calls.filter((call) => call === 'save')).toHaveLength(
      calls.filter((call) => call === 'restore').length
    );
  });
});

test('keeps inline revision marks inside their run at bidi boundaries and applies the text transform', async () => {
  const rectangles: Array<{ x: number; width: number; color: string }> = [];
  const rotations: number[] = [];
  const state: Record<string, unknown> = { fillStyle: '' };
  state.fillRect = (x: number, _y: number, width: number) => rectangles.push({ x, width, color: String(state.fillStyle) });
  state.rotate = (angle: number) => rotations.push(angle);
  const ctx = new Proxy(state, { get(target, key) { return key in target ? target[key as string] : () => {}; } }) as unknown as CanvasRenderingContext2D;
  const box: TextBoxPrimitive = {
    kind: 'textBox', objectId: 1, storyId: 'mixed', x: 0, y: 0, w: 100, h: 30,
    anchor: 'top', paragraphs: [], transform: { rotationDeg: 30, flipH: true },
    lines: [{
      x: 0, y: 0, width: 100, height: 20, baseline: 16, start: 0, end: 4,
      caretStops: [{ position: 0, x: 0 }, { position: 1, x: 10 }, { position: 2, x: 20 }, { position: 2, x: 100 }, { position: 3, x: 90 }, { position: 4, x: 80 }],
      runs: [{
        text: 'ab', start: 0, end: 2, x: 0, width: 20, fontId: 1, fontFamily: 'Arial',
        fontSizePx: 16, bold: false, italic: false, underline: false, color: '#b91c1c', glyphs: [],
      }, {
        text: 'גד', start: 2, end: 4, x: 80, width: 20, fontId: 1, fontFamily: 'Arial',
        fontSizePx: 16, bold: false, italic: false, underline: false, color: '#000000', glyphs: [],
      }],
    }],
  };
  const frame: SlideDisplayList = { contractVersion: 1, width: 100, height: 30, primitives: [box] };
  await paintSlide(ctx, frame, 2, 0.5);
  expect(rectangles).toEqual([]);
  await paintSlide(ctx, frame, 2, 0.5, { textChanges: [{ storyId: 'mixed', start: 0, end: 2, kind: 'deletion' }] });
  expect(rectangles).toEqual([{ x: 0, width: 20, color: '#fee2e2cc' }, { x: 0, width: 20, color: '#b91c1c' }]);
  expect(rotations).toEqual([Math.PI / 6, Math.PI / 6]);
});

test('stroke joins follow each shape and reset for legacy display lists', async () => {
  const joins: string[] = [];
  const state: Record<string, any> = {};
  const ctx = new Proxy(state, {
    get: (target, key) => key === 'stroke'
      ? () => joins.push(target.lineJoin)
      : target[key as string] ?? (() => undefined),
    set: (target, key, value) => { target[key as string] = value; return true; },
  }) as CanvasRenderingContext2D;
  const primitives: ShapePrimitive[] = (['round', 'bevel', undefined] as const).map((join, index) => ({
    kind: 'shape', objectId: index, name: 'Tip', geometry: 'swooshArrow',
    x: index * 20, y: 0, w: 20, h: 20,
    path: [{ type: 'move', x: 0, y: 1 }, { type: 'line', x: 1, y: 0 }],
    stroke: { color: '#000000', width: 1, join },
  }));
  await paintSlide(ctx, { contractVersion: 1, width: 60, height: 20, primitives }, 1, 1);
  expect(joins).toEqual(['round', 'bevel', 'miter']);
});

test('a tiled picture repeats only the part its crop keeps', async () => {
  const globals = globalThis as unknown as Record<string, unknown>;
  const saved = { OffscreenCanvas: globals.OffscreenCanvas, DOMMatrix: globals.DOMMatrix };
  const cuts: unknown[][] = [];
  class Surface {
    constructor(public width: number, public height: number) {}
    getContext() {
      return { drawImage: (...args: unknown[]) => cuts.push(args) };
    }
  }
  class Matrix {
    translateSelf() { return this; }
    scaleSelf() { return this; }
  }
  try {
    globals.OffscreenCanvas = Surface;
    globals.DOMMatrix = Matrix;
    const source = { width: 40, height: 20 };
    const patterns: unknown[] = [];
    const ctx = new Proxy({} as CanvasRenderingContext2D, {
      get: (_, key) => key === 'createPattern'
        ? (image: unknown) => { patterns.push(image); return { setTransform: () => {} }; }
        : () => {},
      set: () => true,
    });
    await paintSlide(ctx, {
      contractVersion: 1,
      width: 100,
      height: 100,
      primitives: [
        { kind: 'image', objectId: 1, name: 'Tiled', x: 0, y: 0, w: 100, h: 100, assetId: 'image',
          crop: { left: 0.25, bottom: 0.5 }, tile: { scaleX: 1, scaleY: 1 } },
      ],
    }, 1, 1, { resolveImage: async () => source as unknown as CanvasImageSource });
    expect(cuts).toEqual([[source, 10, 0, 30, 10, 0, 0, 30, 10]]);
    expect(patterns).toHaveLength(1);
    expect(patterns[0]).toBeInstanceOf(Surface);
    expect([(patterns[0] as Surface).width, (patterns[0] as Surface).height]).toEqual([30, 10]);
  } finally {
    globals.OffscreenCanvas = saved.OffscreenCanvas;
    globals.DOMMatrix = saved.DOMMatrix;
  }
});

test('keeps revision marks at the layout caret stops when a substituted face is fitted to its word widths', async () => {
  const rectangles: Array<{ x: number; width: number }> = [];
  const scales: number[] = [];
  const state: Record<string, unknown> = { fillStyle: '' };
  state.fillRect = (x: number, _y: number, width: number) => rectangles.push({ x, width });
  state.scale = (x: number) => scales.push(x);
  state.measureText = (text: string) => ({ width: text.length * 8 });
  const ctx = new Proxy(state, { get(target, key) { return key in target ? target[key as string] : () => {}; } }) as unknown as CanvasRenderingContext2D;
  const glyphs = [0, 1, 2, 3, 4].map((index) => ({
    glyphId: index + 1, cluster: index, x: index * 10, advance: 10, xOffset: 0, yOffset: 16,
  }));
  const box: TextBoxPrimitive = {
    kind: 'textBox', objectId: 1, storyId: 'fit', x: 0, y: 0, w: 100, h: 30,
    anchor: 'top', paragraphs: [],
    lines: [{
      x: 0, y: 0, width: 50, height: 20, baseline: 16, start: 0, end: 5,
      caretStops: [0, 1, 2, 3, 4, 5].map((position) => ({ position, x: position * 10 })),
      runs: [{
        text: 'ab cd', start: 0, end: 5, x: 0, width: 50, fontId: 1, fontFamily: 'Corbel',
        fontSizePx: 16, bold: false, italic: false, underline: false, color: '#000000', glyphs,
      }],
    }],
  };
  const frame: SlideDisplayList = { contractVersion: 1, width: 100, height: 30, primitives: [box] };
  await paintSlide(ctx, frame, 1, 1, { textChanges: [{ storyId: 'fit', start: 1, end: 4, kind: 'deletion' }] });
  expect(scales).toEqual([1.25, 1.25]);
  expect(rectangles).toEqual([{ x: 10, width: 30 }, { x: 10, width: 30 }]);
});

// Mirrors the released painter in origin/main.
function mainRunChunks(run: PositionedTextRun): Array<{ text: string; x: number }> {
  if (run.glyphs.length === 0) return [{ text: run.text, x: run.x }];
  if (run.glyphs.length > 1 && run.glyphs[1].x < run.glyphs[0].x) {
    const texts = run.text.split('\t');
    const ends: number[] = [];
    let end = -1;
    for (const text of texts) {
      end += text.length + 1;
      ends.push(end);
    }
    const lefts = texts.map(() => Infinity);
    for (const glyph of run.glyphs) {
      const offset = glyph.cluster - run.start;
      let low = 0;
      let high = ends.length - 1;
      while (low < high) {
        const middle = (low + high) >> 1;
        if (ends[middle] < offset) low = middle + 1;
        else high = middle;
      }
      if (offset >= 0 && offset < ends[low]) lefts[low] = Math.min(lefts[low], glyph.x);
    }
    return texts.flatMap((text, index) =>
      text.length > 0 && lefts[index] < Infinity ? [{ text, x: lefts[index] }] : [],
    );
  }
  const chunks: Array<{ text: string; x: number }> = [];
  let textStart = 0;
  let x = run.x;
  let expectedX = run.x;
  for (const glyph of run.glyphs) {
    const offset = glyph.cluster - run.start;
    if (
      offset > textStart &&
      offset < run.text.length &&
      Math.abs(glyph.x - expectedX) > 0.0001
    ) {
      chunks.push({ text: run.text.slice(textStart, offset), x });
      textStart = offset;
      x = glyph.x;
    }
    expectedX = Math.fround(Math.fround(glyph.x) + Math.fround(glyph.advance));
  }
  chunks.push({ text: run.text.slice(textStart), x });
  return chunks;
}

describe('PPTX canvas Round 6 painter comparisons', () => {
  type Draw = { text: string; x: number; scale: number };
  type Position = [cluster: number, x: number, advance: number];

  function runAt(text: string, positions: Position[], start = 11): PositionedTextRun {
    const endX = Math.max(...positions.map(([, x, advance]) => x + advance));
    return {
      text, start, end: start + text.length, x: 40, width: endX - 40, fontId: 1,
      fontFamily: 'sans-serif', fontSizePx: 20, bold: false, italic: false,
      underline: false, color: '#000000',
      glyphs: positions.map(([cluster, x, advance], index) => ({
        glyphId: index + 1, cluster: start + cluster, x, advance,
        xOffset: /\p{M}/u.test(text[cluster]) ? -4 : 0, yOffset: 68,
      })),
    };
  }

  function slideWith(runs: PositionedTextRun[]): SlideDisplayList {
    return {
      contractVersion: 1, width: 640, height: 180,
      primitives: [{
        kind: 'textBox', objectId: 1, x: 40, y: 50, w: 560, h: 80,
        anchor: 'top', paragraphs: [], lines: [{
          x: 40, y: 50, width: 560, height: 24, baseline: 68,
          start: runs[0].start, end: runs[runs.length - 1].end,
          caretStops: [], runs,
        }],
      }],
    };
  }

  function recorder() {
    const calls: Draw[] = [];
    let transform = { x: 0, scale: 1 };
    const stack: typeof transform[] = [];
    const target: Record<string, unknown> = {
      save: () => { stack.push({ ...transform }); },
      restore: () => { transform = stack.pop()!; },
      setTransform: (scale: number, _b: number, _c: number, _d: number, x: number) => {
        transform = { x, scale };
      },
      translate: (x: number) => { transform.x += x * transform.scale; },
      scale: (scale: number) => { transform.scale *= scale; },
      measureText: (text: string) => ({
        width: [...text].reduce((width, character) =>
          width + (/\p{M}/u.test(character) ? 0 : /\s/u.test(character) ? 5 : 10), 0),
      }),
      fillText: (text: string, x: number) => {
        calls.push({ text, x: transform.x + x * transform.scale, scale: transform.scale });
      },
    };
    const ctx = new Proxy(target, {
      get: (record, key) => record[key as string] ?? (() => undefined),
      set: (record, key, value) => { record[key as string] = value; return true; },
    }) as unknown as CanvasRenderingContext2D;
    return { calls, ctx };
  }

  async function draw(runs: PositionedTextRun[]): Promise<Draw[]> {
    const { calls, ctx } = recorder();
    await paintSlide(ctx, slideWith(runs), 1);
    return calls;
  }

  function releasedDraws(run: PositionedTextRun): Draw[] {
    return mainRunChunks(run).map((chunk) => ({ ...chunk, scale: 1 }));
  }

  test('keeps a separate acute cluster at the pen end inside a word', async () => {
    const run = runAt('cafe\u0301s more', [
      [0, 42, 10], [1, 52, 10], [2, 62, 10], [3, 72, 10],
      [4, 82, 0], [5, 82, 10], [6, 92, 5],
      [7, 97, 10], [8, 107, 10], [9, 117, 10], [10, 127, 10],
    ]);
    expect(await draw([run])).toEqual([
      { text: 'cafe\u0301s ', x: 42, scale: 1 }, { text: 'more', x: 97, scale: 1 },
    ]);
  });

  test.each(['\u0301\u0323', '\u0301\u0323\u0304'])(
    'keeps stacked pen-end marks %s attached to their base before b', async (marks) => {
      const run = runAt(`a${marks}b`, [
        [0, 42, 10],
        ...[...marks].map((_, index): Position => [index + 1, 52, 0]),
        [marks.length + 1, 52, 10],
      ]);
      expect(await draw([run])).toEqual([{ text: run.text, x: 42, scale: 1 }]);
    },
  );

  test('keeps a pen-end mark at a word end with its base before a space', async () => {
    const run = runAt('cafe\u0301 more', [
      [0, 42, 10], [1, 52, 10], [2, 62, 10], [3, 72, 10], [4, 82, 0],
      [5, 82, 5], [6, 87, 10], [7, 97, 10], [8, 107, 10], [9, 117, 10],
    ]);
    expect(await draw([run])).toEqual([
      { text: 'cafe\u0301 ', x: 42, scale: 1 }, { text: 'more', x: 87, scale: 1 },
    ]);
  });

  test('keeps a pen-end mark in its base cluster after a nonzero text offset', async () => {
    const run = runAt('ae\u0301 x', [
      [0, 42, 10], [1, 52, 10], [1, 62, 0], [3, 62, 5], [4, 67, 10],
    ]);
    run.glyphs[2].xOffset = -4;
    expect(await draw([run])).toEqual([
      { text: 'ae\u0301 ', x: 42, scale: 1 }, { text: 'x', x: 67, scale: 1 },
    ]);
  });

  test('matches main for a separate mark before the base pen end followed by a departure', async () => {
    const run = runAt('cafe\u0301s more', [
      [0, 42, 10], [1, 52, 10], [2, 62, 10], [3, 72, 10],
      [4, 78, 0], [5, 82, 10], [6, 92, 5],
      [7, 97, 10], [8, 107, 10], [9, 117, 10], [10, 127, 10],
    ]);
    expect(await draw([run])).toEqual(releasedDraws(run));
  });

  test('matches main for a shared-cluster mark before the base pen end followed by a departure', async () => {
    const run = runAt('ae\u0301b x', [
      [0, 42, 10], [1, 52, 10], [1, 58, 0],
      [3, 62, 10], [4, 72, 5], [5, 77, 10],
    ]);
    run.glyphs[2].xOffset = -4;
    expect(await draw([run])).toEqual(releasedDraws(run));
  });

  test('matches main for visually ordered Hebrew whose first glyph differs from run x', async () => {
    const run = runAt('שלום עולם', [
      [8, 42, 10], [7, 52, 10], [6, 62, 10], [5, 72, 10], [4, 82, 5],
      [3, 87, 10], [2, 97, 10], [1, 107, 10], [0, 117, 10],
    ]);
    expect(run.glyphs[0].x).not.toBe(run.x);
    expect(await draw([run])).toEqual(releasedDraws(run));
  });

  test('matches main for visually ordered Hebrew with a justification gap', async () => {
    const run = runAt('שלום עולם', [
      [8, 42, 10], [7, 52, 10], [6, 62, 10], [5, 72, 10], [4, 82, 5],
      [3, 107, 10], [2, 117, 10], [1, 127, 10], [0, 137, 10],
    ]);
    expect(await draw([run])).toEqual(releasedDraws(run));
  });

  test('matches main for visually ordered Hebrew with a tab between words', async () => {
    const run = runAt('שלום\tעולם', [
      [8, 42, 10], [7, 52, 10], [6, 62, 10], [5, 72, 10],
      [3, 142, 10], [2, 152, 10], [1, 162, 10], [0, 172, 10],
    ]);
    expect(await draw([run])).toEqual(releasedDraws(run));
  });

  test('matches main for a visually ordered Hebrew run on a line with anchored Latin words', async () => {
    const hebrew = runAt('שלום עולם', [
      [8, 42, 10], [7, 52, 10], [6, 62, 10], [5, 72, 10], [4, 82, 5],
      [3, 107, 10], [2, 117, 10], [1, 127, 10], [0, 137, 10],
    ]);
    const latin = runAt('ab cd', [
      [0, 200, 10], [1, 210, 10], [2, 220, 5], [3, 225, 10], [4, 235, 10],
    ], hebrew.end);
    latin.x = 200;
    latin.width = 45;
    expect(await draw([hebrew, latin])).toEqual([
      ...releasedDraws(hebrew),
      { text: 'ab ', x: 200, scale: 1 }, { text: 'cd', x: 225, scale: 1 },
    ]);
  });

  test('matches main for a single run mixing visually ordered Hebrew and Latin', async () => {
    const run = runAt('שלום ab cd', [
      [3, 42, 10], [2, 52, 10], [1, 62, 10], [0, 72, 10], [4, 82, 5],
      [5, 107, 10], [6, 117, 10], [7, 127, 5], [8, 132, 10], [9, 142, 10],
    ]);
    expect(await draw([run])).toEqual(releasedDraws(run));
  });

  test('paints all text immediately after a fresh canvas import just as on its second paint', async () => {
    const run = runAt('ab cd', [
      [0, 42, 10], [1, 52, 10], [2, 62, 5], [3, 67, 10], [4, 77, 10],
    ]);
    const slide = slideWith([run]);
    const first = recorder();
    const second = recorder();
    const fresh: typeof import('./canvas') = await import(`./canvas.ts?fresh=round6-${Date.now()}`);
    const firstPaint = fresh.paintSlide(first.ctx, slide, 1);
    expect(fresh.paintSlide).not.toBe(paintSlide);
    await firstPaint;
    expect(first.calls).toEqual([
      { text: 'ab ', x: 42, scale: 1 }, { text: 'cd', x: 67, scale: 1 },
    ]);
    await fresh.paintSlide(second.ctx, slide, 1);
    expect(first.calls).toEqual(second.calls);
  });
});

test('deleted proposal shapes fade once while surviving shapes keep their opacity', async () => {
  let alpha = 1;
  const stack: number[] = [];
  const painted: number[] = [];
  const ctx = new Proxy({
    save() { stack.push(alpha); },
    restore() { alpha = stack.pop()!; },
    fill() { painted.push(alpha); },
  } as Record<string, unknown>, {
    get(target, key) { return key === 'globalAlpha' ? alpha : target[key as string] ?? (() => undefined); },
    set(target, key, value) { if (key === 'globalAlpha') alpha = value; else target[key as string] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  const shape = (shapeId: string): ShapePrimitive => ({
    kind: 'shape', objectId: 1, shapeId, name: shapeId, x: 0, y: 0, w: 10, h: 10, geometry: 'rect',
    path: [{ type: 'move', x: 0, y: 0 }, { type: 'line', x: 1, y: 0 }, { type: 'line', x: 1, y: 1 }, { type: 'close' }],
    fill: { kind: 'solid', color: '#123456' },
  });
  const list: SlideDisplayList = { contractVersion: 2, width: 100, height: 100, primitives: [
    { kind: 'table', objectId: 1, shapeId: 'deleted', name: 'Deleted table', label: 'Table', x: 0, y: 0, w: 10, h: 10, primitives: [shape('deleted')] },
    shape('surviving'),
  ] };
  await paintSlide(ctx, list, 1, 1, { shapeChanges: [{ shapeId: 'deleted', kind: 'deleted' }] });
  expect(painted).toEqual([0.4, 1]);
  expect(alpha).toBe(1);
});

test('paints strike rules with raster geometry, colour, clip and transform', async () => {
  const rules: { args: number[]; color: unknown; clipped: boolean; transformed: boolean }[] = [];
  let clipped = false;
  let transformed = false;
  const ctx = new Proxy({
    clip: () => { clipped = true; },
    rotate: () => { transformed = true; },
    fillRect: (...args: number[]) => rules.push({ args, color: ctx.fillStyle, clipped, transformed }),
  } as Record<string, unknown>, {
    get: (target, key) => target[key as string] ?? (() => undefined),
    set: (target, key, value) => { target[key as string] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  const list: SlideDisplayList = {
    contractVersion: 1, width: 200, height: 100,
    primitives: [{
      kind: 'textBox', objectId: 1, x: 0, y: 0, w: 200, h: 100,
      transform: { rotationDeg: 90 },
      anchor: 'top', paragraphs: [], lines: [{
        x: 10, y: 20, width: 80, height: 50, baseline: 50, start: 0, end: 4,
        caretStops: [], runs: ['sngStrike', 'dblStrike', 'noStrike', undefined].map((strike, i) => ({
          text: 'x', start: i, end: i + 1, x: 10 + i * 20, width: 20,
          fontId: 1, fontFamily: 'Arial', fontSizePx: i === 0 ? 10 : 40, bold: false, italic: false,
          underline: false, strike, color: '#475467', baselineOffsetPx: 6, glyphs: [],
        })),
      }],
    }],
  };
  await paintSlide(ctx, list, 1);
  expect(rules).toEqual([
    { args: [10, 41, 20, 1], color: '#475467', clipped: true, transformed: true },
    { args: [30, 30, 20, 2], color: '#475467', clipped: true, transformed: true },
    { args: [30, 34, 20, 2], color: '#475467', clipped: true, transformed: true },
  ]);
});

describe('font coverage before text paints', () => {
  const run = (text: string, fontFamily: string, x: number): PositionedTextRun => ({
    text, start: 0, end: text.length, x, width: 20 * text.length, fontId: 1,
    fontFamily, fontSizePx: 20, bold: false, italic: false, underline: false, color: '#000000',
    glyphs: [...text].map((_, index) => ({ glyphId: index + 1, cluster: index, x: x + index * 20, advance: 20, xOffset: 0, yOffset: 68 })),
  });
  const textBox = (runs: PositionedTextRun[], objectId: number): TextBoxPrimitive => ({
    kind: 'textBox', objectId, x: 0, y: 0, w: 320, h: 80, anchor: 'top', paragraphs: [],
    lines: [{ x: 0, y: 0, width: 320, height: 24, baseline: 20, start: 0, end: 10, caretStops: [], runs }],
  });
  const list = (): SlideDisplayList => ({
    contractVersion: 1, width: 320, height: 180,
    primitives: [
      textBox([run('かな', 'Noto Sans JP', 0), run('ab', 'Arial', 60)], 1),
      { kind: 'table', objectId: 2, x: 0, y: 90, w: 320, h: 80, primitives: [textBox([run('漢字', 'Noto Sans JP', 0)], 3)] } as TablePrimitive,
    ],
  });
  const recording = () => {
    const events: string[] = [];
    const state: Record<string, unknown> = { font: '' };
    state.fillText = (text: string) => events.push(`draw ${text} ${state.font}`);
    const ctx = new Proxy(state, {
      get: (target, key) => target[key as string] ?? (() => undefined),
      set: (target, key, value) => { target[key as string] = value; return true; },
    }) as unknown as CanvasRenderingContext2D;
    return { ctx, events };
  };

  test('every family a slide draws, tables included, is prepared with all its text before any text paints', async () => {
    const { ctx, events } = recording();
    await paintSlide(ctx, list(), 1, 1, { fontCoverage: {
      async prepare(family, text) {
        await Promise.resolve();
        events.push(`prepare ${family} ${[...text.split('\n').join('')].sort().join('')}`);
        return family === 'Noto Sans JP' ? 'Noto Sans JP r2' : family;
      },
    } });
    const firstDraw = events.findIndex((event) => event.startsWith('draw'));
    expect(events.slice(0, firstDraw).sort()).toEqual(['prepare Arial ab', `prepare Noto Sans JP ${[...'かな漢字'].sort().join('')}`]);
    expect(events.filter((event) => event.startsWith('draw') && event.includes('Noto Sans JP'))
      .every((event) => event.endsWith('"Noto Sans JP r2"'))).toBe(true);
    expect(events.some((event) => event.startsWith('draw') && event.endsWith(' Arial'))).toBe(true);
  });

  test('without a coverage provider text draws with each run\'s own family', async () => {
    const { ctx, events } = recording();
    await paintSlide(ctx, list(), 1, 1);
    expect(events.some((event) => event.includes('prepare'))).toBe(false);
    expect(events.filter((event) => event.includes('Noto Sans JP')).every((event) => event.endsWith('"Noto Sans JP"'))).toBe(true);
  });

  test('a style coverage does not cover draws under its own name and asks for nothing', async () => {
    const run = (text: string, bold: boolean) => ({ text, fontFamily: 'Noto Sans JP', bold });
    const list = { primitives: [{ kind: 'textBox', paragraphs: [], lines: [{ runs: [run('日本', false), run('Bold', true)] }] }] };
    const asked: string[] = [];
    const families = await prepareTextFamilies(list as never, {
      prepare: async (family, text) => { asked.push(text); return `${family} r2`; },
      covers: (_, bold) => !bold,
    });
    expect(asked).toEqual(['日本']);
    expect(families('Noto Sans JP', false, false)).toBe('Noto Sans JP r2');
    expect(families('Noto Sans JP', true, false)).toBe('Noto Sans JP');
  });

  test('document text gets its font and is drawn only where the coverage families apply', async () => {
    const { ctx, events } = recording();
    const family = 'Simplified Arabic';
    const paintFontFamily = 'bo-pptx-editor-simplified arabic';
    const aliased = (text: string, x: number) => ({ ...run(text, family, x), paintFontFamily });
    const slide: SlideDisplayList = { contractVersion: 1, width: 320, height: 180, primitives: [textBox([
      aliased('plain', 0),
      { ...aliased('bold', 100), bold: true },
      { ...aliased('export', 180), fontId: 2 },
    ], 1)] };
    await paintSlide(ctx, slide, 1, 1, {
      fontCoverage: { async prepare(name) { return `${name} r2`; }, covers: (_, bold) => !bold },
      fontFamily: ({ id }) => id === 2 ? 'Export Family' : undefined,
    });
    expect(events).toEqual([
      'draw plain 20px "Simplified Arabic r2"',
      `draw bold bold 20px "${paintFontFamily}", "Simplified Arabic"`,
      'draw export 20px "Export Family"',
    ]);
    const { readFile } = await import('node:fs/promises');
    const canvas = await readFile(new URL('./canvas.ts', import.meta.url), 'utf8');
    const fonts = [...canvas.matchAll(/ctx\.font = ([^;]+);/g)].map((match) => match[1]);
    expect(canvas.includes('?? families(run.fontFamily, run.bold, run.italic);')).toBe(true);
    expect(fonts).toEqual(['`${style}${weight}${run.fontSizePx}px ${stack}${fontMark()}`', "'12px sans-serif'"]);
    const chunks = await readFile(new URL('./textChunks.ts', import.meta.url), 'utf8');
    expect(chunks.includes('.font =')).toBe(false);
  });
});

test('scales OOXML preset dash patterns by line width', async () => {
  const dashesFor = async (stroke: Pick<Stroke, 'width' | 'dashed' | 'dashStyle'>) => {
    const applied: number[][] = [];
    const ctx = new Proxy(
      { setLineDash: (pattern: number[]) => applied.push([...pattern]) } as Record<string, unknown>,
      {
        get: (target, key) => target[key as string] ?? (() => undefined),
        set: (target, key, value) => { target[key as string] = value; return true; },
      }
    ) as unknown as CanvasRenderingContext2D;
    const list: SlideDisplayList = {
      contractVersion: 1,
      width: 240,
      height: 80,
      primitives: [{
        kind: 'shape',
        objectId: 1,
        name: 'Line',
        x: 20,
        y: 40,
        w: 200,
        h: 0,
        geometry: 'line',
        path: [{ type: 'move', x: 0, y: 0 }, { type: 'line', x: 1, y: 0 }],
        stroke: { color: '#111827', ...stroke },
      }],
    };
    await paintSlide(ctx, list, 1);
    return applied;
  };

  const presets = {
    sysDot: [1, 1],
    dot: [1, 3],
    sysDash: [3, 1],
    dash: [4, 3],
    lgDash: [8, 3],
    sysDashDot: [3, 1, 1, 1],
    dashDot: [4, 3, 1, 3],
    lgDashDot: [8, 3, 1, 3],
    sysDashDotDot: [3, 1, 1, 1, 1, 1],
    lgDashDotDot: [8, 3, 1, 3, 1, 3],
    dashDotDot: [3, 1, 1, 1, 1, 1],
  };
  for (const [width, legacy] of [[1, [3, 2]], [3, [6, 3]]] as const) {
    expect(await dashesFor({ width })).toEqual([[]]);
    expect(await dashesFor({ width, dashed: true })).toEqual([[...legacy]]);
    expect(await dashesFor({ width, dashed: true, dashStyle: 'solid' })).toEqual([[]]);
    for (const [dashStyle, units] of Object.entries(presets)) {
      expect(await dashesFor({ width, dashed: true, dashStyle }), `${dashStyle} at width ${width}`)
        .toEqual([units.map((unit) => unit * width)]);
    }
  }
});
