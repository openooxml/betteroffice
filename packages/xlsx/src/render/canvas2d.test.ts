import { describe, expect, it, spyOn } from 'bun:test';
import fixture from '../../test-fixtures/path-backend-agreement.json';
import type { DisplayList, GeometryPathCommand, ImageCmd, PatternType, TextCmd } from '../display-list/types';
import { keepQuarterTurn } from '../../../../shared/cameraTag';
import { paintDisplayList, type PaintOptions } from './canvas2d';
import { PATTERN_MASKS } from './patterns';
import wrapFixture from '../../../../crates/xlsx-render/tests/fixtures/text-wrap-agreement.json';
import richWrapFixture from '../../../../crates/xlsx-render/tests/fixtures/rich-text-wrap-agreement.json';
import * as textRuns from './textRuns';
import * as breaker from './wrap';
import { wrapLines, wrapSpans } from './wrap';

describe('Canvas2D pattern masks', () => {
  it('cover the specified share of each 8x8 tile', () => {
    // gray shares are the spec's percentages of 64 pixels; hatches are 1-px (light) or
    // 2-px (dark) lines every 4 px, and grids and trellises count each crossing once
    const expected: Record<PatternType, number> = {
      gray0625: 64 / 16, gray125: 64 / 8, lightGray: 64 / 4, mediumGray: 64 / 2, darkGray: 64 * 3 / 4,
      lightHorizontal: 16, lightVertical: 16, lightDown: 16, lightUp: 16,
      lightGrid: 16 + 16 - 4, lightTrellis: 16 + 16 - 8,
      darkHorizontal: 32, darkVertical: 32, darkDown: 32, darkUp: 32,
      darkGrid: 32 + 32 - 16, darkTrellis: 32 + 32 - 16,
    };
    const set = (rows: readonly number[]) =>
      rows.reduce((sum, row) => sum + row.toString(2).split('').filter((bit) => bit === '1').length, 0);
    expect(Object.fromEntries(Object.entries(PATTERN_MASKS).map(([pattern, rows]) => [pattern, set(rows)])))
      .toEqual(expected);
  });
});

describe('Canvas2D double lines', () => {
  it('keep the released rails and gap when the command carries no rail width', () => {
    for (const dpr of [1, 2]) for (const width of [0.5, 1, 2]) {
      const strokes: number[][] = [];
      let points: number[] = [];
      const context = {
        lineWidth: 0, strokeStyle: '', lineCap: '',
        save() {}, restore() {}, setTransform() {}, clearRect() {}, rect() {}, clip() {}, setLineDash() {},
        beginPath() { points = []; },
        moveTo(x: number, y: number) { points.push(x, y); },
        lineTo(x: number, y: number) { points.push(x, y); },
        stroke() { strokes.push([this.lineWidth, ...points]); },
      };
      const dl = { width: 100, height: 40, commands: [
        { op: 'line', x1: 0, y1: 10, x2: 100, y2: 10, width, color: '#000000', style: 'double' },
        { op: 'line', x1: 20, y1: 0, x2: 20, y2: 40, width, color: '#000000', style: 'double' },
      ] } as DisplayList;
      paintDisplayList(context as unknown as CanvasRenderingContext2D, dl, dpr);
      const rail = Math.max(width * 0.6, 0.5);
      const offset = Math.max(width * 0.8, 0.8);
      expect(strokes).toEqual([
        [rail, 0, 10 - offset, 100, 10 - offset],
        [rail, 0, 10 + offset, 100, 10 + offset],
        [rail, 20 - offset, 0, 20 - offset, 40],
        [rail, 20 + offset, 0, 20 + offset, 40],
      ]);
    }
  });
});

describe('Canvas2D pattern borders', () => {
  it('paints all six dash styles and a three-pixel double border', () => {
    const dashes: number[][] = [];
    const widths: number[] = [];
    const context = {
      lineWidth: 0, strokeStyle: '', lineCap: '',
      save() {}, restore() {}, setTransform() {}, clearRect() {},
      beginPath() {}, rect() {}, clip() {}, moveTo() {}, lineTo() {},
      setLineDash(value: number[]) { dashes.push(value); },
      stroke() { widths.push(this.lineWidth); },
    };
    const styles = ['mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot', 'double'];
    const dl = { width: 100, height: 40, commands: styles.map((style) => ({
      op: 'line', x1: 0, y1: 10, x2: 100, y2: 10,
      width: style === 'double' ? 3 : style.startsWith('medium') ? 2 : 1,
      color: '#000000', style, ...(style === 'double' ? { rail: 1 } : {}),
    })) } as DisplayList;
    paintDisplayList(context as unknown as CanvasRenderingContext2D, dl, 1);
    expect(dashes).toEqual([[8, 4], [4, 2, 1, 2], [8, 4, 2, 4], [4, 2, 1, 2, 1, 2], [8, 4, 2, 4, 2, 4], [4, 2, 1, 2], []]);
    expect(widths).toEqual([2, 1, 2, 1, 2, 1, 1, 1]);
  });

  it('caches eight device-pixel tiles and anchors them to the sheet at every dpr', () => {
    const tiles: number[][] = [];
    const transforms: number[][] = [];
    const patternTransforms: object[] = [];
    const patterns: object[] = [];
    const original = globalThis.OffscreenCanvas;
    class TileCanvas {
      constructor(public width: number, public height: number) {}
      getContext() {
        return {
          createImageData: () => ({ data: new Uint8ClampedArray(256) }),
          putImageData: (image: ImageData) => tiles.push(Array.from(image.data)),
        };
      }
    }
    globalThis.OffscreenCanvas = TileCanvas as unknown as typeof OffscreenCanvas;
    const context = {
      fillStyle: '',
      save() {}, restore() {}, clearRect() {}, beginPath() {}, rect() {}, clip() {}, fillRect() {},
      setTransform(...value: number[]) { transforms.push(value); },
      createPattern() {
        const pattern = { setTransform(value: object) { patternTransforms.push(value); } };
        patterns.push(pattern);
        return pattern;
      },
    };
    const dl = { width: 32, height: 8, commands: [0, 13].map((x) => ({
      op: 'patternFill', x, y: 0, w: x === 0 ? 13 : 19, h: 8,
      pattern: 'lightUp', fg: '#000000', bg: '#ffffff', originX: -3, originY: -2,
    })) } as unknown as DisplayList;
    try {
      for (const dpr of [1, 2]) paintDisplayList(context as unknown as CanvasRenderingContext2D, dl, dpr);
      paintDisplayList(context as unknown as CanvasRenderingContext2D, dl, 2, { x: 37.5, y: 19.5 });
      expect(tiles).toHaveLength(2);
      expect(patterns).toHaveLength(2);
      for (const tile of tiles) {
        for (let y = 0; y < 8; y += 1) for (let x = 0; x < 8; x += 1) {
          expect(tile[(y * 8 + x) * 4]).toBe((x + y) % 4 === 0 ? 0 : 255);
        }
      }
      expect(patternTransforms).toContainEqual({ a: 1, b: 0, c: 0, d: 1, e: -3, f: -2 });
      expect(patternTransforms).toContainEqual({ a: 0.5, b: 0, c: 0, d: 0.5, e: -3, f: -2 });
      expect(patternTransforms).toContainEqual({ a: 0.5, b: 0, c: 0, d: 0.5, e: -2.75, f: -1.75 });
      expect(transforms).toContainEqual([2, 0, 0, 2, 0, 0]);
    } finally {
      globalThis.OffscreenCanvas = original;
    }
  });
});

interface PathTrace {
  verb: string;
  points: number[];
}

describe('Canvas2D paths', () => {
  it('follows the shared raster and canvas trace contract', () => {
    const trace: PathTrace[] = [];
    let fills = 0;
    let strokes = 0;
    const context = {
      fillStyle: '',
      strokeStyle: '',
      lineWidth: 0,
      save() {},
      restore() {},
      setTransform() {},
      clearRect() {},
      beginPath() {},
      rect() {},
      clip() {},
      setLineDash() {},
      moveTo(x: number, y: number) {
        trace.push({ verb: 'move', points: [x, y] });
      },
      lineTo(x: number, y: number) {
        trace.push({ verb: 'line', points: [x, y] });
      },
      quadraticCurveTo(cpx: number, cpy: number, x: number, y: number) {
        trace.push({ verb: 'quad', points: [cpx, cpy, x, y] });
      },
      bezierCurveTo(
        cp1x: number,
        cp1y: number,
        cp2x: number,
        cp2y: number,
        x: number,
        y: number
      ) {
        trace.push({ verb: 'cubic', points: [cp1x, cp1y, cp2x, cp2y, x, y] });
      },
      closePath() {
        trace.push({ verb: 'close', points: [] });
      },
      fill() {
        fills += 1;
      },
      stroke() {
        strokes += 1;
      },
    };
    const displayList: DisplayList = {
      width: 24,
      height: 24,
      commands: [
        {
          op: 'path',
          commands: fixture.commands as GeometryPathCommand[],
          fill: '#123456',
          stroke: { color: '#654321', width: 2 },
          clip: { x: 1, y: 1, w: 22, h: 22 },
        },
      ],
    };

    paintDisplayList(context as unknown as CanvasRenderingContext2D, displayList, 1);

    expect(trace).toEqual(fixture.trace);
    expect({ fills, strokes }).toEqual({ fills: 1, strokes: 1 });
  });
});

describe('Canvas2D text', () => {
  function formattedTrace(text: string, numberFormat: unknown, width: number, measured: string[] = [], numberDecimal?: string) {
    const trace: { text: string; x: number; align: string }[] = [];
    const context = {
      font: '', fillStyle: '', textAlign: '', textBaseline: '',
      save() {}, restore() {}, setTransform() {}, clearRect() {},
      beginPath() {}, rect() {}, clip() {},
      measureText(value: string) {
        measured.push(value);
        return { width: [...value].reduce((sum, char) => sum + (char === ' ' ? 3 : char === '(' ? 5 : char === ')' ? 7 : 10), 0) };
      },
      fillText(value: string, x: number) { trace.push({ text: value, x, align: this.textAlign }); },
    };
    paintDisplayList(context as unknown as CanvasRenderingContext2D, {
      width, height: 20, numberDecimal,
      commands: [{ op: 'text', x: width - 2, y: 15, text, fontSize: 11,
        color: '#000000', align: 'right', clip: { x: 0, y: 0, w: width, h: 20 },
        numberFormat,
      } as unknown as TextCmd],
    }, 1);
    return trace;
  }

  it('uses character widths and keeps accounting currency and digits at both edges', () => {
    for (const width of [100, 160]) {
      const trace = formattedTrace(' €12 ', {
        left: 2, width: width - 4,
        parts: [
          { offset: 0, kind: 'padding', character: '(' },
          { offset: 4, kind: 'fill', character: ' ' },
          { offset: 6, kind: 'padding', character: ')' },
        ],
      }, width);
      expect(trace.find((run) => run.text === '€')?.x).toBe(7);
      expect(trace.find((run) => run.text === '12')?.x).toBe(width - 29);
      expect(trace.every((run) => run.align === 'left')).toBe(true);
    }
  });

  it('repeats non-space fill at its original position', () => {
    const trace = formattedTrace('$12', {
      left: 2, width: 96, parts: [{ offset: 1, kind: 'fill', character: '.' }],
    }, 100);
    expect(trace.map((run) => run.text)).toEqual(['$', '......', '12']);
    expect(trace[2].x).toBe(78);
  });

  it('pads question placeholders with digit advances', () => {
    const trace = formattedTrace(' 1', {
      left: 2, width: 96, parts: [{ offset: 0, kind: 'padding', character: '0' }],
    }, 100);
    expect(trace[0]).toEqual({ text: '1', x: 88, align: 'left' });
  });

  it('measures and paints fitted General candidates with the editor decimal', () => {
    const measured: string[] = [];
    const layout = { left: 2, width: 76, parts: [], general: 1234.56789, overflow: true };
    expect(formattedTrace('1234,56789', layout, 80, measured, ',')[0].text).toBe('1234,57');
    expect(measured).not.toContain('1234.57');
    expect(formattedTrace('123456789', { ...layout, general: 123456789 }, 80, [], ',')[0].text).toBe('1,2E+08');
  });

  it('fills a narrow date cell with hashes', () => {
    expect(formattedTrace('1/1/2020', { left: 2, width: 26, parts: [], overflow: true }, 30))
      .toEqual([{ text: '##', x: 8, align: 'left' }]);
  });

  it('shrinks General decimals before scientific and hashes', () => {
    expect(formattedTrace('1234.56789', { left: 2, width: 76, parts: [], general: 1234.56789, overflow: true }, 80)[0].text).toBe('1234.57');
    expect(formattedTrace('123456789', { left: 2, width: 66, parts: [], general: 123456789, overflow: true }, 70)[0].text).toBe('1E+08');
    expect(formattedTrace('123456789', { left: 2, width: 26, parts: [], general: 123456789, overflow: true }, 30)[0].text).toBe('##');
  });

  it('rounds fitted scientific Generals from fifteen significant digits', () => {
    for (const value of [1.005e12, 1.005e12 - 2 ** -13]) {
      expect(formattedTrace('1.005E+12', { left: 2, width: 86, parts: [], general: value, overflow: true }, 90)[0].text).toBe('1.01E+12');
    }
  });

  it('paints a fitting number and its underline over the extent its right-aligned text had', () => {
    const runs: { text: string; x: number; align: string }[] = [];
    const rects: number[][] = [];
    const context = {
      font: '', fillStyle: '', textAlign: '', textBaseline: '',
      save() {}, restore() {}, setTransform() {}, clearRect() {},
      beginPath() {}, rect() {}, clip() {},
      measureText(value: string) { return { width: value.length * 10 }; },
      fillText(value: string, x: number) { runs.push({ text: value, x, align: this.textAlign }); },
      fillRect(x: number, y: number, w: number, h: number) { rects.push([x, y, w, h]); },
    };
    paintDisplayList(context as unknown as CanvasRenderingContext2D, {
      width: 100, height: 20,
      commands: [{ op: 'text', x: 98, y: 15, text: '1234', fontSize: 9, color: '#000000',
        align: 'right', underline: true, clip: { x: 0, y: 0, w: 100, h: 20 },
        numberFormat: { left: 2, width: 96, parts: [], overflow: true },
      } as unknown as TextCmd],
    }, 1);
    const px = 9 * (96 / 72);
    expect(runs).toEqual([{ text: '1234', x: 98 - 40, align: 'left' }]);
    expect(rects).toEqual([[98 - 40, 15 + px * 0.1, 40, Math.max(px * 0.05, 0.5)]]);
  });

  it('paints one underline, two for the double kinds, and none without underline', () => {
    function underlines(cmd: Partial<TextCmd>) {
      const rects: number[][] = [];
      const context = {
        font: '', fillStyle: '', textAlign: '', textBaseline: '',
        save() {}, restore() {}, setTransform() {}, clearRect() {},
        beginPath() {}, rect() {}, clip() {}, fillText() {},
        measureText(value: string) { return { width: value.length * 10 }; },
        fillRect(x: number, y: number, w: number, h: number) { rects.push([x, y, w, h]); },
      };
      paintDisplayList(context as unknown as CanvasRenderingContext2D, {
        width: 100, height: 40,
        commands: [{ op: 'text', x: 2, y: 20, text: 'abcd', fontSize: 30, color: '#000000',
          align: 'left', clip: { x: 0, y: 0, w: 100, h: 40 }, ...cmd } as TextCmd],
      }, 1);
      return rects;
    }
    const px = 30 * (96 / 72);
    const top = 20 + px * 0.1;
    const line = px * 0.05;
    expect(underlines({})).toEqual([]);
    expect(underlines({ underline: false, underlineStyle: 'double' })).toEqual([]);
    const single = underlines({ underline: true });
    expect(single).toEqual([[2, top, 40, line]]);
    expect(underlines({ underline: true, underlineStyle: 'singleAccounting' })).toEqual(single);
    const double = underlines({ underline: true, underlineStyle: 'double' });
    expect(double).toEqual([[2, top, 40, line], [2, top + 2 * line, 40, line]]);
    expect(underlines({ underline: true, underlineStyle: 'doubleAccounting' })).toEqual(double);
  });

  it('paints a layout without padding, fill or overflow at its aligned edge without measuring', () => {
    for (const [align, x] of [['left', 2], ['center', 50], ['right', 98]] as const) {
      const runs: { text: string; x: number; align: string }[] = [];
      const context = {
        font: '', fillStyle: '', textAlign: '', textBaseline: '',
        save() {}, restore() {}, setTransform() {}, clearRect() {},
        beginPath() {}, rect() {}, clip() {},
        measureText(value: string): never { throw new Error(`measured ${value}`); },
        fillText(value: string, at: number) { runs.push({ text: value, x: at, align: this.textAlign }); },
      };
      paintDisplayList(context as unknown as CanvasRenderingContext2D, {
        width: 100, height: 20,
        commands: [{ op: 'text', x, y: 15, text: '1234', fontSize: 11, color: '#000000', align,
          clip: { x: 0, y: 0, w: 100, h: 20 }, numberFormat: { left: 2, width: 96, parts: [] },
        } as unknown as TextCmd],
      }, 1);
      expect(runs).toEqual([{ text: '1234', x, align }]);
    }
  });

  it('measures padded, filled and overflow-checked layouts', () => {
    for (const numberFormat of [
      { left: 2, width: 96, parts: [{ offset: 0, kind: 'padding', character: '(' }] },
      { left: 2, width: 96, parts: [{ offset: 1, kind: 'fill', character: '.' }] },
      { left: 2, width: 96, parts: [], general: 1234, overflow: true },
    ]) {
      const measured: string[] = [];
      formattedTrace(' 1234', numberFormat, 100, measured);
      expect(measured.length).toBeGreaterThan(0);
    }
  });

  it('uses point-sized fonts for cells, ghosts, and charts at every display scale', () => {
    const fonts: string[] = [];
    const transforms: number[][] = [];
    const context = {
      font: '',
      fillStyle: '',
      textAlign: '',
      textBaseline: '',
      beginPath() {}, rect() {}, clip() {},
      save() {},
      restore() {},
      setTransform(...values: number[]) { transforms.push(values); },
      clearRect() {},
      fillText() {
        fonts.push(this.font);
      },
    };
    const displayList: DisplayList = {
      width: 120,
      height: 80,
      commands: [undefined, false, true].map((chart) => ({
        op: 'text',
        x: 0,
        y: 20,
        text: 'Quarterly revenue',
        fontSize: 12,
        fontFamily: 'Calibri',
        color: '#000000',
        chart,
      })),
    };
    for (const scale of [1, 2]) {
      paintDisplayList(
        context as unknown as CanvasRenderingContext2D,
        displayList,
        scale
      );
    }
    paintDisplayList(context as unknown as CanvasRenderingContext2D, { width: 1, height: 1, commands: [] }, 2, { x: 37.5, y: 37.5 });
    expect(transforms[transforms.length - 1]).toEqual([2, 0, 0, 2, 37.5, 37.5]);
    expect(fonts.map((font) => Number.parseFloat(font))).toEqual([
      16, 16, 16, 16, 16, 16,
    ]);
  });

  it('rotates 90-degree text around the expected anchor', () => {
    const translates: number[][] = [];
    const rotates: number[] = [];
    const fills: { text: string; x: number; y: number }[] = [];
    const context = {
      font: '', fillStyle: '', textAlign: '', textBaseline: '',
      save() {}, restore() {}, setTransform() {}, clearRect() {},
      beginPath() {}, rect() {}, clip() {}, fillRect() {},
      translate(x: number, y: number) { translates.push([x, y]); },
      rotate(angle: number) { rotates.push(angle); },
      measureText() {
        return { width: 40, actualBoundingBoxAscent: 12, actualBoundingBoxDescent: 4 };
      },
      fillText(text: string, x: number, y: number) { fills.push({ text, x, y }); },
    };
    paintDisplayList(context as unknown as CanvasRenderingContext2D, {
      width: 20, height: 100,
      commands: [{ op: 'text', x: 10, y: 50, text: 'Header', fontSize: 11, color: '#000000',
        align: 'left', clip: { x: 0, y: 0, w: 20, h: 100 },
        rotationDeg: 90, rotationBox: { x: 0, y: 0, w: 20, h: 100 }, rotationValign: 'bottom',
      } as unknown as TextCmd],
    }, 1);
    expect(rotates).toEqual([-Math.PI / 2]);
    expect(translates).toHaveLength(1);
    expect(translates[0][0]).toBeCloseTo(8);
    expect(translates[0][1]).toBeCloseTo(80);
    expect(fills).toEqual([{ text: 'Header', x: 0, y: 4 }]);
  });

  it('positions vertical line boxes independently of glyph ink', () => {
    for (const [align, expectedX] of [['left', 10], ['center', 15], ['right', 20]] as const) {
      for (const [valign, expectedY] of [['top', 20], ['center', 140], ['bottom', 260]] as const) {
        const translates: number[][] = [];
        const baselines: number[] = [];
        const context = {
          font: '', fillStyle: '', textAlign: '', textBaseline: '',
          save() {}, restore() {}, setTransform() {}, clearRect() {},
          beginPath() {}, rect() {}, clip() {}, fillRect() {}, rotate() {},
          translate(x: number, y: number) { translates.push([x, y]); },
          measureText(text: string) {
            return {
              width: 40,
              actualBoundingBoxAscent: text === 'ID' ? 10 : 12,
              actualBoundingBoxDescent: text === 'ID' ? 0 : 4,
              fontBoundingBoxAscent: 12,
              fontBoundingBoxDescent: 4,
            };
          },
          fillText(_text: string, _x: number, y: number) { baselines.push(y); },
        };
        paintDisplayList(context as unknown as CanvasRenderingContext2D, {
          width: 30, height: 284,
          commands: ['ID', 'Fundplatz'].map<TextCmd>((text) => ({
            op: 'text', x: 15, y: 142, text, fontSize: 11, color: '#000000', align,
            clip: { x: 0, y: 0, w: 30, h: 284 }, rotationDeg: 90,
            rotationBox: { x: 2, y: 0, w: 26, h: 280 }, rotationValign: valign,
          })),
        }, 1);
        expect(translates).toHaveLength(2);
        for (const [x, y] of translates) {
          expect(x).toBeCloseTo(expectedX);
          expect(y).toBeCloseTo(expectedY);
        }
        expect(baselines).toEqual([4, 4]);
      }
    }
  });

  it('draws stacked text one character per line', () => {
    const fills: { text: string; x: number; y: number }[] = [];
    const context = {
      font: '', fillStyle: '', textAlign: '', textBaseline: '',
      save() {}, restore() {}, setTransform() {}, clearRect() {},
      beginPath() {}, rect() {}, clip() {}, fillRect() {},
      measureText(value: string) {
        return { width: value.length * 10, actualBoundingBoxAscent: 12, actualBoundingBoxDescent: 4 };
      },
      fillText(text: string, x: number, y: number) { fills.push({ text, x, y }); },
    };
    paintDisplayList(context as unknown as CanvasRenderingContext2D, {
      width: 20, height: 100,
      commands: [{ op: 'text', x: 10, y: 50, text: 'ABC', fontSize: 11, color: '#000000',
        align: 'center', clip: { x: 0, y: 0, w: 20, h: 100 },
        stacked: true, rotationBox: { x: 0, y: 0, w: 20, h: 100 }, rotationValign: 'top',
      } as unknown as TextCmd],
    }, 1);
    expect(fills.map((f) => f.text)).toEqual(['A', 'B', 'C']);
    const px = 11 * (96 / 72);
    expect(fills.map((f) => f.y)).toEqual([0, 1, 2].map((i) => i * px * 1.2 + px * 0.8));
  });

  it('shows hashes for a rotated number that does not fit along its direction', () => {
    const fills: string[] = [];
    const context = {
      font: '', fillStyle: '', textAlign: '', textBaseline: '',
      save() {}, restore() {}, setTransform() {}, clearRect() {},
      beginPath() {}, rect() {}, clip() {}, fillRect() {},
      translate() {}, rotate() {},
      measureText(value: string) {
        return { width: value.length * 10, actualBoundingBoxAscent: 12, actualBoundingBoxDescent: 4 };
      },
      fillText(value: string) { fills.push(value); },
    };
    paintDisplayList(context as unknown as CanvasRenderingContext2D, {
      width: 20, height: 30,
      commands: [{ op: 'text', x: 10, y: 15, text: '1234567890', fontSize: 11, color: '#000000',
        align: 'right', clip: { x: 0, y: 0, w: 20, h: 30 },
        rotationDeg: 90, rotationBox: { x: 0, y: 0, w: 20, h: 30 }, rotationValign: 'bottom',
        numberFormat: { left: 0, width: 20, parts: [], overflow: true },
      } as unknown as TextCmd],
    }, 1);
    expect(fills).toEqual(['###']);
  });

  it('fits a rotated General before falling back to hashes', () => {
    const fills: string[] = [];
    const context = {
      font: '', fillStyle: '', textAlign: '', textBaseline: '',
      save() {}, restore() {}, setTransform() {}, clearRect() {},
      beginPath() {}, rect() {}, clip() {}, fillRect() {},
      translate() {}, rotate() {},
      measureText(value: string) {
        return { width: value.length * 10, actualBoundingBoxAscent: 12, actualBoundingBoxDescent: 4 };
      },
      fillText(value: string) { fills.push(value); },
    };
    paintDisplayList(context as unknown as CanvasRenderingContext2D, {
      width: 20, height: 80,
      commands: [{ op: 'text', x: 10, y: 40, text: '1234.56789', fontSize: 11, color: '#000000',
        align: 'right', clip: { x: 0, y: 0, w: 20, h: 80 },
        rotationDeg: 90, rotationBox: { x: 0, y: 0, w: 20, h: 75 }, rotationValign: 'bottom',
        numberFormat: { left: 0, width: 20, parts: [], general: 1234.56789, overflow: true },
      } as unknown as TextCmd],
    }, 1);
    expect(fills).toEqual(['1234.57']);
  });

  it('stacks grapheme clusters on the shared line height', () => {
    const fills: { text: string; y: number }[] = [];
    const context = {
      font: '', fillStyle: '', textAlign: '', textBaseline: '',
      save() {}, restore() {}, setTransform() {}, clearRect() {},
      beginPath() {}, rect() {}, clip() {}, fillRect() {},
      measureText(value: string) {
        return { width: value.length * 10, actualBoundingBoxAscent: 2, actualBoundingBoxDescent: 1 };
      },
      fillText(text: string, _x: number, y: number) { fills.push({ text, y }); },
    };
    paintDisplayList(context as unknown as CanvasRenderingContext2D, {
      width: 20, height: 100,
      commands: [{ op: 'text', x: 10, y: 50, text: 'e\u0301AB', fontSize: 11, color: '#000000',
        align: 'center', clip: { x: 0, y: 0, w: 20, h: 100 },
        stacked: true, rotationBox: { x: 0, y: 0, w: 20, h: 100 }, rotationValign: 'top',
      } as unknown as TextCmd],
    }, 1);
    expect(fills.map((f) => f.text)).toEqual(['e\u0301', 'A', 'B']);
    const px = 11 * (96 / 72);
    expect(fills[1]!.y - fills[0]!.y).toBeCloseTo(px * 1.2, 6);
    expect(fills[2]!.y - fills[1]!.y).toBeCloseTo(px * 1.2, 6);
  });

  it('keeps underline and strike on stacked text', () => {
    const rects: number[][] = [];
    const context = {
      font: '', fillStyle: '', textAlign: '', textBaseline: '',
      save() {}, restore() {}, setTransform() {}, clearRect() {},
      beginPath() {}, rect() {}, clip() {},
      fillRect(x: number, y: number, w: number, h: number) { rects.push([x, y, w, h]); },
      measureText(value: string) {
        return { width: value.length * 10, actualBoundingBoxAscent: 12, actualBoundingBoxDescent: 4 };
      },
      fillText() {},
    };
    paintDisplayList(context as unknown as CanvasRenderingContext2D, {
      width: 20, height: 100,
      commands: [{ op: 'text', x: 10, y: 50, text: 'AB', fontSize: 11, color: '#000000',
        align: 'left', underline: true, strike: true, clip: { x: 0, y: 0, w: 20, h: 100 },
        stacked: true, rotationBox: { x: 0, y: 0, w: 20, h: 100 }, rotationValign: 'top',
      } as unknown as TextCmd],
    }, 1);
    expect(rects).toHaveLength(4);
  });

  it('paints only the visible lines of a long stack', () => {
    const fills: string[] = [];
    let measured = 0;
    const context = {
      font: '', fillStyle: '', textAlign: '', textBaseline: '',
      save() {}, restore() {}, setTransform() {}, clearRect() {},
      beginPath() {}, rect() {}, clip() {}, fillRect() {},
      measureText(value: string) {
        measured += 1;
        return { width: value.length * 10, actualBoundingBoxAscent: 12, actualBoundingBoxDescent: 4 };
      },
      fillText(value: string) { fills.push(value); },
    };
    paintDisplayList(context as unknown as CanvasRenderingContext2D, {
      width: 20, height: 60,
      commands: [{ op: 'text', x: 10, y: 30, text: 'A'.repeat(1000), fontSize: 11, color: '#000000',
        align: 'center', clip: { x: 0, y: 0, w: 20, h: 60 },
        stacked: true, rotationBox: { x: 0, y: 0, w: 20, h: 60 }, rotationValign: 'top',
      } as unknown as TextCmd],
    }, 1);
    expect(fills.length).toBeLessThanOrEqual(5);
    expect(fills.length).toBeGreaterThan(0);
    expect(measured).toBeLessThanOrEqual(5);
  });
});

describe('Canvas2D wrapped text', () => {
  function wrappedFills(text: string, align: 'left' | 'center' | 'right', valign: 'top' | 'center' | 'bottom', width = 60, maxLines?: number) {
    const fills: { text: string; x: number; y: number; align: string }[] = [];
    const context = {
      font: '', fillStyle: '', textAlign: '', textBaseline: '',
      save() {}, restore() {}, setTransform() {}, clearRect() {},
      beginPath() {}, rect() {}, clip() {}, fillRect() {},
      measureText(value: string) {
        return { width: value.length * 10, actualBoundingBoxAscent: 12, actualBoundingBoxDescent: 4 };
      },
      fillText(value: string, x: number, y: number) { fills.push({ text: value, x, y, align: this.textAlign }); },
    };
    paintDisplayList(context as unknown as CanvasRenderingContext2D, {
      width: 200, height: 200,
      commands: [{ op: 'text', x: 40, y: 50, text, fontSize: 11, color: '#000000',
        align, clip: { x: 0, y: 0, w: 200, h: 200 },
        wrap: { width, lineHeight: 18, valign, maxLines },
      } as unknown as TextCmd],
    }, 1);
    return fills;
  }

  it('breaks at explicit newlines and centres the block on the single-line baseline', () => {
    const fills = wrappedFills('PURCHASE \nTARGET', 'center', 'center', 200);
    expect(fills).toEqual([
      { text: 'PURCHASE', x: 40, y: 41, align: 'center' },
      { text: 'TARGET', x: 40, y: 59, align: 'center' },
    ]);
  });

  it('word-wraps at spaces and anchors top and bottom blocks on the baseline', () => {
    expect(wrappedFills('ab cd ef', 'left', 'top').map((f) => [f.text, f.y])).toEqual([['ab cd', 50], ['ef', 68]]);
    expect(wrappedFills('ab cd ef', 'right', 'bottom').map((f) => [f.text, f.y])).toEqual([['ab cd', 32], ['ef', 50]]);
  });

  function paintedLines(maxLines: number | undefined, zoom: number): number {
    let lines = 0;
    const context = {
      font: '', fillStyle: '', textAlign: '', textBaseline: '',
      save() {}, restore() {}, setTransform() {}, clearRect() {},
      beginPath() {}, rect() {}, clip() {}, fillRect() {},
      measureText(value: string) {
        return { width: value.length * 10, actualBoundingBoxAscent: 12, actualBoundingBoxDescent: 4 };
      },
      fillText() { lines += 1; },
    };
    paintDisplayList(context as unknown as CanvasRenderingContext2D, {
      width: 100 * zoom, height: 100 * zoom,
      commands: [{ op: 'text', x: 4 * zoom, y: 50 * zoom, text: 'a\nb\nc\nd', fontSize: 11 * zoom,
        color: '#000000', align: 'left', clip: { x: 0, y: 0, w: 100 * zoom, h: 100 * zoom },
        wrap: { width: 1000 * zoom, lineHeight: 18 * zoom, valign: 'center', maxLines },
      } as unknown as TextCmd],
    }, 1);
    return lines;
  }

  it('paints at most the wrapped lines the display list keeps, at every zoom', () => {
    expect([1, 2, 4].map((zoom) => paintedLines(2, zoom))).toEqual([2, 2, 2]);
    expect([1, 4294967295, undefined].map((maxLines) => paintedLines(maxLines, 1))).toEqual([1, 4, 4]);
  });

  it('aligns the kept lines as a block of their own', () => {
    const kept = (valign: 'top' | 'center' | 'bottom') =>
      wrappedFills('a\nb\nc', 'left', valign, 60, 2).map((f) => [f.text, f.y]);
    expect(kept('top')).toEqual([['a', 50], ['b', 68]]);
    expect(kept('center')).toEqual([['a', 41], ['b', 59]]);
    expect(kept('bottom')).toEqual([['a', 32], ['b', 50]]);
  });
});

describe('Canvas2D text runs', () => {
  const clip = { x: 0, y: 0, w: 200, h: 30 };
  const base = { op: 'text', x: 10, y: 20, text: 'ABCD', fontSize: 9, color: '#000000', clip, align: 'left' } as const;
  const px = 9 * (96 / 72);
  const redBold = { start: 0, end: 2, bold: true, color: '#ff0000' };
  const mixedWrap = {
    text: 'abcd abcd abcd abcd',
    y: 2 + 11 * (96 / 72) * 0.7,
    fontSize: 11,
    fontFamily: 'Calibri',
    clip: { x: 0, y: 0, w: 69, h: 80 },
    wrap: { width: 65, lineHeight: 56 / 3, valign: 'top' },
    runs: [{ start: 0, end: 5, fontSize: 20 }, { start: 5, end: 19, fontSize: 11 }],
  } satisfies Partial<TextCmd>;
  const measure = (value: string, font: string) =>
    value.length * Number(/([\d.]+)px/.exec(font)?.[1] ?? 0) * (/(^| )bold /.test(font) ? 0.75 : 0.5);

  interface Fill { text: string; x: number; y: number; font: unknown; fillStyle: unknown; textAlign: unknown }

  function record(cmd: Partial<TextCmd>) {
    return recordAll([cmd]);
  }

  function recordAll(cmds: Partial<TextCmd>[], canvas?: { width: number; height: number }) {
    const calls: unknown[][] = [];
    const fills: Fill[] = [];
    const measures: string[] = [];
    const measuredToward: unknown[] = [];
    const state: Record<string, unknown> = { canvas };
    const context = new Proxy(state, {
      get(target, property) {
        if (typeof property !== 'string') return undefined;
        if (property === 'measureText') {
          return (value: string) => {
            measures.push(value);
            measuredToward.push(target.direction);
            return { width: measure(value, String(target.font)) };
          };
        }
        if (property in target) return target[property];
        return (...args: unknown[]) => {
          calls.push([property, ...args]);
          if (property === 'fillText') {
            fills.push({ text: args[0] as string, x: args[1] as number, y: args[2] as number,
              font: target.font, fillStyle: target.fillStyle, textAlign: target.textAlign });
          }
        };
      },
      set(target, property, value) {
        target[String(property)] = value;
        calls.push(['set', String(property), value]);
        return true;
      },
    });
    paintDisplayList(context as unknown as CanvasRenderingContext2D, {
      width: 200, height: Math.max(30, ...cmds.map((cmd) => cmd.clip ? cmd.clip.y + cmd.clip.h : 0)),
      commands: cmds.map((cmd) => ({ ...base, ...cmd }) as TextCmd),
    }, 1);
    const fonts = calls.filter((call) => call[0] === 'set' && call[1] === 'font').map((call) => call[2]);
    return { calls, fills, measures, measuredToward, fonts };
  }

  it('paints a command without runs with the calls it made before', () => {
    const plain = [
      ['save'], ['setTransform', 1, 0, 0, 1, 0, 0], ['beginPath'], ['rect', 0, 0, 200, 30], ['clip'], ['clearRect', 0, 0, 200, 30],
      ['save'], ['beginPath'], ['rect', 0, 0, 200, 30], ['clip'],
      ['set', 'fillStyle', '#000000'], ['set', 'font', '12px sans-serif'], ['set', 'textRendering', 'geometricPrecision'],
      ['set', 'textBaseline', 'alphabetic'], ['set', 'textAlign', 'left'], ['set', 'fillStyle', '#000000'],
      ['fillText', 'ABCD', 10, 20], ['restore'], ['restore'],
    ];
    expect(record({}).calls).toEqual(plain);
    expect(record({ runs: [] }).calls).toEqual(plain);
    expect(record({ runs: [{ start: 0, end: 2 }, { start: 2, end: 4, color: '#000000' }] }).calls).toEqual(plain);
  });

  it('paints each run in its own font and colour from a running x', () => {
    const { fills } = record({ runs: [redBold, { start: 2, end: 4, fontSize: 15 }] });
    expect(fills).toEqual([
      { text: 'AB', x: 10, y: 20, font: 'bold 12px sans-serif', fillStyle: '#ff0000', textAlign: 'left' },
      { text: 'CD', x: 10 + measure('AB', 'bold 12px sans-serif'), y: 20, font: '20px sans-serif', fillStyle: '#000000', textAlign: 'left' },
    ]);
  });

  it("takes a run's family and style and paints uncovered text in the command's font", () => {
    const { fills } = record({ color: '#0000ff', fontFamily: 'Calibri', runs: [{ start: 1, end: 3, fontFamily: 'Cambria', italic: true }] });
    expect(fills.map(({ text, font, fillStyle }) => [text, font, fillStyle])).toEqual([
      ['A', '12px "Calibri", sans-serif', '#0000ff'],
      ['BC', 'italic 12px "Cambria", sans-serif', '#0000ff'],
      ['D', '12px "Calibri", sans-serif', '#0000ff'],
    ]);
    expect(fills.map((fill) => fill.x)).toEqual([10, 16, 28]);
  });

  it('underlines and strikes each run over its own width', () => {
    const { calls } = record({ runs: [{ start: 0, end: 2, underline: true }, { start: 2, end: 4, strike: true }] });
    const width = measure('AB', '12px sans-serif');
    const thickness = Math.max(px * 0.05, 0.5);
    expect(calls.filter((call) => call[0] === 'fillRect')).toEqual([
      ['fillRect', 10, 20 + px * 0.1, width, thickness],
      ['fillRect', 10 + width, 20 - px * 0.26, width, thickness],
    ]);
  });

  it('places the runs where the plain path places the whole text', () => {
    for (const [align, x] of [['center', 100], ['right', 190]] as const) {
      const plain = record({ align, x }).fills[0]!;
      expect(plain).toMatchObject({ x, textAlign: align });
      const width = measure('ABCD', '12px sans-serif');
      const left = align === 'center' ? x - width / 2 : x - width;
      const { fills } = record({ align, x, runs: [{ start: 0, end: 2, color: '#ff0000' }] });
      expect(fills.map((fill) => [fill.x, fill.textAlign])).toEqual([[left, 'left'], [left + measure('AB', '12px sans-serif'), 'left']]);
    }
  });

  it('paints a superscript or subscript run at its own size on the common baseline', () => {
    const plain = record({ runs: [redBold] }).calls;
    expect(record({ runs: [{ ...redBold, baseline: 'superscript' as const }] }).calls).toEqual(plain);
    expect(record({ runs: [{ ...redBold, baseline: 'subscript' as const }] }).calls).toEqual(plain);
  });

  it('paints rotated and stacked text as without runs', () => {
    const layouts: Partial<TextCmd>[] = [
      { rotationDeg: 90, rotationBox: clip },
      { stacked: true, rotationBox: clip },
    ];
    for (const layout of layouts) expect(record({ ...layout, runs: [redBold] }).calls).toEqual(record(layout).calls);
  });

  it("wraps runs where their own fonts break the line and paints each line's pieces in those fonts", () => {
    const wrap = { width: 35, lineHeight: 16, valign: 'top' } as const;
    const runs = [redBold, { start: 3, end: 9, fontSize: 15 }];
    const cmd = { text: 'AB CDE FG', clip: { ...clip, h: 80 }, wrap, runs };
    const { fills } = record(cmd);
    expect(fills.map(({ y, ...fill }) => fill)).toEqual([
      { text: 'AB', x: 10, font: 'bold 12px sans-serif', fillStyle: '#ff0000', textAlign: 'left' },
      { text: 'CDE', x: 10, font: '20px sans-serif', fillStyle: '#000000', textAlign: 'left' },
      { text: 'FG', x: 10, font: '20px sans-serif', fillStyle: '#000000', textAlign: 'left' },
    ]);
    [20, 41.6, 41.6 + 16 * (15 / 9)].forEach((y, index) => expect(fills[index]!.y).toBeCloseTo(y));
    const centred = record({ ...cmd, align: 'center', x: 100 }).fills;
    expect(centred.map((fill) => fill.x)).toEqual([100 - 18 / 2, 100 - 30 / 2, 100 - 20 / 2]);
    const kept = record({ ...cmd, wrap: { ...wrap, maxLines: 2 } }).fills;
    expect(kept).toEqual(fills.slice(0, 2));
  });

  it('paints all four words and uses the measured line sizes for vertical alignment', () => {
    const { clip, wrap, y } = mixedWrap;
    const largeHeight = wrap.lineHeight * (20 / 11);
    const ascentDelta = (20 - 11) * (96 / 72) * 0.7;
    const extraHeight = largeHeight + 2 * wrap.lineHeight;
    const top = [ascentDelta, largeHeight, largeHeight + wrap.lineHeight, extraHeight];
    const centerY = (clip.h + 11 * (96 / 72) * 0.5) / 2;
    const bottomY = clip.h - 2 - 11 * (96 / 72) * 0.2;
    for (const [valign, anchor] of [
      ['top', y], ['center', centerY - extraHeight / 2], ['bottom', bottomY - extraHeight],
    ] as const) {
      const baseline = valign === 'top' ? y : valign === 'center' ? centerY : bottomY;
      const { fills } = record({ ...mixedWrap, y: baseline, wrap: { ...wrap, valign } });
      expect(fills.map(({ text }) => text)).toEqual(['abcd', 'abcd', 'abcd', 'abcd']);
      fills.forEach((fill, index) => expect(fill.y).toBeCloseTo(top[index]! + anchor));
    }
  });

  it('only paints mixed-size lines intersecting the short cell clip', () => {
    const short = { ...mixedWrap.clip, h: 20 * (96 / 72) };
    const { calls, fills } = record({ ...mixedWrap, clip: short });
    const afterClear = calls.slice(calls.findIndex((call) => call[0] === 'clearRect') + 1);
    expect(afterClear.slice(0, 4)).toEqual([['save'], ['beginPath'], ['rect', 0, 0, short.w, short.h], ['clip']]);
    expect(fills.map(({ text }) => text)).toEqual(['abcd']);
  });

  it('anchors bottom and center alignment to the last line at its own size', () => {
    const ascent = (96 / 72) * 0.7;
    const descent = (96 / 72) * 0.2;
    const tall = { ...clip, h: 60 };
    const lineHeight = 20;
    for (const lastSize of [5, 24]) {
      for (const valign of ['bottom', 'center'] as const) {
        const baseline = (size: number) => valign === 'bottom'
          ? tall.h - 2 - size * descent
          : (tall.h + size * (ascent - descent)) / 2;
        const { fills } = record({
          text: 'A\nB', clip: tall, y: baseline(11), fontSize: 11,
          wrap: { width: 40, lineHeight, valign },
          runs: [{ start: 2, end: 3, fontSize: lastSize }],
        });
        expect(fills.map(({ text }) => text)).toEqual(['A', 'B']);
        expect(fills[0]!.y - 11 * ascent).toBeGreaterThanOrEqual(tall.y);
        expect(fills[0]!.y + 11 * descent).toBeLessThanOrEqual(tall.h);
        expect(fills[1]!.y).toBeCloseTo(baseline(lastSize) + (valign === 'center' ? lineHeight / 2 : 0));
        const single = record({
          text: 'B\nA', clip: tall, y: baseline(11), fontSize: 11,
          wrap: { width: 40, lineHeight, valign, maxLines: 1 },
          runs: [{ start: 0, end: 1, fontSize: lastSize }],
        }).fills;
        expect(single.map(({ text }) => text)).toEqual(['B']);
        expect(single[0]!.y).toBeCloseTo(baseline(lastSize));
      }
    }
  });

  it('only calls fillText for lines visible in both the row and the backing canvas', () => {
    const cmd = {
      text: 'a\n'.repeat(2000), fontSize: 11, y: 12,
      clip: { ...clip, h: 20 },
      wrap: { width: 40, lineHeight: 20, valign: 'top' },
      runs: [{ start: 0, end: 1, fontSize: 12 }],
    } satisfies Partial<TextCmd>;
    expect(record(cmd).fills.map(({ text }) => text)).toEqual(['a']);
    expect(recordAll([{ ...cmd, clip }], { width: 200, height: 20 }).fills.map(({ text }) => text)).toEqual(['a']);
    const partiallyVisible = record({ ...cmd, clip: { ...clip, y: 34, h: 5 } }).fills;
    expect(partiallyVisible).toHaveLength(1);
    expect(partiallyVisible[0]!.y).toBeCloseTo(12 + 20 * (12 / 11));
  });

  it('limits mixed-size lines before aligning the kept block', () => {
    const { fills } = record({
      text: 'A\nB\nC', clip: { ...clip, h: 60 }, y: 50,
      wrap: { width: 40, lineHeight: 16, valign: 'bottom', maxLines: 2 },
      runs: [{ start: 0, end: 1, fontSize: 12 }],
    });
    expect(fills.map(({ text }) => text)).toEqual(['A', 'B']);
    expect(fills[1]!.y).toBeCloseTo(50);
  });

  it('keeps old baselines and the limit when every piece shares a size different from the base', () => {
    const { fills } = record({
      text: 'a\nb\nc',
      wrap: { width: 35, lineHeight: 16, valign: 'bottom', maxLines: 2 },
      runs: [{ start: 0, end: 5, fontSize: 14 }],
    });
    expect(fills.map(({ text, y }) => [text, y])).toEqual([['a', 4], ['b', 20]]);
  });

  it('spaces mixed one-point wraps and falls back for zero or overflowing pitch', () => {
    const cmd = {
      text: 'A\nB', fontSize: 1, clip: { ...clip, h: 60 },
      runs: [{ start: 0, end: 1, fontSize: 11 }],
    };
    const wrap = { width: 40, lineHeight: 96 / 72, valign: 'top' } as const;
    const { fills } = record({ ...cmd, wrap });
    expect(fills.map(({ text }) => text)).toEqual(['A', 'B']);
    expect(fills[1]!.y).toBeGreaterThan(fills[0]!.y);

    for (const lineHeight of [0, Number.MAX_VALUE]) {
      const { fills } = record({ ...cmd, wrap: { ...wrap, lineHeight } });
      expect(fills.map(({ text, y }) => [text, y])).toEqual([['A', 20], ['B', 20 + lineHeight]]);
    }
  });

  it('keeps the same-size wrap limit and baselines for plain text and runs', () => {
    const cmd = { text: 'a\nb\nc', wrap: { width: 35, lineHeight: 16, valign: 'bottom', maxLines: 2 } } as const;
    const plain = record(cmd).fills;
    const rich = record({ ...cmd, runs: [{ start: 4, end: 5, fontSize: 9, color: '#ff0000' }] }).fills;
    expect(plain.map(({ text, y }) => [text, y])).toEqual([['a', 4], ['b', 20]]);
    expect(rich).toEqual(plain);
  });

  it('sets the pieces of right-to-left text in the order they are seen, each in its own direction', () => {
    const plain = (start: number, end: number, bidiLevel: number) => ({ start, end, bidiLevel });
    const red = { start: 4, end: 5, bidiLevel: 1, color: '#ff0000' };
    const runs = [plain(0, 3, 0), plain(3, 4, 1), red, plain(5, 6, 1), plain(6, 9, 0)];
    for (const [align, left] of [['left', 10], ['center', 10 - 4.5 * px / 2], ['right', 10 - 4.5 * px]] as const) {
      const { calls, fills } = record({ text: 'ab אבג cd', align, runs });
      const at = (letters: number) => expect.closeTo(left + letters * px / 2, 5);
      expect(fills.map(({ text, x, fillStyle }) => [text, x, fillStyle])).toEqual([
        ['ab ', at(0), '#000000'], ['א', at(5), '#000000'], ['ב', at(4), '#ff0000'], ['ג', at(3), '#000000'], [' cd', at(6), '#000000'],
      ]);
      expect(calls.filter(([, name]) => name === 'direction').map(([, , value]) => value)).toEqual(['ltr', 'rtl', 'rtl', 'rtl', 'ltr']);
    }
    const number = record({ text: 'א 12 ב', runs: [plain(0, 2, 1), { ...plain(2, 4, 2), color: '#ff0000' }, plain(4, 6, 1)] }).fills;
    expect(number.map(({ text, x }) => [text, x])).toEqual([
      ['א ', expect.closeTo(10 + 2 * px, 5)], ['12', expect.closeTo(10 + px, 5)], [' ב', expect.closeTo(10, 5)],
    ]);
  });

  it('keeps Arabic letters joined where their style changes', () => {
    const texts = (text: string, at: number) => record({ text, runs: [
      { start: 0, end: at, bidiLevel: 1, color: '#ff0000' }, { start: at, end: text.length, bidiLevel: 1 },
    ] }).fills.map((fill) => fill.text);
    expect(texts('مرحبا', 3)).toEqual(['مرح\u200d', 'ح\u200dبا']);
    expect(texts('مرحبا', 2)).toEqual(['مر', 'حبا']);
    expect(texts('بَب', 2)).toEqual(['بَ\u200d', 'بَ\u200dب']);
    expect(texts('بب بب', 2)).toEqual(['بب', ' بب']);
    expect(texts('שלום', 2)).toEqual(['של', 'ום']);
  });

  it('measures the letters of a line joined, as it paints them, to find where it breaks', () => {
    const runs = [{ start: 0, end: 1, bidiLevel: 1, color: '#ff0000' }, { start: 1, end: 2, bidiLevel: 1 }];
    const wrap = { width: 3 * px / 2, lineHeight: 16, valign: 'top' } as const;
    const { fills, measures } = record({ text: 'بب', runs, wrap });
    expect(fills.map(({ text }) => text)).toEqual(['ب\u200d', 'ب\u200dب']);
    expect(fills[0]!.y).toBe(fills[1]!.y);
    expect(measures).not.toContain('ب');
  });

  it('keeps letters turned round that a control in the text turns', () => {
    const texts = (text: string, bidiLevel: number) => record({ text, runs: [
      { start: 0, end: 1, bidiLevel: 0 }, { start: 1, end: 4, bidiLevel, color: '#ff0000' }, { start: 4, end: 5, bidiLevel: 0 },
    ] }).fills.map((fill) => fill.text);
    expect(texts('\u202eabc\u202c', 1)).toContain('\u202eabc\u202c');
    expect(texts('\u202dאבג\u202c', 2)).toContain('\u202dאבג\u202c');
    expect(texts('א12 ', 2)).toContain('12 ');
  });

  it('tells the direction of a right-to-left piece without a letter of its own', () => {
    const { fills } = record({ text: 'א(ב 12', runs: [
      { start: 0, end: 1, bidiLevel: 1 }, { start: 1, end: 2, bidiLevel: 1, color: '#ff0000' },
      { start: 2, end: 4, bidiLevel: 1 }, { start: 4, end: 6, bidiLevel: 2 },
    ] });
    expect(fills.map(({ text }) => text)).toEqual(['א', '(\u200f', 'ב ', '12']);
  });

  it('keeps the letter a piece joins with out of sight and out of its width', () => {
    const { calls, fills, measures, measuredToward } = record({ text: 'مرحبا', runs: [
      { start: 0, end: 3, bidiLevel: 1, color: '#ff0000' }, { start: 3, end: 5, bidiLevel: 1, underline: true },
    ] });
    expect(fills.map(({ x }) => x)).toEqual([expect.closeTo(10 + px, 5), expect.closeTo(10, 5)]);
    expect(measures).toEqual(['مرح\u200d', 'ح\u200dبا', 'ح\u200d']);
    expect(measuredToward).toEqual(['rtl', 'rtl', 'rtl']);
    const clips = calls.filter(([name]) => name === 'rect').slice(2);
    expect(clips).toEqual([['rect', expect.closeTo(10 - 4 * px, 5), expect.any(Number), expect.closeTo(5 * px, 5), expect.closeTo(8 * px, 5)]]);
    const clip = calls.findIndex(([name], index) => name === 'clip' && calls[index + 1]?.[0] === 'fillText');
    expect(calls.slice(clip, clip + 3).map(([name]) => name)).toEqual(['clip', 'fillText', 'restore']);
  });

  it('breaks right-to-left text into lines before it orders each of them', () => {
    const runs = [{ start: 0, end: 3, bidiLevel: 1, color: '#ff0000' }, { start: 3, end: 8, bidiLevel: 1 }];
    const wrap = { width: 2.6 * px, lineHeight: 16, valign: 'top' } as const;
    const fills = record({ text: 'אב גד הו', runs, wrap }).fills.map(({ text, x, y }) => [text, x, y]);
    expect(fills.map(([text]) => text).join('|')).toBe('אב |גד|הו');
    expect(fills[0]![1]).toBeGreaterThan(fills[1]![1] as number);
    expect(fills[2]![2]).toBeGreaterThan(fills[0]![2] as number);
  });

  it('draws a cell whose lines run from right to left in that direction', () => {
    const wrap = { width: 400, lineHeight: 16, valign: 'top' } as const;
    for (const cmd of [{}, { wrap }, { rotationDeg: 45 }, { align: 'right' as const }]) {
      const text = 'שלום abc!';
      const { calls } = record({ text, rtl: true, ...cmd });
      const turned = calls.findIndex(([, name, value]) => name === 'direction' && value === 'rtl');
      expect(turned).toBeGreaterThan(-1);
      expect(turned).toBeLessThan(calls.findIndex(([name]) => name === 'fillText'));
      expect(record({ text, ...cmd }).calls.some(([, name]) => name === 'direction')).toBe(false);
    }
  });

  it('paints right-to-left text whose runs carry no level as without runs', () => {
    for (const text of ['שלום עולם', 'abc אבג 123', 'مرحبا']) {
      expect(record({ text, runs: [redBold] }).calls).toEqual(record({ text }).calls);
    }
  });

  it('splits inside a ligature, a combining sequence or a surrogate pair and paints all the text', () => {
    const red = (end: number) => [{ start: 0, end, color: '#ff0000' }];
    const pieces = (text: string, end: number) => record({ text, runs: red(end) }).fills.map((fill) => [fill.text, fill.fillStyle]);
    expect(pieces('office', 2)).toEqual([['of', '#ff0000'], ['fice', '#000000']]);
    expect(record({ text: 'éx', runs: [{ start: 1, end: 3, color: '#ff0000' }] }).fills.map((fill) => [fill.text, fill.fillStyle]))
      .toEqual([['e', '#000000'], ['́x', '#ff0000']]);
    expect(pieces('A😀B', 2)).toEqual([['A', '#ff0000'], ['😀B', '#000000']]);
  });

  it('sets the clip once around all runs, as the plain path sets it around the whole text', () => {
    const narrow = { x: 0, y: 0, w: 25, h: 30 };
    const { calls } = record({ clip: narrow, runs: [redBold] });
    const painted = calls.slice(calls.findIndex((call) => call[0] === 'clearRect') + 1)
      .map((call) => call[0]).filter((name) => name !== 'set');
    expect(painted).toEqual(['save', 'beginPath', 'rect', 'clip', 'fillText', 'fillText', 'restore', 'restore']);
    expect(calls.filter((call) => call[0] === 'rect')[1]).toEqual(['rect', 0, 0, 25, 30]);
  });

  it('never enters the run code or the span breaker for commands without runs', () => {
    const pieces = spyOn(textRuns, 'runPieces');
    const runLines = spyOn(textRuns, 'wrapRunLines');
    const spans = spyOn(breaker, 'wrapSpans');
    const wrap = { width: 35, lineHeight: 16, valign: 'top' } as const;
    try {
      recordAll([
        {},
        { runs: [] },
        { text: 'AB CDE FG', wrap },
        { rotationDeg: 90, rotationBox: clip },
        { stacked: true, rotationBox: clip },
      ]);
      expect(pieces).not.toHaveBeenCalled();
      expect(runLines).not.toHaveBeenCalled();
      expect(spans).not.toHaveBeenCalled();
      recordAll([{ text: 'AB CDE FG', wrap, runs: [redBold] }]);
      expect(pieces).toHaveBeenCalledTimes(1);
      expect(runLines).toHaveBeenCalledTimes(1);
      expect(spans).toHaveBeenCalledTimes(1);
    } finally {
      pieces.mockRestore();
      runLines.mockRestore();
      spans.mockRestore();
    }
  });

  it('sets each font only when it changes and measures each piece once on one line', () => {
    const blueBold = { start: 2, end: 4, bold: true, color: '#0000ff' };
    const { fills, fonts, measures } = record({ text: 'ABCDEF', runs: [redBold, blueBold] });
    expect(fills.map(({ text, x, font, fillStyle }) => [text, x, font, fillStyle])).toEqual([
      ['AB', 10, 'bold 12px sans-serif', '#ff0000'],
      ['CD', 28, 'bold 12px sans-serif', '#0000ff'],
      ['EF', 46, '12px sans-serif', '#000000'],
    ]);
    expect(fonts).toEqual([
      '12px sans-serif', 'bold 12px sans-serif', '12px sans-serif', 'bold 12px sans-serif', '12px sans-serif',
    ]);
    expect(measures).toEqual(['AB', 'CD', 'EF']);
  });

  it('measures each piece of a wrapped command once, reusing the widths found while breaking', () => {
    const wrap = { width: 35, lineHeight: 16, valign: 'top' } as const;
    const runs = [redBold, { start: 3, end: 9, fontSize: 15 }];
    const { fills, fonts, measures } = record({ text: 'AB CDE FG', clip: { ...clip, h: 80 }, wrap, runs });
    expect(fills.map(({ text, font }) => [text, font])).toEqual([
      ['AB', 'bold 12px sans-serif'],
      ['CDE', '20px sans-serif'],
      ['FG', '20px sans-serif'],
    ]);
    expect(fonts).toEqual([
      '12px sans-serif', 'bold 12px sans-serif', '12px sans-serif', '20px sans-serif', 'bold 12px sans-serif',
      '20px sans-serif',
    ]);
    expect(measures).toEqual(['AB', ' ', 'CDE FG', 'CDE', 'FG']);
  });
});

describe('wrapped text breaker', () => {
  it('follows the rules shared with the Rust breaker', () => {
    const Segmenter = (Intl as unknown as {
      Segmenter: new (locales: undefined, options: { granularity: 'grapheme' }) => { segment(value: string): Iterable<unknown> };
    }).Segmenter;
    const segmenter = new Segmenter(undefined, { granularity: 'grapheme' });
    const graphemes = (run: string) => [...segmenter.segment(run)].length;
    for (const { text, width, lines } of wrapFixture) expect(wrapLines(text, width, graphemes)).toEqual(lines);
  });

  it('breaks spans as it breaks lines on every shared case', () => {
    const Segmenter = (Intl as unknown as {
      Segmenter: new (locales: undefined, options: { granularity: 'grapheme' }) => { segment(value: string): Iterable<unknown> };
    }).Segmenter;
    const segmenter = new Segmenter(undefined, { granularity: 'grapheme' });
    const graphemes = (run: string) => [...segmenter.segment(run)].length;
    for (const { text, width, lines } of wrapFixture) {
      const spans = wrapSpans(text, width, (start, end) => graphemes(text.slice(start, end)));
      expect(spans.map(([start, end]) => text.slice(start, end))).toEqual(lines);
      expect(spans.map(([start, end]) => text.slice(start, end))).toEqual(wrapLines(text, width, graphemes));
    }
  });

  it('breaks spans measured per run as the Rust breaker does', () => {
    for (const { text, width, runs, lines } of richWrapFixture) {
      expect([...text].every((char) => char.charCodeAt(0) < 128)).toBe(true);
      const advance = (index: number) => runs.find((run) => index < run.end)?.advance ?? 0;
      const measure = (start: number, end: number) => {
        let sum = 0;
        for (let index = start; index < end; index += 1) sum += advance(index);
        return sum;
      };
      expect(wrapSpans(text, width, measure).map(([start, end]) => text.slice(start, end))).toEqual(lines);
    }
  });

  it('measures each text a bounded number of times', () => {
    let calls = 0;
    let measured = 0;
    const measure = (run: string) => {
      calls += 1;
      measured += run.length;
      return run.replace(/\u200b/g, '').length;
    };
    const unbreakable = `aa${'\u200b'.repeat(32_765)}`;
    expect(wrapLines(unbreakable, 1.5, measure)).toEqual([unbreakable.slice(0, 1), unbreakable.slice(1)]);
    expect(calls).toBeLessThanOrEqual(64);
    expect(measured).toBeLessThanOrEqual(8 * unbreakable.length);

    calls = 0;
    measured = 0;
    const spaced = 'a '.repeat(16_383);
    expect(wrapLines(spaced, Number.NaN, measure)).toEqual([spaced]);
    expect(calls).toBeLessThanOrEqual(64);
    expect(measured).toBeLessThanOrEqual(8 * spaced.length);
  });
});

describe('Canvas2D images', () => {
  it('draws the kept crop of a resolved image over its rect inside its clip', () => {
    const calls: unknown[][] = [];
    const context = {
      save() {}, restore() {}, setTransform() {}, clearRect() {}, beginPath() {}, clip() {},
      rect(...args: number[]) { calls.push(['rect', ...args]); },
      drawImage(...args: unknown[]) { calls.push(['drawImage', ...args]); },
    };
    const bitmap = { width: 200, height: 100 } as ImageBitmap;
    const dl = { width: 400, height: 300, commands: [
      { op: 'image', x: 10, y: 20, w: 80, h: 40, assetId: 'xl/media/image1.png',
        crop: { left: 0.25, bottom: 0.5 }, clip: { x: 0, y: 0, w: 50, h: 300 } },
      { op: 'image', x: 0, y: 0, w: 10, h: 10, assetId: 'xl/media/missing.png' },
    ] } as DisplayList;
    const requested: string[] = [];
    paintDisplayList(context as unknown as CanvasRenderingContext2D, dl, 1, undefined, {
      resolveImage: (assetId) => { requested.push(assetId); return assetId === 'xl/media/image1.png' ? bitmap : null; },
    });
    expect(requested).toEqual(['xl/media/image1.png', 'xl/media/missing.png']);
    expect(calls).toEqual([
      ['rect', 0, 0, 400, 300],
      ['rect', 0, 0, 50, 300],
      ['drawImage', bitmap, 50, 0, 150, 50, 10, 20, 80, 40],
    ]);
  });

  it('mirrors a picture, then turns it about the middle of its rect', () => {
    const calls: unknown[][] = [];
    const record = (name: string) => (...args: unknown[]) => { calls.push([name, ...args]); };
    const context = {
      setTransform() {}, clearRect() {}, beginPath() {}, clip() {}, rect() {},
      save: record('save'), restore: record('restore'), translate: record('translate'),
      rotate: record('rotate'), scale: record('scale'), drawImage: record('drawImage'),
    };
    const bitmap = { width: 200, height: 100 } as ImageBitmap;
    const paint = (turn: ImageCmd['turn']) => {
      calls.length = 0;
      const command = { op: 'image', x: 10, y: 20, w: 80, h: 40, assetId: 'a', crop: { left: 0.5 }, turn };
      paintDisplayList(context as unknown as CanvasRenderingContext2D,
        { width: 400, height: 300, commands: [command] } as DisplayList, 1, undefined, { resolveImage: () => bitmap });
      const at = calls.findIndex(([name]) => name === 'translate');
      return calls.slice(at, at + 5);
    };
    expect(paint({ rotationDeg: 90, flipH: true })).toEqual([
      ['translate', 50, 40], ['rotate', Math.PI / 2], ['scale', -1, 1],
      ['drawImage', bitmap, 100, 0, 100, 100, -40, -20, 80, 40], ['restore'],
    ]);
    expect(paint({ flipV: true }).slice(1, 3)).toEqual([['rotate', 0], ['scale', 1, -1]]);
  });

  it('gives the host the size of the whole picture, and paints the same for a host that reads only the asset', () => {
    const paint = (resolveImage: NonNullable<PaintOptions['resolveImage']>) => {
      const calls: unknown[][] = [];
      const context = {
        save() {}, restore() {}, setTransform() {}, clearRect() {}, beginPath() {}, clip() {}, rect() {},
        drawImage(...args: unknown[]) { calls.push(args); },
      };
      paintDisplayList(context as unknown as CanvasRenderingContext2D, { width: 400, height: 300, commands: [
        { op: 'image', x: 10, y: 20, w: 80, h: 40, assetId: 'a.png' },
        { op: 'image', x: 10, y: 20, w: 80, h: 40, assetId: 'b.png', crop: { left: 0.25, right: 0.25, bottom: 0.5 } },
      ] } as DisplayList, 2, undefined, { resolveImage });
      return calls;
    };
    const bitmap = { width: 200, height: 100 } as ImageBitmap;
    const sizes: unknown[] = [];
    const sized = paint((assetId, drawn) => { sizes.push([assetId, drawn]); return bitmap; });
    expect(sizes).toEqual([['a.png', { width: 160, height: 80 }], ['b.png', { width: 320, height: 160 }]]);
    expect(sized).toHaveLength(2);
    expect(paint((_assetId) => bitmap)).toEqual(sized);
  });

  it('turns a photo in a turned box by the box alone', () => {
    const drawn: unknown[][] = [];
    const context = {
      setTransform() {}, clearRect() {}, beginPath() {}, clip() {}, rect() {}, save() {}, restore() {},
      translate() {}, rotate() {}, scale() {}, transform: (...args: number[]) => { drawn.push(['transform', ...args]); },
      drawImage: (...args: unknown[]) => { drawn.push(['drawImage', ...args.slice(5)]); },
    };
    const photo = keepQuarterTurn({ width: 200, height: 100 } as ImageBitmap, { orientation: 6, width: 200, height: 100 });
    const paint = (turn: ImageCmd['turn']) => {
      drawn.length = 0;
      const command = { op: 'image', x: 10, y: 20, w: 40, h: 80, assetId: 'a', turn };
      paintDisplayList(context as unknown as CanvasRenderingContext2D,
        { width: 400, height: 300, commands: [command] } as DisplayList, 1, undefined, { resolveImage: () => photo });
      return [...drawn];
    };
    expect(paint({ rotationDeg: 90 })).toEqual([['drawImage', -20, -40, 40, 80]]);
    expect(paint(undefined).map(([name]) => name)).toEqual(['transform', 'drawImage']);
  });

  it('skips images when the host resolves none', () => {
    const context = {
      save() {}, restore() {}, setTransform() {}, clearRect() {}, beginPath() {}, rect() {}, clip() {},
      drawImage() { throw new Error('unexpected drawImage'); },
    };
    const dl = { width: 40, height: 40, commands: [
      { op: 'image', x: 0, y: 0, w: 10, h: 10, assetId: 'xl/media/image1.png' },
    ] } as DisplayList;
    paintDisplayList(context as unknown as CanvasRenderingContext2D, dl, 1);
  });
});
