import { beforeAll, describe, expect, it, mock, spyOn } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import {
  buildDisplayListJson,
  preloadLayoutWasm,
  registerMeasureFont,
} from '../../wasm/layout';
import {
  drawDisplayPage,
  drawGlyphRunPrimitive,
  drawPrimitive,
  rasterizeDisplayPageToBackBuffer,
  releaseOffscreenPageCanvas,
  sizeCanvasForPage,
  withFontFamilies,
} from './canvasBackend';
import type {
  DecorationPrimitive,
  DisplayList,
  DisplayPaintClip,
  GlyphRunPrimitive,
  TextRunPrimitive,
} from './displayList';
import { GlyphCache } from '../../../../../shared/glyphCache';

interface Bounds {
  left: number;
  right: number;
  top: number;
  bottom: number;
}

interface PaintedBounds extends Bounds {
  naturalLeft: number;
  naturalRight: number;
  naturalTop: number;
  naturalBottom: number;
}

interface TextInk {
  width: number;
  ascent: number;
  descent: number;
}

interface CanvasState {
  clip: Bounds;
  transform: Pick<DOMMatrix, 'a' | 'b' | 'c' | 'd' | 'e' | 'f'>;
}

interface FakeGlyphPath {
  width: number;
  height: number;
}

const FONT = resolve(
  import.meta.dir,
  '../../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'
);

let fontId = -1;

beforeAll(async () => {
  await preloadLayoutWasm();
  fontId = registerMeasureFont(new Uint8Array(readFileSync(FONT)));
}, 30_000);

function textRun(
  text: string,
  x: number,
  width: number,
  family: string,
  rtl: boolean = false,
  paintClip?: DisplayPaintClip
): TextRunPrimitive {
  return {
    kind: 'text',
    text,
    x,
    baselineY: 20,
    width,
    paintClip,
    font: `16px "${family}"`,
    color: '#000000',
    rtl,
  };
}

function intersect(a: Bounds, b: Bounds): Bounds {
  const left = Math.max(a.left, b.left);
  const right = Math.max(left, Math.min(a.right, b.right));
  const top = Math.max(a.top, b.top);
  const bottom = Math.max(top, Math.min(a.bottom, b.bottom));
  return { left, right, top, bottom };
}

function recordingContext(textInk: ReadonlyMap<string, TextInk>): {
  ctx: CanvasRenderingContext2D;
  paints: PaintedBounds[];
} {
  const paints: PaintedBounds[] = [];
  const stack: CanvasState[] = [];
  let state: CanvasState = {
    clip: { left: -Infinity, right: Infinity, top: -Infinity, bottom: Infinity },
    transform: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 },
  };
  let path: Bounds | undefined;

  const transformedBounds = (x: number, y: number, width: number, height: number): Bounds => {
    const { a, b, c, d, e, f } = state.transform;
    const left = a * x + c * y + e;
    const top = b * x + d * y + f;
    return {
      left: left + Math.min(0, a * width) + Math.min(0, c * height),
      right: left + Math.max(0, a * width) + Math.max(0, c * height),
      top: top + Math.min(0, b * width) + Math.min(0, d * height),
      bottom: top + Math.max(0, b * width) + Math.max(0, d * height),
    };
  };

  const record = (natural: Bounds): void => {
    const painted = intersect(natural, state.clip);
    paints.push({
      ...painted,
      naturalLeft: natural.left,
      naturalRight: natural.right,
      naturalTop: natural.top,
      naturalBottom: natural.bottom,
    });
  };

  const ctx = {
    save(): void {
      stack.push({
        clip: { ...state.clip },
        transform: { ...state.transform },
      });
    },
    restore(): void {
      state = stack.pop() ?? state;
    },
    beginPath(): void {
      path = undefined;
    },
    rect(x: number, y: number, width: number, height: number): void {
      path = transformedBounds(x, y, width, height);
    },
    clip(): void {
      if (path) state.clip = intersect(state.clip, path);
    },
    translate(x: number, y: number): void {
      const { a, b, c, d } = state.transform;
      state.transform.e += a * x + c * y;
      state.transform.f += b * x + d * y;
    },
    scale(x: number, y: number): void {
      state.transform.a *= x;
      state.transform.b *= x;
      state.transform.c *= y;
      state.transform.d *= y;
    },
    rotate(angle: number): void {
      const { a, b, c, d, e, f } = state.transform;
      const cos = Math.cos(angle);
      const sin = Math.sin(angle);
      state.transform = {
        a: a * cos + c * sin,
        b: b * cos + d * sin,
        c: c * cos - a * sin,
        d: d * cos - b * sin,
        e,
        f,
      };
    },
    getTransform() {
      return { ...state.transform };
    },
    resetTransform(): void {
      state.transform = { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 };
    },
    fill(pathToFill: Path2D): void {
      const glyph = pathToFill as unknown as FakeGlyphPath;
      record(transformedBounds(0, 0, glyph.width, glyph.height));
    },
    fillText(text: string, x: number, y: number): void {
      const ink = textInk.get(text) ?? { width: 0, ascent: 0, descent: 0 };
      record(transformedBounds(x, y - ink.ascent, ink.width, ink.ascent + ink.descent));
    },
  } as unknown as CanvasRenderingContext2D;
  return { ctx, paints };
}

function syntheticMixedFamilyDisplayList(): DisplayList {
  const first = '@@@@@@@@@@@@@@@@@@@@';
  const input = {
    measured: [
      {
        block: {
          kind: 'paragraph',
          id: 0,
          runs: [
            {
              kind: 'text',
              text: first,
              pmStart: 1,
              pmEnd: 21,
              fontFamily: 'Liberation Sans',
              fontSize: 12,
            },
            {
              kind: 'text',
              text: 'next',
              pmStart: 21,
              pmEnd: 25,
              fontFamily: 'Unregistered Face',
              fontSize: 12,
            },
          ],
          attrs: { defaultFontFamily: 'Liberation Sans', defaultFontSize: 12 },
          pmStart: 0,
          pmEnd: 26,
        },
        measure: {
          kind: 'paragraph',
          totalHeight: 18.4,
          lines: [
            {
              headRun: 0,
              headChar: 0,
              tailRun: 1,
              tailChar: 4,
              width: 384,
              ascent: 12.8,
              descent: 3.2,
              lineHeight: 18.4,
              syntheticFallback: true,
            },
          ],
        },
      },
    ],
    fontChains: { 'liberation sans|0|0': [fontId] },
    options: {},
    layout: {
      pages: [
        {
          size: { w: 816, h: 1056 },
          margins: { top: 96, right: 96, bottom: 96, left: 96 },
          number: 1,
          fragments: [
            {
              kind: 'paragraph',
              blockId: 0,
              x: 96,
              y: 96,
              width: 624,
              height: 18.4,
              fromLine: 0,
              toLine: 1,
              pmStart: 0,
              pmEnd: 26,
            },
          ],
        },
      ],
    },
  };
  return JSON.parse(buildDisplayListJson(JSON.stringify(input))) as DisplayList;
}

describe('Canvas page extents', () => {
  it.each(['direct', 'back buffer'] as const)(
    'keeps fractional page edges in the %s raster',
    async (mode) => {
      let width = 0;
      let height = 0;
      let resizes = 0;
      const context = {
        scale: mock(() => {}),
        resetTransform: mock(() => {}),
        clearRect: mock(() => {}),
      } as unknown as CanvasRenderingContext2D;
      const canvas = {
        get width() {
          return width;
        },
        set width(value: number) {
          width = Math.trunc(value);
          resizes += 1;
        },
        get height() {
          return height;
        },
        set height(value: number) {
          height = Math.trunc(value);
          resizes += 1;
        },
        style: { width: '', height: '' },
        getContext: () => context,
      };
      const page = {
        pageIndex: 0,
        width: 11906 / 15,
        height: 16838 / 15,
        primitives: [],
      };
      if (mode === 'direct') {
        sizeCanvasForPage(canvas, context, page, 1.25, 1.25);
        expect(canvas.style.width).toBe(`${page.width * 1.25}px`);
        expect(canvas.style.height).toBe(`${page.height * 1.25}px`);
      } else {
        for (let frame = 0; frame < 2; frame += 1) {
          await rasterizeDisplayPageToBackBuffer(
            canvas as unknown as HTMLCanvasElement,
            page,
            {},
            1.25,
            1.25
          );
        }
        expect(resizes).toBe(2);
      }
      expect(canvas.width).toBe(1241);
      expect(canvas.height).toBe(1754);
      expect(context.scale).toHaveBeenLastCalledWith(1.5625, 1.5625);
    }
  );
});

describe('Canvas page layers', () => {
  it.each([undefined, 2])(
    'paints the watermark prefix (%s) under the header, footer and body',
    async (watermarkPrimitiveCount) => {
      const painted: string[] = [];
      const context = {
        fillStyle: '',
        clearRect: () => {},
        fillRect(this: { fillStyle: string }) {
          painted.push(this.fillStyle);
        },
      } as unknown as CanvasRenderingContext2D;
      const rect = (fill: string) => ({ kind: 'rect' as const, x: 0, y: 0, w: 10, h: 10, fill });
      const watermark = watermarkPrimitiveCount === undefined
        ? []
        : [rect('watermark'), rect('wash')];
      await drawDisplayPage(context, {
        pageIndex: 0,
        width: 20,
        height: 20,
        background: '#fefefe',
        primitives: [...watermark, rect('behind'), rect('body'), rect('front')],
        watermarkPrimitiveCount,
        header: {
          rId: 'rIdHeader',
          kind: 'header',
          y: 0,
          height: 10,
          primitives: [rect('header')],
        },
        footer: {
          rId: 'rIdFooter',
          kind: 'footer',
          y: 10,
          height: 10,
          primitives: [rect('footer')],
        },
        noteAreas: [{ kind: 'footnote', y: 10, height: 10, primitives: [rect('note')] }],
      } as unknown as Parameters<typeof drawDisplayPage>[1]);
      expect(painted).toEqual([
        '#fefefe',
        ...watermark.map((primitive) => primitive.fill),
        'header',
        'footer',
        'behind',
        'body',
        'front',
        'note',
      ]);
    }
  );
});

describe('Canvas glyph baselines', () => {
  const run: GlyphRunPrimitive = {
    kind: 'glyphRun', fontId: 1, size: 16, color: '#000000', text: 'ab',
    docStart: 1, docEnd: 3,
    glyphs: [
      { id: 1, x: 10.25, y: 100.37, cluster: 0 },
      { id: 2, x: 18.5, y: 101.21, cluster: 1 },
    ],
  };
  const glyphCache = {
    get: () => ({ path: { width: 2048, height: 2048 }, upem: 2048 }),
  } as unknown as GlyphCache;

  it('snaps only device-space y at 75 percent zoom with a fractional offset', () => {
    const { ctx } = recordingContext(new Map());
    ctx.translate(0.125, 0.375);
    ctx.scale(0.75, 0.75);
    const { a, d, e, f } = ctx.getTransform();
    const origins: Array<[number, number]> = [];
    ctx.fill = () => {
      const { e, f } = ctx.getTransform();
      origins.push([e, f]);
    };

    drawGlyphRunPrimitive(ctx, run, { glyphCache });

    expect(origins).toHaveLength(run.glyphs.length);
    const first = d * run.glyphs[0].y + f;
    const shift = Math.round(first) - first;
    expect(origins[0][1]).toBeCloseTo(Math.round(first), 10);
    run.glyphs.forEach(({ x, y }, i) => {
      expect(origins[i][0]).toBe(a * x + e);
      expect(origins[i][1]).toBeCloseTo(d * y + f + shift, 10);
    });
  });

  it('moves a combining mark with its base, keeping their shaped separation', () => {
    const { ctx } = recordingContext(new Map());
    ctx.scale(0.75, 0.75);
    const origins: number[] = [];
    ctx.fill = () => { origins.push(ctx.getTransform().f); };
    const marked: GlyphRunPrimitive = {
      ...run,
      text: 'e\u0301',
      glyphs: [
        { id: 1, x: 10, y: 100.68, cluster: 0 },
        { id: 2, x: 10, y: 97.99, cluster: 0 },
      ],
    };

    drawGlyphRunPrimitive(ctx, marked, { glyphCache });

    expect(origins[0] - origins[1]).toBeCloseTo(0.75 * (100.68 - 97.99), 10);
  });

  it.each([
    { scale: 1, rotationDeg: 0 },
    { scale: 2, rotationDeg: 0 },
    { scale: 0.75, rotationDeg: 30 },
  ])('preserves glyph translates at scale $scale and rotation $rotationDeg', ({ scale, rotationDeg }) => {
    const { ctx } = recordingContext(new Map());
    ctx.translate(0.125, 0.375);
    ctx.scale(scale, scale);
    const translate = spyOn(ctx, 'translate');

    drawGlyphRunPrimitive(ctx, { ...run, rotationDeg }, { glyphCache });

    expect(translate.mock.calls.slice(-run.glyphs.length)).toEqual(run.glyphs.map(({ x, y }) => [x, y]));
  });

  it('does not change the display-list glyph positions while it paints', () => {
    const { ctx } = recordingContext(new Map());
    ctx.translate(0.125, 0.375);
    ctx.scale(0.75, 0.75);
    const primitive = structuredClone(run);

    drawGlyphRunPrimitive(ctx, primitive, { glyphCache });

    expect(primitive.glyphs).toEqual(run.glyphs);
  });

  it.each([
    { name: 'no getTransform', value: undefined },
    { name: 'a getTransform that returns null', value: () => null },
    { name: 'a getTransform that throws', value: () => { throw new Error('no transform'); } },
  ])('paints outlines unsnapped, without a fallback, on a context with $name', ({ value }) => {
    const { ctx } = recordingContext(new Map());
    ctx.scale(0.75, 0.75);
    Object.defineProperty(ctx, 'getTransform', { value });
    const translate = spyOn(ctx, 'translate');
    const fallbacks: unknown[] = [];

    drawGlyphRunPrimitive(ctx, run, { glyphCache, onGlyphFallback: (error) => fallbacks.push(error) });

    expect(fallbacks).toEqual([]);
    expect(translate.mock.calls.slice(-run.glyphs.length)).toEqual(run.glyphs.map(({ x, y }) => [x, y]));
  });
});

describe('Canvas text-run slot clipping', () => {
  it('clips a Rust-shaped run from a synthetic mixed-family line', async () => {
    const list = syntheticMixedFamilyDisplayList();
    const glyphRun = list.pages[0].primitives.find(
      (primitive): primitive is GlyphRunPrimitive =>
        primitive.kind === 'glyphRun' && primitive.text.startsWith('@')
    );
    const nextRun = list.pages[0].primitives.find(
      (primitive): primitive is TextRunPrimitive =>
        primitive.kind === 'text' && primitive.text === 'next'
    );
    if (!glyphRun?.paintClip || !nextRun?.paintClip) {
      throw new Error('synthetic line did not emit paint clips');
    }

    const clipRight = glyphRun.paintClip.x + glyphRun.paintClip.w;
    const shapedRight = Math.max(
      ...glyphRun.glyphs.map((glyph) => glyph.x + (glyph.advance ?? 0))
    );
    expect(glyphRun.paintClip).toEqual({ x: 96, w: 320 });
    expect(nextRun.paintClip).toEqual({ x: 416, w: 64 });
    expect(shapedRight).toBeGreaterThan(clipRight);

    const glyphPath = { width: 2048, height: 2048 } as unknown as Path2D;
    const glyphCache = {
      get: () => ({ path: glyphPath, upem: 2048 }),
    } as unknown as GlyphCache;
    const { ctx, paints } = recordingContext(
      new Map([['next', { width: 64, ascent: 12.8, descent: 3.2 }]])
    );
    const warn = spyOn(console, 'warn').mockImplementation(() => {});
    try {
      await drawPrimitive(ctx, glyphRun, { glyphCache });
      await drawPrimitive(ctx, nextRun);
      expect(warn).toHaveBeenCalledTimes(1);
    } finally {
      warn.mockRestore();
    }

    const glyphPaints = paints.slice(0, glyphRun.glyphs.length);
    expect(glyphPaints.some((paint) => paint.naturalRight > nextRun.x)).toBe(true);
    expect(glyphPaints.every((paint) => paint.right <= nextRun.x)).toBe(true);
    expect(paints.at(-1)?.left).toBe(nextRun.x);
  });

  it('keeps wide browser glyphs out of the following run', async () => {
    const probes = [
      {
        text: '@@@@@@@@@@',
        family: 'Liberation Sans',
        reservedEm: 10,
        naturalEm: 10.151,
      },
      { text: '⸻', family: 'Noto Sans SC', reservedEm: 1, naturalEm: 2.459 },
      {
        text: '﷽',
        family: 'Noto Sans Arabic',
        reservedEm: 1,
        naturalEm: 9.779,
        rtl: true,
      },
    ];

    for (const probe of probes) {
      const slotWidth = probe.reservedEm * 16;
      const naturalWidth = probe.naturalEm * 16;
      const { ctx, paints } = recordingContext(
        new Map([
          [probe.text, { width: naturalWidth, ascent: 12.8, descent: 3.2 }],
          ['next', { width: 16, ascent: 12.8, descent: 3.2 }],
        ])
      );

      await drawPrimitive(
        ctx,
        textRun(probe.text, 0, slotWidth, probe.family, probe.rtl, {
          x: 0,
          w: slotWidth,
        })
      );
      await drawPrimitive(
        ctx,
        textRun('next', slotWidth, 16, probe.family, false, { x: slotWidth, w: 16 })
      );

      expect(paints).toHaveLength(2);
      expect(paints[0].naturalRight).toBeGreaterThan(paints[1].left);
      expect(paints[0].right).toBeLessThanOrEqual(paints[1].left);
    }
  });

  it('leaves accented capitals and emphasis marks vertically unbounded', async () => {
    const run = textRun('É', 0, 16, 'Liberation Sans', false, { x: 0, w: 16 });
    run.baselineY = 100;
    run.emphasisMark = 'dot';
    const { ctx, paints } = recordingContext(
      new Map([
        ['É', { width: 12, ascent: 13.872, descent: 3.2 }],
        ['•', { width: 8, ascent: 4, descent: 4 }],
      ])
    );

    await drawPrimitive(ctx, run);

    expect(paints).toHaveLength(2);
    expect(paints[0].naturalTop).toBeLessThan(run.baselineY - 12.8);
    expect(paints[0].top).toBe(paints[0].naturalTop);
    expect(paints[0].bottom).toBe(paints[0].naturalBottom);
    expect(paints[1].naturalTop).toBeCloseTo(82.4);
    expect(paints[1].top).toBe(paints[1].naturalTop);
    expect(paints[1].bottom).toBe(paints[1].naturalBottom);
  });

  it('leaves registered-face browser effects unclipped', async () => {
    const { ctx, paints } = recordingContext(
      new Map([['wide', { width: 64, ascent: 12.8, descent: 3.2 }]])
    );
    const run = textRun('wide', 0, 16, 'Liberation Sans');
    run.textShadow = 'shadow';

    await drawPrimitive(ctx, run);

    expect(paints).toHaveLength(1);
    expect(paints[0].right).toBe(paints[0].naturalRight);
    expect(paints[0].right).toBeGreaterThan(run.width);
  });
});

describe('Canvas substitute widths', () => {
  it('paints mixed-direction field text in one call with the field direction', async () => {
    const { ctx } = recordingContext(new Map());
    ctx.textRendering = 'auto';
    ctx.measureText = () => ({ width: 20 }) as TextMetrics;
    const calls: Array<[string, string]> = [];
    ctx.fillText = text => { calls.push([text, ctx.direction]); };
    const text = 'page אבג 12';
    for (const rtl of [false, true]) {
      await drawPrimitive(ctx, { ...textRun(text, 0, 100, 'Calibri', rtl), field: { type: 'REF' } });
    }
    expect(calls).toEqual([[text, 'ltr'], [text, 'rtl']]);
    calls.length = 0;
    const withoutRtlLetters = ['page 2026年', 'page ١٢'];
    for (const text of withoutRtlLetters) {
      await drawPrimitive(ctx, { ...textRun(text, 0, 100, 'Calibri', true), field: { type: 'REF' } });
    }
    expect(calls).toEqual(withoutRtlLetters.map(text => [text, 'rtl']));
  });

  it('suppresses optional ligatures for text and glyph fallback and restores canvas state', async () => {
    const fontFeatures = undefined;
    for (const path of ['text', 'glyphRun', 'modernEffects'] as const) {
      const { ctx } = recordingContext(new Map());
      let rendering = 'auto';
      let kerning = 'auto';
      const states: Array<[string, string]> = [];
      const stack: Array<[string, string]> = [];
      Object.defineProperty(ctx, 'textRendering', { get: () => rendering, set: value => { rendering = value; } });
      Object.defineProperty(ctx, 'fontKerning', { get: () => kerning, set: value => { kerning = value; } });
      const save = ctx.save.bind(ctx);
      const restore = ctx.restore.bind(ctx);
      ctx.save = () => { stack.push([rendering, kerning]); save(); };
      ctx.restore = () => { [rendering, kerning] = stack.pop()!; restore(); };
      ctx.fillText = () => { states.push([rendering, kerning]); };
      const run: TextRunPrimitive | GlyphRunPrimitive = path !== 'glyphRun'
        ? { ...textRun('fi ti', 0, 30, 'Calibri'), fontFeatures,
            modernEffects: path === 'modernEffects' ? {} : undefined }
        : { kind: 'glyphRun', fontId: 0, size: 16, color: '#000000', text: 'fi ti', fontFeatures,
            glyphs: [{ id: 1, x: 0, y: 20, cluster: 0 }] };
      await drawPrimitive(ctx, run);
      expect(states).toEqual([['optimizeSpeed', 'none']]);
      expect(rendering).toBe('auto');
      expect(kerning).toBe('auto');
      run.text = 'العربية';
      await drawPrimitive(ctx, run);
      expect(states.at(-1)).toEqual(['auto', 'none']);
      run.text = 'fi ti';
      run.fontFeatures = ['kern', 'liga', 'clig'];
      await drawPrimitive(ctx, run);
      expect(states.at(-1)).toEqual(['auto', 'normal']);
      run.fontFeatures = ['calt'];
      await drawPrimitive(ctx, run);
      expect(states.at(-1)).toEqual(['auto', 'none']);
    }
  });

  it('keeps requested kerning when optimizeSpeed would disable it', async () => {
    for (const preservesKerning of [false, true]) {
      const { ctx } = recordingContext(new Map());
      let rendering = 'auto';
      let kerning = 'auto';
      const stack: Array<[string, string]> = [];
      Object.defineProperty(ctx, 'textRendering', { get: () => rendering, set: value => { rendering = value; } });
      Object.defineProperty(ctx, 'fontKerning', { get: () => kerning, set: value => { kerning = value; } });
      ctx.save = () => { stack.push([rendering, kerning]); };
      ctx.restore = () => { [rendering, kerning] = stack.pop()!; };
      ctx.measureText = () => ({
        width: kerning === 'normal' && (rendering !== 'optimizeSpeed' || preservesKerning) ? 18 : 20,
      }) as TextMetrics;
      const states: Array<[string, string]> = [];
      ctx.fillText = () => { states.push([rendering, kerning]); };
      const run = { ...textRun('AV fi', 0, 40, 'Calibri'),
        fontFeatures: ['kern'] };
      await drawPrimitive(ctx, run);
      expect(states).toEqual([[preservesKerning ? 'optimizeSpeed' : 'auto', 'normal']]);
      expect([rendering, kerning]).toEqual(['auto', 'auto']);
    }
  });

  it('sets kerning even when textRendering is unavailable', async () => {
    const { ctx } = recordingContext(new Map());
    Object.defineProperty(ctx, 'fontKerning', { value: 'auto', writable: true });
    const states: string[] = [];
    ctx.fillText = () => { states.push(ctx.fontKerning); };
    for (const kern of [false, true]) {
      await drawPrimitive(ctx, { ...textRun('AV', 0, 30, 'Calibri'),
        fontFeatures: kern ? ['kern'] : undefined });
    }
    expect(states).toEqual(['none', 'normal']);
  });
  it('caches crisp and synthetic-bold outlines under separate keys', () => {
    const regular = JSON.stringify({
      upem: 1000,
      cmds: [{ t: 'M', x: 0, y: 0 }, { t: 'L', x: 500, y: 0 }, { t: 'Z' }],
    });
    const synthetic = JSON.stringify({
      upem: 1000,
      cmds: [{ t: 'M', x: -40, y: 0 }, { t: 'L', x: 540, y: 0 }, { t: 'Z' }],
    });
    const requests: boolean[] = [];
    const path = {
      moveTo() {},
      lineTo() {},
      closePath() {},
    } as unknown as Path2D;
    const cache = new GlyphCache({
      provider: (_fontId, _glyphId, syntheticBold) => {
        requests.push(syntheticBold === true);
        return syntheticBold ? synthetic : regular;
      },
      createPath: () => path,
    });
    const crisp = cache.get(1, 2);
    const bold = cache.get(1, 2, true);
    expect(bold).not.toBe(crisp);
    expect(cache.get(1, 2)).toBe(crisp);
    expect(requests).toEqual([false, true]);
    expect(cache.size).toBe(2);
  });

  it('paints the requested synthetic-bold variant once at the glyph origin', async () => {
    const glyphPath = { width: 2048, height: 2048 } as unknown as Path2D;
    const widenedPath = { width: 2176, height: 2176 } as unknown as Path2D;
    const requests: Array<[number, number, boolean]> = [];
    const glyphCache = {
      get: (cacheFontId: number, cacheGlyphId: number, syntheticBold?: boolean) => {
        requests.push([cacheFontId, cacheGlyphId, syntheticBold === true]);
        return { path: syntheticBold ? widenedPath : glyphPath, upem: 2048 };
      },
    } as unknown as GlyphCache;
    const run: GlyphRunPrimitive = {
      kind: 'glyphRun', fontId: 1, size: 16, color: '#000000', text: '楷',
      glyphs: [{ id: 1, x: 10, y: 20, cluster: 0, advance: 16 }],
    };
    const normal = recordingContext(new Map());
    const synthetic = recordingContext(new Map());
    const translate = spyOn(synthetic.ctx, 'translate');
    await drawPrimitive(normal.ctx, run, { glyphCache });
    await drawPrimitive(synthetic.ctx, { ...run, syntheticBold: true }, { glyphCache });
    expect(requests).toEqual([[1, 1, false], [1, 1, true]]);
    expect(normal.paints).toHaveLength(1);
    expect(synthetic.paints).toHaveLength(1);
    expect(synthetic.paints[0].left).toBe(normal.paints[0].left);
    expect(translate.mock.calls).toEqual([[10, 20]]);
    expect(synthetic.paints[0].top).toBeLessThan(normal.paints[0].top);
    expect(synthetic.paints[0].right).toBeGreaterThan(normal.paints[0].right);
    expect(run.glyphs[0].x).toBe(10);
    expect(run.glyphs[0].advance).toBe(16);
  });

  it('shears synthetic-italic outlines around each glyph origin', async () => {
    const glyphPath = { width: 2048, height: 2048 } as unknown as Path2D;
    const glyphCache = { get: () => ({ path: glyphPath, upem: 2048 }) } as unknown as GlyphCache;
    const run: GlyphRunPrimitive = {
      kind: 'glyphRun', fontId: 1, size: 16, color: '#000000', text: '楷',
      glyphs: [{ id: 1, x: 10, y: 20, cluster: 0, advance: 16 }],
    };
    const scale = run.size / 2048;
    const normal = recordingContext(new Map());
    const normalCalls: unknown[][] = [];
    const origNormalTranslate = normal.ctx.translate.bind(normal.ctx);
    const origNormalScale = normal.ctx.scale.bind(normal.ctx);
    Object.assign(normal.ctx, {
      translate: (x: number, y: number) => { normalCalls.push(['translate', x, y]); origNormalTranslate(x, y); },
      transform: (...args: number[]) => { normalCalls.push(['transform', ...args]); },
      scale: (x: number, y: number) => { normalCalls.push(['scale', x, y]); origNormalScale(x, y); },
    });
    const synthetic = recordingContext(new Map());
    const syntheticCalls: unknown[][] = [];
    const origSyntheticTranslate = synthetic.ctx.translate.bind(synthetic.ctx);
    const origSyntheticScale = synthetic.ctx.scale.bind(synthetic.ctx);
    Object.assign(synthetic.ctx, {
      translate: (x: number, y: number) => { syntheticCalls.push(['translate', x, y]); origSyntheticTranslate(x, y); },
      transform: (...args: number[]) => { syntheticCalls.push(['transform', ...args]); },
      scale: (x: number, y: number) => { syntheticCalls.push(['scale', x, y]); origSyntheticScale(x, y); },
    });
    await drawPrimitive(normal.ctx, run, { glyphCache });
    await drawPrimitive(synthetic.ctx, { ...run, syntheticItalic: true }, { glyphCache });
    expect(normalCalls).toEqual([
      ['translate', 10, 20],
      ['scale', scale, -scale],
    ]);
    expect(syntheticCalls).toEqual([
      ['translate', 10, 20],
      ['transform', 1, 0, -0.21, 1, 0, 0],
      ['scale', scale, -scale],
    ]);
    expect(synthetic.paints).toHaveLength(1);
    expect(synthetic.paints[0]).toEqual(normal.paints[0]);
    expect(run.glyphs[0].x).toBe(10);
    expect(run.glyphs[0].advance).toBe(16);
  });

  it('strokes and fills the widened glyph with a modern text outline', async () => {
    const regularPath = { width: 2048, height: 2048 } as unknown as Path2D;
    const widenedPath = { width: 2176, height: 2176 } as unknown as Path2D;
    const glyphCache = {
      get: (_fontId: number, _glyphId: number, syntheticBold?: boolean) => ({
        path: syntheticBold ? widenedPath : regularPath,
        upem: 2048,
      }),
    } as unknown as GlyphCache;
    const run: GlyphRunPrimitive = {
      kind: 'glyphRun', fontId: 1, size: 16, color: '#000000', text: '楷',
      syntheticBold: true,
      glyphs: [{ id: 1, x: 10, y: 20, cluster: 0, advance: 16 }],
    };

    for (const fillEnabled of [true, false]) {
      const { ctx } = recordingContext(new Map());
      const stroke = mock((_path?: Path2D) => {});
      ctx.stroke = stroke;
      const fill = spyOn(ctx, 'fill');

      await drawPrimitive(ctx, {
        ...run,
        modernEffects: {
          textOutline: { color: '#ff0000', width: 1 },
          textFill: fillEnabled ? undefined : { kind: 'none' },
        },
      }, { glyphCache });

      expect(stroke).toHaveBeenCalledTimes(1);
      expect(stroke.mock.calls[0][0]).toBe(widenedPath);
      expect(fill).toHaveBeenCalledTimes(fillEnabled ? 1 : 0);
      if (fillEnabled) expect(fill.mock.calls[0][0]).toBe(widenedPath);
    }
  });

  it('draws glyphs at their share of the text size', async () => {
    const path = { width: 2048, height: 2048 } as unknown as Path2D;
    const glyphCache = { get: () => ({ path, upem: 2048 }) } as unknown as GlyphCache;
    for (const smallCapsScale of [undefined, 80]) {
      const { ctx } = recordingContext(new Map());
      const scale = spyOn(ctx, 'scale');
      const run: GlyphRunPrimitive = {
        kind: 'glyphRun', fontId: 1, size: 16, color: '#000000', text: 'a', smallCapsScale,
        glyphs: [{ id: 1, x: 10, y: 20, cluster: 0, advance: 16 }],
      };
      await drawPrimitive(ctx, run, { glyphCache });
      expect(scale.mock.calls[0]![0]).toBeCloseTo((smallCapsScale ? 12.8 : 16) / 2048, 10);
    }
  });

  it('draws no outline around glyphs whose outline has no fill', async () => {
    const path = { width: 2048, height: 2048 } as unknown as Path2D;
    const glyphCache = { get: () => ({ path, upem: 2048 }) } as unknown as GlyphCache;
    for (const textFill of [undefined, { kind: 'none' as const }]) {
      const { ctx } = recordingContext(new Map());
      const stroke = spyOn(ctx, 'stroke');
      const fill = spyOn(ctx, 'fill');
      const run: GlyphRunPrimitive = {
        kind: 'glyphRun', fontId: 1, size: 16, color: '#000000', text: 'a',
        glyphs: [{ id: 1, x: 10, y: 20, cluster: 0, advance: 16 }],
        modernEffects: { textOutline: { width: 1, noFill: true }, textFill },
      };
      await drawPrimitive(ctx, run, { glyphCache });
      expect(stroke).not.toHaveBeenCalled();
      expect(fill).toHaveBeenCalledTimes(textFill ? 0 : 1);
    }
  });

  it('paints the glyph run stand-in when glyph outlines are unavailable', async () => {
    const { ctx } = recordingContext(new Map([['co-op', { width: 40, ascent: 12, descent: 4 }]]));
    const fillText = spyOn(ctx, 'fillText');
    const run: GlyphRunPrimitive = {
      kind: 'glyphRun',
      fontId: 1,
      size: 16,
      color: '#000000',
      text: 'co\u2011op',
      paintText: 'co-op',
      fallbackFont: '16px Calibri',
      glyphs: [{ id: 1, x: 10, y: 20, cluster: 0 }],
    };

    await drawPrimitive(ctx, run);

    expect(fillText).toHaveBeenCalledWith('co-op', 10, 20);
    expect(run.text).toBe('co\u2011op');
  });

  it('uses the requested CSS bold weight once when outlines are unavailable', async () => {
    const { ctx, paints } = recordingContext(new Map([['楷', { width: 16, ascent: 12, descent: 4 }]]));
    const run: GlyphRunPrimitive = {
      kind: 'glyphRun', fontId: 1, size: 16, color: '#000000', text: '楷',
      fallbackFont: '700 16px KaiTi', syntheticBold: true,
      glyphs: [{ id: 1, x: 10, y: 20, cluster: 0, advance: 16 }],
    };
    await drawPrimitive(ctx, run);
    expect(ctx.font).toBe('700 16px KaiTi');
    expect(paints).toHaveLength(1);
    expect(run.text).toBe('楷');
  });

  it('paints the supplied hyphen stand-in while preserving source text', async () => {
    for (const allCaps of [false, true]) {
      const painted = allCaps ? 'CO-OP' : 'co-op';
      const { ctx } = recordingContext(
        new Map([[painted, { width: 40, ascent: 12, descent: 4 }]])
      );
      const fillText = spyOn(ctx, 'fillText');
      const run = {
        ...textRun('co\u2011op', 40, 40, 'Calibri'),
        paintText: 'co-op',
        allCaps,
      };

      await drawPrimitive(ctx, run);

      expect(fillText).toHaveBeenCalledWith(painted, run.x, run.baselineY);
      expect(run.text).toBe('co\u2011op');
      expect(run.paintText.length).toBe(run.text.length);
    }
  });

  it('paints corrected Japanese cluster positions without scaling CJK outlines', async () => {
    const text = '1111111111中あア';
    for (const effects of [{ allCaps: true }, { textShadow: 'shadow' as const }]) {
      const { ctx, paints } = recordingContext(new Map([
        [text, { width: 136.8, ascent: 12, descent: 4 }],
        ['1', { width: 8.88, ascent: 12, descent: 4 }],
        ...Array.from('中あア', character => [character, { width: 16, ascent: 12, descent: 4 }] as const),
      ]));
      Object.assign(ctx, { letterSpacing: '0px', wordSpacing: '0px' });
      const run = textRun(text, 40, 128, 'MS Gothic');
      Object.assign(run, effects);
      run.canvasClusters = Array.from(text, (character, index) => ({
        text: character,
        offset: index < 10 ? index * 8 : 80 + (index - 10) * 16,
      }));

      await drawPrimitive(ctx, run);

      expect(paints).toHaveLength(13);
      for (let index = 0; index < 10; index++) {
        expect(paints[index].naturalLeft).toBeCloseTo(40 + index * 8);
        expect(paints[index].naturalRight - paints[index].naturalLeft).toBeCloseTo(8.88);
      }
      for (let index = 10; index < 13; index++) {
        expect(paints[index].naturalLeft).toBeCloseTo(120 + (index - 10) * 16);
        expect(paints[index].naturalRight - paints[index].naturalLeft).toBeCloseTo(16);
      }
      expect(paints.at(-1)!.naturalRight).toBeCloseTo(run.x + run.width);
    }
  });

  it('keeps a decomposed kana cluster together at its positioned advance', async () => {
    const cluster = 'か\u3099';
    const { ctx, paints } = recordingContext(new Map([
      [cluster, { width: 16, ascent: 12, descent: 4 }],
      ['中', { width: 16, ascent: 12, descent: 4 }],
    ]));
    const run = textRun(`${cluster}中`, 40, 29.312, 'MS UI Gothic');
    run.allCaps = true;
    run.canvasClusters = [{ text: cluster, offset: 0 }, { text: '中', offset: 13.312 }];

    await drawPrimitive(ctx, run);

    expect(paints).toHaveLength(2);
    expect(paints[0].naturalRight - paints[0].naturalLeft).toBeCloseTo(16);
    expect(paints[1].naturalLeft).toBeCloseTo(53.312);
    expect(paints[1].naturalRight).toBeCloseTo(run.x + run.width);
  });

  it('scales around the text origin and preserves tracking and word spacing', async () => {
    for (const horizontalScale of [undefined, 150]) {
      const { ctx, paints } = recordingContext(
        new Map([['AB C', { width: 100, ascent: 12, descent: 4 }]])
      );
      Object.assign(ctx, { letterSpacing: '0px', wordSpacing: '0px' });
      const spacing: Record<string, string> = {};
      const recorded = new Proxy(ctx, {
        set(target, key, value) {
          if (key === 'letterSpacing' || key === 'wordSpacing') spacing[key] = value;
          return Reflect.set(target, key, value);
        },
      });
      const run = textRun('AB C', 40, 80, 'Liberation Sans');
      run.substituteScale = 0.8;
      run.horizontalScale = horizontalScale;
      run.letterSpacing = 8;
      run.wordSpacing = 4;

      await drawPrimitive(recorded, run);

      expect(spacing).toEqual({ letterSpacing: '10px', wordSpacing: '5px' });
      expect(paints).toHaveLength(1);
      expect(paints[0].naturalLeft).toBeCloseTo(40);
      expect(paints[0].naturalRight).toBeCloseTo(40 + 80 * ((horizontalScale ?? 100) / 100));
      expect(run.letterSpacing).toBe(8);
      expect(run.wordSpacing).toBe(4);

      await drawPrimitive(ctx, textRun('AB C', 200, 100, 'Liberation Sans'));
      expect(paints[1].naturalLeft).toBeCloseTo(200);
      expect(paints[1].naturalRight).toBeCloseTo(300);
    }
  });

  it('keeps measured leader repeat positions while scaling the glyphs', async () => {
    const { ctx, paints } = recordingContext(
      new Map([['.', { width: 10, ascent: 12, descent: 4 }]])
    );
    const run = textRun('...', 40, 36, 'Liberation Sans');
    run.substituteScale = 0.8;
    run.leaderGlyphs = { glyph: '.', count: 3, advance: 12, x: 40, baselineY: 20 };

    await drawPrimitive(ctx, run);

    expect(paints).toHaveLength(3);
    for (let index = 0; index < paints.length; index++) {
      expect(paints[index].naturalLeft).toBeCloseTo(40 + index * 12);
      expect(paints[index].naturalRight - paints[index].naturalLeft).toBeCloseTo(8);
    }
    expect(run.leaderGlyphs.advance).toBe(12);
  });
});

describe('Canvas font families', () => {
  it('swaps only the mapped families of a CSS font shorthand', () => {
    const families = new Map([['Calibri', 'Calibri#1f2e']]);
    expect(withFontFamilies('italic 700 13.333px Calibri, sans-serif', families)).toBe(
      'italic 700 13.333px "Calibri#1f2e", sans-serif'
    );
    expect(withFontFamilies('400 11px "Calibri", serif', families)).toBe(
      '400 11px "Calibri#1f2e", serif'
    );
    expect(withFontFamilies('400 11px Cambria, sans-serif', families)).toBe(
      '400 11px Cambria, sans-serif'
    );
    expect(withFontFamilies('400 11px calibri, sans-serif', families)).toBe(
      '400 11px "Calibri#1f2e", sans-serif'
    );
    expect(withFontFamilies('Calibri', families)).toBe('"Calibri#1f2e"');
    expect(
      withFontFamilies('400 11px "Review, Sans", Calibri', new Map([['Review, Sans', 'Review#2']]))
    ).toBe('400 11px "Review#2", Calibri');
  });

  it('paints browser text with the family the document registered', async () => {
    const fonts: string[] = [];
    const { ctx } = recordingContext(new Map([['Hi', { width: 10, ascent: 8, descent: 2 }]]));
    const recorded = new Proxy(ctx, {
      set(target, key, value) {
        if (key === 'font') fonts.push(value as string);
        return Reflect.set(target, key, value);
      },
    });
    const run = {
      kind: 'text',
      text: 'Hi',
      x: 0,
      baselineY: 10,
      width: 10,
      font: '400 13px Calibri, sans-serif',
      color: '#000000',
    } as TextRunPrimitive;
    await drawPrimitive(recorded, run, { fontFamilies: new Map([['Calibri', 'Calibri#1f2e']]) });
    expect(fonts).toEqual(['400 13px "Calibri#1f2e", sans-serif']);
  });
});

/** One line holding "June", a tracked insertion by Ada, as the layout wasm builds it. */
function insertedLineDisplayList(): DisplayList {
  const input = {
    measured: [
      {
        block: {
          kind: 'paragraph',
          id: 1,
          pmStart: 1,
          pmEnd: 6,
          runs: [
            {
              kind: 'text',
              text: 'June',
              pmStart: 1,
              pmEnd: 5,
              isInsertion: true,
              changeAuthor: 'Ada',
              changeDate: '2026',
              changeRevisionId: 5,
              revisionPaint: { insertionColor: '#5D5A58' },
            },
          ],
        },
        measure: {
          kind: 'paragraph',
          totalHeight: 24,
          lines: [
            {
              headRun: 0,
              headChar: 0,
              tailRun: 0,
              tailChar: 4,
              width: 160,
              ascent: 12,
              descent: 4,
              lineHeight: 24,
            },
          ],
        },
      },
    ],
    options: { trackedChangeAppearance: 'word' },
    layout: {
      pages: [
        {
          size: { w: 400, h: 200 },
          margins: {},
          fragments: [
            {
              kind: 'paragraph',
              blockId: 1,
              x: 50,
              y: 50,
              width: 300,
              height: 24,
              fromLine: 0,
              toLine: 1,
              pmStart: 1,
              pmEnd: 6,
            },
          ],
        },
      ],
    },
  };
  return JSON.parse(buildDisplayListJson(JSON.stringify(input))) as DisplayList;
}

describe('Canvas tracked insertion', () => {
  it('fills the rule as one solid rect in the color of the inserted words', async () => {
    const page = insertedLineDisplayList().pages[0]!;
    const words = page.primitives.find(
      (primitive): primitive is TextRunPrimitive =>
        primitive.kind === 'text' && primitive.text === 'June'
    )!;
    const rule = page.primitives.find(
      (primitive): primitive is DecorationPrimitive =>
        primitive.kind === 'decoration' &&
        primitive.deco === 'underline' &&
        primitive.revision?.kind === 'ins'
    )!;
    const painted: unknown[][] = [];
    const ctx = {
      set fillStyle(color: string) {
        painted.push(['fill', color]);
      },
      set strokeStyle(color: string) {
        painted.push(['stroke', color]);
      },
      set lineWidth(width: number) {
        painted.push(['width', width]);
      },
      setLineDash: (dash: number[]) => painted.push(['dash', dash]),
      beginPath: () => {},
      moveTo: () => {},
      lineTo: () => {},
      stroke: () => painted.push(['stroked']),
      fillRect: (x: number, y: number, w: number, h: number) => painted.push(['rect', x, y, w, h]),
    } as unknown as CanvasRenderingContext2D;

    await drawPrimitive(ctx, rule);

    expect(painted).toEqual([
      ['fill', words.color],
      ['rect', rule.x, rule.y, rule.w, rule.h],
    ]);
    expect(words.color).not.toBe('#000000');
  });
});

describe('Offscreen page canvas release', () => {
  it('shrinks to one pixel with an empty bitmap, never to 0x0, and only once', () => {
    const bitmaps: unknown[] = [];
    const sizes: number[] = [];
    let width = 794;
    let height = 1123;
    const canvas = {
      get width() {
        return width;
      },
      set width(value: number) {
        sizes.push(value);
        width = value;
      },
      get height() {
        return height;
      },
      set height(value: number) {
        sizes.push(value);
        height = value;
      },
      getContext: (kind: string) =>
        kind === 'bitmaprenderer'
          ? { transferFromImageBitmap: (bitmap: unknown) => bitmaps.push(bitmap) }
          : null,
    };
    releaseOffscreenPageCanvas(canvas as unknown as OffscreenCanvas);
    expect(sizes).toEqual([1, 1]);
    expect(bitmaps).toEqual([null]);
    releaseOffscreenPageCanvas(canvas as unknown as OffscreenCanvas);
    expect(sizes).toEqual([1, 1]);
    expect(bitmaps).toEqual([null]);
  });
});
