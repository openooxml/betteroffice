import { expect, test } from 'bun:test';
import type { DisplayPage, GlyphRunPrimitive } from '../layout/render/displayList';
import type { RetainedFrame } from '../layout/render/frameDelta';
import type { DocxWorkerCommandEngine } from './residentCommandProtocol';
import { projectCommandEchoContext, type EchoGlyphProvider } from './residentCommandViewProjection';
import { indexEchoGlyphSet, placeEchoGlyphs } from './residentEchoGlyphs';

function input(text = 'é🙂a') {
  const run: GlyphRunPrimitive = { kind: 'glyphRun', text, size: 12, fontId: 1, color: '#000',
    fallbackFont: '12px Arial', docStart: 1, docEnd: text.length + 1,
    glyphs: [{ id: 1, cluster: 0, x: 0, y: 14, advance: 10 },
      { id: 2, cluster: 2, x: 10, y: 14, advance: 10 },
      { id: 3, cluster: 6, x: 20, y: 14, advance: 10 }] };
  const page: DisplayPage = { pageIndex: 0, width: 100, height: 40, primitives: [
    { kind: 'rect', x: 0, y: 0, w: 100, h: 20, fill: '#ccc' }, run,
    { kind: 'image', relId: 'media', x: 50, y: 0, w: 20, h: 20 },
  ] };
  const frame: RetainedFrame = { protocolVersion: 1, docEpoch: 1, layoutEpoch: 1, frameEpoch: 3,
    pages: [{ pageId: 1n, pageIndex: 0, fingerprint: 1n,
      primitiveIds: new BigUint64Array([10n, 11n, 12n]), page }],
    damagedPageIds: new Set([1n]), removedPageIds: new Set(), displayList: { pages: [page] } };
  const engine = {
    proposalEngine: { readParagraphs: () => ({ ok: true, paragraphs: [{ paraId: 'p', text, atoms: [] }] }) },
    geometryReader: { locateParagraph: () => ({ start: 0, end: text.length }) },
    residentCaretSnapshot: () => ({ frameEpoch: 3,
      caretRect: { pageId: '1', pageIndex: 0, x: 20, y: 2, height: 12 } }),
  } as unknown as DocxWorkerCommandEngine;
  const at = { story: 'body', paraId: 'p', offset: 3 };
  return { engine, selection: { anchor: at, focus: at }, layout: { frame, layoutRevision: 2 }, run };
}

test('d2c_projection_maps_byte_clusters_to_utf16_graphemes', () => {
  const source = input();
  const context = projectCommandEchoContext(source);
  expect(context?.boundaries.map(({ utf16, grapheme, caret }) => [utf16, grapheme, caret.x]))
    .toEqual([[0, 0, 0], [1, 1, 10], [3, 2, 20], [4, 3, 30]]);
  expect(context?.selection).toEqual({ anchorGrapheme: 2, focusGrapheme: 2 });
  expect(context?.damage[0]?.omittedPrimitiveIds).toEqual(['11']);
  expect(context?.serializedBytes).toBe(new TextEncoder().encode(JSON.stringify(context)).byteLength);
  expect(projectCommandEchoContext({ ...source, selection: null })).toBeUndefined();
});

test('retained caret projection declines mismatched epochs and missing or unbuilt pages', () => {
  const source = input();
  const at = { ...source.selection.focus, offset: 1 };
  source.selection = { anchor: at, focus: at };
  source.engine.residentCaretSnapshot = () => ({ frameEpoch: 3,
    caretRect: { pageId: '1', pageIndex: 0, x: 10, y: 2, height: 12 } });
  expect(projectCommandEchoContext(source)?.selection).toEqual({ anchorGrapheme: 1, focusGrapheme: 1 });
  const frame = source.layout.frame;
  source.layout.frame = { ...frame, frameEpoch: 4 };
  expect(projectCommandEchoContext(source)).toBeUndefined();
  source.layout.frame = { ...frame, pages: [{ ...frame.pages[0]!, pageId: 2n }] };
  expect(projectCommandEchoContext(source)).toBeUndefined();
  source.layout.frame = { ...frame, pages: [] };
  expect(projectCommandEchoContext(source)).toBeUndefined();
  source.layout.frame = { ...frame, pages: [{ ...frame.pages[0]!, page: { ...frame.pages[0]!.page, unbuilt: true } }] };
  expect(projectCommandEchoContext(source)).toBeUndefined();
});

test('d2c_projection_declines_oversize_or_unsupported_context', () => {
  const source = input();
  source.run.rtl = true;
  expect(projectCommandEchoContext(source)).toBeUndefined();
  expect(projectCommandEchoContext(input('x'.repeat(16 * 1024 + 1)))).toBeUndefined();
});

test('d2c_projection_reads_only_the_active_paragraph_and_caret_page', () => {
  const source = input();
  const reads: unknown[] = [];
  Object.assign(source.engine, {
    paragraphs() { throw new Error('whole body read'); },
    storySegments() { throw new Error('whole story read'); },
  });
  Object.assign(source.engine.geometryReader, {
    storySegments() { throw new Error('whole story projection'); },
    positionOutline() { throw new Error('whole story outline'); },
  });
  const readParagraphs = source.engine.proposalEngine.readParagraphs;
  source.engine.proposalEngine.readParagraphs = (request) => {
    reads.push(request);
    return readParagraphs(request);
  };
  const retained = source.layout.frame.pages[0]!;
  source.layout.frame = { ...source.layout.frame, pages: [retained, { ...retained, pageId: 2n, pageIndex: 1,
    page: { ...retained.page, get primitives(): never { throw new Error('offscreen page read'); } } }] };
  expect(projectCommandEchoContext(source)?.text).toBe('é🙂a');
  expect(reads).toEqual([{ story: 'body', paraIds: ['p'], view: 'accepted' }]);
});

test('projection reads a paragraph of a body table cell, one an edit minted with its client suffix too', () => {
  const read = (story: string) => {
    const source = input();
    const reads: unknown[] = [];
    const readParagraphs = source.engine.proposalEngine.readParagraphs;
    source.engine.proposalEngine.readParagraphs = (request) => {
      reads.push(request);
      return readParagraphs(request);
    };
    const at = { story, paraId: 'p', offset: 3 };
    projectCommandEchoContext({ ...source, selection: { anchor: at, focus: at } });
    return reads;
  };
  for (const story of ['body:t0:r0c1', 'body:t0:r0c1~1', 'body:t0:r1c0~12:t0:r0c0~12']) {
    expect(read(story)).toEqual([{ story, paraIds: ['p'], view: 'accepted' }]);
  }
  for (const story of ['body:t0:r0c1~', 'body:t0:r0c1~x', 'body~1', 'header1:t0:r0c0', 'body:t0:r0c0:sdt1']) {
    expect(read(story)).toEqual([]);
  }
});

test('d2c_projection_reads_the_active_paragraph_from_its_segments_when_the_engine_has_them', () => {
  const source = input();
  const reads: unknown[] = [];
  Object.assign(source.engine, {
    paragraphs() { throw new Error('whole body read'); },
    storySegments() { throw new Error('whole story read'); },
    paragraphUnit: () => 0,
    paragraphSegments: (story: string, units: readonly number[]) => {
      reads.push({ story, units });
      return [[{ kind: 'text', text: 'é🙂a', attributes: {} },
        { kind: 'pilcrow', paraId: 'p', properties: {}, attributes: {} }]];
    },
  });
  Object.assign(source.engine.geometryReader, {
    storySegments() { throw new Error('whole story projection'); },
    positionOutline() { throw new Error('whole story outline'); },
    paragraphIdCount: () => 1,
  });
  source.engine.proposalEngine.readParagraphs = () => { throw new Error('story read'); };
  expect(projectCommandEchoContext(source)?.text).toBe('é🙂a');
  expect(reads).toEqual([{ story: 'body', units: [0] }]);
});

test('projection echoes the caret line of a wrapped paragraph', () => {
  const line = (text: string, docStart: number, y: number): GlyphRunPrimitive => ({ kind: 'glyphRun', text, size: 12,
    fontId: 1, color: '#000', fallbackFont: '12px Arial', docStart, docEnd: docStart + text.length,
    glyphs: [...text].map((_, index) => ({ id: index + 1, cluster: index, x: index * 10, y, advance: 10 })) });
  const page: DisplayPage = { pageIndex: 0, width: 100, height: 60, primitives: [line('ab ', 1, 14), line('cd', 4, 34)] };
  const frame: RetainedFrame = { protocolVersion: 1, docEpoch: 1, layoutEpoch: 1, frameEpoch: 3,
    pages: [{ pageId: 1n, pageIndex: 0, fingerprint: 1n, primitiveIds: new BigUint64Array([10n, 11n]), page }],
    damagedPageIds: new Set([1n]), removedPageIds: new Set(), displayList: { pages: [page] } };
  const engine = {
    proposalEngine: { readParagraphs: () => ({ ok: true, paragraphs: [{ paraId: 'p', text: 'ab cd', atoms: [] }] }) },
    geometryReader: { locateParagraph: () => ({ start: 0, end: 5 }) },
    residentCaretSnapshot: () => ({ frameEpoch: 3, caretRect: { pageId: '1', pageIndex: 0, x: 10, y: 22, height: 12 } }),
  } as unknown as DocxWorkerCommandEngine;
  const at = { story: 'body', paraId: 'p', offset: 4 };
  const context = projectCommandEchoContext({ engine, selection: { anchor: at, focus: at }, layout: { frame, layoutRevision: 2 } });
  expect(context?.text).toBe('cd');
  expect(context?.selection).toEqual({ anchorGrapheme: 1, focusGrapheme: 1 });
  expect(context?.boundaries.map(({ utf16, caret }) => [utf16, caret.x])).toEqual([[0, 0], [1, 10], [2, 20]]);
  expect(context?.styleRuns.map(({ baseline }) => baseline)).toEqual([{ x: 0, y: 34 }]);
  expect(context?.damage[0]).toMatchObject({ rect: { x: 0, y: 22, width: 100, height: 18 }, omittedPrimitiveIds: ['11'] });
});

test('echo boundary carets take the top and height of the real caret on their line', () => {
  const line = (text: string, docStart: number, y: number): GlyphRunPrimitive => ({ kind: 'glyphRun', text, size: 12,
    fontId: 1, color: '#000', fallbackFont: '12px Arial', docStart, docEnd: docStart + text.length,
    glyphs: [...text].map((_, index) => ({ id: index + 1, cluster: index, x: index * 10, y, advance: 10 })) });
  const page: DisplayPage = { pageIndex: 0, width: 100, height: 60, primitives: [line('ab ', 1, 14), line('cd', 4, 34)] };
  const frame: RetainedFrame = { protocolVersion: 1, docEpoch: 1, layoutEpoch: 1, frameEpoch: 3,
    pages: [{ pageId: 1n, pageIndex: 0, fingerprint: 1n, primitiveIds: new BigUint64Array([10n, 11n]), page }],
    damagedPageIds: new Set([1n]), removedPageIds: new Set(), displayList: { pages: [page] } };
  const engine = {
    proposalEngine: { readParagraphs: () => ({ ok: true, paragraphs: [{ paraId: 'p', text: 'ab cd', atoms: [] }] }) },
    geometryReader: { locateParagraph: () => ({ start: 0, end: 5 }) },
    residentCaretSnapshot: () => ({ frameEpoch: 3, caretRect: { pageId: '1', pageIndex: 0, x: 10, y: 23, height: 13 } }),
  } as unknown as DocxWorkerCommandEngine;
  const at = { story: 'body', paraId: 'p', offset: 4 };
  const context = projectCommandEchoContext({ engine, selection: { anchor: at, focus: at }, layout: { frame, layoutRevision: 2 } });
  expect(context?.boundaries.map(({ caret }) => [caret.y, caret.height])).toEqual([[23, 13], [23, 13], [23, 13]]);
  expect(context?.damage[0]?.rect).toMatchObject({ y: 22, height: 18 });
});

test('projection bounds its scan by the caret line, not by the glyphs on the rest of the page', () => {
  const source = input();
  const other = (index: number): GlyphRunPrimitive => ({ kind: 'glyphRun', text: 'y'.repeat(60), size: 12, fontId: 1,
    color: '#000', fallbackFont: '12px Arial', docStart: 100 + index * 61, docEnd: 160 + index * 61,
    glyphs: Array.from({ length: 60 }, (_, glyph) => ({ id: glyph + 1, cluster: glyph, x: glyph, y: 40 + index * 20, advance: 1 })) });
  const page = source.layout.frame.pages[0]!.page;
  const others = Array.from({ length: 20 }, (_, index) => other(index));
  const extended = { ...page, height: 500, primitives: [...page.primitives, ...others] };
  source.layout.frame = { ...source.layout.frame, pages: [{ ...source.layout.frame.pages[0]!, page: extended,
    primitiveIds: new BigUint64Array([10n, 11n, 12n, ...others.map((_, index) => BigInt(100 + index))]) }],
    displayList: { pages: [extended] } };
  expect(others.reduce((total, run) => total + run.glyphs.length, 0)).toBeGreaterThan(1024);
  expect(projectCommandEchoContext(source)?.text).toBe('é🙂a');
});

test('projection context does not grow with the primitives on the rest of the page', () => {
  const source = input();
  const small = projectCommandEchoContext(source)!;
  const page = source.layout.frame.pages[0]!.page;
  const shading = Array.from({ length: 2048 }, (_, index) => ({ kind: 'rect' as const, x: 0, y: 30, w: 1, h: 1, fill: `#${index}` }));
  const extended = { ...page, primitives: [...page.primitives, ...shading] };
  source.layout.frame = { ...source.layout.frame, pages: [{ ...source.layout.frame.pages[0]!, page: extended,
    primitiveIds: new BigUint64Array([10n, 11n, 12n, ...shading.map((_, index) => BigInt(1000 + index))]) }],
    displayList: { pages: [extended] } };
  const large = projectCommandEchoContext(source);
  expect(large?.damage[0]?.omittedPrimitiveIds).toEqual(['11']);
  expect(large?.serializedBytes).toBe(small.serializedBytes);
});

test('projection echoes a cluster-positioned line as one style run within the context cap', () => {
  const text = 'a'.repeat(160);
  const runs: GlyphRunPrimitive[] = [...text].map((character, index) => ({ kind: 'glyphRun', text: character, size: 12,
    fontId: 1, color: '#000', fallbackFont: '12px Arial', docStart: 1 + index, docEnd: 2 + index,
    glyphs: [{ id: 1, cluster: 0, x: index * 5, y: 14, advance: 5 }] }));
  const page: DisplayPage = { pageIndex: 0, width: 1000, height: 40, primitives: runs };
  const frame: RetainedFrame = { protocolVersion: 1, docEpoch: 1, layoutEpoch: 1, frameEpoch: 3,
    pages: [{ pageId: 1n, pageIndex: 0, fingerprint: 1n, primitiveIds: new BigUint64Array(runs.map((_, index) => BigInt(index + 1))), page }],
    damagedPageIds: new Set([1n]), removedPageIds: new Set(), displayList: { pages: [page] } };
  const engine = {
    proposalEngine: { readParagraphs: () => ({ ok: true, paragraphs: [{ paraId: 'p', text, atoms: [] }] }) },
    geometryReader: { locateParagraph: () => ({ start: 0, end: text.length }) },
    residentCaretSnapshot: () => ({ frameEpoch: 3, caretRect: { pageId: '1', pageIndex: 0, x: 400, y: 2, height: 12 } }),
  } as unknown as DocxWorkerCommandEngine;
  const at = { story: 'body', paraId: 'p', offset: 80 };
  const context = projectCommandEchoContext({ engine, selection: { anchor: at, focus: at }, layout: { frame, layoutRevision: 2 } });
  expect(context?.text).toBe(text);
  expect(context?.styleRuns.map(({ startUtf16, endUtf16, baseline }) => [startUtf16, endUtf16, baseline.x])).toEqual([[0, 160, 0]]);
  expect(context!.serializedBytes).toBeLessThanOrEqual(16 * 1024);
});

type GlyphLineOptions = { shiftX?: number; caretLine?: number; later?: DisplayPage['primitives'];
  x?: number; advance?: number; kerned?: boolean; kerning?: number; right?: number; lines?: string[];
  /** Paint before the paragraph's runs, as a cell border or a list marker comes. */
  under?: DisplayPage['primitives'];
  /** Requests bold on the caret line through a regular face; `mixed` leaves its first run at that weight. */
  syntheticBold?: boolean;
  /** Requests italic on the caret line through an upright face; `mixed` leaves its first run unsheared. */
  syntheticItalic?: boolean; mixed?: boolean };

function glyphLine(options: GlyphLineOptions = {}) {
  const lines = options.lines ?? ['ab ', 'cd'];
  const text = lines.join('');
  const caretLine = options.caretLine ?? lines.length - 1;
  const runs: GlyphRunPrimitive[] = [];
  let doc = 1;
  lines.forEach((line, lineIndex) => {
    let x = options.x ?? 96;
    [...line].forEach((char, index) => {
      const kern = options.kerned && char === 'A' && line[index + 1] === 'V' ? -2 : 0;
      const synthetic = options.syntheticBold === true && lineIndex === caretLine && !(options.mixed && index === 0);
      const italicSynthetic = options.syntheticItalic === true && lineIndex === caretLine && !(options.mixed && index === 0);
      runs.push({ kind: 'glyphRun', text: char, size: 13.333, fontId: 1, color: '#000000',
        echo: { x: 96, right: options.right ?? 720,
          kern: (options.kerning ?? 0) > 0 && (options.kerning ?? 0) <= 20,
          kerning: (options.kerning ?? 0) / 2, primaryFont: true },
        fallbackFont: `${options.syntheticItalic && lineIndex === caretLine ? 'italic ' : ''}${options.syntheticBold && lineIndex === caretLine ? 700 : 400} 13.333px Calibri, sans-serif`,
        docStart: doc, docEnd: doc + 1,
        ...(synthetic ? { syntheticBold: true } : {}),
        ...(italicSynthetic ? { syntheticItalic: true } : {}),
        glyphs: [{ id: char.charCodeAt(0), cluster: 0, y: 120 + lineIndex * 20, advance: 10 + kern,
          x: x + (options.shiftX && lineIndex === 1 && index === 1 ? options.shiftX : 0) }] });
      x += (options.advance ?? 10) + kern;
      doc += 1;
    });
  });
  const primitives = [...(options.under ?? []), ...runs, ...(options.later ?? [])];
  const page: DisplayPage = { pageIndex: 0, width: 816, height: 1056, primitives,
    contentBounds: { x: 96, y: 96, width: options.right === undefined ? 624 : options.right - 96, height: 864 } };
  const frame: RetainedFrame = { protocolVersion: 1, docEpoch: 1, layoutEpoch: 1, frameEpoch: 3,
    pages: [{ pageId: 1n, pageIndex: 0, fingerprint: 1n,
      primitiveIds: new BigUint64Array(primitives.map((_, index) => BigInt(index + 1))), page }],
    damagedPageIds: new Set([1n]), removedPageIds: new Set(), displayList: { pages: [page] } };
  const lineStart = lines.slice(0, caretLine).join('').length;
  const caretGlyph = runs[lineStart + Math.min(1, lines[caretLine]!.length - 1)]!.glyphs[0]!;
  const engine = {
    proposalEngine: { readParagraphs: () => ({ ok: true, paragraphs: [{ paraId: 'p', text, atoms: [] }] }) },
    geometryReader: { locateParagraph: () => ({ start: 0, end: text.length }), paragraphSpans: () => [{ paraId: 'p' }] },
    paragraphSegments: () => [[{ kind: 'text', text,
      attributes: options.kerning ? { characterSpacing: { kerning: options.kerning } } : {} }]],
    residentCaretSnapshot: () => ({ frameEpoch: 3,
      caretRect: { pageId: '1', pageIndex: 0, x: caretGlyph.x + (lines[caretLine]!.length === 1 ? 10 : 0),
        y: 108 + caretLine * 20, height: 16 } }),
  } as unknown as DocxWorkerCommandEngine;
  const at = { story: 'body', paraId: 'p', offset: lineStart + 1 };
  const alphabet = 'abcdeAV ';
  const glyphSet = (kern: boolean, syntheticBold: boolean) => {
    const set = { key: syntheticBold ? 'synthetic' : kern ? 'kern' : 'set', fontId: 1, alphabet, horizontal: 0.01,
      glyphIds: [...alphabet].map((char) => char.charCodeAt(0)), advances: [...alphabet].map(() => 1000),
      kerning: kern ? [[5, 6, -200] as const] : [], unsafePairs: [], outlines: {},
      ...(syntheticBold ? { syntheticBold: true } : {}) };
    // widened outlines reach past the advance, so the same line covers a wider repaint band
    const ink = syntheticBold
      ? { upem: 1000, xMin: -60, yMin: -200, yMax: 700, overhang: 60 }
      : { upem: 1000, xMin: 0, yMin: -200, yMax: 700, overhang: 0 };
    return { key: set.key, ink, glyphs: { set, horizontal: 0.01, advance: (units: number) => units * 0.01,
      chars: new Map([...alphabet].map((char, index) => [char, index])),
      kerning: new Map(set.kerning.map(([left, right, units]) => [left * alphabet.length + right, units])),
      unsafe: new Set<number>() } };
  };
  const sets: unknown[][] = [];
  const inks: unknown[][] = [];
  const glyphs: EchoGlyphProvider = { pixelRatio: 1,
    glyphSet(fontId, size, kern, syntheticBold) {
      sets.push([fontId, size, kern, syntheticBold === true]);
      return glyphSet(kern, syntheticBold === true);
    },
    glyphInk(fontId, glyphId, syntheticBold) {
      inks.push([fontId, glyphId, syntheticBold === true]);
      return syntheticBold
        ? { upem: 1000, xMin: -60, xMax: 560, yMin: -1200, yMax: 700 }
        : { upem: 1000, xMin: 0, xMax: 500, yMin: -200, yMax: 700 };
    },
  };
  return { engine, selection: { anchor: at, focus: at }, layout: { frame, layoutRevision: 2 }, glyphs, sets, inks };
}

test('glyph line reproduces the engine placement of a wrapped continuation line', () => {
  const source = glyphLine();
  const context = projectCommandEchoContext(source);
  expect(source.sets).toEqual([[1, Math.fround(960 / 72), false, false]]);
  expect(context?.glyphs).toEqual({ glyphSet: 'set', fontId: 1, size: 13.333, color: '#000000', x: 96, y: 140,
    next: '', right: 720, previousSlack: 594, device: { x: 95, y: 129, width: 625, height: 15 }, pixelRatio: 1 });
  expect(context?.damage[0]?.rect).toEqual({ x: 95, y: 129, width: 625, height: 15 });
  expect(context?.damage[0]?.omittedPrimitiveIds).toEqual(['4', '5']);
  const first = projectCommandEchoContext(glyphLine({ caretLine: 0 }));
  expect(first?.glyphs).toMatchObject({ next: 'c', nextWord: 20, y: 120 });
  expect(first?.glyphs?.previousSlack).toBeUndefined();
});

test('glyph line keeps only the glyph sets that reproduce the line spacing and kerning', () => {
  expect(projectCommandEchoContext(glyphLine({ shiftX: 0.001 }))).toBeUndefined();
  const { glyphs: _, ...withoutGlyphs } = glyphLine({ shiftX: 0.001 });
  expect(projectCommandEchoContext(withoutGlyphs)?.text).toBe('cd');
  expect(projectCommandEchoContext(glyphLine({ advance: 11 }))).toBeUndefined();
  expect(projectCommandEchoContext(glyphLine({ lines: ['ab ', 'AVc'], kerned: true, kerning: 2 }))?.glyphs?.glyphSet)
    .toBe('kern');
  expect(projectCommandEchoContext(glyphLine({ lines: ['ab ', 'AVc'], kerned: true }))).toBeUndefined();
  expect(projectCommandEchoContext(glyphLine({ lines: ['ab ', 'AVc'], kerning: 2 }))).toBeUndefined();
});

test('glyph line keeps a synthetic-bold line on its widened glyph set', () => {
  const source = glyphLine({ syntheticBold: true });
  const context = projectCommandEchoContext(source);
  expect(source.sets).toEqual([[1, Math.fround(960 / 72), false, true]]);
  expect(context?.glyphs).toMatchObject({ glyphSet: 'synthetic', syntheticBold: true });
  const plain = projectCommandEchoContext(glyphLine())!;
  expect(plain.glyphs?.syntheticBold).toBeUndefined();
  // the widened outlines set the ink, so the repaint band reaches past the regular line's
  expect(context!.damage[0]!.rect.x).toBeLessThan(plain.damage[0]!.rect.x);
  expect(context!.damage[0]!.rect.width).toBeGreaterThan(plain.damage[0]!.rect.width);
});

test('glyph line declines a line that mixes synthetic and real weight', () => {
  expect(projectCommandEchoContext(glyphLine({ syntheticBold: true, mixed: true }))).toBeUndefined();
});

test('routed bold uses widened outlines for faces with known weight', () => {
  const source = withEcho(glyphLine({ lines: ['cd'], syntheticBold: true }), () => ({ primaryFont: false }));
  Object.assign(source.engine, {
    echoFacesJson: (_position: number, alphabet: string, start: number, end: number) => JSON.stringify({
      faces: [...alphabet].map((char) => char === 'e' ? [2, 2, 1, 0] : [1, 1, 1, 0]),
      line: Array.from({ length: end - start }, () => [1, 1, 1, 0]),
      run: [start, end], latin: null, eastAsia: null,
    }),
  });
  const line = projectCommandEchoContext(source)?.glyphs;
  expect(line).toMatchObject({ syntheticBold: true, faces: [{ fontId: 1, glyphSet: 'synthetic', metrics: 1 }] });
  expect(line?.typed?.[0]).toContain('d');
  expect(line?.typed?.[0]).not.toContain('e');
});

test('echo bounds a synthetic-bold run above its line by the widened ink', () => {
  const above = (syntheticBold?: true): GlyphRunPrimitive => ({ kind: 'glyphRun', text: 'z', size: 13.333, fontId: 1,
    color: '#000000', ...(syntheticBold ? { syntheticBold } : {}), fallbackFont: '400 13.333px Calibri, sans-serif',
    docStart: 100, docEnd: 101, glyphs: [{ id: 122, cluster: 0, x: 300, y: 120, advance: 10 }] });
  expect(projectCommandEchoContext(glyphLine({ later: [above()] }))?.glyphs).toBeDefined();
  const source = glyphLine({ later: [above(true)] });
  expect(projectCommandEchoContext(source)).toBeUndefined();
  expect(source.inks).toContainEqual([1, 122, true]);
});

test('glyph line propagates syntheticItalic and widens dirty-band bounds for sheared overhang', () => {
  const plain = projectCommandEchoContext(glyphLine())!;
  expect(plain.glyphs?.syntheticItalic).toBeUndefined();
  const source = glyphLine({ syntheticItalic: true });
  const sheared = projectCommandEchoContext(source)!;
  expect(sheared.glyphs).toMatchObject({ glyphSet: 'set', syntheticItalic: true });
  // yMin = -200 shifts left by -0.21 * 200 / 1000 * 13.333 = -0.56 px (floor(96 - 0.56) - 1 = 94 < 95)
  // yMax = 700 shifts right by +0.21 * 700 / 1000 * 13.333 = +1.96 px (floor(719 + 1.96) + 1 = 721 > 720)
  expect(sheared.damage[0]!.rect.x).toBeLessThan(plain.damage[0]!.rect.x);
  expect(sheared.damage[0]!.rect.x + sheared.damage[0]!.rect.width)
    .toBeGreaterThan(plain.damage[0]!.rect.x + plain.damage[0]!.rect.width);
  // existing glyph right overhang also includes shear
  const longGlyph = glyphLine({ syntheticItalic: true });
  const plainLongGlyph = glyphLine();
  const tallInk = () => ({ upem: 1000, xMin: 0, xMax: 46_000, yMin: -200, yMax: 2_000 });
  longGlyph.glyphs.glyphInk = (_, id) => id === 'd'.charCodeAt(0) ? tallInk() : { upem: 1000, xMin: 0, xMax: 500, yMin: -200, yMax: 700 };
  plainLongGlyph.glyphs.glyphInk = longGlyph.glyphs.glyphInk;
  const shearedLong = projectCommandEchoContext(longGlyph)!.glyphs!.device;
  const plainLong = projectCommandEchoContext(plainLongGlyph)!.glyphs!.device;
  expect(shearedLong.x + shearedLong.width).toBeGreaterThan(plainLong.x + plainLong.width);
});

test('glyph line declines a single-face line that mixes synthetic and real italic', () => {
  expect(projectCommandEchoContext(glyphLine({ syntheticItalic: true, mixed: true }))).toBeUndefined();
});

test('routed italic mixes true-italic Latin and synthetic-italic CJK per face and gates unknown faces', () => {
  const source = withEcho(glyphLine({ lines: ['c中'], caretLine: 0 }), () => ({ autoSpaceOff: 3 }));
  const runs = source.layout.frame.pages[0]!.page.primitives as GlyphRunPrimitive[];
  // Latin 'c' in true-italic face 1; CJK '中' in upright fallback face 2 (syntheticItalic: true)
  Object.assign(runs[0]!, { fontId: 1, fallbackFont: 'italic 400 13.333px Calibri, sans-serif' });
  Object.assign(runs[1]!, { fontId: 2, fallbackFont: 'italic 400 13.333px Calibri, sans-serif', syntheticItalic: true });
  // Caret after '中' (offset 2)
  source.selection = { anchor: { story: 'body', paraId: 'p', offset: 2 }, focus: { story: 'body', paraId: 'p', offset: 2 } };
  Object.assign(source.engine, {
    residentCaretSnapshot: () => ({ frameEpoch: 3, caretRect: { pageId: '1', pageIndex: 0, x: 116, y: 108, height: 16 } }),
    echoFacesJson: (_position: number, alphabet: string, start: number, end: number) => JSON.stringify({
      // 'e' routes to an unseen face 3 whose italic status is unknown, so typing declines 'e'
      faces: [...alphabet].map((char) => char === '中' ? [2, 2, 1, 1] : char === 'e' ? [3, 3, 1, 0] : [1, 1, 1, 0]),
      line: [[1, 1, 1, 0], [2, 2, 1, 1]].slice(0, end - start),
      run: [start, end], latin: null, eastAsia: null,
    }),
  });
  const shared = source.glyphs.glyphSet.bind(source.glyphs);
  source.glyphs.glyphSet = (fontId, size, kern, syntheticBold, language, chars = '') => {
    const base = shared(fontId, size, kern, syntheticBold, language, chars)!;
    const alphabet = [...new Set(base.glyphs.set.alphabet + chars)].join('');
    const set = { ...base.glyphs.set, key: `face-${fontId}`, fontId, alphabet,
      glyphIds: [...alphabet].map((char) => char.charCodeAt(0)),
      advances: [...alphabet].map(() => 1000) };
    return { ...base, key: set.key, glyphs: { ...base.glyphs, set,
      chars: new Map([...alphabet].map((char, index) => [char, index])) } };
  };
  const line = projectCommandEchoContext(source)?.glyphs;
  expect(line?.syntheticItalic).toBeUndefined();
  expect(line?.faces).toEqual([
    { fontId: 1, glyphSet: 'face-1', metrics: 1 },
    { fontId: 2, glyphSet: 'face-2', metrics: 1, syntheticItalic: true },
  ]);
  expect(line?.typed?.[0]).toContain('d');
  expect(line?.typed?.[0]).not.toContain('e');
  expect(line?.typed?.[1]).toContain('中');
});

test('echo paintedOver widens horizontal bounds for a later syntheticItalic glyphRun', () => {
  // Echo band is x: [95, 720], y: [129, 144] (pixelRatio = 1, margin = 1).
  // A tall glyph below the line (y = 154, outside |y - 140| < 13.333) with yMax = 1200 reaches up to y = 138.
  // At x = 85: unsheared right = 85 + 500/1000 * 13.333 = 91.67 (+ margin 1 = 92.67 < 95 -> clear of band),
  // sheared right = 85 + (500 + 0.21 * 1200)/1000 * 13.333 = 95.03 (+ margin 1 = 96.03 > 95 -> overlaps band!).
  const below = (syntheticItalic?: true): GlyphRunPrimitive => ({ kind: 'glyphRun', text: 'z', size: 13.333, fontId: 1,
    color: '#000000', ...(syntheticItalic ? { syntheticItalic } : {}), fallbackFont: 'italic 400 13.333px Calibri, sans-serif',
    docStart: 100, docEnd: 101, glyphs: [{ id: 122, cluster: 0, x: 85, y: 154, advance: 10 }] });
  const make = (syntheticItalic?: true) => {
    const source = glyphLine({ later: [below(syntheticItalic)] });
    source.glyphs.glyphInk = (_, id) => id === 122
      ? { upem: 1000, xMin: 0, xMax: 500, yMin: -200, yMax: 1200 }
      : { upem: 1000, xMin: 0, xMax: 500, yMin: -200, yMax: 700 };
    return source;
  };
  expect(projectCommandEchoContext(make())?.glyphs).toBeDefined();
  expect(projectCommandEchoContext(make(true))).toBeUndefined();
});

test('glyph line declines lines whose origin or stretch moves with their width', () => {
  expect(projectCommandEchoContext(glyphLine({ x: 146 }))).toBeUndefined();
  expect(projectCommandEchoContext(glyphLine({ right: 116 }))).toBeUndefined();
  expect(projectCommandEchoContext(glyphLine({ right: 117 }))?.glyphs).toBeDefined();
});

test('glyph line declines decorations and backgrounds bound to its text', () => {
  const underline = { kind: 'decoration' as const, deco: 'underline' as const, x: 96, y: 142, w: 20, h: 1, color: '#f00',
    docStart: 4, docEnd: 6 };
  expect(projectCommandEchoContext(glyphLine({ later: [underline] }))).toBeUndefined();
  const highlight = { kind: 'rect' as const, x: 96, y: 128, w: 10, h: 16, fill: '#ff0', docStart: 4, docEnd: 5 };
  expect(projectCommandEchoContext(glyphLine({ later: [highlight] }))).toBeUndefined();
});

test('glyph line declines when later paint reaches its band', () => {
  expect(projectCommandEchoContext(glyphLine({ later: [{ kind: 'rect', x: 300, y: 138, w: 20, h: 2, fill: '#f00' }] })))
    .toBeUndefined();
  expect(projectCommandEchoContext(glyphLine({ later: [{ kind: 'rect', x: 300, y: 200, w: 20, h: 2, fill: '#f00' }] }))
    ?.glyphs).toBeDefined();
});

test('echo uses the resolved right edge of a style with a 1440 twip right indent', () => {
  const source = glyphLine({ lines: ['ab ', 'cd'] });
  for (const run of source.layout.frame.pages[0]!.page.primitives) {
    if (run.kind === 'glyphRun') Object.assign(run, { echo: { x: 96, right: 624, kern: false, primaryFont: true } });
  }
  expect(projectCommandEchoContext(source)?.glyphs?.right).toBe(624);
});

test('echo declines a single character with expanded tracking', () => {
  const source = glyphLine({ lines: ['c'] });
  Object.assign(source.engine, { paragraphSegments: () => [[{ kind: 'text', text: 'c',
    attributes: { characterSpacing: { spacing: 40 } } }]] });
  for (const run of source.layout.frame.pages[0]!.page.primitives) {
    if (run.kind === 'glyphRun') Object.assign(run, { echo: { x: 96, right: 720, kern: false, primaryFont: true,
      letterSpacing: 40 / 15 } });
  }
  expect(projectCommandEchoContext(source)).toBeUndefined();
});

test('echo requires resolved geometry and default spacing on every run', () => {
  for (const change of [{ letterSpacing: -1 }, { position: 1 }, { scale: 80 }]) {
    const source = glyphLine();
    const run = source.layout.frame.pages[0]!.page.primitives[4] as GlyphRunPrimitive;
    Object.assign(run.echo!, change);
    expect(projectCommandEchoContext(source)).toBeUndefined();
  }
  const source = glyphLine();
  delete (source.layout.frame.pages[0]!.page.primitives[4] as GlyphRunPrimitive).echo;
  expect(projectCommandEchoContext(source)).toBeUndefined();
  const thresholds = glyphLine({ kerning: 40 });
  const run = thresholds.layout.frame.pages[0]!.page.primitives[4] as GlyphRunPrimitive;
  run.echo!.kerning = 30;
  expect(projectCommandEchoContext(thresholds)).toBeUndefined();
});

test('echo declines substitution starters on another line of the paragraph', () => {
  const source = glyphLine({ lines: ['ab ', 'de'], right: 130 });
  const build = source.glyphs.glyphSet;
  source.glyphs.glyphSet = (font, size, kern) => {
    const set = build(font, size, kern)!;
    return { ...set, glyphs: { ...set.glyphs, unsafe: new Set([1]) } };
  };
  expect(projectCommandEchoContext(source)).toBeUndefined();
});

test('echo declines fallback letters when a digits-only primary will resolve future digits', async () => {
  const { readFileSync } = await import('node:fs');
  const { preloadEditWasm } = await import('./wasm/index');
  const { createResidentEngineSession } = await import('./residentEngineSession');
  await preloadEditWasm(new Uint8Array(readFileSync('packages/docx/src/wasm/generated/edit/docx_edit_bg.wasm')));
  const bytes = new Uint8Array(readFileSync('crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'));
  const primary = new Uint8Array(bytes.length + 40);
  primary.set(bytes);
  const view = new DataView(primary.buffer);
  const cmap = bytes.length;
  view.setUint16(cmap + 2, 1);
  view.setUint16(cmap + 4, 3);
  view.setUint16(cmap + 6, 10);
  view.setUint32(cmap + 8, 12);
  view.setUint16(cmap + 12, 12);
  view.setUint32(cmap + 16, 28);
  view.setUint32(cmap + 24, 1);
  view.setUint32(cmap + 28, 48);
  view.setUint32(cmap + 32, 57);
  view.setUint32(cmap + 36, 36);
  for (let index = 0; index < view.getUint16(4); index += 1) {
    const entry = 12 + index * 16;
    if (view.getUint32(entry) === 0x636d6170) {
      view.setUint32(entry + 8, cmap);
      view.setUint32(entry + 12, 40);
    }
  }
  const engine = await createResidentEngineSession();
  try {
    const digits = engine.registerFont(primary);
    const fallback = engine.registerFont(bytes);
    expect(JSON.parse(engine.echoGlyphSetJson(digits, 13.333333, false, 'abc1')).glyphIds.slice(0, 3)).toEqual([0, 0, 0]);
    const shaped = JSON.parse(engine.echoGlyphSetJson(fallback, Math.fround(960 / 72), false, 'abc1'));
    expect(JSON.parse(engine.echoGlyphSetJson(digits, 13.333333, false, '1')).glyphIds[0]).not.toBe(shaped.glyphIds[3]);
    const glyphs = indexEchoGlyphSet({ key: 'fallback', fontId: fallback, alphabet: 'abc1', ...shaped, outlines: {} });
    const placement = placeEchoGlyphs(glyphs, 'abc', '', 96)!;
    const source = glyphLine({ lines: ['abc'] });
    for (const [index, run] of source.layout.frame.pages[0]!.page.primitives.entries()) {
      if (run.kind !== 'glyphRun') continue;
      run.fontId = fallback;
      run.glyphs[0] = { ...run.glyphs[0]!, id: placement.glyphIds[index]!, x: placement.xs[index]!,
        advance: placement.advances[index]! };
      Object.assign(run, { echo: { x: 96, right: 720, kern: false, primaryFont: false } });
    }
    Object.assign(source.engine, { residentCaretSnapshot: () => ({ frameEpoch: 3,
      caretRect: { pageId: '1', pageIndex: 0, x: placement.xs[1], y: 108, height: 16 } }) });
    source.glyphs.glyphSet = () => ({ key: 'fallback', glyphs,
      ink: { upem: 2048, xMin: 0, yMin: -400, yMax: 1500, overhang: 0 } });
    expect(projectCommandEchoContext(source)).toBeUndefined();
  } finally { engine.destroy(); }
}, 20000);

test('echo projection allocates no encoders or byte arrays per character', () => {
  const source = glyphLine({ lines: ['a'.repeat(40)], caretLine: 0 });
  const Encoder = globalThis.TextEncoder;
  const encode = Encoder.prototype.encode;
  let constructors = 0;
  let characters = 0;
  globalThis.TextEncoder = class extends Encoder { constructor() { super(); constructors += 1; } };
  Encoder.prototype.encode = function (text = '') {
    if ([...text].length === 1) characters += 1;
    return encode.call(this, text);
  };
  try {
    expect(projectCommandEchoContext(source)?.text).toBe('a'.repeat(40));
  } finally {
    Encoder.prototype.encode = encode;
    globalThis.TextEncoder = Encoder;
  }
  expect(constructors).toBe(0);
  expect(characters).toBe(0);
});

test('echo admits ordinary letters when contextual lookups require combining marks outside the alphabet', async () => {
  const { readFileSync } = await import('node:fs');
  const { preloadEditWasm } = await import('./wasm/index');
  const { createResidentEngineSession } = await import('./residentEngineSession');
  const { DOCX_ECHO_ALPHABET } = await import('./residentEchoGlyphs');
  await preloadEditWasm(new Uint8Array(readFileSync('packages/docx/src/wasm/generated/edit/docx_edit_bg.wasm')));
  const engine = await createResidentEngineSession();
  try {
    const font = engine.registerFont(new Uint8Array(readFileSync('packages/fonts/assets/Carlito-Regular.ttf')));
    const set = JSON.parse(engine.echoGlyphSetJson(font, Math.fround(960 / 72), false, DOCX_ECHO_ALPHABET));
    expect(set.glyphIds[DOCX_ECHO_ALPHABET.indexOf('i')]).toBeGreaterThan(0);
    expect(set.glyphIds[DOCX_ECHO_ALPHABET.indexOf('j')]).toBeGreaterThan(0);
  } finally { engine.destroy(); }
}, 20000);

function withEcho(source: ReturnType<typeof glyphLine>, facts: (run: GlyphRunPrimitive, index: number) => object) {
  source.layout.frame.pages[0]!.page.primitives.forEach((run, index) => {
    if (run.kind === 'glyphRun') Object.assign(run.echo!, facts(run, index));
  });
  return source;
}

test('echo places a centered one-line paragraph at the engine centering origin', () => {
  // 'abc' is 30px wide, so the engine centers it at 96 + (624 - 30) / 2
  const source = withEcho(glyphLine({ lines: ['abc'], x: 393 }), () => ({ centerWidth: 624 }));
  const context = projectCommandEchoContext(source);
  expect(context?.glyphs).toMatchObject({ x: 96, right: 720, center: 624 });
  expect(context?.glyphs?.device.x).toBe(95);
  expect(projectCommandEchoContext(withEcho(glyphLine({ lines: ['abc'], x: 392 }), () => ({ centerWidth: 624 }))))
    .toBeUndefined();
});

test('echo declines centered lines it cannot recenter alone', () => {
  expect(projectCommandEchoContext(withEcho(glyphLine({ lines: ['ab ', 'cd'] }), () => ({ centerWidth: 624 }))))
    .toBeUndefined();
  expect(projectCommandEchoContext(withEcho(glyphLine({ lines: ['ab '], x: 381 }), () => ({ centerWidth: 624 }))))
    .toBeUndefined();
  const mixed = withEcho(glyphLine({ lines: ['abc'], x: 393 }), (_, index) => index ? { centerWidth: 624 } : {});
  expect(projectCommandEchoContext(mixed)).toBeUndefined();
});

test('echo declines a justified line that stretches', () => {
  const stretched = withEcho(glyphLine({ lines: ['ab ', 'cd'], caretLine: 0 }), (_, index) => index < 3 ? { stretch: 30 } : {});
  expect(projectCommandEchoContext(stretched)).toBeUndefined();
  expect(projectCommandEchoContext(glyphLine({ lines: ['ab ', 'cd'], caretLine: 0 }))?.glyphs).toBeDefined();
});

test('the closing line of a justified paragraph measures the previous line before its stretch', () => {
  const closing = withEcho(glyphLine({ lines: ['ab ', 'cd'] }), (_, index) => index < 3 ? { stretch: 20 } : {});
  // 604 px unstretched, plus a quarter of its one space the line breaker may squeeze, plus the trailing space
  expect(projectCommandEchoContext(closing)?.glyphs?.previousSlack).toBe(616.5);
});

test('a justified closing line counts the space the line breaker may squeeze out of the line above', () => {
  // 10 px glyphs, 100 px wide: "a a a a " is 80 px with 40 px of spaces; "bbb" fits once squeezed
  // (80 + 30 - 10 = 100), so deleting one "b" of "bbbb" must not be echoed on the second line
  const source = withEcho(glyphLine({ lines: ['a a a a ', 'bbbb'], right: 196 }), (_, index) => index < 8 ? { stretch: 80 } : {});
  const slack = projectCommandEchoContext(source)?.glyphs?.previousSlack;
  expect(slack).toBeDefined();
  expect(30).toBeLessThanOrEqual(slack! + 1);
});

test('the echo band ends at the last pixel the line can ink, or past it where a glyph inks further', () => {
  // typed glyphs advance to the right edge less a pixel, so the band ends with pixel 719
  expect(projectCommandEchoContext(glyphLine())?.glyphs?.device).toEqual({ x: 95, y: 129, width: 625, height: 15 });
  const ink = (xMax: number) => ({ upem: 1000, xMin: 0, xMax, yMin: -200, yMax: 700 });
  const reaching = glyphLine();
  // 'd' at 106 inks 46.8 em-thousandths of 13.333 px further, to 729.98
  reaching.glyphs.glyphInk = (_, id) => id === 'd'.charCodeAt(0) ? ink(46_800) : ink(500);
  expect(projectCommandEchoContext(reaching)?.glyphs?.device).toEqual({ x: 95, y: 129, width: 635, height: 15 });
  // on a line ending at 116.8, 'd' advances to 116, past the 115.8 typed glyphs reach: a glyph whose
  // ink is unknown may ink there, and one without ink inks nowhere
  const short = (inkOfD: ReturnType<typeof ink> | null | undefined) => {
    const source = glyphLine({ right: 116.8 });
    source.glyphs.glyphInk = (_, id) => id === 'd'.charCodeAt(0) ? inkOfD : ink(500);
    return projectCommandEchoContext(source)?.glyphs?.device.width;
  };
  expect(short(ink(500))).toBe(21);
  expect(short(null)).toBe(21);
  expect(short(undefined)).toBe(22);
});

test('echo declines a rule or fill under its band whose edge covers only part of a pixel there', () => {
  // the band is x 95 to 720 and y 129 to 144; its background is rastered apart from the page
  const rule = (x: number, y: number, w: number, h: number) => ({ kind: 'rect' as const, x, y, w, h, fill: '#000000' });
  const echoes = (under: DisplayPage['primitives']) => projectCommandEchoContext(glyphLine({ under }))?.glyphs !== undefined;
  expect(echoes([rule(300, 130, 20, 2)])).toBe(true);
  expect(echoes([rule(300.5, 130, 20, 2)])).toBe(false);
  expect(echoes([rule(300, 130, 20.5, 2)])).toBe(false);
  expect(echoes([rule(300, 130.25, 20, 2)])).toBe(false);
  expect(echoes([rule(300, 130, 20, 2.5)])).toBe(false);
  // fractional edges outside the band, or on a rule clear of it, raster alike
  expect(echoes([rule(80.5, 100.5, 700, 100)])).toBe(true);
  expect(echoes([rule(300.5, 150, 20, 2)])).toBe(true);
  expect(echoes([rule(300.5, 120.5, 20, 8.5)])).toBe(true);
});

test("echo types a list paragraph's first line beside its marker, which stays put", () => {
  const marker = (x: number, y = 120) => ({ kind: 'glyphRun' as const, text: '•', size: 13.333, fontId: 1,
    color: '#000000', listMarker: true, fallbackFont: '400 13.333px Calibri, sans-serif',
    echo: { x: 96, right: 720, kern: false, primaryFont: true },
    glyphs: [{ id: 8226, cluster: 0, x, y, advance: 10 }] });
  expect(projectCommandEchoContext(glyphLine({ caretLine: 0, under: [marker(80)] }))?.glyphs).toBeDefined();
  // a marker reaching where the line starts, or text like it on a later line, is not left alone
  expect(projectCommandEchoContext(glyphLine({ caretLine: 0, under: [marker(90)] }))).toBeUndefined();
  expect(projectCommandEchoContext(glyphLine({ under: [marker(80, 140)] }))).toBeUndefined();
  // a centered line moves its marker with it
  const centered = (under: DisplayPage['primitives']) =>
    withEcho(glyphLine({ lines: ['abc'], x: 393, under }), (run) => run.listMarker ? {} : { centerWidth: 624 });
  expect(projectCommandEchoContext(centered([]))?.glyphs).toBeDefined();
  expect(projectCommandEchoContext(centered([marker(370)]))).toBeUndefined();
});

test('a justified line above that mixes faces counts each space at its own face width', () => {
  // the caret line types through the engine's font routing; the line above spaces in a face 20 px wide
  const routed = (spaceSize = 13.333) => {
    const source = withEcho(glyphLine({ lines: ['a a ', 'cd'] }),
      (_, index) => index < 4 ? { stretch: 30 } : { primaryFont: false });
    const primitives = source.layout.frame.pages[0]!.page.primitives as GlyphRunPrimitive[];
    for (const index of [1, 3]) Object.assign(primitives[index]!, { fontId: 2, size: spaceSize });
    Object.assign(source.engine, {
      echoFacesJson: (_position: number, alphabet: string, start: number, end: number) => JSON.stringify({
        faces: [...alphabet].map(() => [1, 1, 1, 0]), line: Array.from({ length: end - start }, () => [1, 1, 1, 0]),
        run: [5, 7], latin: null, eastAsia: null }),
    });
    const shared = source.glyphs.glyphSet.bind(source.glyphs);
    source.glyphs.glyphSet = (fontId, size, kern, syntheticBold, language, chars) => {
      const set = shared(fontId, size, kern, syntheticBold, language, chars)!;
      return fontId === 2 ? { ...set, glyphs: { ...set.glyphs, advance: (units: number) => units * 0.02 } } : set;
    };
    return source;
  };
  // 594 px unstretched, a quarter of the two 20 px spaces the line breaker may squeeze, and the widest space
  expect(projectCommandEchoContext(routed())?.glyphs?.previousSlack).toBe(624);
  // a space size off the half point grid has no glyph set to measure it with
  expect(projectCommandEchoContext(routed(13.4))).toBeUndefined();
});

test('echo accepts a line that ends a rounding hair past the content box', () => {
  const rounded = glyphLine();
  rounded.layout.frame.pages[0]!.page.contentBounds!.width = 623.9997;
  expect(projectCommandEchoContext(rounded)?.glyphs?.right).toBe(720);
  const hanging = glyphLine();
  hanging.layout.frame.pages[0]!.page.contentBounds!.width = 623.47;
  expect(projectCommandEchoContext(hanging), 'a line hanging half a pixel past the content box declines').toBeUndefined();
});

test('echo ignores the empty position marker of a blank line just below, not text there', () => {
  const marker = (text: string) => ({ kind: 'text' as const, text, x: 96, baselineY: 150, width: text ? 10 : 0,
    font: '400 13.333px Calibri, sans-serif', color: '#000000', docStart: 9, docEnd: 9 });
  expect(projectCommandEchoContext(glyphLine({ later: [marker('')] }))?.glyphs).toBeDefined();
  expect(projectCommandEchoContext(glyphLine({ later: [marker('x')] }))).toBeUndefined();
});
