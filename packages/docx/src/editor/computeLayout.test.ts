import { beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { preloadEditWasm } from '../wasm/edit';
import { createYrsSession, type YrsRenderEnv, type YrsSession } from '../yrs';
import { documentToYrs } from '../yrs/documentToYrs';
import { yrsToDocument } from '../yrs/yrsToDocument';
import type { Document, Paragraph } from '../types/document';
import { DEFAULT_COMPATIBILITY_FLAGS } from '../docx/settingsParser';
import {
  buildResidentRegionLayoutRequest,
  computeLayout,
  getLayoutKernelInputs,
  type ComputeLayoutInputs,
} from './computeLayout';

const WASM = resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm');
const FONT = resolve(
  import.meta.dir,
  '../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'
);

type LoweredParagraph = {
  attrs?: { styleId?: string; effectiveStyleId?: string };
  runs?: unknown[];
};

function stylesDoc(
  styles: Array<{ styleId: string; type: string; default?: boolean; name?: string }>
): Document {
  return {
    package: { styles: { styles }, document: { content: [] } },
  } as unknown as Document;
}

function textParagraph(text: string, styleId?: string): Paragraph {
  return {
    type: 'paragraph',
    ...(styleId === undefined ? {} : { formatting: { styleId } }),
    content: [{ type: 'run', content: [{ type: 'text', text }] } as never],
  } as Paragraph;
}

function bodyDoc(
  paragraphs: Paragraph[],
  styles: Array<{ styleId: string; type: string; default?: boolean; name?: string }>
): Document {
  return {
    package: { document: { content: paragraphs }, styles: { styles } },
  } as unknown as Document;
}

function lowered(session: Pick<YrsSession, 'yrsBlocksForStory'>, env: YrsRenderEnv) {
  return session.yrsBlocksForStory('body', env) as LoweredParagraph[];
}

describe('computeLayout retained kernel inputs', () => {
  beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(WASM))), 30_000);

  test('the measured arena is fetched lazily, once, and only on demand', () => {
    const layout = { pages: [] };
    let kernelFetches = 0;
    const session = {
      layoutDocumentWithRegionsRetainedJson: () =>
        JSON.stringify({ layout, notesConverged: true }),
      residentWorkerProbe: () => ({ layoutRevision: 1 }),
      retainedKernelInputsJson: (expectedLayoutRevision: number) => {
        expect(expectedLayoutRevision).toBe(1);
        kernelFetches += 1;
        return JSON.stringify({ measured: [{ block: { kind: 'paragraph' } }], options: { pageGap: 24 } });
      },
    };
    const computation = computeLayout({
      document: null,
      pageGap: 24,
      session: session as never,
      renderEnv: {},
      measurement: { fontChains: {}, defaults: { fontSize: 11, fontFamily: 'Calibri' }, authoritativeShaping: true } as never,
    });
    expect(computation.notesConverged).toBe(true);
    const inputs = getLayoutKernelInputs(computation.layout);
    expect(inputs).toBeDefined();
    expect(kernelFetches).toBe(0);
    expect(inputs!.measured.length).toBe(1);
    expect(inputs!.options).toEqual({ pageGap: 24 });
    expect(kernelFetches).toBe(1);
  });

  test('an older layout cannot fetch a newer retained arena', async () => {
    const session = await createYrsSession({ clientId: 247 });
    try {
      const { paraId } = session.createStory('body', 'first');
      const fontId = session.registerFont(new Uint8Array(readFileSync(FONT)));
      const inputs: ComputeLayoutInputs = {
        document: null,
        pageGap: 24,
        session,
        renderEnv: {},
        measurement: {
          fontChains: { 'calibri|0|0': [fontId] },
          defaults: { fontSize: 11, fontFamily: 'Calibri' },
          compat: { noLeading: false, doNotExpandShiftReturn: false },
          authoritativeShaping: true,
        },
      };

      const first = computeLayout(inputs);
      session.insertText({ story: 'body', paraId, offset: 5 }, ' second');
      const second = computeLayout(inputs);
      const firstKernel = getLayoutKernelInputs(first.layout);
      const secondKernel = getLayoutKernelInputs(second.layout);

      expect(() => firstKernel!.measured).toThrow(
        'retained layout revision mismatch: expected 1, current 2'
      );
      expect(secondKernel!.measured).toHaveLength(1);
      expect([firstKernel!.layoutRevision, secondKernel!.layoutRevision]).toEqual([1, 2]);
    } finally {
      session.destroy();
    }
  });
});

test('buildResidentRegionLayoutRequest forwards the parsed theme without changing it', () => {
  const document = stylesDoc([]);
  const theme = { fontScheme: { majorFont: { latin: 'Calibri' }, minorFont: { latin: 'Arial' } } };
  document.package.theme = theme;
  const request = buildResidentRegionLayoutRequest(document, 24, {});
  expect(request.renderEnv.fontTheme).toBe(theme);
  expect(document.package.theme).toBe(theme);
});

describe('buildResidentRegionLayoutRequest compatibilityFlags', () => {
  test('forwards document spacing compatibility settings to lowering', () => {
    const document = stylesDoc([]);
    const compatibilityFlags = {
      ...DEFAULT_COMPATIBILITY_FLAGS,
      doNotUseHTMLParagraphAutoSpacing: true,
      suppressSpBfAfterPgBrk: true,
      allowSpaceOfSameStyleInTable: true,
      adjustLineHeightInTable: true,
    };
    document.package.settings = { defaultTabStop: 720, compatibilityFlags };
    const request = buildResidentRegionLayoutRequest(document, 24, {});
    expect(request.renderEnv.compatibilityFlags).toEqual(compatibilityFlags);
    expect(request.regions.settings?.compatibilityFlags).toEqual(compatibilityFlags);
  });
});

describe('buildResidentRegionLayoutRequest defaultParagraphStyleId', () => {
  test('empty without styles and without document', () => {
    expect(buildResidentRegionLayoutRequest(null, 24, {}).renderEnv.defaultParagraphStyleId).toBeUndefined();
    const empty = stylesDoc([]);
    expect(buildResidentRegionLayoutRequest(empty, 24, {}).renderEnv.defaultParagraphStyleId).toBeUndefined();
  });

  test('derives Normal when present without explicit default', () => {
    const doc = stylesDoc([{ styleId: 'Normal', type: 'paragraph' }]);
    expect(buildResidentRegionLayoutRequest(doc, 24, {}).renderEnv.defaultParagraphStyleId).toBe('Normal');
  });

  test('custom BodyDefault wins over existing Normal', () => {
    const doc = stylesDoc([
      { styleId: 'BodyDefault', type: 'paragraph', default: true },
      { styleId: 'Normal', type: 'paragraph' },
    ]);
    expect(buildResidentRegionLayoutRequest(doc, 24, {}).renderEnv.defaultParagraphStyleId).toBe(
      'BodyDefault'
    );
  });

  test('explicit caller override wins over derived default', () => {
    const doc = stylesDoc([
      { styleId: 'BodyDefault', type: 'paragraph', default: true },
      { styleId: 'Normal', type: 'paragraph' },
    ]);
    const request = buildResidentRegionLayoutRequest(doc, 24, {
      defaultParagraphStyleId: 'Override',
    });
    expect(request.renderEnv.defaultParagraphStyleId).toBe('Override');
    const bare = stylesDoc([]);
    const preserved = buildResidentRegionLayoutRequest(bare, 24, {
      defaultParagraphStyleId: 'Normal',
    });
    expect(preserved.renderEnv.defaultParagraphStyleId).toBe('Normal');
  });

  test('a styles part without docDefaults sz resolves every paragraph style chain', () => {
    const doc = {
      package: {
        styles: {
          styles: [
            { styleId: 'Normal', type: 'paragraph', default: true, rPr: { fontSize: 24 } },
            { styleId: 'Plain', type: 'paragraph' },
          ],
        },
        document: { content: [] },
      },
    } as unknown as Document;
    const env = buildResidentRegionLayoutRequest(doc, 24, {}).renderEnv;
    expect(env.paragraphStyleFontSizes).toEqual({ Normal: 12, Plain: 10 });
    expect(env.docDefaultFontSize).toBe(10);
  });

  test('ignores character defaults and empty ids', () => {
    const characterOnly = stylesDoc([{ styleId: 'BodyDefault', type: 'character', default: true }]);
    expect(
      buildResidentRegionLayoutRequest(characterOnly, 24, {}).renderEnv.defaultParagraphStyleId
    ).toBeUndefined();
    const emptyId = stylesDoc([
      { styleId: '', type: 'paragraph', default: true },
      { styleId: 'Normal', type: 'paragraph' },
    ]);
    expect(buildResidentRegionLayoutRequest(emptyId, 24, {}).renderEnv.defaultParagraphStyleId).toBe(
      'Normal'
    );
  });

  test('react-shaped env derives without mutation and keeps toc merge', () => {
    const doc = stylesDoc([
      { styleId: 'BodyDefault', type: 'paragraph', default: true },
      { styleId: 'Normal', type: 'paragraph' },
      { styleId: 'TOC1', type: 'paragraph', name: 'TOC 1' },
    ]);
    const renderEnv: YrsRenderEnv = {
      themeColors: { accent1: '4472C4' },
      defaultTabStopTwips: 720,
      numericIds: {},
      showHiddenText: false,
    };
    const snapshot = structuredClone(renderEnv);
    const request = buildResidentRegionLayoutRequest(doc, 24, renderEnv);
    expect(renderEnv).toEqual(snapshot);
    expect(request.renderEnv.defaultParagraphStyleId).toBe('BodyDefault');
    expect(request.renderEnv.tocStyleIds).toContain('TOC1');
    expect(request.renderEnv.themeColors).toEqual({ accent1: '4472C4' });
    expect(request.renderEnv).not.toBe(renderEnv);
  });

  test('incremental document change updates derived default', () => {
    const normal = stylesDoc([{ styleId: 'Normal', type: 'paragraph' }]);
    const custom = stylesDoc([
      { styleId: 'BodyDefault', type: 'paragraph', default: true },
      { styleId: 'Normal', type: 'paragraph' },
    ]);
    const first = buildResidentRegionLayoutRequest(normal, 24, {});
    const second = buildResidentRegionLayoutRequest(custom, 24, {});
    expect(first.renderEnv.defaultParagraphStyleId).toBe('Normal');
    expect(second.renderEnv.defaultParagraphStyleId).toBe('BodyDefault');
    expect(first.renderEnv).not.toBe(second.renderEnv);
    const repeat = buildResidentRegionLayoutRequest(custom, 24, {});
    expect(repeat.renderEnv.defaultParagraphStyleId).toBe('BodyDefault');
    expect(repeat.renderEnv).not.toBe(second.renderEnv);
  });
});

describe('buildResidentRegionLayoutRequest paragraph style font sizes', () => {
  function sizedDoc(docDefault: number | undefined, styles: Array<Record<string, unknown>>): Document {
    return {
      package: {
        styles: {
          ...(docDefault === undefined ? {} : { docDefaults: { rPr: { fontSize: docDefault } } }),
          styles,
        },
        document: { content: [] },
      },
    } as unknown as Document;
  }

  test('walks basedOn to the first sized style and converts half points', () => {
    const doc = sizedDoc(20, [
      { styleId: 'Normal', type: 'paragraph', rPr: { fontSize: 22 } },
      { styleId: 'TOC1', type: 'paragraph', basedOn: 'Normal' },
      { styleId: 'Heading1', type: 'paragraph', basedOn: 'Normal', rPr: { fontSize: 32 } },
      { styleId: 'Plain', type: 'paragraph' },
      { styleId: 'Strong', type: 'character', rPr: { fontSize: 40 } },
    ]);
    const env = buildResidentRegionLayoutRequest(doc, 24, {}).renderEnv;
    expect(env.paragraphStyleFontSizes).toEqual({ Normal: 11, TOC1: 11, Heading1: 16, Plain: 10 });
    expect(env.docDefaultFontSize).toBe(10);
  });

  test('a basedOn cycle ends the walk at the docDefaults size', () => {
    const doc = sizedDoc(undefined, [
      { styleId: 'A', type: 'paragraph', basedOn: 'B' },
      { styleId: 'B', type: 'paragraph', basedOn: 'A' },
    ]);
    const env = buildResidentRegionLayoutRequest(doc, 24, {}).renderEnv;
    expect(env.paragraphStyleFontSizes).toEqual({ A: 10, B: 10 });
    expect(env.docDefaultFontSize).toBe(10);
  });

  test('resolves Hyperlink and FollowedHyperlink sizes from their own style chains', () => {
    const doc = sizedDoc(20, [
      { styleId: 'Normal', type: 'paragraph', rPr: { fontSize: 22 } },
      { styleId: 'LinkBase', type: 'character', rPr: { fontSize: 28 } },
      { styleId: 'Hyperlink', type: 'character', basedOn: 'LinkBase' },
      { styleId: 'Visited', name: 'FollowedHyperlink', type: 'character', basedOn: 'Hyperlink' },
      { styleId: 'Strong', type: 'character', rPr: { fontSize: 40 } },
    ]);
    const env = buildResidentRegionLayoutRequest(doc, 24, {}).renderEnv;
    expect(env.hyperlinkStyleFontSizes).toEqual({ Hyperlink: 14, Visited: 14 });
    expect(env.paragraphStyleFontSizes).toEqual({ Normal: 11 });
  });

  test('omits unsized Hyperlink chains without falling back to docDefaults', () => {
    const doc = sizedDoc(20, [
      { styleId: 'Hyperlink', type: 'character', basedOn: 'FollowedHyperlink' },
      { styleId: 'FollowedHyperlink', type: 'character', basedOn: 'Hyperlink' },
      { styleId: 'Link', name: 'Hyperlink', type: 'character', basedOn: 'Missing' },
    ]);
    const env = buildResidentRegionLayoutRequest(doc, 24, {}).renderEnv;
    expect(env.hyperlinkStyleFontSizes).toBeUndefined();
  });

  test('preserves caller supplied Hyperlink sizes per style', () => {
    const doc = sizedDoc(20, [
      { styleId: 'Hyperlink', type: 'character', rPr: { fontSize: 28 } },
      { styleId: 'FollowedHyperlink', type: 'character', rPr: { fontSize: 30 } },
    ]);
    const env = buildResidentRegionLayoutRequest(doc, 24, {
      hyperlinkStyleFontSizes: { Hyperlink: 12 },
    }).renderEnv;
    expect(env.hyperlinkStyleFontSizes).toEqual({ Hyperlink: 12, FollowedHyperlink: 15 });
  });

  test('caller supplied sizes win per style', () => {
    const doc = sizedDoc(20, [{ styleId: 'Normal', type: 'paragraph', rPr: { fontSize: 22 } }]);
    const env = buildResidentRegionLayoutRequest(doc, 24, {
      paragraphStyleFontSizes: { Normal: 9 },
      docDefaultFontSize: 8,
    }).renderEnv;
    expect(env.paragraphStyleFontSizes).toEqual({ Normal: 9 });
    expect(env.docDefaultFontSize).toBe(8);
  });
});

describe('computeLayout default style forwarding', () => {
  test('forwards derived default and preserves caller override', () => {
    const doc = stylesDoc([
      { styleId: 'BodyDefault', type: 'paragraph', default: true },
      { styleId: 'Normal', type: 'paragraph' },
    ]);
    const seen: unknown[] = [];
    const session = {
      layoutDocumentWithRegionsRetainedJson: (input: string) => {
        seen.push(JSON.parse(input).renderEnv);
        return JSON.stringify({ layout: { pages: [] }, notesConverged: true });
      },
      residentWorkerProbe: () => ({ layoutRevision: 1 }),
      retainedKernelInputsJson: () => JSON.stringify({ measured: [], options: {} }),
    };
    computeLayout({
      document: doc,
      pageGap: 24,
      session: session as never,
      renderEnv: {},
      measurement: { fontChains: {}, defaults: { fontSize: 11, fontFamily: 'Calibri' } } as never,
    });
    expect((seen[0] as YrsRenderEnv).defaultParagraphStyleId).toBe('BodyDefault');
    computeLayout({
      document: doc,
      pageGap: 24,
      session: session as never,
      renderEnv: { defaultParagraphStyleId: 'Override' },
      measurement: { fontChains: {}, defaults: { fontSize: 11, fontFamily: 'Calibri' } } as never,
    });
    expect((seen[1] as YrsRenderEnv).defaultParagraphStyleId).toBe('Override');
  });

  test('requests cached page totals only when asked', () => {
    const seen: Array<Record<string, unknown>> = [];
    const session = {
      layoutDocumentWithRegionsRetainedJson: (input: string) => {
        seen.push(JSON.parse(input));
        return JSON.stringify({ layout: { pages: [] }, notesConverged: true });
      },
      residentWorkerProbe: () => ({ layoutRevision: 1 }),
      retainedKernelInputsJson: () => JSON.stringify({ measured: [], options: {} }),
    };
    const inputs = {
      document: null,
      pageGap: 24,
      session: session as never,
      renderEnv: {},
      measurement: { fontChains: {}, defaults: { fontSize: 11, fontFamily: 'Calibri' } } as never,
    };
    computeLayout(inputs);
    computeLayout({ ...inputs, cachedPageTotals: true });
    expect(seen[0]).not.toHaveProperty('cachedPageTotals');
    expect(seen[1]!.cachedPageTotals).toBe(true);
  });

  test('legacy empty env without document still succeeds', () => {
    const session = {
      layoutDocumentWithRegionsRetainedJson: () =>
        JSON.stringify({ layout: { pages: [] }, notesConverged: true }),
      residentWorkerProbe: () => ({ layoutRevision: 1 }),
      retainedKernelInputsJson: () => JSON.stringify({ measured: [], options: {} }),
    };
    const computation = computeLayout({
      document: null,
      pageGap: 24,
      session: session as never,
      renderEnv: {},
      measurement: { fontChains: {}, defaults: { fontSize: 11, fontFamily: 'Calibri' } } as never,
    });
    expect(computation.layout).toMatchObject({ pages: [] });
  });
});

describe('frontend derived default lowering', () => {
  test('implicit Normal matches explicit both orders with raw preserved', async () => {
    const styles = [{ styleId: 'Normal', type: 'paragraph' }];
    for (const explicitFirst of [false, true]) {
      const paragraphs = explicitFirst
        ? [textParagraph('FIRST', 'Normal'), textParagraph('SECOND')]
        : [textParagraph('FIRST'), textParagraph('SECOND', 'Normal')];
      const document = bodyDoc(paragraphs, styles);
      const session = await createYrsSession({ clientId: explicitFirst ? 24811 : 24810 });
      try {
        documentToYrs(session, document);
        const env = buildResidentRegionLayoutRequest(document, 24, {}).renderEnv;
        expect(env.defaultParagraphStyleId).toBe('Normal');
        const blocks = lowered(session, env);
        const legacy = lowered(session, {});
        expect(legacy[0]?.attrs?.effectiveStyleId).toBeUndefined();
        expect(blocks[0]?.attrs?.styleId).toBe(explicitFirst ? 'Normal' : undefined);
        expect(blocks[1]?.attrs?.styleId).toBe(explicitFirst ? undefined : 'Normal');
        const implicitIndex = explicitFirst ? 1 : 0;
        const explicitIndex = explicitFirst ? 0 : 1;
        expect(blocks[implicitIndex]?.attrs?.effectiveStyleId).toBe('Normal');
        expect(blocks[explicitIndex]?.attrs?.effectiveStyleId).toBeUndefined();
        const raw = session.paragraphs('body').map((paragraph) => paragraph.properties['pStyle'] ?? null);
        expect(raw).toEqual(explicitFirst ? ['Normal', null] : [null, 'Normal']);
        const state = session.encodeState();
        lowered(session, env);
        expect(session.encodeState()).toEqual(state);
      } finally {
        session.destroy();
      }
    }
  });

  test('custom default keeps Normal distinct and matches BodyDefault both orders', async () => {
    const styles = [
      { styleId: 'BodyDefault', type: 'paragraph', default: true },
      { styleId: 'Normal', type: 'paragraph' },
      { styleId: 'Different', type: 'paragraph' },
    ];
    const cases: Array<{ paragraphs: Paragraph[]; implicit: number; explicit?: string }> = [
      { paragraphs: [textParagraph('FIRST'), textParagraph('SECOND', 'Normal')], implicit: 0, explicit: 'Normal' },
      { paragraphs: [textParagraph('FIRST'), textParagraph('SECOND', 'BodyDefault')], implicit: 0, explicit: 'BodyDefault' },
      { paragraphs: [textParagraph('FIRST', 'BodyDefault'), textParagraph('SECOND')], implicit: 1, explicit: 'BodyDefault' },
      { paragraphs: [textParagraph('FIRST'), textParagraph('SECOND', 'Different')], implicit: 0, explicit: 'Different' },
    ];
    for (const [index, entry] of cases.entries()) {
      const document = bodyDoc(entry.paragraphs, styles);
      const session = await createYrsSession({ clientId: 24820 + index });
      try {
        documentToYrs(session, document);
        const env = buildResidentRegionLayoutRequest(document, 24, {}).renderEnv;
        expect(env.defaultParagraphStyleId).toBe('BodyDefault');
        const blocks = lowered(session, env);
        expect(blocks[entry.implicit]?.attrs?.effectiveStyleId).toBe('BodyDefault');
        expect(blocks[entry.implicit]?.attrs?.styleId).toBeUndefined();
        const other = entry.implicit === 0 ? 1 : 0;
        expect(blocks[other]?.attrs?.styleId).toBe(entry.explicit);
        const same = entry.explicit === 'BodyDefault';
        expect((blocks[entry.implicit]?.attrs?.effectiveStyleId ?? blocks[entry.implicit]?.attrs?.styleId) ===
          (blocks[other]?.attrs?.effectiveStyleId ?? blocks[other]?.attrs?.styleId)).toBe(same);
      } finally {
        session.destroy();
      }
    }
  });

  test('explicit override changes derived identity without touching raw', async () => {
    const document = bodyDoc([textParagraph('FIRST'), textParagraph('SECOND', 'Normal')], [
      { styleId: 'BodyDefault', type: 'paragraph', default: true },
      { styleId: 'Normal', type: 'paragraph' },
    ]);
    const session = await createYrsSession({ clientId: 24830 });
    try {
      documentToYrs(session, document);
      const derived = buildResidentRegionLayoutRequest(document, 24, {}).renderEnv;
      const overridden = buildResidentRegionLayoutRequest(document, 24, {
        defaultParagraphStyleId: 'Normal',
      }).renderEnv;
      expect(derived.defaultParagraphStyleId).toBe('BodyDefault');
      expect(overridden.defaultParagraphStyleId).toBe('Normal');
      const derivedBlocks = lowered(session, derived);
      const overriddenBlocks = lowered(session, overridden);
      expect(derivedBlocks[0]?.attrs?.effectiveStyleId).toBe('BodyDefault');
      expect(overriddenBlocks[0]?.attrs?.effectiveStyleId).toBe('Normal');
      expect(derivedBlocks[0]?.attrs?.styleId).toBeUndefined();
      expect(overriddenBlocks[0]?.attrs?.styleId).toBeUndefined();
      expect(derivedBlocks[1]?.attrs?.styleId).toBe('Normal');
    } finally {
      session.destroy();
    }
  });

  test('save projection keeps raw pStyle after derived lowering', async () => {
    const document = bodyDoc([textParagraph('FIRST'), textParagraph('SECOND', 'Normal')], [
      { styleId: 'BodyDefault', type: 'paragraph', default: true },
      { styleId: 'Normal', type: 'paragraph' },
    ]);
    const session = await createYrsSession({ clientId: 24840 });
    try {
      documentToYrs(session, document);
      const env = buildResidentRegionLayoutRequest(document, 24, {}).renderEnv;
      lowered(session, env);
      lowered(session, {});
      const saved = yrsToDocument(session, document);
      const savedParagraphs = saved.package.document.content.filter(
        (block): block is Paragraph => block.type === 'paragraph'
      );
      expect(savedParagraphs).toHaveLength(2);
      expect(savedParagraphs[0]?.formatting?.styleId).toBeUndefined();
      expect(savedParagraphs[1]?.formatting?.styleId).toBe('Normal');
    } finally {
      session.destroy();
    }
  });

  test('legacy direct callers without env remain compatible', async () => {
    const session = await createYrsSession({ clientId: 24850 });
    try {
      session.loadStories([{ storyId: 'body', paragraphs: [{ text: 'legacy' }] }]);
      expect(() => session.yrsBlocksForStory('body')).not.toThrow();
      expect(() => session.yrsBlocksForStory('body', {})).not.toThrow();
      const blocks = session.yrsBlocksForStory('body') as LoweredParagraph[];
      expect(blocks).toHaveLength(1);
      expect(blocks[0]?.attrs?.effectiveStyleId).toBeUndefined();
    } finally {
      session.destroy();
    }
  });
});

describe('table style cell margins in the render environment', () => {
  beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(WASM))), 30_000);

  const normalTable = {
    styleId: 'TableNormal',
    type: 'table',
    default: true,
    tblPr: { cellMargins: { left: { value: 108, type: 'dxa' }, right: { value: 108, type: 'dxa' } } },
  };

  test('a table inserted into an opened parsed document takes its default table style margins', async () => {
    const document = bodyDoc(
      [textParagraph('ab')],
      [{ styleId: 'Normal', type: 'paragraph', default: true }, normalTable as never]
    );
    const env = buildResidentRegionLayoutRequest(document, 24, {}).renderEnv;
    expect(env.defaultTableStyleId).toBe('TableNormal');
    expect(env.tableStyleCellMargins?.TableNormal).toEqual(normalTable.tblPr.cellMargins as never);
    const session = await createYrsSession({ clientId: 24840 });
    try {
      documentToYrs(session, document);
      const anchor = session.paragraphs('body')[0];
      session.insertTable({ story: 'body', paraId: anchor.paraId, offset: 2 }, 1, 2);
      const blocks = session.yrsBlocksForStory('body', env) as Array<{
        kind: string;
        rows?: Array<{ cells: Array<{ padding?: { left: number; right: number } }> }>;
      }>;
      const table = blocks.find((block) => block.kind === 'table');
      const padding = table?.rows?.[0]?.cells[0]?.padding;
      expect(padding?.left).toBeCloseTo(7.2, 6);
      expect(padding?.right).toBeCloseTo(7.2, 6);
      const flush = session.yrsBlocksForStory('body', {}) as typeof blocks;
      expect(flush.find((block) => block.kind === 'table')?.rows?.[0]?.cells[0]?.padding?.left).toBe(0);
    } finally {
      session.destroy();
    }
  });
});

test('computeLayout paints Word tracked changes only when requested', async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(WASM)));
  const session = await createYrsSession({ clientId: 248 });
  try {
    session.createStory('body', 'Add Remove Bold');
    const date = '2026-01-01T00:00:00Z';
    session.applyRawOps('body', [
      { op: 'format', index: 0, len: 3, attrs: { ins: { id: 1, author: 'Ada', date } } },
      { op: 'format', index: 4, len: 6, attrs: { del: { id: 2, author: 'Ada', date } } },
      { op: 'format', index: 11, len: 4, attrs: {
        bold: true,
        rPrChange: [{ info: { id: 3, author: 'Ada', date }, previousFormatting: {}, formatting: { bold: true } }],
      } },
    ]);
    const font = session.registerFont(new Uint8Array(readFileSync(FONT)));
    const state = session.encodeState();
    const display = (trackedChangeAppearance?: 'default' | 'word') => {
      const renderEnv = { showHiddenText: false, trackedChangeAppearance };
      const { layout } = computeLayout({
        document: null,
        pageGap: 24,
        session,
        renderEnv,
        measurement: {
          fontChains: { 'calibri|0|0': [font], 'calibri|1|0': [font] },
          defaults: { fontSize: 11, fontFamily: 'Calibri' },
          compat: { noLeading: false, doNotExpandShiftReturn: false },
          authoritativeShaping: true,
        },
      });
      const { measured, options } = getLayoutKernelInputs(layout)!;
      return session.buildDisplayListJson(JSON.stringify({ measured, options, layout }));
    };
    const defaultDisplay = display('default');
    expect(display()).toBe(defaultDisplay);
    expect(defaultDisplay).toContain('rgba(52, 168, 83, 0.08)');
    expect(defaultDisplay).toContain('"dotted":true');
    const bars = (json: string) => JSON.parse(json).pages[0].primitives.filter(
      (primitive: { kind: string; fill?: string; w: number }) =>
        primitive.kind === 'rect' && primitive.fill === '#000000' && primitive.w === 0.96
    );
    expect(bars(defaultDisplay)).toHaveLength(0);

    const word = display('word');
    expect(word).not.toContain('rgba(52, 168, 83, 0.08)');
    expect(word).not.toContain('"dotted":true');
    expect(bars(word).length).toBeGreaterThan(0);
    expect(JSON.parse(word).pages[0].primitives).toEqual(expect.arrayContaining([
      expect.objectContaining({ deco: 'underline', revision: expect.objectContaining({ kind: 'ins' }) }),
      expect.objectContaining({ deco: 'strike', revision: expect.objectContaining({ kind: 'del' }) }),
    ]));
    expect(display('default')).toBe(defaultDisplay);
    expect(session.encodeState()).toEqual(state);
  } finally {
    session.destroy();
  }
}, 30_000);
