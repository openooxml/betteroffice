import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { parseDocx } from '../docx';
import { buildResidentRegionLayoutRequest, documentRenderEnv } from '../editor/computeLayout';
import type { Layout, LayoutBlock } from '../layout/pagination/types';
import type { DisplayPage, DisplayPrimitive } from '../layout/render/displayList';
import { applyFrameDelta, decodeFrameDelta } from '../layout/render/frameDelta';
import type { Document } from '../types/document';
import { cases } from './__fixtures__/open-routes/cases';
import { listFont, preloadListWasm } from './listCommandsTestSupport';
import { createResidentEngineSession } from './residentEngineSession';
import { decodeDocxHostJson } from './yrsSessionFacade';

const root = resolve(import.meta.dir, '../../../..');
const font = listFont();
const fixtures = ['apps/demo/public', 'crates/*/tests', 'fuzz/corpus', 'packages/*/src']
  .flatMap(dir => [...new Bun.Glob(`${dir}/**/*.docx`).scanSync(root)])
  .sort();
const documents = [
  ...fixtures.map(name => ({ name, get bytes() { return new Uint8Array(readFileSync(resolve(root, name))); } })),
  ...cases,
];

beforeAll(preloadListWasm, 60_000);

const KNOWN_FAILURES: readonly string[] = [
  'column-break',
  'crates/betteroffice-docx/tests/corpus/fixtures/wordprocessingml-comprehensive.docx',
  'crates/betteroffice-docx/tests/fixtures/fidelity.docx',
  'crates/docx-edit/tests/fixtures/compatibility-spacing/break-default.docx',
  'crates/docx-edit/tests/fixtures/compatibility-spacing/break-enabled.docx',
  'crates/docx-edit/tests/fixtures/footnote-anchor.docx',
  'crates/docx-edit/tests/fixtures/header-footer-reservation/continuous-title-page-at-page-break.docx',
  'crates/docx-edit/tests/fixtures/layout-request/request-edges.docx',
  'crates/docx-edit/tests/fixtures/page-fragments/pages.docx',
  'crates/docx-edit/tests/fixtures/structured-export/principal.docx',
  'crates/docx-edit/tests/fixtures/textbox-text/outline.docx',
  'crates/docx-edit/tests/fixtures/textbox-text/styles.docx',
  'direct-run',
  'field',
  'first-line-zero',
  'footnote-separator',
  'fuzz/corpus/docx-s9-wire/footnote-anchor.docx',
  'hyperlink',
  'level-start-five',
  'list-style-first-line-zero',
  'long-marker-start-five',
  'never-restart',
  'normal-east-asia-mark',
  'normal-latin-mark',
  'page-break-alone',
  'page-break-before-section',
  'page-break-before-text',
  'page-break-in-run',
  'picture-bullet',
  'style-italic-mark',
  'styled-defaults-no-size',
  'styled-header',
  'table-cell',
  'text-box-style',
  'themed-defaults',
  'two-page-breaks',
  'unstyled-text-box',
];

function pageStarts(body: LayoutBlock[], layout: Layout) {
  const indexes = new Map<LayoutBlock['id'], number[]>();
  for (const [i, block] of body.entries()) {
    const matches = indexes.get(block.id) ?? [];
    matches.push(i);
    indexes.set(block.id, matches);
  }
  return layout.pages.map(({ fragments }) => {
    const first = fragments[0];
    if (!first) return null;
    const matches = indexes.get(first.blockId) ?? [];
    const contains = (block: LayoutBlock) =>
      block.kind === first.kind && 'pmStart' in block && first.pmStart !== undefined &&
      (block.pmStart ?? Infinity) <= first.pmStart && first.pmStart < (block.pmEnd ?? -1);
    const index = matches.length === 1 ? matches[0] : matches.find(i => contains(body[i])) ?? body.findIndex(contains);
    if (index < 0) throw new Error('Cannot locate first body fragment');
    return [index, first.kind === 'paragraph' ? first.fromLine : first.kind === 'table' ? first.rowStart : 0];
  });
}

function geometry(p: DisplayPrimitive) {
  const common = [p.kind, p.clipGroup?.clip, p.chart?.frame];
  switch (p.kind) {
    case 'text':
    case 'glyphRun': {
      const leader = p.leaderGlyphs;
      return [...common, p.text, p.paintText, p.rotationDeg, p.paintClip, p.horizontalScale,
        leader && [leader.glyph, leader.x, leader.baselineY, leader.advance, leader.width, leader.count],
        p.kind === 'text' ? [p.x, p.baselineY, p.width, p.letterSpacing, p.wordSpacing,
          p.canvasClusters?.map(cluster => [cluster.text, cluster.offset])] : p.glyphs.map(g => [g.x, g.y, g.advance])];
    }
    case 'line': return [...common, p.x1, p.y1, p.x2, p.y2, p.strokeWidth];
    case 'shape': return [...common, p.x, p.y, p.w, p.h, p.geometryPath, p.transform];
    case 'image': return [...common, p.x, p.y, p.w, p.h, p.contentFrame, p.rotationDeg, p.flipH, p.flipV];
    default: return [...common, p.x, p.y, p.w, p.h];
  }
}

function paint(page: DisplayPage) {
  return {
    borders: page.pageBorders?.map(p => [p.x, p.y, p.w, p.h]),
    gridlines: page.tableGridlines,
    body: page.primitives.map(geometry),
    header: (page.header?.primitives ?? []).map(geometry),
    footer: (page.footer?.primitives ?? []).map(geometry),
    notes: (page.noteAreas ?? []).map(note => ({
      kind: note.kind,
      separator: (note.separatorPrimitives ?? []).map(geometry),
      primitives: (note.primitives ?? []).map(geometry),
    })),
  };
}

async function snapshot(bytes: Uint8Array, route: 'bytes' | 'parsed') {
  const session = await createResidentEngineSession(undefined, 101);
  try {
    let document: Document;
    const options = { mediaTokens: false, initialUpdate: undefined };
    if (route === 'bytes') {
      document = decodeDocxHostJson(session.openSourceDocx(bytes, options), bytes).document;
    } else {
      document = await parseDocx(bytes.slice().buffer, { preloadFonts: false });
      session.openDocument(document, options);
    }
    session.setDirectBatches(true);
    const { themeColors, defaultTabStopTwips } = documentRenderEnv(document);
    const request = buildResidentRegionLayoutRequest(document, 24, {
      themeColors, defaultTabStopTwips, mediaTokens: false, showHiddenText: false, showTableGridlines: false,
    });
    const blocks: Record<string, LayoutBlock[]> = {};
    for (const { story, kind, parent } of session.listStories().stories) {
      if (parent !== undefined) continue;
      let role = kind;
      if (kind === 'other' && story.startsWith('hf:')) {
        if (document.package.headers?.has(story.slice(3))) role = 'header';
        else if (document.package.footers?.has(story.slice(3))) role = 'footer';
      }
      blocks[`${role}:${story}`] = session.yrsBlocksForStory(story, request.renderEnv) as LayoutBlock[];
    }
    const requirements = JSON.parse(session.layoutFontRequirementsJson(JSON.stringify(request))) as { key: string }[];
    const id = session.registerFont(font);
    const fontChains = Object.fromEntries(requirements.map(({ key }) => [key, [id]]));
    const compat = request.regions.settings?.compatibilityFlags;
    request.measurement = {
      fontChains,
      defaults: { fontSize: 11, fontFamily: 'Liberation Sans' },
      compat: {
        compatibilityMode: compat?.compatibilityMode ?? 12,
        noLeading: compat?.noLeading ?? false,
        doNotExpandShiftReturn: compat?.doNotExpandShiftReturn ?? false,
      },
      authoritativeShaping: true,
    };
    const input = JSON.stringify(request);
    const { layout } = JSON.parse(session.layoutDocumentWithRegionsRetainedJson(input)) as { layout: Layout };
    const frame = session.buildDisplayListFrame(JSON.stringify({ fontChains }), 0);
    const { pages } = applyFrameDelta(null, decodeFrameDelta(frame)).displayList;
    if (layout.partial || pages.length !== layout.pages.length || pages.some(p => p.unbuilt)) {
      throw new Error(`Incomplete ${route} layout`);
    }
    return { blocks, starts: pageStarts(blocks['body:body'], layout), paint: pages.map(paint) };
  } finally {
    session.destroy();
  }
}

const derived = new Set(['id', 'blockId', 'storyId', 'paraId', 'key', 'pmStart', 'pmEnd', 'docStart', 'docEnd']);
type Part = 'blocks' | 'starts' | 'paint';

function firstDifference(a: unknown, b: unknown, part: Part, path: string = part): string | undefined {
  if (a === b) return;
  if (part === 'paint' && typeof a === 'number' && typeof b === 'number') {
    return Math.round(a * 100) === Math.round(b * 100) ? undefined : path;
  }
  if (!a || !b || typeof a !== 'object' || typeof b !== 'object') return path;
  if (Array.isArray(a) && Array.isArray(b)) {
    if (a.length !== b.length) return path + '.length';
    for (let i = 0; i < a.length; i++) {
      const diff = firstDifference(a[i], b[i], part, `${path}[${i}]`);
      if (diff) return diff;
    }
    return;
  }
  if (Array.isArray(a) || Array.isArray(b)) return path;
  const left = a as Record<string, unknown>, right = b as Record<string, unknown>;
  for (const key of new Set([...Object.keys(left), ...Object.keys(right)])) {
    if (part === 'blocks' && derived.has(key)) continue;
    const child = path + '.' + key;
    if (!Object.hasOwn(left, key) || !Object.hasOwn(right, key)) return child;
    const diff = firstDifference(left[key], right[key], part, child);
    if (diff) return diff;
  }
}

async function compare({ name, bytes }: typeof documents[number], route: 'bytes' | 'parsed') {
  const a = await snapshot(bytes, 'bytes');
  const b = await snapshot(bytes, route);
  const differences = (['blocks', 'starts', 'paint'] as const)
    .map(part => firstDifference(a[part], b[part], part))
    .filter(Boolean);
  if (route === 'parsed' && KNOWN_FAILURES.includes(name)) {
    if (!differences.length) throw new Error(`Both routes agree. Remove ${name} from KNOWN_FAILURES.`);
  } else if (differences.length) {
    throw new Error(`${name} differs at ${differences.join(', ')}`);
  }
}

test('open route fixtures and known failures are accounted for', () => {
  expect(fixtures.length).toBeGreaterThanOrEqual(100);
  expect(cases).toHaveLength(53);
  const names = new Set(documents.map(doc => doc.name));
  expect(names.size).toBe(documents.length);
  expect(KNOWN_FAILURES).toEqual([...new Set(KNOWN_FAILURES)].sort());
  expect(KNOWN_FAILURES.filter(name => !names.has(name))).toEqual([]);
});

test('the bytes route agrees with itself', async () => {
  await compare(cases[0], 'bytes');
  await compare(documents.find(doc => doc.name === 'apps/demo/public/betteroffice-demo.docx')!, 'bytes');
}, 60_000);

for (const doc of documents) {
  test(doc.name, () => compare(doc, 'parsed'), 60_000);
}
