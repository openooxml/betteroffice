import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { basename, resolve } from 'node:path';

import { parseDocx } from '../docx';
import { buildResidentRegionLayoutRequest, documentRenderEnv, type LayoutComputation } from '../editor/computeLayout';
import type { ResidentFontRequirement } from '../layout/measure';
import type { LayoutBlock } from '../layout/pagination/types';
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
  .filter(name => !basename(name).startsWith('~$')
    && name !== 'crates/docx-edit/tests/fixtures/anchored-header.docx'
    && name !== 'crates/docx-edit/tests/fixtures/alternate-main-part.docx')
  .sort();
const documents = [
  ...fixtures.map(name => ({ name, get bytes() { return new Uint8Array(readFileSync(resolve(root, name))); } })),
  ...cases,
];

beforeAll(preloadListWasm, 60_000);

const KNOWN_FAILURES: Readonly<Record<string, readonly string[]>> = {
  'column-break': ['blocks.body:body.length', 'layout', 'paint[].primitives.length', 'paint[].primitives[].text'],
  'crates/betteroffice-docx/tests/corpus/fixtures/wordprocessingml-comprehensive.docx': [
    'blocks.body:body.length', 'fonts', 'layout', 'paint[].noteAreas[].y', 'paint[].primitives.length',
  ],
  'crates/betteroffice-docx/tests/fixtures/fidelity.docx': ['blocks.body:body[].innerText[].runs[].fontFamily'],
  'crates/docx-edit/tests/fixtures/compatibility-spacing/break-default.docx': [
    'blocks.body:body.length', 'layout', 'paint[].primitives.length',
  ],
  'crates/docx-edit/tests/fixtures/compatibility-spacing/break-enabled.docx': [
    'blocks.body:body.length', 'layout', 'paint[].primitives.length',
  ],
  'crates/docx-edit/tests/fixtures/footnote-anchor.docx': ['fonts', 'layout', 'paint[].noteAreas[].y'],
  'crates/docx-edit/tests/fixtures/header-footer-reservation/continuous-title-page-at-page-break.docx': [
    'blocks.body:body.length', 'layout', 'paint[].columnBounds[].x', 'paint[].columnBounds[].y',
    'paint[].contentBounds.x', 'paint[].contentBounds.y', 'paint[].header.rId', 'paint[].primitives.length',
    'paint[].sectionId', 'paint[].sectionIndex', 'paint[].sectionPageIndex',
  ],
  'crates/docx-edit/tests/fixtures/layout-request/request-edges.docx': ['layout', 'paint[].noteAreas[].y'],
  'crates/docx-edit/tests/fixtures/page-fragments/pages.docx': [
    'fonts', 'layout', 'paint[].noteAreas[].height', 'paint[].noteAreas[].y', 'paint[].primitives.length',
  ],
  'crates/docx-edit/tests/fixtures/structured-export/principal.docx': [
    'blocks.body:body[].sectionMarkIneligible', 'fonts', 'layout', 'paint[].noteAreas[].y',
  ],
  'crates/docx-edit/tests/fixtures/textbox-text/outline.docx': [
    'blocks.body:body[].innerText[].runs[].fontFamily', 'fonts', 'paint[].primitives[].echo.stretch',
  ],
  'crates/docx-edit/tests/fixtures/textbox-text/styles.docx': [
    'blocks.body:body[].innerText[].runs[].fontFamily', 'fonts', 'paint[].primitives[].echo.stretch',
  ],
  'direct-run': ['blocks.body:body[].runs[].language.latin', 'fonts', 'layout', 'paint[].primitives[].lang'],
  'field': ['blocks.body:body[].runs[].language.latin', 'layout', 'paint[].primitives[].lang'],
  'first-line-zero': ['blocks.body:body[].attrs.indent.firstLine'],
  'footnote-separator': [
    'fonts', 'layout', 'paint[].noteAreas[].y', 'paint[].primitives.length', 'paint[].primitives[].blockKey',
  ],
  'fuzz/corpus/docx-s9-wire/footnote-anchor.docx': ['fonts', 'layout', 'paint[].noteAreas[].y'],
  'hyperlink': ['blocks.body:body[].runs[].language.latin', 'fonts', 'layout', 'paint[].primitives[].lang'],
  'level-start-five': ['blocks.body:body[].attrs.listMarker', 'paint[].primitives[].text'],
  'list-style-first-line-zero': ['blocks.body:body[].attrs.indent.firstLine'],
  'long-marker-start-five': ['blocks.body:body[].attrs.listMarker', 'paint[].primitives[].text'],
  'never-restart': ['blocks.body:body[].attrs.listMarker', 'paint[].primitives[].text'],
  'normal-east-asia-mark': [
    'blocks.body:body[].attrs.defaultFontFamily', 'fonts', 'layout', 'paint[].primitives[].lang',
  ],
  'normal-latin-mark': ['blocks.body:body[].attrs.defaultFontFamily', 'fonts', 'layout', 'paint[].primitives[].lang'],
  'numbering-restart': ['blocks.body:body[].attrs.listMarker', 'paint[].primitives[].text'],
  'page-break-alone': ['blocks.body:body.length', 'layout', 'paint[].primitives.length', 'paint[].primitives[].text'],
  'page-break-before-section': [
    'blocks.body:body.length', 'layout', 'paint.length', 'paint[].primitives.length', 'paint[].primitives[].text',
    'paint[].sectionId', 'paint[].sectionIndex', 'paint[].sectionPageIndex',
  ],
  'page-break-before-text': [
    'blocks.body:body.length', 'layout', 'paint[].primitives.length', 'paint[].primitives[].text',
  ],
  'page-break-in-run': ['blocks.body:body[].sectionMarkIneligible'],
  'picture-bullet': [
    'blocks.body:body[].attrs.leadingInlineBox', 'layout', 'paint[].primitives[].glyphs[].x',
  ],
  'style-italic-mark': [
    'blocks.body:body[].attrs.defaultFontSize', 'fonts', 'layout', 'paint[].primitives.length', 'paint[].primitives[].text',
  ],
  'styled-defaults-no-size': [
    'blocks.body:body[].attrs.defaultFontFamily', 'fonts', 'layout', 'paint[].primitives[].lang',
  ],
  'styled-header': [
    'blocks.header:hf:rheader[].attrs.defaultFontSize', 'fonts', 'layout', 'paint[].columnBounds[].y',
    'paint[].contentBounds.y', 'paint[].header.height', 'paint[].primitives[].glyphs[].y',
  ],
  'table-cell': [
    'blocks.body:body[].rows[].cells[].blocks[].attrs.defaultFontSize', 'fonts', 'layout',
    'paint[].primitives.length', 'paint[].primitives[].text',
  ],
  'text-box-style': ['blocks.body:body[].innerText[].runs[].fontFamily', 'fonts', 'paint[].primitives[].size'],
  'themed-defaults': [
    'blocks.body:body[].attrs.defaultFontSize', 'fonts', 'layout', 'paint[].primitives.length', 'paint[].primitives[].text',
  ],
  'two-page-breaks': [
    'blocks.body:body.length', 'layout', 'paint.length', 'paint[].primitives.length', 'paint[].primitives[].text',
  ],
  'unstyled-text-box': ['blocks.body:body[].innerText[].attrs.spacing', 'fonts', 'paint[].primitives[].glyphs[].y'],
};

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
    const compat = request.regions.settings?.compatibilityFlags;
    request.measurement = {
      fontChains: {},
      defaults: { fontSize: 11, fontFamily: 'Calibri' },
      compat: {
        compatibilityMode: compat?.compatibilityMode ?? 12,
        noLeading: compat?.noLeading ?? false,
        doNotExpandShiftReturn: compat?.doNotExpandShiftReturn ?? false,
      },
      authoritativeShaping: true,
    };
    const fonts = JSON.parse(session.layoutFontRequirementsJson(JSON.stringify(request))) as ResidentFontRequirement[];
    fonts.sort((a, b) => a.key.localeCompare(b.key));
    const id = session.registerFont(font);
    const fontChains = request.measurement.fontChains;
    for (const { key } of fonts) fontChains[key] = [id];
    const input = JSON.stringify(request);
    const reply = session.layoutDocumentWithRegionsRetainedJson(input);
    const { layout, notesConverged } = JSON.parse(reply) as LayoutComputation;
    fontChains['calibri|0|0'] ??= [id];
    const frame = session.buildDisplayListFrame(JSON.stringify({
      fontChains,
      headersFooters: JSON.parse(session.retainedHeadersFootersJson() ?? 'null'),
    }), 0);
    const { pages } = applyFrameDelta(null, decodeFrameDelta(frame)).displayList;
    if (layout.partial || pages.length !== layout.pages.length || pages.some(p => p.unbuilt)) {
      throw new Error(`Incomplete ${route} layout`);
    }
    return { blocks, fonts, layout: { pages: layout.pages, notesConverged }, paint: pages };
  } finally {
    session.destroy();
  }
}

const positions = new Set([
  'pmStart', 'pmEnd', 'docStart', 'docEnd', 'fragmentDocStart', 'fragmentDocEnd',
  'anchorDocStart', 'anchorDocEnd',
]);
const identities = new Map([
  ['blockId', 'block'], ['blockKey', 'block'], ['tableId', 'block'], ['parentTableId', 'block'],
  ['cellId', 'cell'], ['headerIds', 'cell'], ['paraId', 'para'], ['sectionId', 'section'],
  ['groupId', 'group'],
]);

function identity(path: string, key: string) {
  if (key !== 'id') return identities.get(key);
  if (path.endsWith('.clipGroup')) return 'clip';
  if (path.endsWith('.cells[]')) return 'cell';
  if (path.startsWith('paint[]') || path.endsWith('.sdtGroups[]')
    || path.endsWith('.notes[]') || path.endsWith('.separator')) return;
  return 'block';
}

type Snapshot = Awaited<ReturnType<typeof snapshot>>;

function differences(a: Snapshot, b: Snapshot) {
  const forward = new Map<string, string>(), reverse = new Map<string, string>();

  function firstDifference(
    part: keyof Snapshot, left: unknown, right: unknown, path: string = part, domain?: string,
  ): string | undefined {
    if (domain && (typeof left === 'string' || typeof left === 'number')
      && (typeof right === 'string' || typeof right === 'number')) {
      const l = `${domain}:${typeof left}:${left}`, r = `${domain}:${typeof right}:${right}`;
      if (forward.has(l) || reverse.has(r)) return forward.get(l) === r && reverse.get(r) === l ? undefined : path;
      forward.set(l, r);
      reverse.set(r, l);
      return;
    }
    if (left === right) return;
    if (typeof left === 'number' && typeof right === 'number' && (part === 'paint' || part === 'layout')) {
      return Math.abs(left - right) < 0.001 ? undefined : path;
    }
    if (!left || !right || typeof left !== 'object' || typeof right !== 'object') return path;
    if (Array.isArray(left) && Array.isArray(right)) {
      if (left.length !== right.length) return path + '.length';
      for (let i = 0; i < left.length; i++) {
        const diff = firstDifference(part, left[i], right[i], path + '[]', domain);
        if (diff) return diff;
      }
      return;
    }
    if (Array.isArray(left) || Array.isArray(right)) return path;
    return fieldDifferences(part, left, right, path).next().value;
  }

  function* fieldDifferences(
    part: keyof Snapshot, left: object, right: object, path: string,
  ): Generator<string, undefined> {
    const x = left as Record<string, unknown>, y = right as Record<string, unknown>;
    for (const key of new Set([...Object.keys(x), ...Object.keys(y)])) {
      const child = path + '.' + key;
      if (!Object.hasOwn(x, key) || !Object.hasOwn(y, key)) {
        yield child;
        continue;
      }
      if (positions.has(key) || (key === 'pos' && path.endsWith('.inlineSdtWidget'))) continue;
      const diff = firstDifference(part, x[key], y[key], child, part === 'fonts' ? undefined : identity(path, key));
      if (diff) yield diff;
    }
    return undefined;
  }

  const found = [...fieldDifferences('blocks', a.blocks, b.blocks, 'blocks')].sort();
  for (const part of ['fonts', 'layout'] as const) {
    if (firstDifference(part, a[part], b[part])) found.push(part);
  }
  const paint = new Set<string>();
  if (a.paint.length !== b.paint.length) paint.add('paint.length');
  for (let i = 0; i < Math.min(a.paint.length, b.paint.length); i++) {
    for (const diff of fieldDifferences('paint', a.paint[i], b.paint[i], 'paint[]')) paint.add(diff);
  }
  return found.concat([...paint].sort());
}

async function compare({ name, bytes }: typeof documents[number], route: 'bytes' | 'parsed') {
  const found = differences(await snapshot(bytes, 'bytes'), await snapshot(bytes, route));
  const recorded = route === 'parsed' ? KNOWN_FAILURES[name] ?? [] : [];
  if (recorded.length !== found.length || recorded.some((value, i) => value !== found[i])) {
    const reason = found.length ? 'Unexpected differences.' : `Both routes agree. Remove ${name} from KNOWN_FAILURES.`;
    throw new Error(`${reason}\nPARITY ${name} recorded=${JSON.stringify(recorded)} found=${JSON.stringify(found)}`);
  }
}

test('open route fixtures and known failures are accounted for', () => {
  expect(fixtures.length).toBeGreaterThanOrEqual(100);
  expect(cases).toHaveLength(53);
  const names = new Set(documents.map(doc => doc.name));
  expect(names.size).toBe(documents.length);
  const known = Object.keys(KNOWN_FAILURES);
  expect(known).toEqual([...known].sort());
  expect(known.filter(name => !names.has(name) || !KNOWN_FAILURES[name].length)).toEqual([]);
});

test('the bytes route agrees with itself', async () => {
  await compare(cases[0], 'bytes');
  const header = cases.find(doc => doc.name === 'styled-header')!;
  const { paint } = await snapshot(header.bytes, 'bytes');
  expect(paint[0]?.header?.primitives.length ?? 0).toBeGreaterThan(0);
  await compare(documents.find(doc => doc.name === 'apps/demo/public/betteroffice-demo.docx')!, 'bytes');
}, 60_000);

for (const doc of documents) {
  test(doc.name, () => compare(doc, 'parsed'), 60_000);
}
