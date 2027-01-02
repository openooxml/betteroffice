import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { parseDocx } from '../docx';
import { createDocx } from '../docx/rezip';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { readDocxContainer } from '../docx/zipContainer';
import { buildResidentRegionLayoutRequest } from '../editor/computeLayout';
import type { LayoutBlock, TableBlock } from '../layout/pagination/types';
import { applyFrameDelta, decodeFrameDelta, type RetainedFrame } from '../layout/render/frameDelta';
import type { Document } from '../types/document';
import { twipsToPixels } from '../utils/units';
import { preloadOpcWasm } from '../wasm/opc';
import { preloadParseWasm } from '../wasm/parse';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { readTableFragment } from './clipboardFragment';
import { documentToYrs } from './documentToYrs';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { buildDocxFromParts, expectCellSpacing, preloadSeedParityWasm } from './projectionParity.support';
import { createResidentEngineSession, type ResidentEngineSession } from './residentEngineSession';
import { ResidentEngineWorkerClient } from './residentEngineWorkerClient';

beforeAll(async () => {
  const wasm = (file: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated', file)));
  await preloadSeedParityWasm();
  await preloadOpcWasm(wasm('opc/ooxml_opc_bg.wasm'));
  await preloadParseWasm(wasm('parse/docx_parse_bg.wasm'));
}, 30_000);

function row(content: string, header = false): string {
  const flag = header ? '<w:tblHeader/>' : '';
  return `<w:tr><w:trPr><w:cantSplit/>${flag}</w:trPr><w:tc>${content}</w:tc></w:tr>`;
}

function table(rows: string): string {
  return `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`;
}

function contextualTable(rows: string, kind = ''): Uint8Array {
  const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  let id = 10000000;
  let body = rows ? table(rows).replaceAll('<w:p>', () => `<w:p w14:paraId="${id++}">`) : '';
  if (kind === 'styled') {
    body = body.replaceAll('<w:tbl>', '<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/></w:tblPr>');
  }
  return buildDocxFromParts(new Map([
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rIdStyles" Type="${rel}/styles" Target="styles.xml"/>
      <Relationship Id="rIdSettings" Type="${rel}/settings" Target="settings.xml"/>
    </Relationships>`)],
    ['word/styles.xml', toBytes(`<w:styles xmlns:w="${word}">
      ${kind === 'implicit paragraph defaults' ? '' : '<w:docDefaults><w:pPrDefault/></w:docDefaults>'}
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>
        ${kind === 'inherited' ? '<w:pPr><w:contextualSpacing/></w:pPr>' : ''}
      </w:style>
      <w:style w:type="paragraph" w:styleId="Other"><w:name w:val="Other"/></w:style>
      <w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/>
        <w:pPr><w:contextualSpacing/></w:pPr>
      </w:style>
      <w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/></w:style>
    </w:styles>`)],
    ['word/settings.xml', toBytes(`<w:settings xmlns:w="${word}"><w:compat>
      ${kind === 'paste with allow' ? '<w:allowSpaceOfSameStyleInTable/>' : ''}
      <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
    </w:compat></w:settings>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${word}" xmlns:x="${word}"
        xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>
      ${body}<w:p w14:paraId="${id}"/>
      <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
    </w:body></w:document>`)],
  ]));
}

function layoutInputs(
  session: Pick<YrsSession, 'layoutFontRequirementsJson' | 'registerFont'>,
  document: Document
) {
  const request = buildResidentRegionLayoutRequest(document, 24, {});
  const requirements = JSON.parse(session.layoutFontRequirementsJson(JSON.stringify(request))) as Array<{ key: string }>;
  const font = session.registerFont(new Uint8Array(readFileSync(
    resolve(import.meta.dir, '../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf')
  )));
  const fontChains = Object.fromEntries(requirements.map(({ key }) => [key, [font]]));
  request.measurement = {
    fontChains,
    defaults: { fontSize: 11, fontFamily: 'Liberation Sans' },
    compat: { noLeading: false, doNotExpandShiftReturn: false },
    authoritativeShaping: true,
  };
  return { input: JSON.stringify(request), extras: JSON.stringify({ fontChains }) };
}

function frameGeometry(frame: RetainedFrame, expectedRows: readonly number[]) {
  const pages = frame.displayList.pages.map(({ width, height, contentBounds, primitives }) => ({
    width, height, contentBounds,
    rows: primitives.flatMap(primitive => {
      if (primitive.kind !== 'text' && primitive.kind !== 'glyphRun') return [];
      if (primitive.text !== 'X' && primitive.text !== 'Y') return [];
      const box = primitive.clipGroup?.clip;
      if (!primitive.cell || !box?.h) throw new Error('Expected a full cell box for each unsplit row');
      const baseline = primitive.kind === 'text' ? primitive.baselineY : primitive.glyphs[0]?.y;
      return [{
        row: primitive.cell.row,
        repeated: primitive.cell.repeatedHeader,
        text: primitive.text,
        x: box.x,
        y: box.y,
        width: box.w,
        height: box.h,
        baseline,
      }];
    }),
  }));
  expect(pages.flatMap(page => page.rows.filter(row => !row.repeated).map(row => row.row))).toEqual([...expectedRows]);
  return pages;
}

const on = '<w:contextualSpacing/>';
const after = 'w:after="720"';
const both = 'w:before="240" w:after="720"';
const paragraph = (spacing: string, contextual: string) =>
  `<w:p><w:pPr><w:pStyle w:val="Normal"/><w:spacing ${spacing}/>${contextual}</w:pPr><w:r><w:t>X</w:t></w:r></w:p>`;
const spaced = paragraph(both, on);
const plain = paragraph(both, '');
const nested = row(table(row(spaced)) + spaced);
const indices = (count: number) => Array.from({ length: count }, (_, index) => index);
const trimmed = [0, 0];
const kept = [16, 48];

type Reader = Pick<YrsSession, 'yrsBlocksForStory' | 'paragraphs' | 'replaceRange'>;

const key = 'cellEdgeContextualSpacing';

function tableOf(session: Reader): TableBlock {
  const block = session.yrsBlocksForStory('body')[0] as LayoutBlock;
  if (block.kind !== 'table') throw new Error('Expected a table');
  return block;
}

function checkCells(session: Reader, table = tableOf(session)): number[][] {
  const edges: number[][] = [];
  for (const row of table.rows) {
    for (const cell of row.cells) {
      const story = String(cell.id);
      const direct = session.yrsBlocksForStory(story) as LayoutBlock[];
      expect(direct).toHaveLength(cell.blocks.length);
      cell.blocks.forEach((block, index) => {
        const local = direct[index]!;
        if (block.kind === 'paragraph' && local.kind === 'paragraph') {
          const spacing = block.attrs!.spacing!;
          expect(local.attrs?.spacing).toEqual(spacing);
          expect(spacing.beforeLines).toBeUndefined();
          expect(spacing.afterLines).toBeUndefined();
          edges.push([spacing.before!, spacing.after!]);
        } else if (block.kind === 'table' && local.kind === 'table') {
          const nestedEdges = checkCells(session, block);
          expect(checkCells(session, local)).toEqual(nestedEdges);
          edges.push(...nestedEdges);
        } else throw new Error(`Unexpected block in ${story}`);
      });
    }
  }
  return edges;
}

function editFirstCell(session: Reader, table = tableOf(session)): void {
  const cell = table.rows[0]!.cells[0]!;
  const child = cell.blocks[0]!;
  if (child.kind === 'table') return editFirstCell(session, child);
  const story = String(cell.id);
  const { paraId } = session.paragraphs(story)[0]!;
  session.replaceRange({ story, start: { paraId, offset: 0 }, end: { paraId, offset: 1 } }, 'Y');
}

let startWorker: Awaited<ReturnType<typeof residentWorkerFactory>>;

test('seeding after two empty replicas connect sends the spacing decision through local updates', async () => {
  const source = await createYrsSession();
  const peer = await createYrsSession();
  const stop = source.onUpdate((update, origin) => {
    if (origin === 'local') peer.applyUpdate(update);
  });
  try {
    source.seedFromDocx(contextualTable(row(spaced)));
    expectCellSpacing(peer, { styleId: 'Normal', inherited: false });
    expect(checkCells(peer)).toEqual([trimmed]);
  } finally {
    stop();
    peer.destroy();
    source.destroy();
  }
});

test('seeding a second document without eligible spacing clears the first decision', async () => {
  const session = await createYrsSession();
  try {
    for (const [kind, expected] of [['', trimmed], ['paste with allow', kept]] as const) {
      const bytes = contextualTable(row(spaced), kind);
      const document = await parseDocx(bytes.slice().buffer, { preloadFonts: false });
      for (const story of session.storyIds()) session.deleteStory(story);
      documentToYrs(session, document);
      expect(checkCells(session)).toEqual([expected]);
    }
  } finally {
    session.destroy();
  }
});

test('a document without its original buffer keeps spacing just like createDocx', async () => {
  const rows = row(paragraph(`${both} w:line="300" w:lineRule="exact"`, on)).repeat(3);
  const bytes = contextualTable(rows);
  const parsed = await parseDocx(bytes.slice().buffer, { preloadFonts: false });
  const document = { ...parsed, originalBuffer: undefined };
  const projected = await createYrsSession();
  const opened = await createYrsSession();
  try {
    documentToYrs(projected, document);
    const host = opened.openDocx(new Uint8Array(await createDocx(document)), true).document;
    const heights = (session: YrsSession, model: Document) => {
      expectCellSpacing(session);
      expect(checkCells(session)).toEqual([kept, kept, kept]);
      const { input, extras } = layoutInputs(session, model);
      session.layoutDocumentWithRegionsRetainedJson(input);
      const frame = applyFrameDelta(null, decodeFrameDelta(session.buildDisplayListFrame(extras, 0)));
      return frameGeometry(frame, indices(3)).flatMap(page => page.rows.map(cell => cell.height));
    };
    expect(heights(projected, document)).toEqual(heights(opened, host));
  } finally {
    opened.destroy();
    projected.destroy();
  }
});

function insertedRowHeight(session: YrsSession | ResidentEngineSession, document: Document) {
  const { input, extras } = layoutInputs(session, document);
  session.layoutDocumentWithRegionsRetainedJson(input);
  const frame = applyFrameDelta(null, decodeFrameDelta(session.buildDisplayListFrame(extras, 0)));
  return frameGeometry(frame, [0])[0]!.rows[0]!.height;
}

const reopenedRowHeight = 29.761;
const implicitDefaults = () => contextualTable('', 'implicit paragraph defaults');
const existingTable = () => contextualTable(row('<w:p/>'), 'implicit paragraph defaults');
for (const [title, createSession, fixture, liveHeight] of [
  ['an inserted table row keeps its height across save and reopen from bytes',
    createYrsSession, implicitDefaults, reopenedRowHeight],
  ['known_limit_parsed_inserted_table_row_lacks_default_spacing_until_reopened',
    createResidentEngineSession, implicitDefaults, 16.667],
  ['an inserted table row keeps its height without a styles part', createYrsSession, withoutStyles, undefined],
  ['a row inserted into an opened table keeps its height across save and reopen', createYrsSession, existingTable, undefined],
] as const) {
  test(title, async () => {
    const bytes = fixture();
    const session = await createSession();
    try {
      let document: Document;
      if ('openDocument' in session) {
        document = await parseDocx(bytes.slice().buffer, { preloadFonts: false });
        session.openDocument(document, {});
      } else {
        document = session.openDocx(bytes, true).document;
      }
      const { paraId } = session.paragraphs('body')[0]!;
      const inserted = fixture === existingTable
        ? session.insertRow({ story: 'body', tableIndex: 0, row: 0, column: 0 }, 'above')
        : session.insertTable({ story: 'body', paraId, offset: 0 }, 1, 1);
      const story = inserted.createdStoryIds[0]!;
      session.insertText({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 }, 'X');
      const live = insertedRowHeight(session, document);
      if (liveHeight !== undefined) expect(live).toBeCloseTo(liveHeight, 2);
      const saved = 'saveDocument' in session
        ? new Uint8Array(await session.saveDocument(undefined, [], { full: false }))
        : (await saveYrsDocx(session)).bytes;
      const reopened = await createYrsSession();
      try {
        const host = reopened.openDocx(saved, true).document;
        const expected = liveHeight === undefined ? live : reopenedRowHeight;
        expect(insertedRowHeight(reopened, host)).toBeCloseTo(expected, 2);
      } finally {
        reopened.destroy();
      }
    } finally {
      session.destroy();
    }
  });
}

function withoutStyles(): Uint8Array {
  const source = readDocxContainer(contextualTable('').slice().buffer);
  const parts = new Map<string, Uint8Array>();
  for (const path of source.paths()) {
    if (path === 'word/styles.xml') continue;
    if (path === '[Content_Types].xml' || path === 'word/_rels/document.xml.rels') {
      parts.set(path, toBytes(source.text(path)!.replace(/<[^<>]*styles\.xml[^<>]*\/>/g, '')));
    } else {
      parts.set(path, source.file(path)!);
    }
  }
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

const cases: [string, string, number[], number[][], boolean?][] = [
  ['trimmed', row(spaced).repeat(16), indices(16), Array(16).fill(trimmed)],
  ['before only and after only', row(paragraph('w:before="240"', on)) + row(paragraph(after, on)), [0, 1], [trimmed, trimmed]],
  ['absent', row(plain), [0], [kept]],
  ['off', row(paragraph(both, '<w:contextualSpacing w:val="0"/>')), [0], [kept]],
  ['explicit off', row(paragraph(both, '<w:contextualSpacing w:val="off"/>')), [0], [kept]],
  ['explicit on', row(paragraph(both, '<w:contextualSpacing w:val="on"/>')), [0], [trimmed]],
  ['alias off', row(paragraph(both, '<w:contextualSpacing x:val="0"/>')), [0], [kept]],
  ['alias on', row(paragraph(both, '<w:contextualSpacing x:val="1"/>')), [0], [trimmed]],
  ['lines', row(paragraph('w:beforeLines="100" w:afterLines="50"', on)), [0], [trimmed]],
  ['automatic', row(paragraph('w:beforeAutospacing="1" w:afterAutospacing="1"', '')), [0], [trimmed]],
  ['first', row(spaced + plain), [0, 0], [[0, 48], kept]],
  ['last', row(plain + spaced), [0, 0], [kept, [16, 0]]],
  ['same style', row(spaced + spaced), [0, 0], [[0, 48], [16, 0]]],
  ['nested', nested, [0, 0], [trimmed, [16, 0]]],
  ['repeated header', row(spaced, true) + row(spaced).repeat(80), indices(81), Array(81).fill(trimmed)],
  ['inherited', row(plain) + row(spaced), [0, 1], [kept, trimmed], true],
  ['paste', '', [0, 0], [trimmed, [16, 0]]],
  ['paste', '', [0, 0], [trimmed, [16, 0]], true],
  ['paste from inherited', '', [0], [kept]],
  ['paste styled', '', [0, 0], [trimmed, [16, 0]]],
  ['paste with allow', '', [0, 0], [kept, kept]],
  ['insert', '', [0], [trimmed]],
  ['insert', '', [0], [kept], true],
  ['Enter', row(spaced), [0], [[0, 48], [16, 0]]],
  ['Enter', row(spaced), [0], [[0, 48], kept], true],
  ['attributes', row(plain), [0], [trimmed]],
  ['restyle', row(spaced), [0], [kept]],
  ['restyle', row(spaced), [0], [kept], true],
  ['restyle to Normal', row(plain.replace('Normal', 'ListParagraph')), [0], [kept]],
  ['legacy snapshot', row(spaced).repeat(16), indices(16), Array(16).fill(kept)],
];

for (const [name, rows, expectedRows, edges, inherited = false] of cases) {
  const title = name === 'Enter' && inherited ? 'known_limit_enter_at_end_of_direct_contextual_cell_with_inherited_spacing'
    : `bytes, parsed, worker and cell stories agree before and after an edit: ${name}${inherited ? ' (inherited)' : ''}`;
  test(title, async () => {
    startWorker ??= await residentWorkerFactory();
    const worker = startWorker();
    const client = new ResidentEngineWorkerClient(worker);
    const main = await createYrsSession();
    const parsed = await createResidentEngineSession();
    const bytes = contextualTable(rows, inherited ? 'inherited' : name);
    const document = await parseDocx(bytes.slice().buffer, { preloadFonts: false });
    const legacy = name === 'legacy snapshot';
    const paste = name.startsWith('paste');
    const expected = legacy || name === 'paste with allow'
      ? undefined
      : { styleId: 'Normal', inherited };
    const peer = await createYrsSession();
    let legacyState: Uint8Array | undefined;
    try {
      const { document: host } = main.openDocx(bytes, !legacy);
      if (legacy) {
        const old = await createYrsSession();
        const fresh = await createYrsSession();
        const loaded = await createYrsSession();
        try {
          documentToYrs(old, { ...document, originalBuffer: undefined });
          fresh.openDocx(bytes, true);
          expectCellSpacing(fresh, { styleId: 'Normal', inherited: false });
          expect(old.storyChecksum('body')).toEqual(fresh.storyChecksum('body'));
          const initialUpdate = old.encodeState();
          legacyState = initialUpdate.slice();
          main.loadState(initialUpdate);
          expect(main.encodeState()).toEqual(legacyState);
          parsed.openDocument(document, { initialUpdate });
          const exchange = (a: YrsSession, b: YrsSession) => {
            const update = a.encodeStateAsUpdate(b.encodeStateVector());
            a.applyUpdate(b.encodeStateAsUpdate(a.encodeStateVector()));
            b.applyUpdate(update);
          };
          loaded.openDocx(bytes, false);
          loaded.loadState(initialUpdate);
          exchange(old, loaded);
          expectCellSpacing(old);
          expectCellSpacing(loaded);
          expect(checkCells(old)).toEqual(edges);
          expect(tableOf(loaded)).toEqual(tableOf(old));
          exchange(old, fresh);
          exchange(old, loaded);
          for (const replica of [fresh, loaded]) {
            expectCellSpacing(replica, { styleId: 'Normal', inherited: false });
            expect(checkCells(replica)).toEqual(Array(16).fill(trimmed));
          }
          expect(tableOf(loaded)).toEqual(tableOf(fresh));
        } finally {
          loaded.destroy();
          fresh.destroy();
          old.destroy();
        }
        expect(main.paragraphSavePlan().splicedParts?.flatMap(part => part.tablePatches ?? []) ?? []).toEqual([]);
        const saved = await saveYrsDocx(main);
        const xml = (data: Uint8Array) => readDocxContainer(data.slice().buffer).file('word/document.xml');
        expect(xml(saved.bytes)).toEqual(xml(bytes));
      } else {
        parsed.openDocument(document, {});
      }
      for (const session of [main, parsed]) expectCellSpacing(session, expected);
      if (paste) {
        const source = await createYrsSession();
        try {
          const fromInherited = name === 'paste from inherited';
          source.openDocx(fromInherited
            ? contextualTable(row(plain), 'inherited')
            : contextualTable(nested, name === 'paste' ? '' : 'styled'), true);
          expectCellSpacing(source, { styleId: 'Normal', inherited: fromInherited });
          const fragment = readTableFragment(source, { story: 'body', tableIndex: 0 });
          expect(JSON.stringify(fragment)).not.toContain(key);
          for (const session of [main, parsed]) {
            const { paraId } = session.paragraphs('body')[0]!;
            session.insertTableFragment({ story: 'body', paraId, offset: 0 }, fragment);
            expect(checkCells(session)).toEqual(edges);
            session.addUndoBoundary();
            expect(session.undo()).toBe(true);
            expect(session.tablePayload('body', 0)).toBeNull();
            const body = session.yrsBlocksForStory('body') as LayoutBlock[];
            expect(body.some(block => block.kind === 'table')).toBe(false);
            expectCellSpacing(session, expected);
            expect(session.redo()).toBe(true);
            expect(checkCells(session)).toEqual(edges);
          }
        } finally {
          source.destroy();
        }
      }

      for (const session of [main, parsed]) {
        let story = 'body:t0:r0c0';
        if (name === 'insert') {
          const { paraId } = session.paragraphs('body')[0]!;
          story = session.insertTable({ story: 'body', paraId, offset: 0 }, 1, 1).createdStoryIds[0]!;
          session.insertText({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 }, 'X');
        }
        if (name === 'insert' || name === 'Enter' || name === 'attributes' || name.startsWith('restyle')) {
          const { paraId } = session.paragraphs(story)[0]!;
          const range = { story, start: { paraId, offset: 0 }, end: { paraId, offset: 1 } };
          if (name === 'Enter') {
            expect(checkCells(session)).toEqual([trimmed]);
            session.splitParagraph({ story, ...range.end });
          } else if (name === 'restyle to Normal') {
            session.applyParagraphStyle(range, 'Normal');
            const { attrs } = session.yrsBlocksForStory(story)[0] as { attrs: Record<string, unknown> };
            // A session that was only given the parsed document knows no styles: what the one before gave stays.
            expect([attrs.styleId, attrs.contextualSpacing]).toEqual(['Normal', session === main ? undefined : true]);
          } else if (name === 'restyle') {
            expect(checkCells(session)).toEqual([trimmed]);
            session.applyParagraphStyle(range, 'Other');
          } else {
            session.setParagraphAttrs(range, {
              ...(name === 'insert' ? { spaceBefore: 240, spaceAfter: 720 } : {}),
              other: { contextualSpacing: true },
            });
          }
        }
        expect(checkCells(session)).toEqual(edges);
      }
      peer.openDocx(bytes, false);
      peer.loadState(main.encodeState());
      const { input, extras } = layoutInputs(main, host);
      const projected = layoutInputs(parsed, document);
      const compare = async (previous: RetainedFrame | null, firstCell: string) => {
        main.adoptResidentWorkerLayout!(input);
        const snapshot = main.residentWorkerSnapshot({
          knownStateVector: client.remoteStateVector(),
          knownFontsRevision: client.syncedFontsRevision(),
        })!;
        const options = { layoutExtras: extras, stateVector: main.encodeStateVector() };
        const reply = previous
          ? await client.sync(snapshot, '', previous.frameEpoch, false, options)
          : await client.bootstrap(snapshot, '', options);
        const remote = applyFrameDelta(previous, decodeFrameDelta(reply.frame));
        main.layoutDocumentWithRegionsRetainedJson(input);
        parsed.layoutDocumentWithRegionsRetained(projected.input);
        const local = applyFrameDelta(null, decodeFrameDelta(main.buildDisplayListFrame(extras, 0)));
        const fromDocument = applyFrameDelta(null, decodeFrameDelta(parsed.buildDisplayListFrame(projected.extras, 0)));
        const pages = frameGeometry(local, expectedRows);
        expect(frameGeometry(fromDocument, expectedRows)).toEqual(pages);
        expect(frameGeometry(remote, expectedRows)).toEqual(pages);
        for (const session of [main, parsed, peer, worker.sessions[0]!]) {
          expectCellSpacing(session, expected);
          expect(checkCells(session)).toEqual(edges);
        }
        expect(pages[0]!.rows[0]!.text).toBe(firstCell);
        if (name === 'repeated header') {
          expect(pages.length).toBeGreaterThanOrEqual(2);
          expect(pages[1]!.rows[0]!.repeated).toBe(true);
        } else {
          expect(pages).toHaveLength(legacy ? 2 : 1);
        }
        if (name === 'trimmed' || name === 'lines' || legacy) {
          for (const cell of pages.flatMap(page => page.rows)) {
            if (legacy) expect(cell.height).toBeGreaterThanOrEqual(twipsToPixels(240 + 720));
            else expect(cell.height).toBeLessThan(twipsToPixels(720));
          }
        }
        return remote;
      };

      const initial = await compare(null, 'X');
      if (legacyState) expect(main.encodeState()).toEqual(legacyState);
      if (paste || name.startsWith('restyle') || ['insert', 'Enter', 'attributes', 'inherited'].includes(name)) {
        const fromBytes = (await saveYrsDocx(main)).bytes;
        const fromParsed = new Uint8Array(await parsed.saveDocument(undefined, [], { full: false }));
        for (const saved of [fromBytes, fromParsed]) {
          const parts = readDocxContainer(saved.slice().buffer);
          for (const path of parts.paths()) {
            const xml = parts.text(path)!;
            expect(xml).not.toContain(key);
            expect(xml).not.toContain('inherited');
          }
          const reopened = await createYrsSession();
          try {
            const savedHost = reopened.openDocx(saved, true).document;
            expectCellSpacing(reopened, expected);
            expect(checkCells(reopened)).toEqual(edges);
            const savedInputs = layoutInputs(reopened, savedHost);
            reopened.layoutDocumentWithRegionsRetainedJson(savedInputs.input);
            const frame = applyFrameDelta(null, decodeFrameDelta(reopened.buildDisplayListFrame(savedInputs.extras, 0)));
            const pages = frameGeometry(frame, expectedRows);
            expect(pages).toEqual(frameGeometry(initial, expectedRows));
          } finally {
            reopened.destroy();
          }
        }
      }
      editFirstCell(main);
      editFirstCell(parsed);
      peer.applyUpdate(main.encodeStateAsUpdate(peer.encodeStateVector()));
      await compare(initial, 'Y');
    } finally {
      peer.destroy();
      client.destroy();
      parsed.destroy();
      main.destroy();
    }
  }, 30_000);
}

test('known_limit_contextual_attribute_set_by_its_name_alone', async () => {
  const session = await createYrsSession();
  const reopened = await createYrsSession();
  try {
    session.openDocx(contextualTable(row(plain)), true);
    session.setParagraphAttr(session.paragraphs('body:t0:r0c0')[0]!.paraId, 'contextualSpacing', true);
    expect(checkCells(session)).toEqual([kept]);
    reopened.openDocx((await saveYrsDocx(session)).bytes, true);
    expect(checkCells(reopened)).toEqual([trimmed]);
  } finally {
    session.destroy();
    reopened.destroy();
  }
});
