import { afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from '../docx/rezip/parts';
import type { Document, TabStop } from '../types/document';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { residentWorkerFactory, type InProcessResidentWorker } from './__fixtures__/residentWorker';
import { DirtyProjectionStories, hostSaveMetadata, mergeDocxHostMetadata, saveEditorDocument } from './editorSave';
import { createYrsSession, decodeDocxHostJson, saveYrsDocx, type YrsSession } from './index';
import { ResidentEngineWorkerClient } from './residentEngineWorkerClient';
import { yrsToDocument } from './yrsToDocument';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const OFFICE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const TIMEOUT = 120_000;

const tab = (position: number, alignment: TabStop['alignment'] = 'left', leader?: TabStop['leader']): TabStop =>
  ({ position, alignment, ...(leader ? { leader } : {}) });
const tabsXml = (stops: TabStop[]) => `<w:tabs>${stops.map(({ position, alignment, leader }) =>
  `<w:tab w:val="${alignment}"${leader ? ` w:leader="${leader}"` : ''} w:pos="${position}"/>`).join('')}</w:tabs>`;

const OWN = [tab(720), tab(2160, 'right', 'dot')];
const STYLE = [tab(1440, 'center'), tab(2880)];
const PARAGRAPHS = {
  'no properties': { xml: '', style: [], stops: [] },
  'a direct property': { xml: '<w:pPr><w:keepNext/></w:pPr>', style: [], stops: [] },
  'stops of its own': { xml: `<w:pPr>${tabsXml(OWN)}</w:pPr>`, style: [], stops: OWN },
  'a style': { xml: '<w:pPr><w:pStyle w:val="Plain"/></w:pPr>', style: [], stops: [] },
  'a style with stops': { xml: '<w:pPr><w:pStyle w:val="Stops"/></w:pPr>', style: STYLE, stops: STYLE },
} as const satisfies Record<string, { xml: string; style: readonly TabStop[]; stops: readonly TabStop[] }>;
type Kind = keyof typeof PARAGRAPHS;

const EDITS = {
  add: (stops: readonly TabStop[]) => [...stops, tab(4320, 'decimal')],
  move: (stops: readonly TabStop[]) => stops.map((stop, index) => index ? stop : { ...stop, position: stop.position + 200 }),
  remove: (stops: readonly TabStop[]) => stops.slice(1),
  'remove all': () => [],
} as const;
type Edit = keyof typeof EDITS;

function fixture(kind: Kind, xml: string = PARAGRAPHS[kind].xml): Uint8Array {
  const parts: PartsMap = new Map();
  parts.set('[Content_Types].xml', toBytes(
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    `<Override PartName="/word/document.xml" ContentType="${OFFICE}.document.main+xml"/>` +
    `<Override PartName="/word/styles.xml" ContentType="${OFFICE}.styles+xml"/></Types>`
  ));
  parts.set('_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rIdDoc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`));
  parts.set('word/_rels/document.xml.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rIdStyles" Type="${R}/styles" Target="styles.xml"/></Relationships>`));
  parts.set('word/styles.xml', toBytes(`<w:styles xmlns:w="${W}">` +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Plain"><w:name w:val="Plain"/><w:basedOn w:val="Normal"/></w:style>' +
    `<w:style w:type="paragraph" w:styleId="Stops"><w:name w:val="Stops"/><w:basedOn w:val="Normal"/><w:pPr>${tabsXml(STYLE)}</w:pPr></w:style></w:styles>`));
  parts.set('word/document.xml', toBytes(`<w:document xmlns:w="${W}"><w:body>` +
    `<w:p>${xml}<w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`));
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

const owned: Array<{ destroy(): void }> = [];
afterEach(() => {
  for (const session of owned.splice(0)) session.destroy();
});

let startWorker: (clientId?: number) => InProcessResidentWorker;
beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
  startWorker = await residentWorkerFactory();
}, 30_000);

type Engine = Pick<YrsSession, 'paragraphs' | 'setParagraphAttrs' | 'undo'>;
type Change = (engine: Engine) => void;

function setStops(engine: Engine, stops: TabStop[]): void {
  const at = { paraId: engine.paragraphs('body')[0]!.paraId, offset: 0 };
  engine.setParagraphAttrs({ story: 'body', start: at, end: at }, { tabs: stops });
}

async function open(bytes: Uint8Array): Promise<YrsSession> {
  const session = await createYrsSession();
  owned.push(session);
  session.openDocx(bytes.slice(), true);
  return session;
}

const SAVES: Record<string, (bytes: Uint8Array, change: Change) => Promise<Uint8Array>> = {
  'worker editor': async (bytes, change) => {
    const worker = startWorker(311);
    const client = new ResidentEngineWorkerClient(worker);
    owned.push(client);
    const { hostJson } = await client.open(bytes);
    const host = decodeDocxHostJson(hostJson, bytes).document;
    change(worker.sessions[0]!);
    return new Uint8Array((await client.save({ comments: [], host: hostSaveMetadata(host) })).bytes);
  },
  'in-page editor': async (bytes, change) => {
    const session = await createYrsSession({ clientId: 312 });
    owned.push(session);
    const host = session.openDocx(bytes.slice(), true).document;
    change(session);
    const dirty = new DirtyProjectionStories();
    dirty.add('body');
    const base = session.materializeDocx() as Document;
    const projected = yrsToDocument(session, mergeDocxHostMetadata(base, host), dirty.projectionOptions());
    return new Uint8Array(await saveEditorDocument(session, projected, []));
  },
  'second person': async (bytes, change) => {
    const first = await open(bytes);
    change(first);
    const second = await createYrsSession();
    owned.push(second);
    second.openDocx(bytes.slice(), false);
    second.loadState(first.encodeState());
    return (await saveYrsDocx(second)).bytes;
  },
};

function firstParagraph(bytes: Uint8Array): string {
  return new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']).match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/)![0]
    .replace(/<w:p\b[^>]*>/, '<w:p>');
}

/** The stops the saved paragraph has: those of its style, with its own on top. */
function savedStops(bytes: Uint8Array, kind: Kind): TabStop[] {
  const stops = new Map(PARAGRAPHS[kind].style.map((stop): [number, TabStop] => [stop.position, stop]));
  for (const [element] of firstParagraph(bytes).matchAll(/<w:tab [^>]*w:pos=[^>]*>/g)) {
    const value = (name: string) => element.match(new RegExp(`w:${name}="([^"]*)"`))?.[1];
    const stop = tab(Number(value('pos')), value('val') as TabStop['alignment'], value('leader') as TabStop['leader']);
    if (stop.alignment === 'clear') stops.delete(stop.position);
    else stops.set(stop.position, stop);
  }
  return [...stops.values()].sort((a, b) => a.position - b.position);
}

describe.each(Object.keys(SAVES))('tab stops in the save of the %s', (route) => {
  const save = SAVES[route]!;

  for (const kind of Object.keys(PARAGRAPHS) as Kind[]) {
    const { stops } = PARAGRAPHS[kind];
    for (const edit of (stops.length ? Object.keys(EDITS) : ['add']) as Edit[]) {
      it(`${edit} in a paragraph with ${kind}`, async () => {
        const wanted: TabStop[] = EDITS[edit](stops);
        const saved = await save(fixture(kind), (engine) => {
          expect(engine.paragraphs('body')[0]!.properties.tabs ?? []).toEqual([...stops]);
          setStops(engine, wanted);
        });
        expect(savedStops(saved, kind)).toEqual(wanted);
        const reopened = (await open(saved)).paragraphs('body')[0]!.properties.tabs as TabStop[] | undefined;
        expect((reopened ?? []).filter(({ alignment }) => alignment !== 'clear')).toEqual(wanted);
      }, TIMEOUT);
    }

    it(`undo in a paragraph with ${kind}`, async () => {
      const source = fixture(kind);
      const saved = await save(source, (engine) => {
        setStops(engine, EDITS.add(stops));
        expect(engine.undo()).toBe(true);
      });
      expect(firstParagraph(saved)).toBe(firstParagraph(source));
    }, TIMEOUT);
  }

  it('a removed stop of the style stays removed after reopening and saving again', async () => {
    const kind = 'a style with stops';
    const once = await save(fixture(kind), (engine) => setStops(engine, [STYLE[1]!]));
    const center = await save(once, (engine) => {
      const at = { paraId: engine.paragraphs('body')[0]!.paraId, offset: 0 };
      engine.setParagraphAttrs({ story: 'body', start: at, end: at }, { alignment: 'center' });
    });
    expect(savedStops(center, kind)).toEqual([STYLE[1]!]);
    const shown = (engine: Engine) => engine.paragraphs('body')[0]!.properties.tabs as TabStop[];
    const more = await save(center, (engine) => setStops(engine, [...shown(engine), tab(4320)]));
    expect(savedStops(more, kind)).toEqual([STYLE[1]!, tab(4320)]);
    const unmarked = await save(more, (engine) => setStops(engine, shown(engine).filter(({ alignment }) => alignment !== 'clear')));
    expect(savedStops(unmarked, kind)).toEqual([STYLE[1]!, tab(4320)]);
  }, TIMEOUT);

  it('two edits in a row keep the removed stop of the style removed', async () => {
    const saved = await save(fixture('a style with stops'), (engine) => {
      setStops(engine, [STYLE[1]!]);
      setStops(engine, [STYLE[1]!, tab(4320)]);
    });
    expect(savedStops(saved, 'a style with stops')).toEqual([STYLE[1]!, tab(4320)]);
  }, TIMEOUT);
});

describe('a suggested change of the tab stops, saved and opened again', () => {
  for (const kind of ['stops of its own', 'a style with stops'] as Kind[]) {
    const { stops } = PARAGRAPHS[kind];
    const wanted = EDITS.move(stops);
    it.each([['accepted', wanted], ['rejected', [...stops]]] as const)(`is %s in a paragraph with ${kind}`, async (decision, expected) => {
      const first = await open(fixture(kind));
      const at = { paraId: first.paragraphs('body')[0]!.paraId, offset: 0 };
      first.setParagraphAttrs({ story: 'body', start: at, end: at }, { tabs: wanted }, { name: 'Ann', date: '2026-01-01T00:00:00Z' });
      const suggested = (await saveYrsDocx(first)).bytes;
      expect(firstParagraph(suggested)).toContain('<w:pPrChange ');

      const second = await open(suggested);
      const range = { story: 'body', start: { paraId: second.paragraphs('body')[0]!.paraId, offset: 0 },
        end: { paraId: second.paragraphs('body')[1]!.paraId, offset: 0 } };
      if (decision === 'accepted') second.acceptChange(range);
      else second.rejectChange(range);
      const resolved = (await saveYrsDocx(second)).bytes;
      expect(firstParagraph(resolved)).not.toContain('<w:pPrChange ');
      expect(savedStops(resolved, kind)).toEqual([...expected]);
    }, TIMEOUT);
  }

  for (const [name, stops] of [['a stop', [STYLE[1]!]], ['all stops', []]] as [string, TabStop[]][]) {
    it(`does not bring ${name} of the style back when another suggestion is rejected`, async () => {
      const kind = 'a style with stops';
      const first = await open(fixture(kind));
      setStops(first, stops);
      const at = { paraId: first.paragraphs('body')[0]!.paraId, offset: 0 };
      first.setParagraphAttrs({ story: 'body', start: at, end: at }, { alignment: 'center' }, { name: 'Ann', date: '2026-01-01T00:00:00Z' });
      const suggested = (await saveYrsDocx(first)).bytes;
      expect(firstParagraph(suggested)).toContain('<w:pPrChange ');

      const second = await open(suggested);
      const [start, end] = second.paragraphs('body').map(({ paraId }) => ({ paraId, offset: 0 }));
      second.rejectChange({ story: 'body', start: start!, end: end! });
      const rejected = (await saveYrsDocx(second)).bytes;
      expect(firstParagraph(rejected)).not.toMatch(/<w:(pPrChange|jc) /);
      expect(savedStops(rejected, kind)).toEqual(stops);
    }, TIMEOUT);
  }

  it('keeps a stop at the place of a cleared one in the earlier formatting', async () => {
    const stops = [tab(1440, 'clear'), tab(1440, 'right')];
    const session = await open(fixture('a style with stops', `<w:pPr><w:pStyle w:val="Stops"/>${tabsXml(stops)}</w:pPr>`));
    const at = { paraId: session.paragraphs('body')[0]!.paraId, offset: 0 };
    session.setParagraphAttrs({ story: 'body', start: at, end: at }, { alignment: 'center' }, { name: 'Ann', date: '2026-01-01T00:00:00Z' });
    const earlier = firstParagraph((await saveYrsDocx(session)).bytes).match(/<w:pPrChange .*<\/w:pPrChange>/)![0];
    expect([...earlier.matchAll(/<w:tab [^>]*w:val="(\w+)"/g)].map(([, alignment]) => alignment)).toEqual(['clear', 'right']);
  }, TIMEOUT);
});
