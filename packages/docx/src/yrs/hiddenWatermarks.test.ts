import { expect, test } from 'bun:test';
import JSZip from 'jszip';
import { getDocumentWatermark, getHeaderWatermarks, setDocumentWatermark } from '../docx/watermarkApi';
import { unzipContainer } from '../docx/wasm';
import type { Watermark } from '../types/document';
import { createYrsSession, type YrsSession } from './index';
import { createResidentEngineSession, type ResidentEngineSession } from './residentEngineSession';
import { patchSection } from './residentProperties';
import { sectionPackage } from './sectionTestPackage';
import { sessionPartMetadata } from './sessionInternals';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const V = 'urn:schemas-microsoft-com:vml';
const OTHER: Watermark = {
  kind: 'text', text: 'OTHER', font: 'Calibri', color: '#aaaaaa', semitransparent: true, layout: 'diagonal',
};

const shape = (id: string, type: string, style: string, text: string) =>
  `<v:shape id="${id}" type="#_x0000_${type}" style="${style}" fillcolor="silver"><v:textpath string="${text}"/></v:shape>`;
const hidden = shape('PowerPlusWaterMarkObject1', 't136', 'width:240pt;height:80pt;visibility:hidden', 'DRAFT');
const marks: Record<string, { shapes: string; painted?: string }> = {
  hidden: { shapes: hidden },
  'hidden without a size': { shapes: shape('PowerPlusWaterMarkObject1', 't136', 'visibility:hidden', 'DRAFT') },
  'letterhead in WordArt': { shapes: shape('WordArt1', 't144', 'width:240pt;height:80pt', 'DRAFT') },
  'hidden beside visible': {
    shapes: hidden + shape('PowerPlusWaterMarkObject2', 't136', 'width:240pt;height:80pt', 'FINAL'), painted: 'FINAL',
  },
};

async function source(shapes: string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await sectionPackage());
  const text = (path: string) => zip.file(path)!.async('string');
  const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml';
  zip.file('[Content_Types].xml', (await text('[Content_Types].xml')).replace('</Types>',
    `${[1, 2].map(n => `<Override PartName="/word/header${n}.xml" ContentType="${type}"/>`).join('')}</Types>`));
  zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${
    [1, 2].map(n => `<Relationship Id="h${n}" Type="${R}/header" Target="header${n}.xml"/>`).join('')}</Relationships>`);
  zip.file('word/document.xml', (await text('word/document.xml')).replace('<w:document ', `<w:document xmlns:r="${R}" `)
    .replace('<w:sectPr>', '<w:sectPr><w:headerReference w:type="default" r:id="h1"/><w:headerReference w:type="first" r:id="h2"/>'));
  const header = (runs: string) => `<w:hdr xmlns:w="${W}" xmlns:v="${V}"><w:p>${runs}</w:p></w:hdr>`;
  zip.file('word/header1.xml', header(`<w:r><w:pict>${shapes}</w:pict></w:r>`));
  zip.file('word/header2.xml', header('<w:r><w:t>Cover</w:t></w:r>'));
  return zip.generateAsync({ type: 'uint8array' });
}

const painted = (engine: ResidentEngineSession) => Object.fromEntries(
  Object.entries(getHeaderWatermarks(engine.partDocument()) ?? {}).map(([id, mark]) => [id, mark.kind === 'text' ? mark.text : mark.kind])
);

/** The keys of the stored box of the marked header. */
function storedBox(session: YrsSession): string[] | undefined {
  const [, header] = sessionPartMetadata(session)!.headers!.find(([id]) => id === 'h1')!;
  expect(header).toMatchObject({ watermark: { text: 'DRAFT' } });
  const { watermarkBox: box } = header as { watermarkBox?: Record<string, unknown> };
  return box && Object.keys(box).sort();
}
const boxOf = (name: string) => name === 'hidden without a size' ? undefined : ['heightPt', 'rotation', 'widthPt'];

const edits: Record<string, { apply(engine: ResidentEngineSession): unknown; adds?: Record<string, string> }> = {
  'the other header': {
    apply: engine => {
      const document = engine.partDocument(), headers = new Map(document.package.headers);
      headers.set('h2', { ...headers.get('h2')!, watermark: OTHER });
      return engine.setPartDocument({ ...document, package: { ...document.package, headers } });
    },
    adds: { h2: 'OTHER' },
  },
  'the page setup': {
    apply: engine => engine.setPropertyDocument(patchSection(engine.propertyDocument(), 'final', { marginLeft: 1800 })!),
  },
  'the sections': {
    apply: engine => engine.insertSectionBreak({ story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 2 }, 'nextPage'),
  },
};

for (const [name, { shapes, painted: visible }] of Object.entries(marks)) for (const [edit, { apply, adds }] of Object.entries(edits)) {
  test(`${name}: an edit of ${edit} stores no new key and paints what the file shows`, async () => {
    const bytes = await source(shapes);
    const opened: Record<string, string> = visible ? { h1: visible } : {};
    const engine = await createResidentEngineSession(undefined, 9501), peer = await createResidentEngineSession(undefined, 9502);
    const store = await createYrsSession();
    try {
      const hostJson = engine.openSourceDocx(bytes.slice(), {});
      expect(painted(engine)).toEqual(opened);

      apply(engine);
      expect(painted(engine)).toEqual({ ...opened, ...adds });
      expect(getDocumentWatermark(engine.partDocument())).toMatchObject({ text: 'DRAFT' });

      store.loadState(engine.encodeState());
      expect(storedBox(store)).toEqual(boxOf(name));

      peer.openSourceDocx(bytes.slice(), { state: engine.encodeState() });
      expect(painted(peer)).toEqual({ ...opened, ...adds });

      const saved = unzipContainer(new Uint8Array(await engine.save(bytes.slice(), hostJson, undefined, [], { full: false })));
      const header1 = new TextDecoder().decode(saved['word/header1.xml']);
      expect(header1).toContain(shapes);
      expect(header1).not.toContain('paint');

      expect(engine.undo()).toBeTruthy();
      expect(painted(engine)).toEqual(opened);
    } finally {
      for (const session of [engine, peer, store]) session.destroy();
    }
  }, 30_000);
}

for (const [name, { shapes }] of Object.entries(marks)) {
  test(`${name}: a program's section break stores no new key`, async () => {
    const session = await createYrsSession({ clientId: 9505 });
    try {
      session.openDocx(await source(shapes), true);
      session.insertSectionBreak({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 2 }, 'nextPage');
      expect(storedBox(session)).toEqual(boxOf(name));
    } finally {
      session.destroy();
    }
  }, 30_000);
}

for (const [name, { shapes }] of Object.entries(marks)) {
  test(`${name}: a watermark set afterwards is painted on every header`, async () => {
    const bytes = await source(shapes);
    const engine = await createResidentEngineSession(undefined, 9503), peer = await createResidentEngineSession(undefined, 9504);
    try {
      engine.openSourceDocx(bytes.slice(), {});
      expect(engine.setPartDocument(setDocumentWatermark(engine.partDocument(), OTHER))).toBe(true);
      expect(painted(engine)).toEqual({ h1: 'OTHER', h2: 'OTHER' });
      peer.openSourceDocx(bytes.slice(), { state: engine.encodeState() });
      expect(painted(peer)).toEqual({ h1: 'OTHER', h2: 'OTHER' });
    } finally {
      engine.destroy();
      peer.destroy();
    }
  }, 30_000);
}

for (const [name, { shapes }] of Object.entries(marks)) if (name !== 'hidden without a size') {
  test(`${name}: the same watermark set afresh is painted`, async () => {
    const engine = await createResidentEngineSession(undefined, 9506);
    try {
      engine.openSourceDocx(await source(shapes), {});
      const document = engine.partDocument();
      expect(engine.setPartDocument(setDocumentWatermark(document, { ...getDocumentWatermark(document)! }))).toBe(true);
      expect(painted(engine)).toEqual({ h1: 'DRAFT', h2: 'DRAFT' });
    } finally {
      engine.destroy();
    }
  }, 30_000);
}

const visible = shape('PowerPlusWaterMarkObject1', 't136', 'width:240pt;height:80pt', 'DRAFT');
/** What stays of the opened header after another watermark is set, and what is painted once that one is removed. */
const kept: Record<string, { shapes: string; stays: string[]; afterwards: Record<string, string> }> = {
  visible: { shapes: visible, stays: [], afterwards: {} },
  hidden: { shapes: marks.hidden!.shapes, stays: [], afterwards: {} },
  'hidden without a size': { shapes: marks['hidden without a size']!.shapes, stays: [], afterwards: {} },
  'letterhead in WordArt': { shapes: marks['letterhead in WordArt']!.shapes, stays: ['DRAFT'], afterwards: {} },
  'hidden beside visible': { shapes: marks['hidden beside visible']!.shapes, stays: ['FINAL'], afterwards: { h1: 'FINAL' } },
};

for (const [name, { shapes, stays, afterwards }] of Object.entries(kept)) for (const who of ['its editor', 'a second person'] as const) {
  test(`${name}: a watermark set, changed and removed by ${who} stands once in every save`, async () => {
    const bytes = await source(shapes);
    const first = await createResidentEngineSession(undefined, 9507), second = await createResidentEngineSession(undefined, 9508);
    try {
      let hostJson = first.openSourceDocx(bytes.slice(), {}), engine = first;
      if (who === 'a second person') {
        hostJson = second.openSourceDocx(bytes.slice(), { state: first.encodeState() });
        engine = second;
      }
      const record = { full: false };
      const save = async () => new Uint8Array(await engine.save(bytes.slice(), hostJson, undefined, [], record));
      const texts = (saved: Uint8Array) => ['word/header1.xml', 'word/header2.xml'].map(part =>
        [...new TextDecoder().decode(unzipContainer(saved)[part]).matchAll(/ string="([^"]*)"/g)].map(([, text]) => text!).sort());
      const reopened = async (saved: Uint8Array) => {
        const session = await createResidentEngineSession(undefined, 9509);
        try {
          session.openSourceDocx(saved.slice(), {});
          return painted(session);
        } finally {
          session.destroy();
        }
      };
      const set = (watermark: Watermark | null) => engine.setPropertyDocument(setDocumentWatermark(engine.propertyDocument(), watermark));

      for (const text of ['OTHER', 'COPY']) {
        expect(set({ ...OTHER, text })).toBe(true);
        for (const saved of [await save(), await save()]) {
          expect(texts(saved)).toEqual([[text, ...stays].sort(), [text]]);
          expect(await reopened(saved)).toEqual({ h1: text, h2: text });
        }
      }
      expect(set(null)).toBe(true);
      for (const saved of [await save(), await save()]) {
        expect(texts(saved)).toEqual([stays, []]);
        expect(await reopened(saved)).toEqual(afterwards);
      }
    } finally {
      first.destroy();
      second.destroy();
    }
  }, 60_000);
}

test('a visible watermark set to what it is stays the one Word drew', async () => {
  const bytes = await source(visible);
  const engine = await createResidentEngineSession(undefined, 9510);
  try {
    const hostJson = engine.openSourceDocx(bytes.slice(), {});
    engine.setPropertyDocument(setDocumentWatermark(engine.propertyDocument(), { ...getDocumentWatermark(engine.propertyDocument())! }));
    const saved = unzipContainer(new Uint8Array(await engine.save(bytes.slice(), hostJson, undefined, [], { full: false })));
    const header = new TextDecoder().decode(saved['word/header1.xml']);
    expect(header.match(/ string="DRAFT"/g)).toHaveLength(1);
    expect(header).toContain(visible);
  } finally {
    engine.destroy();
  }
}, 30_000);
