import { beforeAll, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseDocx } from '../docx';
import { repackDocx } from '../docx/rezip';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import type { Document } from '../types/document';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { ALTERNATE_TEXTBOX_RUN, V, WPS } from './__fixtures__/untouchedBytes';
import { documentToYrs } from './documentToYrs';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { yrsToDocument } from './yrsToDocument';

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);

const NS = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="${V}" xmlns:wps="${WPS}"`;
const WRAPPER = ALTERNATE_TEXTBOX_RUN.match(/<mc:AlternateContent>.*<\/mc:AlternateContent>/s)![0];

function fixture(): Uint8Array {
  const parts = new Map<string, Uint8Array>();
  const add = (name: string, xml: string) => parts.set(name, toBytes(xml));
  add('[Content_Types].xml',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  add('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  add('word/document.xml', `<w:document ${NS}><w:body><w:p w14:paraId="00000001"><w:r><w:t>Before</w:t></w:r></w:p>`
    + `<w:p w14:paraId="00000002"><w:r><w:t>Host</w:t></w:r>${ALTERNATE_TEXTBOX_RUN}</w:p><w:sectPr/></w:body></w:document>`);
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

const at = (session: YrsSession, text: string) => {
  const { paraId } = session.paragraphs('body').find(entry => entry.text.startsWith(text))!;
  return { paraId, offset: 0 };
};

function retitleBox(session: YrsSession): void {
  let index = 0;
  for (const segment of session.storySegments('body')) {
    if (segment.kind === 'embed' && segment.embedKind === 'shape') {
      const shape = String((segment.payload as Record<string, unknown>).shapeJson);
      expect(shape).toContain('Box text');
      session.applyRawOps('body', [{ op: 'setEmbedAttr', index, key: 'shapeJson', value: shape.replace('Box text', 'New title') }]);
      return;
    }
    index += segment.kind === 'text' ? segment.text.length : 1;
  }
  throw new Error('no text box in the session');
}

/** The body of a save from the whole model and, for a session opened from the file, of the session's own save. */
async function bodies(session: YrsSession, base: Document, native: boolean): Promise<string[]> {
  const outputs = [new Uint8Array(await repackDocx(yrsToDocument(session, base)))];
  if (native) outputs.push(new Uint8Array((await saveYrsDocx(session)).bytes));
  return outputs.map(bytes => new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']));
}

function expectKept(xml: string): void {
  expect(xml).toContain(WRAPPER);
  expect(xml.split('<wps:wsp>').length - 1, xml).toBe(1);
}

function expectRetitled(xml: string): void {
  expect(xml.split('New title').length - 1, xml).toBe(1);
  expect(xml).not.toContain('Box text');
  expect(xml).not.toContain('Fallback');
}

const besides = {
  'typing beside it': session => { session.insertText({ story: 'body', ...at(session, 'Host') }, 'x '); },
  'centring its paragraph': session => {
    const start = at(session, 'Host');
    session.setParagraphAttrs({ story: 'body', start, end: start }, { alignment: 'center' });
  },
  'typing in another paragraph': session => { session.insertText({ story: 'body', ...at(session, 'Before') }, 'x '); },
} satisfies Record<string, (session: YrsSession) => void>;

for (const seeder of ['native', 'projected'] as const) {
  const open = async (clientId?: number) => {
    const source = fixture();
    const base = await parseDocx(source.slice().buffer, { preloadFonts: false });
    const session = await createYrsSession(clientId === undefined ? undefined : { clientId });
    if (seeder === 'native') session.openDocx(source, true);
    else documentToYrs(session, base);
    return { base, session };
  };

  for (const [name, edit] of Object.entries(besides)) {
    it(`${seeder}: a text box keeps its fallback after ${name}`, async () => {
      const { base, session } = await open();
      try {
        edit(session);
        for (const xml of await bodies(session, base, seeder === 'native')) {
          expectKept(xml);
          expect(xml).toMatch(/x (Host|Before)|<w:jc w:val="center"\/>/);
        }
      } finally { session.destroy(); }
    });
  }

  it(`${seeder}: an edited text box drops the fallback with its old text`, async () => {
    const { base, session } = await open();
    try {
      retitleBox(session);
      for (const xml of await bodies(session, base, false)) expectRetitled(xml);
    } finally { session.destroy(); }
  });

  for (const boxEdited of [false, true]) {
    it(`${seeder}: two people save the same text box, edited by one: ${boxEdited}`, async () => {
      const { base, session: first } = await open(91051);
      const second = await createYrsSession({ clientId: 91052 });
      try {
        second.loadState(first.encodeState());
        besides['typing beside it'](first);
        if (boxEdited) retitleBox(second);
        else besides['typing in another paragraph'](second);
        first.applyUpdate(second.encodeStateAsUpdate(first.encodeStateVector()));
        second.applyUpdate(first.encodeStateAsUpdate(second.encodeStateVector()));
        const [ours] = await bodies(first, base, false);
        const [theirs] = await bodies(second, base, false);
        expect(theirs).toBe(ours);
        expect(ours).toContain('x Host');
        (boxEdited ? expectRetitled : expectKept)(ours!);
      } finally {
        first.destroy();
        second.destroy();
      }
    });
  }
}

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PIXEL = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
/** A run with a text box of its own number, whose copy for older apps says the same. */
const boxOf = (id: number, content: string, click = '') => {
  const lines = `<w:txbxContent><w:p w14:paraId="000000${id}">${content}</w:p></w:txbxContent>`;
  return `<w:r><w:rPr><w:noProof/></w:rPr>${WRAPPER
    .replaceAll(/<w:txbxContent>.*?<\/w:txbxContent>/gs, () => lines)
    .replace(/<wp:docPr id="\d+" name="([^"]*)"\/>/, (_, name) => `<wp:docPr id="${id}" name="${name}">${click}</wp:docPr>`)}</w:r>`;
};
const TABLE = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid><w:tr><w:tc><w:p w14:paraId="00000008">${text('Cell')}</w:p></w:tc></w:tr></w:tbl>`;
/** The boxes in a paragraph of their own, and a table whose new column makes a save write the body anew. */
function around(boxes: string, relationships = ''): Uint8Array {
  const parts = unzipContainer(fixture());
  parts['word/_rels/document.xml.rels'] = toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relationships}</Relationships>`);
  parts['word/document.xml'] = toBytes(`<w:document ${NS} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:body><w:p w14:paraId="00000001">${text('Before')}</w:p>`
    + `<w:p w14:paraId="00000002">${boxes}${text('Host')}</w:p>${TABLE}<w:p w14:paraId="00000003">${text('Last')}</w:p><w:sectPr/></w:body></w:document>`);
  return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts))));
}
async function written(source: Uint8Array, edit: (session: YrsSession) => void): Promise<{ xml: string; leads: Map<string, string> }> {
  const session = await createYrsSession();
  try {
    session.openDocx(source, true);
    session.beginUndoCapture();
    session.insertColumn({ story: 'body', tableIndex: 0, row: 0, column: 0 }, 'right');
    session.addUndoBoundary();
    edit(session);
    const parts = unzipContainer(new Uint8Array((await saveYrsDocx(session)).bytes));
    const read = (name: string) => new TextDecoder().decode(parts[name]);
    const links = read('word/_rels/document.xml.rels').match(/<Relationship [^>]*>/g) ?? [];
    return {
      xml: read('word/document.xml'),
      leads: new Map(links.map(link => [link.match(/\bId="([^"]*)"/)![1]!, link.match(/Target="([^"]*)"/)![1]!])),
    };
  } finally { session.destroy(); }
}
const host = (start: number, end: number) => ({
  story: 'body', start: { paraId: '00000002', offset: start }, end: { paraId: '00000002', offset: end },
});

it('links in and on a kept text box lead where they did beside a new link and a new picture', async () => {
  const link = (id: string, to: string) => `<Relationship Id="${id}" Type="${REL}/hyperlink" Target="https://example.org/${to}" TargetMode="External"/>`;
  const inner = `${text('See ')}<w:hyperlink r:id="rId5">${text('inside')}</w:hyperlink>`;
  const click = `<a:hlinkClick xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:id="rId6"/>`;
  const box = boxOf(41, inner, click);
  const { xml, leads } = await written(around(box, link('rId5', 'in') + link('rId6', 'on')), session => {
    session.setHyperlink({ story: 'body', start: { paraId: '00000001', offset: 0 }, end: { paraId: '00000001', offset: 6 } }, { href: 'https://example.org/new' });
    session.insertImage({ story: 'body', paraId: '00000003', offset: 0 }, { src: PIXEL, alt: 'pixel', width: 10, height: 10 });
  });
  expect(xml).toContain(box);
  expect([leads.get('rId5'), leads.get('rId6')]).toEqual(['https://example.org/in', 'https://example.org/on']);
  const added = xml.match(/<w:hyperlink [^>]*r:id="([^"]*)"[^>]*>(?:(?!<\/w:hyperlink>).)*Before/s)![1]!;
  expect(leads.get(added)).toBe('https://example.org/new');
  expect(leads.get(xml.match(/r:embed="([^"]*)"/)![1]!)).toMatch(/^media\//);
});

const [ONE, TWO] = [boxOf(41, text('One')), boxOf(42, text('Two'))];
const BO = { name: 'Bo', date: '2026-02-02T00:00:00Z' };
const settle = (session: YrsSession, how: 'acceptChange' | 'rejectChange') => {
  for (let [change] = session.listRevisions(); change; [change] = session.listRevisions()) session[how]({ revisionId: change.revisionId });
};
for (const [name, edit, kept] of [
  ['nothing happens to them', () => {}, [ONE, TWO]],
  ['the first is deleted', session => { session.deleteRange(host(0, 1)); }, [TWO]],
  ['the first is deleted and undone', session => { session.deleteRange(host(0, 1)); expect(session.undo()).toBe(true); }, [ONE, TWO]],
  ['a suggestion to delete the first is accepted', session => { session.deleteRange(host(0, 1), BO); settle(session, 'acceptChange'); }, [TWO]],
  ['a suggestion to delete the first is rejected', session => { session.deleteRange(host(0, 1), BO); settle(session, 'rejectChange'); }, [ONE, TWO]],
  ['a suggestion to set the first bold is rejected', session => { session.formatRange(host(0, 1), { bold: true }, BO); settle(session, 'rejectChange'); }, [ONE, TWO]],
] satisfies Array<[string, (session: YrsSession) => void, string[]]>) {
  it(`two text boxes in a line when ${name}`, async () => {
    const { xml } = await written(around(ONE + TWO), edit);
    expect(xml).toContain(`<w:p w14:paraId="00000002">${kept.join('')}`);
    expect(xml.split('<mc:Fallback>').length - 1).toBe(kept.length);
  });
}
