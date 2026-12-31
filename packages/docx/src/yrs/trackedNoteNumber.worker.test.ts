import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { closeCommandEngines, openCommandEngine, TIMEOUT } from './residentCommandTestSupport';
import { createYrsSession, saveYrsDocx } from './index';
import type { ResidentEngineSession } from './residentEngineSession';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';

let start: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await openCommandEngine();
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(process.cwd(), 'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm'))));
  start = await residentWorkerFactory({ transferBuffers: true });
}, 30_000);
afterEach(closeCommandEngines);

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const NAMES = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${REL}"`;
type Kind = 'footnote' | 'endnote';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const change = (tag: 'ins' | 'del', id: number, content: string) => `<w:${tag} w:id="${id}" w:author="Ada" w:date="2026-01-01T00:00:00Z">${tag === 'del' ? content.replaceAll('w:t', 'w:delText') : content}</w:${tag}>`;
const line = (id: number, content: string) => `<w:p w14:paraId="0E00000${id}">${content}</w:p>`;
const withoutIds = (bytes: Uint8Array) => {
  const read = new TextDecoder(), parts = Object.entries(unzipContainer(bytes)).map(([path, data]) => [path, path.endsWith('.xml') ? toBytes(read.decode(data).replace(/ w14:paraId="[^"]*"/g, '')) : data] as const);
  return new Uint8Array(rezipPartsToArrayBuffer(new Map(parts)));
};

/** The content of a note by its number mark, and its shape: `#` the number, `[ ]` an insertion, `{ }` a deletion. */
const NOTES: Record<string, [(mark: string) => string, string]> = {
  'that is not tracked': [(mark) => mark + run(' Seen'), '# Seen'],
  'added as a suggestion': [(mark) => change('ins', 31, mark + run(' Seen')), '[# Seen]'],
  'added as a suggestion, the text in two runs': [(mark) => change('ins', 31, mark + run(' Se') + run('en')), '[# Seen]'],
  'added as a suggestion, with text behind it': [(mark) => change('ins', 31, mark + run(' Se')) + run('en'), '[# Se]en'],
  'whose number is a suggestion of its own': [(mark) => change('ins', 31, mark) + change('ins', 32, run(' Seen')), '[#][ Seen]'],
  'suggested for deletion': [(mark) => change('del', 31, mark + run(' Seen')), '{# Seen}'],
};

function noted(kind: Kind, content: (mark: string) => string): Uint8Array {
  const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const note = `<w:${kind} w:id="2">${line(4, content(`<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Ref/></w:r>`))}</w:${kind}>`;
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${type}.document.main+xml"/><Override PartName="/word/${kind}s.xml" ContentType="${type}.${kind}s+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="r1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rIdNotes" Type="${REL}/${kind}s" Target="${kind}s.xml"/></Relationships>`)],
    [`word/${kind}s.xml`, toBytes(`<w:${kind}s ${NAMES}><w:${kind} w:type="separator" w:id="0"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="1"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>${note}</w:${kind}s>`)],
    ['word/document.xml', toBytes(`<w:document ${NAMES}><w:body>${line(1, `${run('Text')}<w:r><w:${kind}Reference w:id="2"/></w:r>`)}${line(2, run('The end'))}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`)],
  ])));
}

/** The shape of the note in a saved file. */
function noteShape(bytes: Uint8Array, kind: Kind): string {
  const note = new TextDecoder().decode(unzipContainer(bytes)[`word/${kind}s.xml`]!).split(`w:id="2"`)[1]!;
  return note.slice(note.indexOf('>') + 1).split(`</w:${kind}>`)[0]!
    .replace(new RegExp(`<w:${kind}Ref/>`, 'g'), '#')
    .replace(/<w:ins [^>]*>/g, '[').replace(/<\/w:ins>/g, ']').replace(/<w:del [^>]*>/g, '{').replace(/<\/w:del>/g, '}')
    .replace(/<[^>]*>/g, '');
}

async function openPage(kind: Kind, content: (mark: string) => string, change = (bytes: Uint8Array) => bytes) {
  const worker = start(9611), client = new DocxSourceWorkerClient(worker);
  await client.openSource({ bytes: change(noted(kind, content)), collaboration: { clientId: 9611 } });
  const engine = worker.sessions[0]!;
  return { client, engine, story: `${kind === 'footnote' ? 'fn' : 'en'}:2`,
    async saved() {
      return noteShape(new Uint8Array((await client.save({ comments: [] })).bytes), kind);
    } };
}
const newMargins = (engine: ResidentEngineSession) => engine.setSectionMargins('final', { marginLeft: 2880 });
const letter = (engine: ResidentEngineSession) => engine.insertText({ story: 'body', paraId: engine.paragraphs('body')[1]!.paraId, offset: 0 }, 'x');

for (const kind of ['footnote', 'endnote'] as const) for (const [name, [content, shape]] of Object.entries(NOTES))
  test(`every save after a letter and new margins keeps the number of a ${kind} ${name}`, async () => {
    const page = await openPage(kind, content);
    try {
      letter(page.engine);
      expect(newMargins(page.engine)).toBe(true);
      for (let save = 0; save < 3; save += 1) expect(await page.saved()).toBe(shape);
    } finally { page.client.destroy(); }
  }, TIMEOUT);

test('a letter typed into a suggested footnote leaves its number in each save', async () => {
  const page = await openPage('footnote', NOTES['added as a suggestion']![0]);
  try {
    page.engine.insertText({ story: page.story, paraId: page.engine.paragraphs(page.story)[0]!.paraId, offset: 3 }, 'x');
    const first = await page.saved();
    expect(first.replace(/[[\]]/g, '')).toBe('# Sexen');
    expect(newMargins(page.engine)).toBe(true);
    for (let save = 0; save < 2; save += 1) expect((await page.saved()).replace(/[[\]]/g, '')).toBe('# Sexen');
  } finally { page.client.destroy(); }
}, TIMEOUT);

const BO = { name: 'Bo', date: '2026-02-02T00:00:00Z' };
const resolve31 = (how: 'acceptChange' | 'rejectChange', id = '31') => (engine: ResidentEngineSession) => {
  engine[how]({ revisionId: id });
  engine.markProjectionStories(engine.geometryReader.storyIds());
};
const type = (offset: number, by?: typeof BO) => (engine: ResidentEngineSession) => {
  engine.insertText({ story: 'fn:2', paraId: engine.paragraphs('fn:2')[0]!.paraId, offset }, 'x', by);
};
const removeFirstWord = (engine: ResidentEngineSession) => {
  const { paraId } = engine.paragraphs('fn:2')[0]!;
  engine.deleteRange({ story: 'fn:2', start: { paraId, offset: 0 }, end: { paraId, offset: 3 } });
};
const refuseFirstParagraph = (engine: ResidentEngineSession) => {
  const [first, second] = engine.paragraphs('fn:2');
  engine.rejectChange({ story: 'fn:2', startPara: first!.paraId, startOffset: 0, endPara: second!.paraId, endOffset: 0 } as never);
  engine.markProjectionStories(engine.geometryReader.storyIds());
};
const suggested = NOTES['added as a suggestion']![0], refused = resolve31('rejectChange');
const inFront = (words: string, old: string) => (mark: string) => change('ins', 31, mark + run(words)) + run(old);
const EDITED: [string, (mark: string) => string, ((engine: ResidentEngineSession) => void)[], string][] = [
  ['stays when its first word is deleted', suggested, [removeFirstWord], '[#en]'],
  ["stays when another person writes in its text", suggested, [type(3, BO)], '[# Se][x][en]'],
  ['is gone with a refused suggestion in front of older text', inFront('Added', 'Original'), [refused], 'Original'],
  ['is gone with a refused suggestion whose words stand in the older text too', inFront('See', 'See also Appendix A.'), [refused], 'See also Appendix A.'],
  ['is gone with a refused suggestion, another of the same person and minute stays', (mark) => inFront('Added', 'Original')(mark) + change('ins', 32, run('More')), [refused], 'Original[More]'],
  ['is gone with the refused first paragraph of a suggested note, the second one stays', (mark) => `<w:pPr><w:rPr><w:ins w:id="31" w:author="Ada" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>${change('ins', 31, mark + run('Added'))}</w:p><w:p w14:paraId="0E000005">${change('ins', 31, run('Remaining'))}`, [refuseFirstParagraph], '[Remaining]'],
  ['is one, not two, when the deletion of the note before it is accepted', (mark) => change('ins', 30, mark) + change('del', 31, mark + run('Old')) + run('New'), [resolve31('acceptChange')], '[#]New'],
];
for (const [name, content, edits, shape] of EDITED)
  test(`the number of a footnote ${name}`, async () => {
    const page = await openPage('footnote', content);
    try {
      for (const edit of edits) edit(page.engine);
      letter(page.engine);
      expect(newMargins(page.engine)).toBe(true);
      for (let save = 0; save < 3; save += 1) expect(await page.saved()).toBe(shape);
    } finally { page.client.destroy(); }
  }, TIMEOUT);

test('the number of a suggested footnote is gone when the suggestion is refused between two saves', async () => {
  const page = await openPage('footnote', inFront('Added', 'Original'));
  try {
    letter(page.engine);
    expect(newMargins(page.engine)).toBe(true);
    for (let save = 0; save < 2; save += 1) expect(await page.saved()).toBe('[#Added]Original');
    refused(page.engine);
    for (let save = 0; save < 2; save += 1) expect(await page.saved()).toBe('Original');
  } finally { page.client.destroy(); }
}, TIMEOUT);

const twoParagraphs = (secondId: string) => (mark: string) => `<w:pPr><w:rPr><w:ins w:id="31" w:author="Ada" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>${change('ins', 31, mark + run('Added'))}</w:p><w:p w14:paraId="${secondId}">${change('ins', 31, run('Remaining'))}`;
const KEYS: [string, Uint8Array, ((engine: ResidentEngineSession) => void)[], string][] = [
  ['stays in a file whose paragraphs have no ids', withoutIds(noted('footnote', suggested)), [], '[# Seen]'],
  ['is gone with the refused first paragraph in a file without ids', withoutIds(noted('footnote', twoParagraphs('0E000005'))), [refuseFirstParagraph], '[Remaining]'],
  ['is gone with the refused first paragraph when both have the same id', noted('footnote', twoParagraphs('0E000004')), [refuseFirstParagraph], '[Remaining]'],
];
for (const [name, bytes, edits, shape] of KEYS)
  test(`the number of a suggested footnote ${name}`, async () => {
    const page = await openPage('footnote', suggested, () => bytes);
    try {
      for (const edit of edits) edit(page.engine);
      letter(page.engine);
      expect(newMargins(page.engine)).toBe(true);
      for (let save = 0; save < 3; save += 1) expect(await page.saved()).toBe(shape);
    } finally { page.client.destroy(); }
  }, TIMEOUT);

test('the number of a suggested footnote stays once the paragraphs of a file without ids were given some', async () => {
  const session = await createYrsSession({ clientId: 9612 });
  try {
    session.openDocx(withoutIds(noted('footnote', suggested)), true);
    session.persistParagraphIds();
    session.insertText({ story: 'fn:2', paraId: session.paragraphs('fn:2')[0]!.paraId, offset: 3 }, 'x');
    for (let save = 0; save < 2; save += 1) {
      const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
      expect(noteShape(new Uint8Array(bytes), 'footnote')).toBe('[# Se]x[en]');
    }
  } finally { session.destroy(); }
}, TIMEOUT);
