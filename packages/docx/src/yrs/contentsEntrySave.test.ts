import { afterEach, expect, test } from 'bun:test';
import { unzipContainer } from '../wasm/opc';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { createYrsSession, saveYrsDocx } from './index';
import { TIMEOUT, closeCommandEngines, openCommandEngine } from './residentCommandTestSupport';

afterEach(closeCommandEngines);

const run = (text: string, bold = false) => `<w:r>${bold ? '<w:rPr><w:b/></w:rPr>' : ''}<w:t>${text}</w:t></w:r>`;
const character = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
const open = (code: string) => `${character('begin')}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>${character('separate')}`;
const complex = (name: string, value: string) => `${open(`PAGEREF ${name} \\h`)}${run(value, true)}${character('end')}`;
const simple = (name: string, value: string) => `<w:fldSimple w:instr=" PAGEREF ${name} \\h ">${run(value, true)}</w:fldSimple>`;

/** Fields, links, bold and text in document order, so that a number outside its field shows. */
const outline = (xml: string) =>
  xml.match(/ TOC | PAGEREF \w+ |fldCharType="\w+"|<\/?w:fldSimple|<\/?w:hyperlink|<w:tab\/>|<w:b\/>|<w:bookmark(?:Start|End)|w:name="\w+"|<\/w:p>|[^<>]+(?=<\/w:t>)/g);

async function savedXml(bytes: Uint8Array, state: Uint8Array) {
  const session = await createYrsSession();
  try {
    session.openDocx(bytes, false);
    session.loadState(state);
    const saved = await saveYrsDocx(session, { updateModifiedDate: false });
    return new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
  } finally {
    session.destroy();
  }
}

test.each([
  ['complex', complex, ['First', 'Middle', 'Last']], ['simple', simple, ['First', 'Middle', 'Last']],
  ['complex', complex, ['Only']], ['simple', simple, ['Only']],
] as const)('updated page numbers save inside their %s page references', async (_kind, field, names) => {
  const entries = (value: string) => names.map((name, index) =>
    `<w:p>${index === 0 ? open('TOC \\h') : ''}<w:hyperlink w:anchor="${name}">${run(name)}<w:r><w:tab/></w:r>${field(name, value)}</w:hyperlink>` +
    `${index === names.length - 1 ? character('end') : ''}</w:p>`).join('');
  const headings = names.map((name, index) =>
    `<w:p><w:bookmarkStart w:id="${index}" w:name="${name}"/>${run(name)}<w:bookmarkEnd w:id="${index}"/></w:p>`).join('');
  const bytes = makeDocx(entries('99') + headings);
  const { resident } = await openCommandEngine([], { bytes });
  expect(resident.refreshPageNumbers()).toEqual({ ok: true, changed: names.length });
  const xml = await savedXml(bytes, resident.encodeState());
  expect(outline(xml)).toEqual(outline(entries('1') + headings));
}, TIMEOUT);

test.each([
  ['range', run('Z')], ['point', ''],
] as const)('a bookmark %s stays after a one-line contents field on refresh and typing', async (_kind, text) => {
  const body = (title: string) =>
    `<w:p>${open('TOC \\h')}<w:hyperlink w:anchor="Only">${run(title)}<w:r><w:tab/></w:r>${complex('Only', '99')}</w:hyperlink>${character('end')}` +
    `<w:bookmarkStart w:id="1" w:name="Zed"/>${text}<w:bookmarkEnd w:id="1"/></w:p>` +
    `<w:p><w:bookmarkStart w:id="0" w:name="Only"/>${run('Only')}<w:bookmarkEnd w:id="0"/></w:p>`;
  const bytes = makeDocx(body('Only'));
  const { engine } = await openCommandEngine([], { bytes });
  const before = engine.encodeState();
  expect(engine.refreshPageNumbers()).toEqual({ ok: true, changed: 0, skipped: ['Only\t99'] });
  const refreshed = engine.encodeState();
  expect(refreshed).toEqual(before);
  expect(outline(await savedXml(bytes, refreshed))).toEqual(outline(body('Only')));
  engine.insertText({ story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 2 }, 'X');
  const xml = await savedXml(bytes, engine.encodeState());
  expect(outline(xml)?.join('')).toEqual(outline(body('OnXly'))?.join(''));
}, TIMEOUT);
