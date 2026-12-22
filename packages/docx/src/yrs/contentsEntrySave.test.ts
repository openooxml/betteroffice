import { afterEach, expect, test } from 'bun:test';
import { unzipContainer } from '../wasm/opc';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { createYrsSession, saveYrsDocx } from './index';
import { TIMEOUT, closeCommandEngines, openCommandEngine } from './residentCommandTestSupport';

afterEach(closeCommandEngines);

const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const character = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
const open = (code: string) => `${character('begin')}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>${character('separate')}`;
const complex = (name: string, value: string) => `${open(`PAGEREF ${name} \\h`)}${run(value)}${character('end')}`;
const simple = (name: string, value: string) => `<w:fldSimple w:instr=" PAGEREF ${name} \\h ">${run(value)}</w:fldSimple>`;
const names = ['First', 'Middle', 'Last'];

const shape = (xml: string) => ({
  references: [...xml.matchAll(/ (TOC|PAGEREF \w+) /g)].map((match) => match[1]),
  characters: [...xml.matchAll(/fldCharType="(\w+)"/g)].map((match) => match[1]),
  links: xml.match(/<w:hyperlink /g)?.length,
  numbers: [...xml.matchAll(/>(\d+)<\/w:t>/g)].map((match) => match[1]),
});

test.each([['complex', complex], ['simple', simple]] as const)('updated page numbers save inside their %s page references', async (_kind, field) => {
  const entries = (value: string) => names.map((name, index) =>
    `<w:p>${index === 0 ? open('TOC \\h') : ''}<w:hyperlink w:anchor="${name}">${run(name)}<w:r><w:tab/></w:r>${field(name, value)}</w:hyperlink>` +
    `${index === 2 ? character('end') : ''}</w:p>`).join('');
  const headings = names.map((name, index) =>
    `<w:p><w:bookmarkStart w:id="${index}" w:name="${name}"/>${run(name)}<w:bookmarkEnd w:id="${index}"/></w:p>`).join('');
  const bytes = makeDocx(entries('99') + headings);
  const { resident } = await openCommandEngine([], { bytes });
  expect(resident.refreshPageNumbers()).toEqual({ ok: true, changed: 3 });
  const session = await createYrsSession();
  try {
    session.openDocx(bytes, false);
    session.loadState(resident.encodeState());
    const saved = await saveYrsDocx(session, { updateModifiedDate: false });
    const xml = new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
    expect(shape(xml)).toEqual(shape(entries('1')));
  } finally {
    session.destroy();
  }
}, TIMEOUT);
