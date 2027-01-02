import { afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { openedAsSet, readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const NAMES = ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
const run = (inner: string) => `<w:r>${inner}</w:r>`;
const t = (text: string) => run(`<w:t>${text}</w:t>`);
const mark = (kind: string) => run(`<w:fldChar w:fldCharType="${kind}"/>`);
const change = (kind: 'ins' | 'del', id: number, author: string, inner: string) => `<w:${kind} w:id="${id}" w:author="${author}" w:date="2026-01-01T00:00:00Z">${inner}</w:${kind}>`;
const line = (id: string, inner: string) => `<w:p w14:paraId="${id}" w14:textId="77777777">${inner}</w:p>`;
const [FIRST, OWN, NEXT, LAST] = ['1A2B3C01', '1A2B3C02', '1A2B3C03', '1A2B3C04'];
const EQUATION = '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>';

/** What stands in a line and nobody is shown, drawn as in `drawn`. */
const HIDDEN: Record<string, [xml: string, drawn: string]> = {
  'an equation somebody inserted': [change('ins', 41, 'Ada', EQUATION), '[~x~]'],
  'an equation between words of one insertion': [change('ins', 41, 'Ada', t('new') + EQUATION + t('est')), '[new~x~est]'],
  'a word one person inserted and another struck': [change('ins', 41, 'Ada', change('del', 42, 'Ben', run('<w:delText>word</w:delText>'))), '[(word)]'],
  'a field of Word': [change('ins', 41, 'Ada', mark('begin') + run('<w:instrText> PAGE </w:instrText>')) + mark('separate') + t('12') + change('ins', 42, 'Ada', mark('end')), '[{ PAGE ]|12[}]'],
};
/** What somebody does, and the lines that are left, with `*` for what nobody is shown. */
const ACTS: Record<string, [act: (session: YrsSession) => unknown, lines: string]> = {
  'joined to the line ahead of it': [session => session.mergeParagraphs('body', FIRST!), 'Firstabc*def/Next/Last/'],
  'the next line joined to it': [session => session.mergeParagraphs('body', OWN!), 'First/abc*defNext/Last/'],
  'both lines around it joined to it': [session => { session.mergeParagraphs('body', OWN!); session.mergeParagraphs('body', FIRST!); }, 'Firstabc*defNext/Last/'],
  'joined to the line ahead of it, then a letter': [session => { session.mergeParagraphs('body', FIRST!); session.insertText({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 2 }, 'Q'); }, 'FiQrstabc*def/Next/Last/'],
  'joined to the line ahead of it and parted again': [session => { session.mergeParagraphs('body', FIRST!); session.splitParagraph({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 5 }); }, 'First/abc*def/Next/Last/'],
  'the line ahead of it deleted whole': [session => session.deleteRange({ story: 'body', start: { paraId: FIRST!, offset: 0 }, end: { paraId: OWN!, offset: 0 } }), 'abc*def/Next/Last/'],
  'all but its front deleted up to the next line': [session => session.deleteRange({ story: 'body', start: { paraId: FIRST!, offset: 2 }, end: { paraId: OWN!, offset: 1 } }), 'Fibc*def/Next/Last/'],
};
/** The body as letters: `[]` an insertion, `()` a deletion, `{|}` the marks of a field, `~` the ends of an equation, `/` the end of a line. */
const drawn = (bytes: Uint8Array) => {
  const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  const marks: Array<[RegExp, string]> = [[/<w:ins [^>]*>/g, '['], [/<\/w:ins>/g, ']'], [/<w:del [^>]*>/g, '('], [/<\/w:del>/g, ')'], [/<w:fldChar [^>]*"begin"[^>]*>/g, '{'], [/<w:fldChar [^>]*"separate"[^>]*>/g, '|'], [/<w:fldChar [^>]*"end"[^>]*>/g, '}'], [/<\/?m:oMath>/g, '~'], [/<\/w:p>/g, '/'], [/<[^>]*>/g, ''], [/\]\[|\)\(|\[\]|\(\)/g, '']];
  return marks.reduce((text, [from, to]) => text.replace(from, to), xml.slice(xml.indexOf('<w:body>')));
};

const sessions: YrsSession[] = [];
let clientId = 43600;
beforeAll(async () => {
  const wasm = (path: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated', path)));
  await preloadEditWasm(wasm('edit/docx_edit_bg.wasm'));
  await preloadOpcWasm(wasm('opc/ooxml_opc_bg.wasm'));
}, 30_000);
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
  readFieldsInChanges?.(false);
});

describe('what nobody is shown in a line stays when lines are joined', () => {
  const EQUATIONS = Object.values(HIDDEN).slice(0, 2);
  const open = async (body: string) => {
    const session = await createYrsSession({ clientId: (clientId += 1) });
    sessions.push(session);
    session.openDocx(makeDocx(body, '', NAMES), true);
    return session;
  };
  const around = (xml: string) => line(FIRST!, t('First')) + line(OWN!, t('abc') + xml + t('def')) + line(NEXT!, t('Next')) + line(LAST!, t('Last'));
  const savedFile = async (session: YrsSession) => drawn((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
  it('also where a change is accepted in the same save', async () => {
    for (const [xml, shown] of EQUATIONS) {
      const session = await open(around(xml) .replace(t('Next'), change('ins', 49, 'Bo', t('Next'))));
      session.mergeParagraphs('body', FIRST!);
      session.acceptChange({ revisionId: session.listRevisions().find(({ author }) => author === 'Bo')!.revisionId });
      expect(await savedFile(session)).toBe(`Firstabc${shown}def/Next/Last/`);
    }
  });
  it('also where the join is taken back', async () => {
    for (const [xml, shown] of EQUATIONS) {
      const session = await open(around(xml));
      session.addUndoBoundary();
      session.mergeParagraphs('body', FIRST!);
      expect(session.undo()).toBe(true);
      expect(await savedFile(session)).toBe(`First/abc${shown}def/Next/Last/`);
    }
  });
  it('also where somebody else joined them', async () => {
    for (const [xml, shown] of EQUATIONS) {
      const session = await open(around(xml)), other = await createYrsSession({ clientId: (clientId += 1) });
      sessions.push(other);
      other.applyUpdate(session.encodeState());
      other.mergeParagraphs('body', FIRST!);
      session.applyUpdate(other.encodeState());
      expect(await savedFile(session)).toBe(`Firstabc${shown}def/Next/Last/`);
    }
  });
  it('and a document with a passage only some may edit keeps the source of the line', async () => {
    const source = `<w:r w:rsidR="00AB12CD"><w:t>First</w:t></w:r>`, passage = '<w:permStart w:id="9" w:edGrp="everyone"/>' + t('Next') + '<w:permEnd w:id="9"/>';
    const session = await open(around(EQUATIONS[0]![0]).replace(t('First'), source).replace(t('Next'), passage));
    session.mergeParagraphs('body', FIRST!);
    const file = (await saveYrsDocx(session, { updateModifiedDate: false })).bytes;
    expect(new TextDecoder().decode(unzipContainer(file)['word/document.xml'])).toContain('w:rsidR="00AB12CD"');
  });
  for (const alone of readFieldsInChanges ? [true, false] : [false]) for (const [name, [xml, shown]] of Object.entries(HIDDEN)) for (const [act, [edit, lines]] of Object.entries(ACTS)) {
    it(`${name}: ${act}, ${alone ? 'one person alone' : 'shared'}`, async () => {
      readFieldsInChanges?.(alone);
      const session = openedAsSet(await createYrsSession({ clientId: (clientId += 1) }));
      sessions.push(session);
      session.openDocx(makeDocx(line(FIRST!, t('First')) + line(OWN!, t('abc') + xml + t('def')) + line(NEXT!, t('Next')) + line(LAST!, t('Last')), '', NAMES), true);
      edit(session);
      for (const save of [1, 2]) {
        const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
        expect(drawn(bytes), `save ${save}`).toBe(lines.replace('*', shown));
      }
    });
  }
  const LINK = '<w:hyperlink w:anchor="spot"><w:bookmarkStart w:id="7" w:name="here"/>' + t('Link') + '<w:bookmarkEnd w:id="7"/></w:hyperlink>' + t('First');
  const PICTURE = run('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" Requires="wps"><w:drawing/></mc:Choice><mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent>');
  for (const [name, held, kept] of [['a bookmark in a link', LINK, '<w:bookmarkStart w:id="7" w:name="here"/>'], ['a picture for older apps', PICTURE + t('First'), '<w:pict/>']] as const) it(`the line it is joined to keeps ${name}`, async () => {
    const session = await createYrsSession({ clientId: (clientId += 1) });
    sessions.push(session);
    session.openDocx(makeDocx(line(FIRST!, held) + line(OWN!, t('abc') + change('ins', 41, 'Ada', EQUATION) + t('def')) + line(LAST!, t('Last')), '', NAMES), true);
    session.mergeParagraphs('body', FIRST!);
    for (const save of [1, 2]) {
      const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
      const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
      expect(xml, `save ${save}`).toContain(kept);
      expect(xml.replace(/<[^>]*>/g, '')).toContain('First');
      expect(xml.match(/<w:p[ >]/g)).toHaveLength(2);
    }
  });
});
