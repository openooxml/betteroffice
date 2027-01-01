import { afterEach, expect, test } from 'bun:test';
import { W, W14, documentXml, setupStructuralPackageSaves, structuralFixture } from './structuralSaveTestSupport';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { fieldsInChangesSessions, readingFieldsInChanges } from './fieldsInChanges';
import { engineKind } from '../wasm/engineEdit';
import { readFieldsInChanges } from './fieldsInChanges.support';
import { DirtyProjectionStories, mergeDocxHostMetadata, saveEditorDocument } from './editorSave';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { yrsToDocument } from './yrsToDocument';

setupStructuralPackageSaves();
const owned: YrsSession[] = [];
afterEach(() => {
  for (const session of owned.splice(0)) session.destroy();
});

const BO = { name: 'Bo', date: '2026-02-02T00:00:00Z' };
const by = 'w:id="7" w:author="Bo" w:date="2026-02-02T00:00:00Z"';
const run = (xml: string) => `<w:r>${xml}</w:r>`;
const text = (value: string) => run(`<w:t xml:space="preserve">${value}</w:t>`);
/** A citation as EndNote writes it, with a field of its own data inside. */
const cite = (shown: string, of: string, end: string) => {
  const held = `<w:fldData xml:space="preserve">${btoa(of)}${end}QkJCQkJC${end}</w:fldData>`;
  const mark = (kind: string, data = '') => run(`<w:fldChar w:fldCharType="${kind}">${data}</w:fldChar>`);
  const code = (value: string) => run(`<w:instrText xml:space="preserve"> ${value} </w:instrText>`);
  return mark('begin', held) + code('ADDIN EN.CITE') + mark('begin', held) + code('ADDIN EN.CITE.DATA') + mark('end') +
    mark('separate') + text(shown) + mark('end');
};
const struck = (xml: string) => `<w:del ${by}>${xml.replaceAll('<w:t ', '<w:delText ').replaceAll('</w:t>', '</w:delText>').replaceAll('w:instrText', 'w:delInstrText')}</w:del>`;
const added = (xml: string) => `<w:ins ${by}>${xml}</w:ins>`;

/** A session of one person alone, on a text of these lines. */
async function open(...lines: string[]): Promise<YrsSession> {
  const parts = unzipContainer(structuralFixture(`<w:document xmlns:w="${W}">`));
  const body = [text('First'), ...lines, text('Last')].map((line, index) => `<w:p w14:paraId="0000000${index + 1}">${line}</w:p>`);
  parts['word/document.xml'] = toBytes(`<w:document xmlns:w="${W}" xmlns:w14="${W14}"><w:body>${body.join('')}</w:body></w:document>`);
  const session = await createYrsSession();
  owned.push(session);
  readingFieldsInChanges(() => session.openDocx(new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts)))), true));
  fieldsInChangesSessions.add(session);
  return session;
}

/** Each citation of a saved file as it reads, with whose data it holds. */
const cited = (xml: string) => [...xml.matchAll(/<w:fldChar w:fldCharType="begin".*?<w:(?:instrT|delInstrT)ext[^>]*> ADDIN EN\.CITE <.*?<w:fldChar w:fldCharType="separate".*?<w:(?:t|delText)(?: [^>]*)?>([^<]*)/gs)]
  .map(([field, shown]) => `${shown}=${[...field.matchAll(/<w:fldData[^>]*>\s*(\S+)/g)].map(([, held]) => atob(held!)).join('+') || '-'}`);

/** Saves as an editor does, each over the file it wrote before; `whole` as after a new first page. */
function editorOf(session: YrsSession, part = 'word/document.xml') {
  let last: ArrayBuffer | undefined;
  return async (whole = false) => {
    const dirty = new DirtyProjectionStories(), base = session.materializeDocx()!;
    for (const story of session.storyIds()) dirty.add(story);
    const document = yrsToDocument(session, mergeDocxHostMetadata(base, base), dirty.projectionOptions());
    const body = document.package.document;
    if (whole) body.finalSectionProperties = { ...body.finalSectionProperties, titlePg: true };
    last = await saveEditorDocument(session, last ? { ...document, originalBuffer: last } : document, []);
    return new TextDecoder().decode(unzipContainer(new Uint8Array(last))[part]);
  };
}
const saved = async (session: YrsSession) => {
  const { bytes, structureDropped } = await saveYrsDocx(session, { updateModifiedDate: false });
  return { cited: cited(documentXml(new Uint8Array(bytes))), named: (structureDropped ?? []).some(({ dropped }) => dropped.includes('w:fldData')) };
};
const settle = (session: YrsSession, how: 'accept' | 'reject') => {
  for (let [change] = session.listRevisions(); change; [change] = session.listRevisions()) session[`${how}Change`]({ revisionId: change.revisionId });
};
const second = (session: YrsSession) => session.paragraphs('body')[1]!.paraId;
const over = (session: YrsSession, from: number, to: number) =>
  ({ story: 'body', start: { paraId: second(session), offset: from }, end: { paraId: second(session), offset: to } });

const alone = test.skipIf(!readFieldsInChanges);
for (const [ends, end] of [['Unix', '\n'], ['Windows', '\r\n']] as const) {
  const ONE = cite('[1]', 'one', end), one = '[1]=one+one';
  const beside: Record<string, [(line: string) => string[], string]> = {
    'beside another one': [(line) => [text('See ') + line + text(' and ') + cite('[2]', 'two', end)], '[2]=two+two'],
    'that is its whole line': [(line) => [line, cite('[2]', 'two', end)], '[2]=two+two'],
    'in front of one that reads the same': [(line) => [text('See ') + line + text(' and ') + cite('[1]', 'two', end)], '[1]=two+two'],
    'above one that reads the same': [(line) => [text('See ') + line, text('Also ') + cite('[1]', 'two', end)], '[1]=two+two'],
  };
  for (const [where, [lines, other]] of Object.entries(beside)) {
    for (const [kind, line] of [['inserted', added(ONE)], ['deleted', struck(ONE)]] as const) for (const how of ['accept', 'reject'] as const) {
      alone(`a citation suggested as ${kind} ${where}, ${how}ed: what stays holds its own data, ${ends} line ends`, async () => {
        const session = await open(...lines(line)), save = editorOf(session);
        settle(session, how);
        const left = (kind === 'inserted') === (how === 'accept') ? [one, other] : [other];
        expect(await saved(session)).toEqual({ cited: left, named: false });
        for (const whole of [false, true, true]) {
          const xml = await save(whole);
          expect(cited(xml)).toEqual(left);
          // Nothing stays in the file that the editor no longer lists.
          expect(xml).not.toMatch(/<w:(ins|del|delText|delInstrText)\b/);
        }
      });
    }
    alone(`a citation struck here ${where} is named while it is struck, and has its data when the deletion is rejected, ${ends} line ends`, async () => {
      const session = await open(...lines(ONE)), save = editorOf(session), at = where === 'that is its whole line' ? 0 : 4;
      session.deleteRange(over(session, at, at + 1), BO);
      const { cited: left, named } = await saved(session);
      expect(left.map((each, index) => each === [one, other][index] || each.endsWith('=-'))).toEqual([true, true]);
      expect(named).toBe(true);
      await save();
      settle(session, 'reject');
      expect(cited(await save())).toEqual([one, other]);
      expect(cited(await save(true))).toEqual([one, other]);
    });
  }
}

test('a citation struck in a footnote keeps the number of its suggestion at the next save', async () => {
  const parts = unzipContainer(structuralFixture(`<w:document xmlns:w="${W}">`)), names = 'http://schemas.openxmlformats.org';
  const add = (path: string, end: string, xml: string) => (parts[path] = toBytes(new TextDecoder().decode(parts[path]).replace(end, `${xml}${end}`)));
  add('[Content_Types].xml', '</Types>', '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>');
  parts['word/_rels/document.xml.rels'] = toBytes(`<Relationships xmlns="${names}/package/2006/relationships"><Relationship Id="n" Type="${names}/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>`);
  parts['word/footnotes.xml'] = toBytes(`<w:footnotes xmlns:w="${W}" xmlns:w14="${W14}"><w:footnote w:id="8"><w:p w14:paraId="00000021">${text('See ') + cite('[1]', 'one', '\n')}</w:p></w:footnote></w:footnotes>`);
  parts['word/document.xml'] = toBytes(`<w:document xmlns:w="${W}" xmlns:w14="${W14}"><w:body><w:p w14:paraId="00000001">${text('First') + run('<w:footnoteReference w:id="8"/>')}</w:p></w:body></w:document>`);
  const session = await createYrsSession();
  owned.push(session);
  session.openDocx(new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts)))), true);
  const story = session.storyIds().find((id) => id.startsWith('fn:'))!, { paraId } = session.paragraphs(story)[0]!, save = editorOf(session, 'word/footnotes.xml');
  session.deleteRange({ story, start: { paraId, offset: 4 }, end: { paraId, offset: 5 } }, BO);
  const numbers = (xml: string) => [...xml.matchAll(/<w:del w:id="(\d+)"/g)].map(([, id]) => id);
  const first = await save(), next = await save(true);
  expect(numbers(first)).toHaveLength(1);
  expect(numbers(next)).toEqual(numbers(first));
});

const [ONE, TWO] = [cite('[1]', 'one', '\n'), cite('[1]', 'two', '\n')];
test('a letter in its line leaves a citation its data', async () => {
  const session = await open(text('See ') + ONE + text(' and ') + TWO);
  session.insertText({ story: 'body', paraId: second(session), offset: 1 }, 'x');
  expect(await saved(session)).toEqual({ cited: ['[1]=one+one', '[1]=two+two'], named: false });
});

test.each([true, false])('one put by a program into the line of one that was deleted gets its data only where the line reads as it was opened: %s', async (same) => {
  const session = await open(text('See ') + ONE + text(' and more'), text('Last'));
  const field = session.storySegments('body').find((segment) => JSON.stringify(segment).includes('"displayText":"[1]"'))! as { payload: Record<string, unknown> };
  session.deleteRange(over(session, 4, 5));
  const start = session.paragraphSpans('body')[0]!.length + 1;
  session.applyRawOps('body', [{ op: 'insertEmbed', index: start + (same ? 4 : 8), kind: 'field', payload: field.payload }]);
  const { cited: entries, named } = await saved(session);
  expect(same ? ['[1]=one+one', '[1]=-'] : ['[1]=-']).toContain(entries.join());
  expect(named).toBe(entries.join() === '[1]=-');
});
test.each([true, false])('a copy put into another line has no data, the one it reads like deleted: %s', async (gone) => {
  const session = await open(text('See ') + ONE, text('Last'));
  const field = session.storySegments('body').find((segment) => JSON.stringify(segment).includes('"displayText":"[1]"'))! as { payload: Record<string, unknown> };
  if (gone) session.deleteRange(over(session, 4, 5));
  session.applyRawOps('body', [{ op: 'insertEmbed', index: session.storyLength('body') - 1, kind: 'field', payload: field.payload }]);
  expect((await saved(session)).cited).toEqual([...(gone ? [] : ['[1]=one+one']), '[1]=-']);
});

test.skipIf(engineKind === 'native')('the rows with changes run where the engine reads them', () => {
  expect(readFieldsInChanges).toBeFunction();
});
