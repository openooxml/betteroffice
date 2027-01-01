import { afterEach, beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import type { Comment } from '../types/document';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';

let start: Awaited<ReturnType<typeof residentWorkerFactory>>;
const clients: { destroy(): void }[] = [];
beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
  start = await residentWorkerFactory({ transferBuffers: true });
}, 30_000);
afterEach(() => { for (const client of clients.splice(0)) client.destroy(); });

const STAMP = 'w:author="Ada" w:date="2026-01-01T00:00:00Z"';
const run = (text: string) => `<w:r w:rsidR="00B10001"><w:rPr><w:lang w:val="en-GB"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const mark = (type: string, inner = '') => `<w:r><w:fldChar w:fldCharType="${type}"${inner ? `>${inner}</w:fldChar>` : '/>'}</w:r>`;
const FIELD = `${mark('begin', '<w:fldData xml:space="preserve">QUFB</w:fldData>')}<w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE </w:instrText></w:r>${mark('separate')}${run('(1)')}${mark('end')}`;
const from = (id: number) => `<w:commentRangeStart w:id="${id}"/>`;
const to = (id: number) => `<w:commentRangeEnd w:id="${id}"/>`;
const at = (id: number) => `<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`;
const whole = (name: string, id: number, more = '') => `<w:${name} w:id="${id}"${more}></w:${name}>`;
const line = (inner: string, properties = '') => `<w:p>${properties}${inner}</w:p>`;
const remark = (id: number) => `<w:comment w:id="${id}" ${STAMP} w:initials="A"><w:p><w:r><w:t>Remark ${id}</w:t></w:r></w:p></w:comment>`;

const LINES = {
  'plain words': `${run('Head ')}${from(1)}${run('noted')}${to(1)}${at(1)}${run(' tail')}`,
  'a citation in the range': `${run('Head ')}${from(1)}${run('noted')}${FIELD}${to(1)}${at(1)}${run(' tail')}`,
  'a citation beside the range': `${run('Head ')}${from(1)}${run('noted')}${to(1)}${at(1)}${run(' and ')}${FIELD}${run(' tail')}`,
  'an insertion in the range': `${run('Head ')}${from(1)}${run('no')}<w:ins w:id="7" ${STAMP}>${run('ted')}</w:ins>${to(1)}${at(1)}${FIELD}${run(' tail')}`,
  'range marks that are opened and closed': `${run('Head ')}${whole('bookmarkStart', 5, ' w:name="Place"')}${whole('commentRangeStart', 1)}${run('noted')}${whole('commentRangeEnd', 1)}${whole('bookmarkEnd', 5)}${FIELD}<w:r>${whole('commentReference', 1)}</w:r>${run(' tail')}`,
  'the reference in the next line': `${run('Head ')}${from(1)}${run('noted')}${FIELD}${to(1)}`,
  'two comments on the same words': `${run('Head ')}${from(1)}${from(2)}${run('noted')}${to(1)}${at(1)}${to(2)}${at(2)}${FIELD}${run(' tail')}`,
};
/** The first line: letters, `[1` and `]1` for the sides of comment 1, `@1` for its reference, `<7` and `7>` for a change, `{` and `}` for a field, `=` for its data. */
const read = (bytes: Uint8Array, index = 0) => {
  const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  expect(xml).not.toMatch(/<w:((?:commentR|bookmark)\w+)\b[^>]*[^/>]>(?!<\/w:\1>)/);
  const open: string[] = [];
  return [...xml.match(/<w:p\b[^>]*>.*?<\/w:p>/gs)![index]!.matchAll(/<(\/?)w:(\w+)([^>]*?)\/?>([^<]*)/g)].map(([, end, name, attributes, text]) => {
    const id = /w:id="(\d+)"/.exec(attributes!)?.[1] ?? '';
    if (name === 'ins' || name === 'del') return end ? `${open.pop()}>` : (open.push(id), `<${id}`);
    if (end) return '';
    if (name === 'fldChar') return attributes!.includes('begin') ? '{' : attributes!.includes('"end"') ? '}' : '';
    return { t: text!, delText: text!, fldData: '=', commentRangeStart: `[${id}`, commentRangeEnd: `]${id}`, commentReference: `@${id}` }[name!] ?? '';
  }).join('');
};

async function opened(bytes: Uint8Array, shared: boolean) {
  const worker = start(91), client = new DocxSourceWorkerClient(worker);
  clients.push(client);
  const { document } = await client.openSource({ bytes: bytes.slice(), ...(shared ? { collaboration: { clientId: 91 } } : { fieldsInChanges: true }) });
  const engine = worker.sessions.at(-1)!;
  const comments = structuredClone(document.package.document.comments ?? []);
  return {
    engine, comments,
    type: (index: number, offset: number, letter: string) => engine.insertText({ story: 'body', paraId: engine.paragraphs('body')[index]!.paraId, offset }, letter),
    save: async (list: readonly Comment[]) => new Uint8Array((await client.save({ comments: [...list] })).bytes),
  };
}
const reply = (id: number, parentId: number, comments: readonly Comment[], done?: boolean): Comment =>
  ({ ...comments[0]!, id, parentId, author: 'Lin', ...(done === undefined ? {} : { done }) });

for (const shared of [false, true]) describe(shared ? 'in a shared document' : 'alone', () => {
  for (const [name, inner] of Object.entries(LINES)) describe(`with ${name}`, () => {
    const count = name.startsWith('two') ? 2 : 1;
    const last = `${name.startsWith('the reference') ? at(1) : ''}${run('Last')}`;
    const source = makeDocx(line(inner) + line(last), Array.from({ length: count }, (_, index) => remark(index + 1)).join(''));
    // A line with a tracked change, or one a comment is deleted in, is written from the model, which holds no data of a field.
    const written = (text: string) => (name.startsWith('an insertion') ? text.replace('=', '') : text);
    const withReplies = (text: string, ids: readonly number[]) => text
      .replace('[1', `[1${ids.map((id) => `[${id}`).join('')}`)
      .replace(']1', `]1${ids.map((id) => `]${id}@${id}`).join('')}`);

    const places = [['in front of the range', 0], ['in the range', 7], ['right in front of the citation', 10]] as const;
    for (const [place, offset] of places.slice(0, name === 'a citation in the range' ? 3 : 2))
      test(`a reply has its place when a letter is typed ${place}, and keeps it at the next save`, async () => {
        const { comments, type, save } = await opened(source, shared);
        type(0, offset, 'X');
        const without = read(await save(comments));
        expect(without).toContain('X');
        expect(without.replace('X', '')).toBe(written(read(source)));
        const list = [...comments, reply(10, 1, comments)];
        type(0, offset, 'Y');
        const saved = await save(list);
        expect(read(saved)).toBe(withReplies(without.replace('X', 'YX'), [10]));
        expect(read(saved, 1)).toBe(read(source, 1));
        type(0, offset, 'Z');
        expect(read(await save(list))).toBe(read(saved).replace('Y', 'ZY'));
        type(0, offset, 'V');
        expect(read(await save(comments))).toBe(without.replace('X', 'VZYX'));
        const again = await opened(saved, shared);
        expect(again.comments.map(({ id }) => id).sort()).toEqual([...comments.map(({ id }) => id), 10].sort());
      });

    test('two replies, one of them resolved, stand behind each other', async () => {
      const { comments, type, save } = await opened(source, shared);
      type(0, 0, 'X');
      const saved = await save([...comments, reply(10, 1, comments), reply(11, 1, comments, true)]);
      expect(read(saved)).toBe(`X${withReplies(written(read(source)), [10, 11])}`);
    });

    test('a reply has its place when a letter is typed in another line', async () => {
      const { comments, type, save } = await opened(source, shared);
      type(1, 0, 'X');
      const saved = await save([...comments, reply(10, 1, comments)]);
      // The line with the reply is written from the model where its marks are no plain ones.
      if (/^(?:range marks|the reference)/.test(name)) expect(read(saved)).toMatch(/\[1\[10noted.*\]1(?:@1)?\]10@10/);
      else expect(read(saved)).toBe(withReplies(read(source), [10]));
      expect(read(saved, 1)).toBe('XLast');
    });

    test('a reply that is saved already has its place when a letter is typed before the next save', async () => {
      const { comments, type, save } = await opened(source, shared);
      const list = [...comments, reply(10, 1, comments)];
      expect(read(await save(list))).toContain('@10');
      type(0, 0, 'X');
      expect(read(await save(list))).toBe(`X${withReplies(written(read(source)), [10])}`);
    });

    test('a deleted comment takes its marks and those of its reply along', async () => {
      const { engine, comments, type, save } = await opened(source, shared);
      type(0, 0, 'X');
      await save([...comments, reply(10, 1, comments)]);
      type(0, 0, 'Y');
      engine.applyRawOps('body', [{ op: 'removeComment', id: '1' }]);
      const saved = await save(comments.filter(({ id }) => id !== 1));
      expect(read(saved).replace('=', '')).toBe(`YX${read(source).replace(/[[\]@]1(?!\d)|=/g, '')}`);
    });
  });

  for (const typed of [0, 1, 2]) test(`replies to a comment over three lines have both their sides when a letter is typed in line ${typed + 1}`, async () => {
    const source = makeDocx([`${run('Head ')}${typed === 0 ? FIELD : ''}${from(1)}${run('one')}`, run('two'), `${run('three')}${typed === 2 ? FIELD : ''}${to(1)}${at(1)}${run(' tail')}`, run('Last')].map((inner) => line(inner)).join(''), remark(1));
    const { comments, type, save } = await opened(source, shared);
    type(typed, 0, 'X');
    const saved = await save([...comments, reply(10, 1, comments), reply(11, 1, comments)]);
    const field = (index: number) => (index === typed ? '{=(1)}' : '');
    const lines = [`Head ${field(0)}[1[10[11one`, 'two', `three${field(2)}]1]10@10]11@11@1 tail`, 'Last'];
    expect(lines.map((_, index) => read(saved, index))).toEqual(lines.map((text, index) => (index === typed ? `X${text}` : text)));
  });

  test('a new comment in an edited line stands around its words beside the replies', async () => {
    const source = makeDocx(line(LINES['plain words']) + line(run('Last')), remark(1));
    const { engine, comments, type, save } = await opened(source, shared);
    type(0, 0, 'X');
    const { content, author, date } = reply(9, 1, comments);
    engine.applyRawOps('body', [{ op: 'setComment', id: '9', ranges: [[1, 5]], author, date: date!, body: content }]);
    const saved = await save([...comments, { id: 9, author, date, content }, reply(10, 1, comments), reply(11, 9, comments)]);
    expect(read(saved)).toBe('X[9[11Head]9@9]11@11 [1[10noted]1]10@10@1 tail');
  });

  test('a reply to a tracked change stands around the change', async () => {
    const source = makeDocx(line(`${run('Head ')}<w:ins w:id="7" ${STAMP}>${run('added')}</w:ins>${run(' tail')}`) + line(run('Last')), remark(1));
    const { comments, type, save } = await opened(source, shared);
    type(0, 0, 'X');
    const list = [reply(10, 7, comments), reply(11, 7, comments)];
    const [, before, change, behind] = /^(.*?)(<(\d+)added\3>)(.*)$/.exec(read(source))!.filter((_, index) => index !== 3);
    expect(read(await save(list))).toBe(`X${before}[10[11${change}]10@10]11@11${behind}`);
  });
});
