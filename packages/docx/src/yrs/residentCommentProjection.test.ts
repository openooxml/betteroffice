import { afterEach, expect, test } from 'bun:test';
import { closeCommandEngines, openCommandEngine, TIMEOUT } from './residentCommandTestSupport';
import { readCommentInsertionRange, savedCommentIds } from './residentCommentProjection';

afterEach(closeCommandEngines);

const at = (paraId: string, offset: number) => ({ story: 'body', paraId, offset });
const deletion = (id: number) =>
  `<w:del w:id="${id}" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>XY</w:delText></w:r></w:del>`;

test('comment insertion ranges refuse search text that occurs more than once', async () => {
  const { engine, resident } = await openCommandEngine(['Seed and Seed', 'Alpha aaa']);
  const [first, second] = engine.paragraphs('body').map(paragraph => paragraph.paraId);
  expect(readCommentInsertionRange(resident, first!, 'Seed')).toEqual({ status: 'refused', reason: 'ambiguous-target' });
  expect(readCommentInsertionRange(resident, second!, 'aa')).toEqual({ status: 'refused', reason: 'ambiguous-target' });
  expect(readCommentInsertionRange(resident, first!, 'and')).toEqual({ story: 'body', start: at(first!, 5), end: at(first!, 8) });
}, TIMEOUT);

test('comment insertion ranges start at the match after a tracked deletion', async () => {
  const { engine, resident } = await openCommandEngine([], { bodyXml:
    `<w:p w14:paraId="00000001"><w:r><w:t>ab</w:t></w:r>${deletion(1)}<w:r><w:t>cd</w:t></w:r></w:p>` +
    `<w:p w14:paraId="00000002">${deletion(2)}<w:r><w:t>ef</w:t></w:r></w:p>` });
  const [first, second] = engine.paragraphs('body').map(paragraph => paragraph.paraId);
  expect(readCommentInsertionRange(resident, first!, 'cd')).toEqual({ story: 'body', start: at(first!, 4), end: at(first!, 6) });
  expect(readCommentInsertionRange(resident, second!, 'ef')).toEqual({ story: 'body', start: at(second!, 2), end: at(second!, 4) });
}, TIMEOUT);

test('comment insertion ranges take the page number of a contents line whole', async () => {
  const run = (inner: string) => `<w:r>${inner}</w:r>`;
  const page = `${run('<w:fldChar w:fldCharType="begin"/>')}${run('<w:instrText> PAGEREF One \\h </w:instrText>')}` +
    `${run('<w:fldChar w:fldCharType="separate"/>')}${run('<w:t>42</w:t>')}${run('<w:fldChar w:fldCharType="end"/>')}`;
  const { engine, resident } = await openCommandEngine([], { bodyXml:
    `<w:p w14:paraId="00000001">${deletion(1)}<w:hyperlink w:anchor="One">${run('<w:t>Intro 4</w:t>')}${run('<w:tab/>')}${page}</w:hyperlink>${run('<w:t xml:space="preserve"> end</w:t>')}</w:p>` });
  const { paraId } = engine.paragraphs('body')[0]!;
  const read = (search: string) => readCommentInsertionRange(resident, paraId, search);
  expect(read('42')).toEqual({ story: 'body', start: at(paraId, 10), end: at(paraId, 11) });
  expect(read('4\t42 e')).toEqual({ story: 'body', start: at(paraId, 8), end: at(paraId, 13) });
  expect(read('end')).toEqual({ story: 'body', start: at(paraId, 12), end: at(paraId, 15) });
  for (const cut of ['2 end', '\t4', '43']) expect(read(cut)).toEqual({ status: 'refused', reason: 'missing-target' });
  expect(read('4')).toEqual({ status: 'refused', reason: 'ambiguous-target' });
}, TIMEOUT);

test('saved comment ids keep source and free numeric ids and number the rest after the source ids', () => {
  expect([...savedCommentIds([], [{ id: '5' }, { id: '9201:0' }])]).toEqual([['5', 5], ['9201:0', 1]]);
  expect([...savedCommentIds([1], [{ id: '9201:0' }, { id: '5' }, { id: '1' }, { id: '01' }])])
    .toEqual([['1', 1], ['9201:0', 2], ['5', 5], ['01', 3]]);
});

test('saved comment ids refuse instead of looping when the next id cannot be counted', () => {
  expect(() => savedCommentIds([1e16, 4], [{ id: '10000000000000000' }, { id: '9201:0' }]))
    .toThrow('The document holds a comment id too large to extend');
  expect(() => savedCommentIds([Number.NaN], [{ id: '9201:0' }])).toThrow(RangeError);
  expect([...savedCommentIds([Number.MAX_SAFE_INTEGER], [{ id: '9201:0' }])]).toEqual([['9201:0', 2 ** 53]]);
  expect(() => savedCommentIds([Number.MAX_SAFE_INTEGER], [{ id: '9201:0' }, { id: '9201:1' }])).toThrow(RangeError);
  expect([...savedCommentIds([9007199254740994], [{ id: '9201:0' }])]).toEqual([['9201:0', 9007199254740996]]);
}, 5000);

test('saved comment ids preserve survivors and reserve identities of deleted comments', () => {
  const previous = new Map([['9201:0', 1], ['9201:1', 2]]);
  expect([...savedCommentIds([], [{ id: '9201:1' }, { id: '9201:2' }], previous)])
    .toEqual([['9201:1', 2], ['9201:2', 3]]);
});
