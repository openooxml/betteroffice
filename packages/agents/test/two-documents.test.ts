import { expect, test } from 'bun:test';
import { openDocument } from '../src';
import { fixture } from './fixture';
import { xlsxFixture } from './format-fixtures';
import { presentationFixture } from './pptx-fixture';

const formats = {
  docx: { file: () => fixture(), query: 'e', handle: 'match', unknown: 'UNKNOWN_MATCH' },
  pptx: { file: () => presentationFixture(), query: 'e', handle: 'match', unknown: 'UNKNOWN_MATCH' },
  xlsx: { file: () => xlsxFixture(), query: 'a', handle: 'cell', unknown: 'UNKNOWN_CELL' },
} as const;

async function refusal(run: () => unknown): Promise<string> {
  try { await run(); } catch (error) { return (error as { code: string }).code; }
  return 'nothing refused';
}

for (const [format, { file, query, handle, unknown }] of Object.entries(formats)) {
  async function both(run: (one: any, other: any) => Promise<void>) {
    const bytes = await file();
    const [one, other]: any[] = [await openDocument(bytes), await openDocument(bytes)];
    try { await run(one, other); } finally { one.close(); other.close(); }
  }
  const find = (doc: any, cursor?: string) => doc.grep({ query, limit: 1, cursor });
  const edit = (doc: any, place: string, text: string) => format === 'xlsx'
    ? doc.proposeCells({ author: 'Agent', edits: [{ cell: place, input: text }] })
    : doc.propose({ author: 'Agent', edits: [{ match: place, newText: text }] });
  const holds = (doc: any, text: string) => doc.grep({ query: text }).matches.length;

  test(`${format}: a ${handle} belongs to the document that gave it`, () => both(async (one, other) => {
    const [mine, foreign] = [find(one).matches[0][handle], find(other).matches[0][handle]];
    expect(mine).not.toBe(foreign);
    expect(await refusal(() => edit(one, foreign, 'Elsewhere'))).toBe(unknown);
    expect(one.listProposals()).toEqual([]);
    await one.accept(edit(one, mine, 'Here').id);
    expect([holds(one, 'Here'), holds(other, 'Here')]).toEqual([1, 0]);
  }));

  test(`${format}: a proposal belongs to the document it was made for`, () => both(async (one, other) => {
    const mine = edit(one, find(one).matches[0][handle], 'Here').id;
    const foreign = edit(other, find(other).matches[0][handle], 'Elsewhere').id;
    expect(mine).not.toBe(foreign);
    for (const use of ['review', 'accept', 'reject', 'discard', 'export']) {
      expect(`${use}: ${await refusal(() => one[use](foreign))}`).toBe(`${use}: UNKNOWN_PROPOSAL`);
    }
    expect(one.review(mine)).toMatchObject({ id: mine, status: 'pending' });
    expect(holds(one, 'Here')).toBe(0);
    await one.accept(mine);
    expect([holds(one, 'Here'), other.review(foreign).status]).toEqual([1, 'pending']);
  }));

  test(`${format}: a search goes on in its own document`, () => both(async (one, other) => {
    const [mine, foreign] = [find(one).nextCursor, find(other).nextCursor];
    expect(mine).not.toBe(foreign);
    expect(await refusal(() => find(one, foreign))).toBe('STALE_CURSOR');
    expect(find(one, mine).matches).toHaveLength(1);
  }));
}

test('pptx: a proposal of typed edits belongs to the deck it was made for', async () => {
  const bytes = await presentationFixture();
  const [one, other]: any[] = [await openDocument(bytes), await openDocument(bytes)];
  try {
    const remove = (deck: any) => deck.propose({ author: 'Agent', edits: [{ type: 'deleteSlide', slideId: deck.list().items[0].slideId }] }).id;
    const [mine, foreign] = [remove(one), remove(other)];
    expect(mine).not.toBe(foreign);
    for (const use of ['review', 'accept', 'reject', 'discard', 'export']) {
      expect(`${use}: ${await refusal(() => one[use](foreign))}`).toBe(`${use}: UNKNOWN_PROPOSAL`);
    }
    const slides = one.overview().slides;
    await one.accept(mine);
    expect([one.overview().slides, other.overview().slides]).toEqual([slides - 1, slides]);
  } finally { one.close(); other.close(); }
});
