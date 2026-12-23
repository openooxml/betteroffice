import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { preloadEditWasm } from '../wasm/edit';
import { createYrsSession } from './index';
import { createYrsPositionProjection } from './yrsPositionProjection';
import { readSidebar, readOutlineHeadings } from './sidebarReads';
import { sidebarDocx } from './__fixtures__/sidebarDocx';
import { createYrsSidebarProjection, yrsIdToNumericId } from '../layout/render/yrsSidebarProjection';
import { extractTrackedChangesFromYrs } from '../layout/render/yrsTrackedChanges';
import { anchorPositionsFromPoints, computeAnchorPositionsFromYrs } from '../layout/render/displayListAnchors';
import type { DisplayListQueries } from '../layout/render/displayListQueries';

beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(
  resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm')
))), 30_000);

test('sidebar reads preserve session anchor order and tracked changes', async () => {
  const session = await createYrsSession();
  try {
    session.openDocx(sidebarDocx(), true);
    const version = session.version();
    const projection = createYrsSidebarProjection(session);
    const value = readSidebar(session, ['7', 'missing'], version)!;
    expect(value.comments).toEqual([
      { id: '7', anchors: session.resolveComment('7').map((anchor) => ({
        start: projection.storyOffsetToDisplayPoint(anchor.story, anchor.start),
        end: projection.storyOffsetToDisplayPoint(anchor.story, anchor.end),
      })) },
      { id: 'missing', anchors: [] },
    ]);
    expect(value.comments[0]!.anchors.length).toBeGreaterThan(0);
    const revisions = session.listRevisions();
    expect(revisions.map(({ kind }) => kind).sort()).toEqual(['deletion', 'insertion']);
    expect(value.revisions).toEqual(revisions.map((revision) => ({
      key: `revision-${yrsIdToNumericId(revision.revisionId)}`,
      start: projection.locToDisplayPoint({ story: revision.story, ...revision.range.start }),
    })));
    const tracked = extractTrackedChangesFromYrs(revisions, projection);
    expect(value.trackedChanges).toEqual({ entries: tracked.entries, commentToRevision: [...tracked.commentToRevision] });
    const queries = {
      pageCount: () => 1,
      pageSize: () => ({ width: 600, height: 800 }),
      anchorRect: (position: number) => ({ pageIndex: 0, x: 0, y: position, width: 1, height: 10 }),
    } as unknown as DisplayListQueries;
    const points = [
      ...value.comments.flatMap(({ id, anchors }) => anchors.map(({ start }) => [`comment-${id}`, start] as const)),
      ...value.revisions.map(({ key, start }) => [key, start] as const),
    ];
    expect(anchorPositionsFromPoints(points, queries)).toEqual(
      computeAnchorPositionsFromYrs(session, ['7', 'missing'], revisions, projection, queries)
    );
    expect(readSidebar(session, ['7'], 'stale')).toBeNull();
    const throwing = Object.create(session) as typeof session;
    throwing.resolveComment = () => { throw new Error('missing comment'); };
    expect(readSidebar(throwing, ['7'], version)!.comments).toEqual([{ id: '7', anchors: [] }]);
  } finally {
    session.destroy();
  }
});

test('outline headings have trimmed text and the editor display positions', async () => {
  const session = await createYrsSession();
  try {
    session.openDocx(sidebarDocx(), true);
    const headings = readOutlineHeadings(session, session.version())!;
    expect(headings.map(({ text, level }) => [text, level])).toEqual([
      ['First heading', 0], ['Second heading', 1],
    ]);
    const levels = new Set(session.headings('body').map(({ paraId }) => paraId));
    expect(headings.map(({ paraId, text }) => [paraId, text])).toEqual(session.paragraphs('body')
      .filter(({ paraId, text }) => levels.has(paraId) && text.trim())
      .map(({ paraId, text }) => [paraId, text.trim()]));
    const projection = createYrsSidebarProjection(session);
    const editorProjection = createYrsPositionProjection(session, 'body');
    for (const heading of headings) {
      const loc = { story: heading.story, paraId: heading.paraId, offset: 0 };
      expect(heading.position).toBe(projection.locToDisplayPoint(loc)!.position);
      expect<number | null>(heading.position).toBe(editorProjection!.positionForLoc(loc));
    }
    expect(readOutlineHeadings(session, 'stale')).toBeNull();
  } finally {
    session.destroy();
  }
});

test('outline headings match accepted paragraph text and search results', async () => {
  const writer = { name: 'Alice', date: '2026-10-03T00:00:00Z' };
  const reviewer = { name: 'Bob', date: '2026-10-04T00:00:00Z' };
  const cases = [
    { initial: 'Annual old report', strike: ['old '], expected: 'Annual report' },
    { initial: 'Old annual report draft', strike: ['Old ', ' draft'], expected: 'annual report' },
    { initial: 'Obsolete', strike: ['Obsolete'], expected: '' },
    { initial: 'Annxyzual report', strike: ['xyz'], expected: 'Annual report' },
    { initial: 'Annual report', insert: 'draft ', strike: ['draft '], expected: 'Annual report' },
    { initial: 'Annual report', insert: 'sales ', strike: [], expected: 'Annual sales report' },
  ];
  for (const { initial, insert, strike, expected } of cases) {
    const session = await createYrsSession();
    try {
      session.openDocx(sidebarDocx(), true);
      const story = 'body';
      const paraId = '00000004';
      const range = (start: number, end: number) => ({
        story, start: { paraId, offset: start }, end: { paraId, offset: end },
      });
      session.replaceRange(range(0, 'Second heading'.length), initial);
      if (insert) session.insertText({ story, paraId, offset: 'Annual '.length }, insert, writer);
      const original = session.paragraphs(story).find((p) => p.paraId === paraId)!.text;
      for (const part of strike) {
        const start = original.indexOf(part);
        session.deleteRange(range(start, start + part.length), reviewer);
      }

      const read = session.readParagraphs({ story, paraIds: [paraId], view: 'accepted' });
      if (!read.ok) throw new Error(read.failure.message);
      expect(read.paragraphs[0]!.text.trim()).toBe(expected);
      const headings = readOutlineHeadings(session, session.version())!;
      expect(headings.map(({ text }) => text)).toEqual(
        expected ? ['First heading', expected] : ['First heading']
      );
      const find = (text: string, id: string) => session.findText({
        text, within: { kind: 'paragraph', story, paraId: id }, view: 'accepted',
      });
      for (const heading of headings) {
        expect(find(heading.text, heading.paraId)).toMatchObject({
          ok: true, matches: [{ text: heading.text }],
        });
      }
      for (const part of strike) {
        expect(find(part.trim(), paraId)).toMatchObject({ ok: true, matches: [] });
      }
    } finally {
      session.destroy();
    }
  }
});

test('outline keeps host proposal deletions in every state and hides ordinary deletions', async () => {
  const session = await createYrsSession();
  try {
    session.openDocx(sidebarDocx(), true);
    session.deleteRange({
      story: 'body',
      start: { paraId: '00000004', offset: 0 },
      end: { paraId: '00000004', offset: 'Second '.length },
    }, { name: 'Reviewer', date: '2026-10-03T00:00:00Z' });
    const proposed = session.proposeChanges({
      expectVersion: session.version(),
      proposals: [{
        id: 'remove-first',
        paragraph: {
          kind: 'persisted',
          story: { partUri: '/word/document.xml', kind: 'body' },
          paraId: '00000001',
        },
        suggest: { author: 'Assistant', date: '2026-10-04T00:00:00Z' },
        op: 'replaceText',
        search: 'First ',
        replaceWith: '',
      }],
    });
    if (!proposed.ok) throw new Error(proposed.failure.message);
    expect(readOutlineHeadings(session, session.version())!.map(({ text }) => text))
      .toEqual(['heading', 'heading']);

    const outline = () => {
      const ids = new Set(session.getProposals().proposals.flatMap((proposal) => proposal.revisionIds));
      return readOutlineHeadings(session, session.version(), ids)!.map(({ text }) => text);
    };
    const expected = ['First heading', 'heading'];
    expect(outline()).toEqual(expected);
    for (const state of ['rejected', 'accepted'] as const) {
      const result = session.setProposalStates({
        expectVersion: session.version(),
        expectPreviewVersion: session.getProposals().previewVersion,
        changes: [{ id: 'remove-first', state }],
      });
      if (!result.ok) throw new Error(result.failure.message);
      expect(outline()).toEqual(expected);
    }
  } finally {
    session.destroy();
  }
});
