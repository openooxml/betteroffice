import { expect, test } from 'bun:test';
import type { YrsRevisionInfo } from '@betteroffice/docx/yrs';
import { groupRevisions } from './revisionGroups';

const site = (
  revisionId: string,
  kind: YrsRevisionInfo['kind'],
  paraId: string,
  offset: number,
  preview: string,
  date = '2026-09-29T12:00:00Z'
): YrsRevisionInfo => ({
  revisionId,
  kind,
  author: 'Ann',
  date,
  story: 'body',
  preview,
  range: {
    story: 'body',
    start: { paraId, offset },
    end: { paraId, offset: offset + preview.length },
  },
});

test('groups nonadjacent sites of one revision in first-site order', () => {
  const revisions = groupRevisions([
    site('2', 'insertion', 'p1', 0, 'new'),
    site('5', 'deletion', 'p1', 9, 'old'),
    site('2', 'insertion', 'p2', 3, 'text'),
  ]);
  expect(revisions.map(({ id }) => id)).toEqual(['2', '5']);
  expect(revisions[0]).toMatchObject({
    kind: 'insertion',
    author: 'Ann',
    date: '2026-09-29T12:00:00Z',
    preview: 'new text',
  });
  expect(revisions[0]!.sites).toHaveLength(2);
  expect(revisions[0]!.sites[0]).toMatchObject({ kind: 'insertion', preview: 'new' });
  expect(revisions[0]!.sites[1]!.range.start).toEqual({ paraId: 'p2', offset: 3 });
  expect(revisions[1]).toMatchObject({ kind: 'deletion', preview: 'old' });
  expect(revisions[1]!.sites).toHaveLength(1);
});

test('keeps mixed site kinds under the first site kind', () => {
  const [revision] = groupRevisions([
    site('9', 'deletion', 'p1', 6, 'beta'),
    site('9', 'insertion', 'p1', 6, 'BETA'),
  ]);
  expect(revision!.kind).toBe('deletion');
  expect(revision!.sites.map(({ kind }) => kind)).toEqual(['deletion', 'insertion']);
  expect(revision!.sites.map(({ preview }) => preview)).toEqual(['beta', 'BETA']);
  expect(revision!.preview).toBe('beta BETA');
});

test('skips empty site previews when joining', () => {
  const [revision] = groupRevisions([
    site('4', 'deletion', 'p1', 0, 'foo'),
    site('4', 'pPrDel', 'p1', 3, ''),
    site('4', 'deletion', 'p2', 0, 'bar'),
  ]);
  expect(revision!.preview).toBe('foo bar');
  expect(groupRevisions([site('5', 'pPrDel', 'p1', 0, ''), site('5', 'pPrDel', 'p3', 0, '')])[0]!.preview).toBe('');
});

test('caps the joined preview at 80 code points and nulls an empty date', () => {
  const [revision] = groupRevisions([
    site('1', 'insertion', 'p1', 0, '😀'.repeat(50), ''),
    site('1', 'insertion', 'p1', 50, 'x'.repeat(50), ''),
  ]);
  expect([...revision!.preview]).toHaveLength(80);
  expect(revision!.preview.startsWith(`${'😀'.repeat(50)} `)).toBe(true);
  expect(revision!.date).toBeNull();
});

test('drops excluded revision ids', () => {
  const revisions = groupRevisions(
    [site('1', 'insertion', 'p1', 0, 'a'), site('2', 'deletion', 'p1', 1, 'b')],
    new Set(['1'])
  );
  expect(revisions.map(({ id }) => id)).toEqual(['2']);
});
