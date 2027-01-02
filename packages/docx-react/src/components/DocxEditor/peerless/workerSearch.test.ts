import { expect, mock, test } from 'bun:test';
import { createWorkerSearch } from './workerSearch';

function deferred<T>() {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>(done => { resolve = done; });
  return { promise, resolve };
}

function fixture(starts = [7], pageInView = 1, text = 'xx cat') {
  const native = { story: 'body', start: { paraId: 'p', offset: 7 }, end: { paraId: 'p', offset: 10 } };
  const accepted = { story: 'body', view: 'accepted', start: { paraId: 'p', offset: 3 }, end: { paraId: 'p', offset: 6 } };
  let version = 0;
  const listeners = new Set<() => void>();
  let geometry = { frameEpoch: 1, layoutRevision: 1, pages: starts.map((_, pageIndex) => ({ page: { pageId: String(pageIndex + 1), pageIndex },
    bounds: { x: 10, y: 20 + pageIndex * 1000 }, displayPage: { unbuilt: true, positionSpan: [1, 20] } })) };
  const read = mock(async (request: { kind: string }) => request.kind === 'readParagraphs'
    ? { ok: true, version: 'native-token', paragraphs: [{ story: 'body', paraId: 'p', text }] }
    : request.kind === 'searchText' ? { matches: starts.map(start => ({ story: 'body', paraId: 'p', start, text: 'cat', displayFrom: start + 1, displayTo: start + 4 })), carried: 0 }
    : request.kind === 'findMatches' ? [{ yrsRange: native, text: 'cat', startOffset: 7, endOffset: 10 }]
    : request.kind === 'findText' ? { ok: true, version: 'native-token', matches: [{ text: 'cat', range: accepted }], truncated: false }
    : request.kind === 'rangeHighlights' ? { version: 'native-token', frameEpoch: 1, layoutRevision: 1,
      rects: starts.map((_, pageIndex) => [{ pageId: String(pageIndex + 1), pageIndex, x: 4, y: 5, width: 30, height: 12 }]), unbuiltPages: [] }
    : request.kind === 'stickyAnchors' && anchors ? (request as unknown as { locs: { story: string; offset: number }[]; words?: (string | null)[] })
      .locs.map(({ story, offset }, index, { length }) => index === length - 1 && units !== 'cat' ? null : { story, encoded: new Uint8Array([offset]) }) : []);
  let anchors = false, units = 'cat';
  const submit = mock(async () => ({ ok: true, status: 'executed' }));
  const replaceMatches = mock(async ({ targets }: { targets: unknown[] }): Promise<number | null> => targets.length);
  const controller = { read, readAt: read, submit, replaceMatches, environment: () => ({ mode: 'editing', readOnly: false }),
    getSnapshot: () => ({ status: 'ready', view: { identity: { session: 's', epoch: 1 }, version, geometry } }),
    subscribe: (listener: () => void) => { listeners.add(listener); return () => listeners.delete(listener); },
    ref: { readParagraphs: (request: unknown) => read({ kind: 'readParagraphs', request } as never), getCurrentPage: () => pageInView, flushPendingInput: async () => {} },
  };
  const reveal = mock(() => {});
  const search = createWorkerSearch(controller as never, reveal);
  const replaceAll = (text: string) => search.replaceAll('cat', { matchCase: false, matchWholeWord: false }, text);
  return { search, replaceAll, read, submit, replaceMatches, reveal, native, accepted, holdPlaces(line = 'cat') { anchors = true; units = line; },
    /** The pages laid out anew and drawn, so that the words are found by where they are drawn. */
    relayout() { geometry = { ...geometry, pages: geometry.pages.map((page) => ({ ...page, displayPage: undefined as never })) }; listeners.forEach((listener) => listener()); }, change(notify = true) { version++; if (notify) listeners.forEach((listener) => listener()); } };
}

test('host search reads worker matches, highlights without selecting, navigates and clears', async () => {
  const { search, submit, reveal } = fixture();
  expect(await search.host.search('cat')).toMatchObject({ query: 'cat', total: 1, current: 0 });
  expect(search.getSnapshot().highlights[0]).toMatchObject({ x: 14, y: 25, width: 30 });
  expect(submit).not.toHaveBeenCalled();
  expect(search.host.searchNext()?.current).toBe(0);
  expect(submit).not.toHaveBeenCalled();
  expect(reveal).toHaveBeenCalled();
  search.host.clearSearch();
  expect(search.host.getSearchState()).toBeNull();
  expect(search.getSnapshot().highlights).toEqual([]);
  search.dispose();
});

test('closing find selects the current worker match before clearing search', async () => {
  const { search, submit } = fixture([0, 4]);
  search.open(false);
  await search.find('cat', { matchCase: false, matchWholeWord: false });
  search.host.searchNext();
  expect(submit).not.toHaveBeenCalled();
  search.close('cat', { matchCase: false, matchWholeWord: false });
  expect(submit).toHaveBeenCalledTimes(1);
  expect(submit).toHaveBeenCalledWith({ kind: 'select', payload: { selection: {
    anchor: { story: 'body', paraId: 'p', offset: 4 }, focus: { story: 'body', paraId: 'p', offset: 7 },
  } } });
  expect(search.getSnapshot()).toMatchObject({ isOpen: false, result: null, highlights: [] });
  expect(search.host.getSearchState()).toBeNull();
  search.dispose();
});

test('closing find sends the anchor of the match that is shown, also when the page in view is known only later', async () => {
  const { search, submit, read, holdPlaces, relayout } = fixture([7, 4], 2);
  holdPlaces();
  const answer = read.getMockImplementation()!;
  let drawn = false;
  read.mockImplementation(async request => request.kind === 'rangeHighlights' && !drawn ? null as never : answer(request));
  search.open(false);
  await search.find('cat', { matchCase: false, matchWholeWord: false });
  expect(search.host.getSearchState()?.current).toBe(0);
  drawn = true;
  relayout();
  for (let turn = 0; turn < 40; turn++) await Promise.resolve();
  expect(search.host.getSearchState()?.current).toBe(1);
  search.close('cat', { matchCase: false, matchWholeWord: false });
  expect(submit).toHaveBeenLastCalledWith({ kind: 'select', payload: { selection: {
    anchor: { story: 'body', paraId: 'p', offset: 4, sticky: new Uint8Array([4]) }, focus: { story: 'body', paraId: 'p', offset: 7 },
  }, found: { text: 'cat', version: 'native-token' } } });
  search.dispose();
});

test('Find next asks the worker for the place of the words, letter by letter, and for the marks, and for nothing else', async () => {
  const { search, read, holdPlaces } = fixture([7, 4]);
  holdPlaces();
  search.open(false);
  await search.find('cat', { matchCase: false, matchWholeWord: false });
  read.mockClear();
  search.host.searchNext();
  for (let turn = 0; turn < 40; turn++) await Promise.resolve();
  expect(read.mock.calls.map(([request]) => request.kind).sort()).toEqual(['rangeHighlights', 'stickyAnchors']);
  const at = { story: 'body', paraId: 'p', offset: 4 };
  expect(read.mock.calls.find(([request]) => request.kind === 'stickyAnchors')![0]).toMatchObject({ locs: [at, at], words: [null, 'cat'] });
  search.dispose();
});

test.each([['a page number in a link', 'ca\uFFFC'], ['a page number of more digits', 'c\uFFFC'], ['a letter somebody deleted', 'ct'], ['nothing that is known', undefined]])('closing find sends the numbers alone where the line holds %s', async (_name, line) => {
  const { search, submit, read, holdPlaces } = fixture([4]);
  holdPlaces(line);
  const answer = read.getMockImplementation()!;
  if (line === undefined) read.mockImplementation(async request => { if (request.kind === 'stickyAnchors') throw new Error('Out of the line'); return answer(request); });
  search.open(false);
  await search.find('cat', { matchCase: false, matchWholeWord: false });
  search.close('cat', { matchCase: false, matchWholeWord: false });
  expect(submit).toHaveBeenLastCalledWith({ kind: 'select', payload: { selection: {
    anchor: { story: 'body', paraId: 'p', offset: 4 }, focus: { story: 'body', paraId: 'p', offset: 7 },
  } } });
  search.dispose();
});

test.each([
  ['editing the query', 'dog', false, false],
  ['clearing the query', '', false, false],
  ['toggling Match case', 'cat', true, false],
  ['toggling Whole words', 'cat', false, true],
] as const)('closing find after %s before the next search does not select the old match', async (_, query, matchCase, matchWholeWord) => {
  const { search, submit } = fixture();
  search.open(false);
  await search.find('cat', { matchCase: false, matchWholeWord: false });
  search.close(query, { matchCase, matchWholeWord });
  expect(submit).not.toHaveBeenCalled();
  expect(search.getSnapshot()).toMatchObject({ isOpen: false, result: null, highlights: [] });
  expect(search.host.getSearchState()).toBeNull();
  search.dispose();
});

test('closing find after the document version changes does not select the old match', async () => {
  const { search, submit, change } = fixture();
  search.open(false);
  await search.find('cat', { matchCase: false, matchWholeWord: false });
  change(false);
  search.close('cat', { matchCase: false, matchWholeWord: false });
  expect(submit).not.toHaveBeenCalled();
  expect(search.getSnapshot()).toMatchObject({ isOpen: false, result: null, highlights: [] });
  search.dispose();
});

test('dialog find and navigation reveal matches on later pages without selecting', async () => {
  const { search, submit, reveal } = fixture([0, 4, 8]);
  search.open(false);
  await search.find('cat', { matchCase: false, matchWholeWord: false });
  const expectCurrent = async (pageIndex: number) => {
    await new Promise<void>(resolve => setImmediate(resolve));
    const target = { x: 14, y: 25 + pageIndex * 1000, width: 30, height: 12, current: true };
    expect(search.getSnapshot().highlights.filter(rect => rect.current)).toEqual([target]);
    expect(reveal).toHaveBeenLastCalledWith(target);
    expect(submit).not.toHaveBeenCalled();
  };
  await expectCurrent(0);
  search.host.searchNext();
  await expectCurrent(1);
  search.host.searchNext();
  await expectCurrent(2);
  search.host.searchNext();
  await expectCurrent(0);
  search.host.searchPrevious();
  await expectCurrent(2);
  search.host.searchPrevious();
  await expectCurrent(1);
  search.host.searchGoTo(2);
  await expectCurrent(2);
  search.host.searchGoTo(1);
  await expectCurrent(1);
  search.dispose();
});

test('closing find without matches leaves the worker selection unchanged', async () => {
  const { search, submit } = fixture([]);
  search.open(false);
  await search.find('cat', { matchCase: false, matchWholeWord: false });
  search.close('cat', { matchCase: false, matchWholeWord: false });
  expect(submit).not.toHaveBeenCalled();
  search.dispose();
});

test('replacement uses native document token and accepted targets rather than native highlight offsets', async () => {
  const { search, replaceAll, replaceMatches, accepted } = fixture();
  await search.host.search('cat', { caseSensitive: true });
  expect(await replaceAll('dog')).toBe(1);
  expect(replaceMatches).toHaveBeenCalledWith({ targets: [accepted], text: 'dog', expectVersion: 'native-token' });
  search.dispose();
});

test.each([
  ['closing', false],
  ['closing', true],
  ['clearing', false],
  ['clearing', true],
] as const)('%s find while replacement is pending does not restore search after acknowledgement (all: %s)', async (action, all) => {
  const { search, replaceAll, replaceMatches, read, reveal } = fixture();
  search.open(true);
  await search.find('cat', { matchCase: false, matchWholeWord: false });
  const started = deferred<void>();
  const acknowledgement = deferred<number | null>();
  replaceMatches.mockImplementation(() => { started.resolve(); return acknowledgement.promise; });
  const replacement = all ? replaceAll('dog') : search.replace('dog');
  await started.promise;
  if (action === 'closing') search.close('cat', { matchCase: false, matchWholeWord: false });
  else search.host.clearSearch();
  expect(replaceMatches).toHaveBeenCalledTimes(1);
  expect(search.getSnapshot()).toMatchObject({ result: null, highlights: [] });
  const published = mock(() => {});
  const hostPublished = mock(() => {});
  search.subscribe(published);
  search.host.onSearchChange(hostPublished);
  const reads = read.mock.calls.length;
  const reveals = reveal.mock.calls.length;
  acknowledgement.resolve(1);
  expect(await replacement).toBe(1);
  expect(replaceMatches).toHaveBeenCalledTimes(1);
  expect(read).toHaveBeenCalledTimes(reads);
  expect(reveal).toHaveBeenCalledTimes(reveals);
  expect(published).not.toHaveBeenCalled();
  expect(hostPublished).not.toHaveBeenCalled();
  expect(search.getSnapshot()).toMatchObject({ result: null, highlights: [] });
  expect(search.host.getSearchState()).toBeNull();
  if (action === 'closing') expect(search.getSnapshot().isOpen).toBe(false);
  search.dispose();
});

test('dialog find after a pending replacement resolves does not restore a closed search', async () => {
  const { search, replaceMatches, read, reveal } = fixture();
  const options = { matchCase: false, matchWholeWord: false };
  search.open(true);
  await search.find('cat', options);
  const started = deferred<void>();
  const acknowledgement = deferred<number | null>();
  replaceMatches.mockImplementation(() => { started.resolve(); return acknowledgement.promise; });
  const replacement = search.replace('dog');
  await started.promise;
  search.close('cat', options);
  const closed = search.getSnapshot();
  const published = mock(() => {});
  const hostPublished = mock(() => {});
  search.subscribe(published);
  search.host.onSearchChange(hostPublished);
  const reads = read.mock.calls.length;
  const reveals = reveal.mock.calls.length;
  acknowledgement.resolve(1);
  expect(await replacement).toBe(1);
  expect(await search.find('cat', options)).toMatchObject({ total: 0, current: -1 });
  expect(search.getSnapshot()).toBe(closed);
  expect(search.getSnapshot()).toMatchObject({ isOpen: false, result: null, highlights: [] });
  expect(search.host.getSearchState()).toBeNull();
  expect(published).not.toHaveBeenCalled();
  expect(hostPublished).not.toHaveBeenCalled();
  expect(read).toHaveBeenCalledTimes(reads);
  expect(reveal).toHaveBeenCalledTimes(reveals);
  expect(replaceMatches).toHaveBeenCalledTimes(1);
  search.dispose();
});

test.each([false, true])('replacement refreshes an open search and preserves navigation and settled close (all: %s)', async all => {
  const { search, replaceAll, submit, replaceMatches, read, reveal } = fixture();
  search.open(true);
  await search.find('cat', { matchCase: false, matchWholeWord: false });
  const started = deferred<void>();
  const acknowledgement = deferred<number | null>();
  replaceMatches.mockImplementationOnce(() => { started.resolve(); return acknowledgement.promise; });
  const searches = read.mock.calls.filter(([request]) => request.kind === 'searchText').length;
  const reveals = reveal.mock.calls.length;
  const replacement = all ? replaceAll('dog') : search.replace('dog');
  await started.promise;
  acknowledgement.resolve(1);
  expect(await replacement).toBe(1);
  expect(read.mock.calls.filter(([request]) => request.kind === 'searchText')).toHaveLength(searches + (all ? 2 : 1));
  expect(reveal).toHaveBeenCalledTimes(reveals + (all ? 2 : 1));
  expect(search.getSnapshot()).toMatchObject({ isOpen: true, result: { totalCount: 1 } });
  expect(search.getSnapshot().highlights).toHaveLength(1);
  expect(search.host.searchNext()).toMatchObject({ total: 1, current: 0 });
  search.close('cat', { matchCase: false, matchWholeWord: false });
  expect(submit).toHaveBeenCalledTimes(1);
  expect(submit).toHaveBeenLastCalledWith({ kind: 'select', payload: { selection: {
    anchor: { story: 'body', paraId: 'p', offset: 7 }, focus: { story: 'body', paraId: 'p', offset: 10 },
  } } });
  expect(search.getSnapshot()).toMatchObject({ isOpen: false, result: null, highlights: [] });
  search.dispose();
});

test('a replacement meant for an older document is not made, and the search refreshes', async () => {
  const { search, replaceMatches, read } = fixture();
  await search.host.search('cat', { caseSensitive: true });
  replaceMatches.mockImplementation(async () => null);
  const before = read.mock.calls.length;
  expect(await search.replace('dog')).toBe(0);
  expect(replaceMatches).toHaveBeenCalledTimes(1);
  expect(read.mock.calls.length).toBeGreaterThan(before);
  search.dispose();
});

test('navigation reveals a never-built match using retained page position spans', async () => {
  const { search, read, reveal } = fixture();
  const original = read.getMockImplementation()!;
  read.mockImplementation(async (request) => request.kind === 'rangeHighlights'
    ? { version: 'native-token', frameEpoch: 1, layoutRevision: 1, rects: [[]], unbuiltPages: [0] } as never
    : original(request));
  expect(await search.host.search('cat')).toMatchObject({ total: 1 });
  expect(reveal).toHaveBeenCalled();
  search.dispose();
});

test('changed documents immediately discard old highlight rectangles', async () => {
  const { search, change } = fixture();
  await search.host.search('cat');
  expect(search.getSnapshot().highlights).toHaveLength(1);
  change();
  expect(search.getSnapshot().highlights).toEqual([]);
  await new Promise<void>(resolve => setImmediate(resolve));
  search.dispose();
});

test('a mismatch between native and accepted matches refuses replacement', async () => {
  const { search, replaceAll, replaceMatches, read } = fixture();
  await search.host.search('cat', { caseSensitive: true });
  const original = read.getMockImplementation()!;
  read.mockImplementation(async request => request.kind === 'readParagraphs'
    ? { ok: true, version: 'native-token', paragraphs: [{ story: 'body', paraId: 'p', text: 'cat cat' }] } as never
    : original(request));
  expect(await replaceAll('dog')).toBe(0);
  expect(replaceMatches).not.toHaveBeenCalled();
  search.dispose();
});

test('highlight frame mismatch leaves the overlay empty', async () => {
  const { search, read } = fixture();
  const original = read.getMockImplementation()!;
  read.mockImplementation(async request => request.kind === 'rangeHighlights'
    ? { ...await original(request), frameEpoch: 2 } as never : original(request));
  await search.host.search('cat');
  expect(search.getSnapshot().highlights).toEqual([]);
  search.dispose();
});

test('replacing many matches reads the text once, whatever their number', async () => {
  const many = fixture(Array.from({ length: 300 }, (_, at) => at * 4), 1, 'cat '.repeat(300));
  await many.search.host.search('cat');
  const before = many.read.mock.calls.length;
  expect(await many.replaceAll('dog')).toBe(300);
  const reads = many.read.mock.calls.slice(before).map(([request]) => request.kind);
  expect(reads.filter((kind) => kind === 'readParagraphs')).toHaveLength(3);
  expect(reads).not.toContain('findText');
  const { targets } = many.replaceMatches.mock.calls[0]![0] as { targets: { start: { offset: number } }[] };
  expect(targets.map(({ start }) => start.offset)).toEqual(Array.from({ length: 300 }, (_, at) => at * 4));
});

test('matches in deleted text stay out of a replacement', async () => {
  const { search, replaceAll, replaceMatches } = fixture([0, 4, 8], 1, 'cat cat');
  await search.host.search('cat');
  expect(await replaceAll('dog')).toBe(2);
  expect(replaceMatches).toHaveBeenCalledTimes(1);
  await search.host.search('cat');
  expect(await search.replace('dog')).toBe(0);
  expect(replaceMatches).toHaveBeenCalledTimes(1);
});

test('all matches are looked for again while others change the document', async () => {
  const { search, replaceAll, replaceMatches, read, change } = fixture();
  await search.host.search('cat');
  const searches = () => read.mock.calls.filter(([request]) => request.kind === 'searchText').length;
  const before = searches();
  replaceMatches.mockImplementationOnce(async () => null).mockImplementationOnce(async () => null);
  expect(await replaceAll('dog')).toBe(1);
  expect([replaceMatches.mock.calls.length, searches() - before]).toEqual([3, 4]);
  const original = read.getMockImplementation()!;
  let moved = false;
  read.mockImplementation(async (request) => {
    if (request.kind === 'readParagraphs' && !moved) { moved = true; change(); throw new Error('Worker read was superseded'); }
    return original(request);
  });
  expect(await replaceAll('dog')).toBe(1);
  expect(replaceMatches).toHaveBeenCalledTimes(4);
  replaceMatches.mockImplementation(async () => null);
  expect(await replaceAll('dog')).toBe(0);
  expect(replaceMatches).toHaveBeenCalledTimes(9);
});

test.each(['closed', 'cleared', 'followed by another search', 'followed by another search and then by the same'])('a replacement of all matches ends when its search is %s', async (how) => {
  const { search, replaceAll, replaceMatches, read } = fixture();
  const options = { matchCase: false, matchWholeWord: false };
  search.open(true);
  const original = read.getMockImplementation()!;
  for (const held of ['searchText', 'readParagraphs']) {
    const reached = deferred<void>();
    const go = deferred<void>();
    let waits = held === 'searchText' ? 1 : 2;
    read.mockImplementation(async (request) => {
      if (request.kind === held && --waits === 0) { reached.resolve(); await go.promise; }
      return original(request);
    });
    const replacement = replaceAll('dog');
    await reached.promise;
    if (how === 'closed') search.close('cat', options);
    else if (how === 'cleared') search.host.clearSearch();
    else {
      void search.find('xx', options).catch(() => {});
      if (how.endsWith('the same')) void search.find('cat', options).catch(() => {});
    }
    go.resolve();
    expect(await replacement).toBe(0);
    search.open(true);
    read.mockImplementation(original);
  }
  expect(replaceMatches).not.toHaveBeenCalled();
});

test('a line joined with the next one does not keep the other matches from being replaced', async () => {
  const { search, replaceAll, replaceMatches, read, accepted } = fixture([7, 0]);
  const original = read.getMockImplementation()!;
  read.mockImplementation(async (request) => {
    const { paraIds } = (request as { request?: { paraIds?: string[] } }).request ?? {};
    if (request.kind === 'readParagraphs' && paraIds?.length) return { ok: false, version: 'native-token', failure: { code: 'missing-target' } } as never;
    const result = await original(request) as { matches?: { paraId: string }[] };
    if (request.kind === 'searchText') result.matches![1]!.paraId = 'joined';
    return result as never;
  });
  await search.host.search('cat');
  expect(await replaceAll('dog')).toBe(1);
  expect(replaceMatches.mock.calls[0]![0].targets).toEqual([accepted]);
});

test('the same search again does not end a replacement of all matches', async () => {
  const { search, replaceAll, replaceMatches, read } = fixture();
  const options = { matchCase: false, matchWholeWord: false };
  search.open(true);
  await search.find('cat', options);
  const original = read.getMockImplementation()!;
  const reached = deferred<void>();
  const go = deferred<void>();
  read.mockImplementation(async (request) => {
    if (request.kind === 'searchText') { reached.resolve(); await go.promise; }
    return original(request);
  });
  const replacement = replaceAll('dog');
  await reached.promise;
  void search.find('cat', { ...options }).catch(() => {});
  go.resolve();
  expect(await replacement).toBe(1);
  expect(replaceMatches).toHaveBeenCalledTimes(1);
});

test('Replace All pressed before one replacement has answered leaves both, also when the dialog searches again', async () => {
  const { search, replaceAll, replaceMatches, read } = fixture();
  const options = { matchCase: false, matchWholeWord: false };
  search.open(true);
  await search.find('cat', options);
  const answer = deferred<number | null>();
  const sent = deferred<void>();
  const searchedAgain = deferred<void>();
  replaceMatches.mockImplementationOnce(() => { sent.resolve(); return answer.promise; });
  const one = search.replace('dog').then((count) => { void search.find('cat', { ...options }).catch(() => {}); return count; });
  await sent.promise;
  const original = read.getMockImplementation()!;
  read.mockImplementation(async (request) => {
    if (request.kind === 'searchText') await searchedAgain.promise;
    return original(request);
  });
  const all = replaceAll('dog');
  answer.resolve(1);
  expect(await one).toBe(1);
  searchedAgain.resolve();
  expect(await all).toBe(1);
  expect(replaceMatches).toHaveBeenCalledTimes(2);
});

test('a listener that searches for other words when Replace All starts keeps them from being replaced', async () => {
  const { search, replaceAll, replaceMatches } = fixture([7], 1, 'xx cat fox');
  search.open(true);
  let other: Promise<unknown> | undefined;
  const stop = search.host.onSearchChange(() => { stop(); other = search.host.search('fox'); });
  expect(await replaceAll('dog')).toBe(0);
  expect(await other).toMatchObject({ query: 'fox', total: 1 });
  expect(replaceMatches).not.toHaveBeenCalled();
});

test('Replace All pressed twice while the first search waits replaces once', async () => {
  const { search, replaceAll, replaceMatches, read } = fixture();
  search.open(true);
  const original = read.getMockImplementation()!;
  const shown = deferred<void>();
  let turn: Promise<unknown> = Promise.resolve();
  read.mockImplementation((request) => {
    if (request.kind === 'rangeHighlights') shown.resolve();
    const answer = turn.then(() => new Promise((resolve) => setTimeout(resolve))).then(() => original(request));
    turn = answer;
    return answer;
  });
  const first = replaceAll('dog');
  await shown.promise;
  const second = replaceAll('dog');
  expect([await first, await second]).toEqual([0, 1]);
  expect(replaceMatches).toHaveBeenCalledTimes(1);
});

/** A line of its own and one in a suggested table row, whose text is not given out; `row` is that text. */
function besideClosedRow(row = 'a cat b', code = 'unsupported') {
  const made = fixture([0], 1, 'cat'), original = made.read.getMockImplementation()!, at = row.indexOf('cat');
  const place = (offset: number) => ({ paraId: 'q', offset });
  made.read.mockImplementation(async (request) => {
    if (request.kind === 'searchText') return { matches: [{ story: 'body', paraId: 'p', start: 0, text: 'cat', displayFrom: 1, displayTo: 4 },
      { story: 'row', paraId: 'q', start: at, text: 'cat', displayFrom: 9 + at, displayTo: 12 + at }], carried: 0 } as never;
    if (request.kind === 'selectionText') {
      const { anchor, head } = request as unknown as { anchor: number; head: number };
      const [from, to] = [anchor - 9, head - 9], outside = from < 0 || to > row.length;
      return { text: outside ? '\n' : row.slice(from, to), range: outside ? null : { story: 'row', start: place(from), end: place(to), view: 'accepted' } } as never;
    }
    const { story } = (request as unknown as { request?: { story?: string } }).request ?? {};
    return request.kind === 'readParagraphs' && story === 'row' ? { ok: false, version: 'native-token', failure: { code } } as never : original(request);
  });
  return made;
}

test('a match in a suggested table row is replaced with the others', async () => {
  const { search, replaceAll, replaceMatches } = besideClosedRow();
  search.open(true);
  expect((await search.find('cat', { matchCase: false, matchWholeWord: false })).total).toBe(2);
  expect(await replaceAll('dog')).toBe(2);
  expect(replaceMatches.mock.calls[0]![0].targets).toEqual([
    { story: 'row', start: { paraId: 'q', offset: 2 }, end: { paraId: 'q', offset: 5 }, view: 'accepted' },
    { story: 'body', start: { paraId: 'p', offset: 0 }, end: { paraId: 'p', offset: 3 }, view: 'accepted' }]);
});

test('a match that hides deleted letters in a suggested table row stays, and the others are replaced', async () => {
  const { search, replaceAll, replaceMatches, read } = besideClosedRow();
  const original = read.getMockImplementation()!;
  read.mockImplementation(async (request) => request.kind === 'selectionText'
    ? { text: 'cat', range: { story: 'row', start: { paraId: 'q', offset: 2 }, end: { paraId: 'q', offset: 4 }, view: 'accepted' } } as never : original(request));
  search.open(true);
  await search.find('cat', { matchCase: false, matchWholeWord: false });
  expect(await replaceAll('dog')).toBe(1);
  expect(replaceMatches.mock.calls[0]![0].targets).toHaveLength(1);
});

test.each([['a cat b', 2], ['cat', 2], ['a cats', 1], ['tomcat', 1]])('whole words in a suggested table row that says %s', async (row, total) => {
  const { search } = besideClosedRow(row);
  search.open(true);
  expect((await search.find('cat', { matchCase: false, matchWholeWord: true })).total).toBe(total);
});

test.each(['stale-version', 'limit-exceeded'])('text refused with %s is no closed place', async (code) => {
  const { search, replaceAll, replaceMatches } = besideClosedRow('a cat b', code);
  search.open(true);
  await search.find('cat', { matchCase: false, matchWholeWord: false });
  await expect(replaceAll('dog')).rejects.toThrow('Search text is unavailable');
  expect(replaceMatches).not.toHaveBeenCalled();
});
