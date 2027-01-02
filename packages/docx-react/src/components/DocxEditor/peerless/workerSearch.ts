import { findAllMatches, type FindMatch, type FindOptions, type FindResult } from '@betteroffice/docx/utils/findReplace';
import type { DocxTextRange, YrsStoryRange, YrsStickyPosition } from '@betteroffice/docx/yrs';
import type { DocxHostSearch, DocxSearchState } from '../hooks/useHostSearch';
import type { createPeerlessShellController } from './shellController';
import type { DocxEchoRect } from '@betteroffice/docx/worker';

type Hit = { text: string; anchor?: YrsStickyPosition | null; spelled?: boolean; displayFrom: number; displayTo: number; range: YrsStoryRange; ordinal: number; match: FindMatch };
type Run = { query: string; options: FindOptions; token: string; version: number; session: string; hits: Hit[]; all: Hit[]; current: number; starting: boolean };

/** How often all matches are looked for again while others keep changing the document. */
const REPLACE_TRIES = 5;

const lineOf = ({ range }: Hit) => `${range.story}\n${range.start.paraId}`;

export function createWorkerSearch(controller: ReturnType<typeof createPeerlessShellController>, reveal: (rect: DocxEchoRect) => void) {
  let run: Run | null = null;
  let generation = 0;
  let pendingReplaces = 0;
  /** What was asked for last, and how often that changed; asking again for the same is no new search. */
  let last: Pick<Run, 'query' | 'options'> | null = null;
  let searches = 0;
  /** Each press of Replace or Replace All ends the one before it. */
  let presses = 0;
  let disposed = false;
  let state = { isOpen: false, replaceMode: false, initialSearchText: '', result: null as FindResult | null, highlights: [] as Array<DocxEchoRect & { current: boolean }> };
  const listeners = new Set<() => void>();
  const hostListeners = new Set<(state: DocxSearchState | null) => void>();
  const hostState = (): DocxSearchState | null => run ? { query: run.query, options: { caseSensitive: run.options.matchCase }, total: run.hits.length, current: run.current } : null;
  const publish = () => {
    state = { ...state, result: run ? { matches: run.hits.map(hit => hit.match), totalCount: run.hits.length, currentIndex: Math.max(0, run.current) } : null };
    listeners.forEach(listener => listener());
    hostListeners.forEach(listener => { try { listener(hostState()); } catch {} });
  };
  const clear = () => { generation++; searches++; last = null; run = null; state = { ...state, highlights: [] }; publish(); };
  const current = (candidate: Run) => {
    const view = controller.getSnapshot().view;
    return !disposed && run === candidate && view?.identity.session === candidate.session && view.version === candidate.version;
  };
  const select = (candidate: Run) => {
    const hit = candidate.hits[candidate.current];
    if (!state.isOpen || !hit || !current(candidate)) return;
    const anchor = { story: hit.range.story, ...hit.range.start }, focus = { story: hit.range.story, ...hit.range.end };
    void controller.submit({ kind: 'select', payload: hit.anchor && hit.spelled
      ? { selection: { anchor: { ...anchor, sticky: hit.anchor.encoded }, focus }, found: { text: hit.text, version: candidate.token } }
      : { selection: { anchor, focus } } }).catch(() => {});
  };
  /** The text of the lines with matches, and the stories whose text is not given out, as that of a suggested table row. */
  const paragraphs = async (candidate: Run) => {
    const groups = new Map<string, Set<string>>();
    for (const hit of candidate.all) {
      const ids = groups.get(hit.range.story) ?? new Set<string>();
      ids.add(hit.range.start.paraId); groups.set(hit.range.story, ids);
    }
    const text = new Map<string, string>(), closed = new Set<string>();
    for (const [story, ids] of groups) {
      const read = (paraIds?: string[]) => controller.readAt({ kind: 'readParagraphs', request: { story, paraIds, view: 'accepted' } }, candidate.token);
      let result = await read([...ids]);
      // A line that a tracked deletion joins with the next one is none of its own here.
      if (!result.ok) result = await read();
      if (!result.ok) {
        if (result.failure.code !== 'unsupported') throw new Error('Search text is unavailable');
        closed.add(story);
        continue;
      }
      for (const paragraph of result.paragraphs) if (ids.has(paragraph.paraId)) text.set(`${story}\n${paragraph.paraId}`, paragraph.text);
    }
    return { text, closed };
  };
  /** What a stretch of the page beside or at a match says and where that stands, or null where the line ends or hides something. */
  const stretch = async (candidate: Run, { range: { story, start: { paraId } } }: Hit, from: number, to: number) => {
    const read = await controller.readAt({ kind: 'selectionText', story: 'body', anchor: from, head: to, expectVersion: candidate.token }, candidate.token);
    const range = read?.range;
    return read && range && range.story === story && range.start.paraId === paraId && range.end.paraId === paraId &&
      range.end.offset - range.start.offset === read.text.length ? { text: read.text, range } : null;
  };
  const isWholeWord = async (candidate: Run, hit: Hit) => {
    const before = (await stretch(candidate, hit, hit.displayFrom - 1, hit.displayFrom))?.text ?? '';
    const after = (await stretch(candidate, hit, hit.displayTo, hit.displayTo + 1))?.text ?? '';
    return findAllMatches(before + hit.text + after, candidate.query, candidate.options).some(({ start }) => start === before.length);
  };
  /** Where `asked` stands in the text a replacement works on, which leaves out deleted text. */
  const places = async (candidate: Run, asked: readonly Hit[], all: boolean): Promise<DocxTextRange[]> => {
    const { text, closed } = await paragraphs(candidate);
    const lines = new Map<string, { found: number; asked: Hit[] }>();
    for (const hit of candidate.all) {
      const line = lines.get(lineOf(hit)) ?? { found: 0, asked: [] };
      line.found += 1; lines.set(lineOf(hit), line);
    }
    for (const hit of asked) lines.get(lineOf(hit))!.asked.push(hit);
    const inClosed: DocxTextRange[] = [];
    for (const hit of asked) {
      const read = closed.has(hit.range.story) ? await stretch(candidate, hit, hit.displayFrom, hit.displayTo) : null;
      if (read) inClosed.push(read.range);
    }
    return inClosed.concat([...lines].flatMap(([line, { found, asked }]) => {
      if (!asked.length) return [];
      const { story, start: { paraId } } = asked[0]!.range;
      const value = text.get(line) ?? '';
      const matches = findAllMatches(value, candidate.query, { ...candidate.options, matchWholeWord: false });
      const taken = matches.length === found ? asked.map(hit => matches[hit.ordinal]!)
        : all && matches.length < found ? findAllMatches(value, candidate.query, candidate.options) : [];
      return taken.map(({ start, end }): DocxTextRange => ({ story, start: { paraId, offset: start }, end: { paraId, offset: end }, view: 'accepted' }));
    }));
  };
  const highlights = async (candidate: Run, scroll: boolean) => {
    const geometry = controller.getSnapshot().view?.geometry;
    if (!geometry || !current(candidate)) return;
    const result = await controller.readAt({ kind: 'rangeHighlights', ranges: candidate.hits.map(hit => hit.range),
      expectVersion: candidate.token, expectFrameEpoch: geometry.frameEpoch, expectLayoutRevision: geometry.layoutRevision }, candidate.token);
    if (!current(candidate) || geometry !== controller.getSnapshot().view?.geometry || !result || result.version !== candidate.token ||
      result.frameEpoch !== geometry.frameEpoch || result.layoutRevision !== geometry.layoutRevision) return;
    if (candidate.starting) {
      const pageIndex = controller.ref.getCurrentPage() - 1;
      const first = candidate.hits.findIndex((hit, index) => result.rects[index]?.some(rect => rect.pageIndex >= pageIndex) ||
        geometry.pages.some(page => page.page.pageIndex >= pageIndex && page.displayPage?.positionSpan &&
          hit.displayFrom >= page.displayPage.positionSpan[0] && hit.displayFrom <= page.displayPage.positionSpan[1]));
      if (first >= 0) candidate.current = first;
      candidate.starting = false;
    }
    const rects = result.rects.flatMap((rects, index) => rects.flatMap(rect => {
      const page = geometry.pages.find(page => page.page.pageId === rect.pageId && page.page.pageIndex === rect.pageIndex);
      return page ? [{ x: page.bounds.x + rect.x, y: page.bounds.y + rect.y, width: rect.width, height: rect.height, current: index === candidate.current }] : [];
    }));
    state = { ...state, highlights: rects }; publish();
    const target = rects.find(rect => rect.current);
    if (scroll && target) reveal(target);
    else if (scroll) {
      const hit = candidate.hits[candidate.current];
      const pages = hit ? geometry.pages.filter(page => page.displayPage?.unbuilt && page.displayPage.positionSpan &&
        hit.displayFrom >= page.displayPage.positionSpan[0] && hit.displayFrom <= page.displayPage.positionSpan[1]) : [];
      if (pages.length && hit) {
        const low = Math.max(...pages.map(page => page.displayPage!.positionSpan![0]));
        const high = Math.min(...pages.map(page => page.displayPage!.positionSpan![1]));
        const share = high > low ? (hit.displayFrom - low) / (high - low + 1) : 1;
        const page = pages[Math.min(pages.length - 1, Math.floor(share * pages.length))]!;
        reveal({ x: page.bounds.x + (page.displayPage?.contentBounds?.x ?? 0), y: page.bounds.y + (page.displayPage?.contentBounds?.y ?? 0), width: 0, height: 0 });
      }
    }
  };
  /** Reads the place of the words shown, and whether the worker finds them there unit by unit, as it does when they have moved. */
  const remember = async (candidate: Run) => {
    const hit = candidate.hits[candidate.current];
    if (!hit || hit.anchor) return;
    const { story, start, end } = hit.range, at = { story, ...start };
    try {
      const [place, held] = await controller.readAt({ kind: 'stickyAnchors', locs: [at, at], words: [null, hit.text], version: candidate.token }, candidate.token);
      if (!current(candidate)) return;
      hit.anchor = place ?? null;
      hit.spelled = !!held && end.offset - start.offset === hit.text.length;
    } catch {}
  };
  const find = async (query: string, options: FindOptions, carry = false): Promise<DocxSearchState> => {
    const request = ++generation;
    const previous = run;
    const anchor = carry ? previous?.hits[previous.current]?.anchor : undefined;
    run = null; state = { ...state, highlights: [] }; publish();
    if (!query) return { query, options: { caseSensitive: options.matchCase }, total: 0, current: -1 };
    const token = await controller.ref.readParagraphs({ view: 'accepted', paraIds: [] });
    if (!token.ok) throw new Error('Search version is unavailable');
    const view = controller.getSnapshot().view;
    if (!view) throw new Error('Document was replaced');
    const result = await controller.readAt({ kind: 'searchText', query, caseSensitive: options.matchCase, carry: anchor }, token.version);
    if (request !== generation || disposed) throw new Error('Search was superseded');
    const counts = new Map<string, number>();
    const hits = result.matches.map((hit, index): Hit => {
      const key = `${hit.story}\n${hit.paraId}`;
      const ordinal = counts.get(key) ?? 0; counts.set(key, ordinal + 1);
      return { ordinal, text: hit.text, displayFrom: hit.displayFrom, displayTo: hit.displayTo, range: { story: hit.story, start: { paraId: hit.paraId, offset: hit.start }, end: { paraId: hit.paraId, offset: hit.start + query.length } },
        match: { paragraphIndex: index, contentIndex: 0, startOffset: hit.start, endOffset: hit.start + query.length, text: query } };
    });
    const candidate: Run = { query, options, token: token.version, version: view.version, session: view.identity.session, hits, all: hits, current: hits.length ? 0 : -1, starting: !carry };
    if (options.matchWholeWord) {
      const { text, closed } = await paragraphs(candidate), whole = new Set<Hit>();
      for (const hit of hits) if (closed.has(hit.range.story) && await isWholeWord(candidate, hit)) whole.add(hit);
      candidate.hits = hits.filter(hit => {
        if (closed.has(hit.range.story)) return whole.has(hit);
        const value = text.get(lineOf(hit)) ?? '';
        const plain = findAllMatches(value, query, { ...options, matchWholeWord: false });
        const native = hits.filter(other => other.range.story === hit.range.story && other.range.start.paraId === hit.range.start.paraId);
        const at = plain[hit.ordinal];
        return plain.length === native.length && at && findAllMatches(value, query, options).some(word => word.start === at.start && word.end === at.end);
      });
    }
    if (request !== generation || disposed) throw new Error('Search was superseded');
    const old = carry ? previous?.hits[previous.current] : undefined;
    const carried = old ? candidate.hits.findIndex(hit => hit.range.story === old.range.story && hit.range.start.paraId === old.range.start.paraId && hit.range.start.offset >= old.range.start.offset) : -1;
    const anchored = anchor && result.carried >= 0 ? candidate.hits.indexOf(candidate.all[result.carried]!) : -1;
    candidate.current = candidate.hits.length ? Math.max(0, anchored >= 0 ? anchored : carried) : -1;
    run = candidate; publish();
    await highlights(candidate, true);
    await remember(candidate);
    if (request !== generation || disposed) throw new Error('Search was superseded');
    return hostState()!;
  };
  const note = (query: string, options: FindOptions) => {
    if (last?.query !== query || last.options.matchCase !== options.matchCase || last.options.matchWholeWord !== options.matchWholeWord) searches++;
    last = { query, options };
  };
  const ask = (query: string, options: FindOptions) => { note(query, options); return find(query, options); };
  /** Whether this press is still wanted later: followed by no other one, its search not closed, cleared or followed by another one. */
  const pressed = () => {
    const press = ++presses, since = searches;
    return () => !disposed && presses === press && searches === since;
  };
  /** Null when the matches found are no longer those of the document. */
  const replaceOnce = async (text: string, all: boolean, wanted: () => boolean): Promise<number | null> => {
    const candidate = run;
    if (controller.environment().readOnly || controller.environment().mode === 'viewing') return 0;
    if (!candidate) return null;
    const request = generation;
    pendingReplaces++;
    try {
      await controller.ref.flushPendingInput();
      if (!wanted() || !current(candidate)) return null;
      const asked = all ? candidate.hits : candidate.hits.slice(candidate.current, candidate.current + 1);
      const targets = await places(candidate, asked, all).catch(error => { if (current(candidate)) throw error; return null; });
      if (!targets || !wanted() || !current(candidate)) return null;
      if (!targets.length) return 0;
      const replaced = await controller.replaceMatches({ targets, text, expectVersion: candidate.token });
      if (replaced !== null && request === generation && !disposed) await find(candidate.query, candidate.options, true);
      return replaced;
    } finally {
      pendingReplaces--;
    }
  };
  const goTo = (index: number) => {
    if (!run?.hits.length || !Number.isInteger(index)) return hostState();
    run.current = ((index % run.hits.length) + run.hits.length) % run.hits.length;
    state = { ...state, highlights: [] }; publish();
    void remember(run);
    void highlights(run, true).catch(() => {});
    return hostState();
  };
  const host: DocxHostSearch = {
    search: (query, options) => ask(query, { matchCase: options?.caseSensitive ?? false, matchWholeWord: false }),
    searchNext: () => goTo((run?.current ?? -1) + 1), searchPrevious: () => goTo((run?.current ?? 0) - 1), searchGoTo: goTo,
    clearSearch: clear, getSearchState: hostState,
    onSearchChange(listener) { hostListeners.add(listener); return () => hostListeners.delete(listener); },
  };
  let geometry = controller.getSnapshot().view?.geometry;
  let session = controller.getSnapshot().view?.identity.session;
  const unsubscribe = controller.subscribe(() => {
    const { view } = controller.getSnapshot();
    if (view?.identity.session !== session) { session = view?.identity.session; state = { ...state, initialSearchText: '' }; }
    if (!run) return;
    if (!view || view.identity.session !== run.session) return clear();
    if (view.version !== run.version) {
      const previous = run;
      void find(previous.query, previous.options, true).catch(() => {});
    } else if (view.geometry !== geometry) {
      geometry = view.geometry; state = { ...state, highlights: [] }; publish();
      const shown = run;
      void highlights(shown, false).then(() => remember(shown)).catch(() => {});
    }
  });
  return {
    host, getSnapshot: () => state,
    async find(query: string, options: FindOptions): Promise<DocxSearchState> {
      if (!state.isOpen) return { query, options: { caseSensitive: options.matchCase }, total: 0, current: -1 };
      return ask(query, options);
    },
    subscribe(listener: () => void) { listeners.add(listener); return () => listeners.delete(listener); },
    open(replaceMode: boolean, selectedText?: string) {
      if (disposed) return;
      state = { ...state, isOpen: true, replaceMode, initialSearchText: selectedText ?? state.initialSearchText };
      publish();
    },
    close(query: string, options: FindOptions) {
      if (!pendingReplaces && run && run.query === query && run.options.matchCase === options.matchCase && run.options.matchWholeWord === options.matchWholeWord) select(run);
      state = { ...state, isOpen: false }; clear();
    },
    /** Replaces the current match; resolves how many were replaced. */
    async replace(text: string): Promise<number> {
      const found = run;
      if (!found) return 0;
      const wanted = pressed();
      const replaced = await replaceOnce(text, false, wanted);
      if (replaced === null && wanted()) await find(found.query, found.options, true).catch(() => {});
      return replaced ?? 0;
    },
    /** Looks for all matches and replaces them; resolves how many were replaced. */
    async replaceAll(query: string, options: FindOptions, text: string): Promise<number> {
      if (!query) return 0;
      note(query, options);
      // A listener may search for other words as soon as this search starts.
      const wanted = pressed();
      await find(query, options).catch(() => {});
      for (let tries = REPLACE_TRIES; tries > 0 && wanted(); tries -= 1) {
        const replaced = await replaceOnce(text, true, wanted);
        if (replaced !== null) return replaced;
        if (wanted()) await find(query, options, true).catch(() => {});
      }
      return 0;
    },
    dispose() { disposed = true; generation++; unsubscribe(); listeners.clear(); hostListeners.clear(); },
  };
}
