import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, jest, mock, spyOn, test } from 'bun:test';
import { useRef } from 'react';
import { createPeerlessShellController, WorkerReadSupersededError } from './shellController';
import { createPeerlessViewStore, type PeerlessFrameGeometry, type PeerlessViewSnapshot } from './viewStore';
import { useWorkerNavigation } from './useWorkerNavigation';
import { createWorkerPluginGeometry } from './workerPluginGeometry';
import { createInputAdmission } from './inputAdmission';
import { ResidentEngineWorkerClient, type DocxTextRange, type YrsLoc } from '@betteroffice/docx/yrs';
import * as displayQueries from '@betteroffice/docx/layout/render';
import type { PeerlessEditSessionBinding } from '../hooks/usePeerlessEditSession';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render, waitFor } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => {
  await act(async () => { await new Promise<void>((resolve) => setImmediate(resolve)); });
  if (ownsDom) await GlobalRegistrator.unregister();
});

test('worker bookmark target selects and scrolls', async () => {
  const identity = { session: 'bookmark', incarnation: 1, epoch: 1 };
  const loc = { story: 'body:t0:r0c0', paraId: 'target', offset: 1 };
  const viewStore = createPeerlessViewStore({ identity, version: 0, throughSeq: 0, presentedThroughSeq: 0,
    workerSelection: null, anchors: null, editState: undefined, geometry: { identity, frameEpoch: 1, layoutRevision: 1,
      coversThroughSeq: 0, caret: { x: 10, y: 1200, width: 1, height: 14 }, selectionRects: [], pages: [] } });
  const submit = mock(() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'applied' }), presented: Promise.resolve('presented') } }));
  const binding = { viewStore, admission: {}, session: { flush: async () => {} }, commands: { submit } } as unknown as PeerlessEditSessionBinding;
  const read = mock(async () => ({ status: 'ok', version: 'native', value: { loc, position: 50 } }));
  const controller = createPeerlessShellController({ zoom: 1, focus() {}, read: read as never });
  controller.attach(binding);
  let navigation!: ReturnType<typeof useWorkerNavigation>;
  function Harness() {
    const scroller = useRef<HTMLDivElement>(null);
    const host = useRef<HTMLDivElement>(null);
    navigation = useWorkerNavigation(controller, () => binding, scroller, host, 1, {});
    return <div ref={scroller} data-testid="scroll"><div ref={host} /></div>;
  }
  try {
    const view = render(<Harness />);
    await act(async () => { expect(await navigation.scrollToBookmark('target')).toBe(true); });
    expect(read).toHaveBeenCalledWith({ kind: 'bookmarkTarget', story: 'body', name: 'target' });
    expect(submit).toHaveBeenCalledWith({ kind: 'select', payload: { selection: { anchor: loc, focus: loc } } }, { source: 'selection', fence: true });
    expect(view.getByTestId('scroll').scrollTop).toBe(1176);
    read.mockImplementation(async () => ({ status: 'ok', version: 'native', value: null } as never));
    await act(async () => { expect(await navigation.scrollToBookmark('missing')).toBe(false); });
    expect(submit).toHaveBeenCalledTimes(1);
  } finally { cleanup(); controller.dispose(); viewStore.dispose(); }
});

test('worker paragraph flash keeps two same-page column fragments separate', async () => {
  const identity = { session: 'columns', incarnation: 1, epoch: 1 };
  const loc = { story: 'body', paraId: 'target', offset: 0 };
  const first = { pageIndex: 0, x: 10, y: 30, width: 80, height: 14 };
  const second = { ...first, x: 120 };
  const rangeRects = mock((_from: number, _to: number) => [first, second]);
  const engine = spyOn(displayQueries, 'loadRustDisplayListQueryEngine').mockResolvedValue(
    {} as Awaited<ReturnType<typeof displayQueries.loadRustDisplayListQueryEngine>>);
  const queries = spyOn(displayQueries, 'createDisplayListQueries').mockReturnValue({
    paragraphRects: () => [{ ...first, width: 190, from: 50, to: 70, paraId: loc.paraId }],
    rangeRects, dispose() {},
  } as unknown as displayQueries.DisplayListQueries);
  const viewStore = createPeerlessViewStore({ identity, version: 0, throughSeq: 0, presentedThroughSeq: 0,
    workerSelection: null, anchors: null, editState: undefined, geometry: { identity, frameEpoch: 1, layoutRevision: 1,
      coversThroughSeq: 0, caret: { x: 20, y: 50, width: 1, height: 14 }, selectionRects: [], pages: [{
        page: { pageId: '1', pageIndex: 0 }, bounds: { x: 10, y: 20, width: 220, height: 100 },
        transform: [1, 0, 0, 1, 0, 0], displayPage: { pageIndex: 0, width: 220, height: 100, primitives: [] },
      }] } });
  const submit = mock(() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'applied' }), presented: Promise.resolve('presented') } }));
  const binding = { viewStore, admission: {}, session: { flush: async () => {} }, commands: { submit } } as unknown as PeerlessEditSessionBinding;
  const read = mock(async () => ({ status: 'ok', version: 'native', value: { loc, position: 50 } }));
  const controller = createPeerlessShellController({ zoom: 1, focus() {},
    read: read as unknown as ResidentEngineWorkerClient['documentRead'] });
  controller.attach(binding);
  let navigation!: ReturnType<typeof useWorkerNavigation>;
  function Harness() {
    const scroller = useRef<HTMLDivElement>(null);
    const host = useRef<HTMLDivElement>(null);
    navigation = useWorkerNavigation(controller, () => binding, scroller, host, 1, {});
    return <div ref={scroller}><div ref={host} /></div>;
  }
  try {
    render(<Harness />);
    await act(async () => { expect(await navigation.scrollToParagraph(loc.paraId, { highlight: {} })).toBe(true); });
    expect(navigation.paragraphFlash?.rects).toEqual([
      { x: 20, y: 50, width: 80, height: 14 },
      { x: 130, y: 50, width: 80, height: 14 },
    ]);
    expect(rangeRects).toHaveBeenCalledWith(50, 70);
  } finally { cleanup(); controller.dispose(); viewStore.dispose(); queries.mockRestore(); engine.mockRestore(); }
});

type ParagraphReadRequest = { kind: string; story?: string; paraId?: string };

const firstChild = { story: 'body:sdt0', paraId: 'target', offset: 0 };
const bodyLookup = { kind: 'navigationTarget', story: 'body', paraId: 'target' };
const identityLookup = { kind: 'paragraphIdentities' };
const childLookup = { ...bodyLookup, story: firstChild.story };
const paragraphFallback = {
  navigationTarget: 'missing-target',
  paragraphIdentities: { paragraphs: [
    { session: null, ooxmlParaId: 'target' }, { session: firstChild }, { session: { story: 'body:t0:r0c0', paraId: 'target' } },
  ] },
  childNavigationTarget: { loc: firstChild, position: 50 },
};

function paragraphNavigation(values: Record<string, unknown> = paragraphFallback) {
  const identity = { session: 'paragraph', incarnation: 1, epoch: 1 };
  const viewStore = createPeerlessViewStore({ identity, version: 0, throughSeq: 0, presentedThroughSeq: 0,
    workerSelection: null, anchors: null, editState: undefined, geometry: { identity, documentVersion: 'native', frameEpoch: 1,
      layoutRevision: 1, coversThroughSeq: 0, caret: { x: 10, y: 430, width: 1, height: 14 }, selectionRects: [],
      pages: [0, 1, 2].map(pageIndex => ({ page: { pageId: String(pageIndex), pageIndex },
        bounds: { x: 10, y: 200 * pageIndex, width: 200, height: 180 }, transform: [1, 0, 0, 1, 10, 200 * pageIndex],
      })),
    } });
  const submit = mock(() => ({ status: 'submitted', ticket: {
    ack: Promise.resolve({ status: 'applied' }), presented: Promise.resolve('presented'),
  } }));
  const respond = async ({ kind, story, paraId }: ParagraphReadRequest) => {
    let value = values[kind] ?? null;
    if (kind === 'navigationTarget') {
      if (paraId !== 'target') value = 'missing-target';
      else if (story !== 'body') value = values.childNavigationTarget ?? 'missing-target';
    }
    return { status: 'ok' as const, version: 'native', value };
  };
  const read = mock(respond);
  const readAt = mock((...[request]: [ParagraphReadRequest, string]) => respond(request));
  const binding = { viewStore, admission: {}, session: { flush: async () => {} }, commands: { submit } } as unknown as PeerlessEditSessionBinding;
  const controller = createPeerlessShellController({ zoom: 1, focus() {}, read: read as never, readAt: readAt as never });
  controller.attach(binding);
  let navigation!: ReturnType<typeof useWorkerNavigation>;
  function Harness() {
    const scroller = useRef<HTMLDivElement>(null);
    const host = useRef<HTMLDivElement>(null);
    navigation = useWorkerNavigation(controller, () => binding, scroller, host, 1, {});
    return <div ref={scroller} data-testid="scroll"><div ref={host} /></div>;
  }
  const view = render(<Harness />);
  return { controller, viewStore, respond, read, readAt, submit, scroller: view.getByTestId('scroll'),
    navigation: () => navigation,
    scroll: (...args: Parameters<typeof navigation.scrollToParagraph>) => navigation.scrollToParagraph(...args),
    flash: () => navigation.paragraphFlash,
    dispose() { view.unmount(); controller.dispose(); viewStore.dispose(); },
  };
}

test('worker paragraph lookup selects the unique body occurrence before checking other stories', async () => {
  const body = { story: 'body', paraId: 'target', offset: 0 };
  const nav = paragraphNavigation({ ...paragraphFallback, navigationTarget: { loc: body, position: 50 },
    paragraphIdentities: { paragraphs: [{ session: body }, ...paragraphFallback.paragraphIdentities.paragraphs] } });
  try {
    await act(async () => { expect(await nav.scroll('target')).toBe(true); });
    expect(nav.read.mock.calls).toEqual([[bodyLookup]]);
    expect(nav.readAt).not.toHaveBeenCalled();
    expect(nav.submit).toHaveBeenCalledWith({ kind: 'select', payload: { selection: { anchor: body, focus: body } } }, { source: 'selection', fence: true });
  } finally { nav.dispose(); }
});

test('worker paragraph lookup uses the first live story in identity order for a cross-story duplicate', async () => {
  const nav = paragraphNavigation();
  try {
    await act(async () => { expect(await nav.scroll('target')).toBe(true); });
    expect(nav.read.mock.calls).toEqual([[bodyLookup], [identityLookup], [childLookup]]);
    expect(nav.readAt).not.toHaveBeenCalled();
    expect(nav.submit).toHaveBeenCalledWith({ kind: 'select', payload: { selection: { anchor: firstChild, focus: firstChild } } }, { source: 'selection', fence: true });
  } finally { nav.dispose(); }
});

test('worker paragraph lookup stops when the first matching story has no display start', async () => {
  const nav = paragraphNavigation({ ...paragraphFallback, childNavigationTarget: 'unsupported' });
  try {
    await act(async () => { expect(await nav.scroll('target')).toBe(false); });
    expect(nav.read.mock.calls).toEqual([[bodyLookup], [identityLookup], [childLookup]]);
    expect(nav.readAt).not.toHaveBeenCalled();
    expect(nav.submit).not.toHaveBeenCalled();
    expect(nav.scroller.scrollTop).toBe(0);
  } finally { nav.dispose(); }
});

test('worker paragraph lookup keeps an explicit story exact with or without a version', async () => {
  const nav = paragraphNavigation();
  try {
    await act(async () => { expect(await nav.scroll('target', undefined, 'body')).toBe(false); });
    await act(async () => { expect(await nav.scroll('target', undefined, 'body', 'native')).toBe(false); });
    expect(nav.read.mock.calls).toEqual([[bodyLookup]]);
    expect(nav.readAt.mock.calls).toEqual([[bodyLookup, 'native']]);
    expect(nav.submit).not.toHaveBeenCalled();
  } finally { nav.dispose(); }
});

for (const change of ['document edit', 'document replacement'] as const) {
  test(`worker paragraph lookup drops a fallback superseded by a ${change}`, async () => {
    const nav = paragraphNavigation();
    const held = holdParagraphRead(nav, identityLookup);
    try {
      await act(async () => {
        const pending = nav.scroll('target', { highlight: {} });
        await held.waitUntilReading(pending);
        if (change === 'document replacement') nav.controller.opening({});
        else {
          const view = nav.viewStore.getSnapshot();
          nav.viewStore.acceptWorkerState(view.identity, { epoch: view.identity.epoch, version: view.version + 1,
            throughSeq: 1, presentedThroughSeq: 0, selection: null, editState: view.editState });
        }
        held.release();
        expect(await pending).toBe(false);
      });
      expect(nav.read.mock.calls).toEqual([[bodyLookup], [identityLookup]]);
      expect(nav.submit).not.toHaveBeenCalled();
      expect(nav.scroller.scrollTop).toBe(0);
      expect(nav.flash()).toBeNull();
    } finally { held.release(); nav.dispose(); }
  });
}

for (const story of ['body', firstChild.story]) {
  test(`worker paragraph lookup refuses a repeated live ID in ${story}`, async () => {
    const nav = paragraphNavigation({ ...paragraphFallback,
      navigationTarget: story === 'body' ? 'ambiguous-target' : 'missing-target',
      childNavigationTarget: 'ambiguous-target',
      paragraphIdentities: { paragraphs: Array.from({ length: 2 }, () => ({ session: { story, paraId: 'target' } })) },
    });
    try {
      expect(await nav.scroll('target')).toBe(false);
      expect(nav.read.mock.calls).toEqual(story === 'body' ? [[bodyLookup]] : [[bodyLookup], [identityLookup], [childLookup]]);
      expect(nav.scroller.scrollTop).toBe(0);
      expect(nav.submit).not.toHaveBeenCalled();
    } finally { nav.dispose(); }
  });
}

const newerNavigations = {
  scrollToPage: (nav: ReturnType<typeof useWorkerNavigation>) => nav.scrollToPage(3),
  scrollToParagraph: (nav: ReturnType<typeof useWorkerNavigation>) => nav.scrollToParagraph('other', undefined, 'body'),
  scrollToBookmark: (nav: ReturnType<typeof useWorkerNavigation>) => nav.scrollToBookmark('other'),
  scrollToReviewTarget: (nav: ReturnType<typeof useWorkerNavigation>) => nav.scrollToReviewTarget({ kind: 'comment', id: 1 }),
  revealParagraph: (nav: ReturnType<typeof useWorkerNavigation>) => nav.revealParagraph('other', 'body'),
};

function holdParagraphRead(nav: ReturnType<typeof paragraphNavigation>, lookup: ParagraphReadRequest) {
  let started!: () => void;
  let release!: () => void;
  const reading = new Promise<void>(resolve => { started = resolve; });
  const released = new Promise<void>(resolve => { release = resolve; });
  nav.read.mockImplementation(async request => {
    if (request.kind === lookup.kind && request.story === lookup.story && request.paraId === lookup.paraId) {
      started();
      await released;
    }
    return nav.respond(request);
  });
  return {
    release,
    async waitUntilReading(pending: Promise<boolean>) {
      expect(await Promise.race([reading.then(() => 'reading'), pending.then(() => 'finished')])).toBe('reading');
    },
  };
}

test('a later scrollToPage overtakes a paragraph lookup before it reads paragraph identities', async () => {
  const nav = paragraphNavigation();
  const held = holdParagraphRead(nav, bodyLookup);
  try {
    const pending = nav.scroll('target');
    await held.waitUntilReading(pending);
    nav.navigation().scrollToPage(3);
    held.release();
    expect(await pending).toBe(false);
    expect(nav.read.mock.calls).toEqual([[bodyLookup]]);
    expect(nav.submit).not.toHaveBeenCalled();
  } finally { held.release(); nav.dispose(); }
});

test('a later scrollToPage overtakes a highlighted paragraph lookup while the flash engine loads', async () => {
  const nav = paragraphNavigation();
  let release!: () => void;
  const loaded = new Promise<void>(resolve => { release = resolve; });
  let loading!: () => void;
  const started = new Promise<void>(resolve => { loading = resolve; });
  const engine = spyOn(displayQueries, 'loadRustDisplayListQueryEngine').mockImplementation(async () => {
    loading();
    await loaded;
    return {} as Awaited<ReturnType<typeof displayQueries.loadRustDisplayListQueryEngine>>;
  });
  try {
    const pending = nav.scroll('target', { highlight: {} });
    await started;
    nav.navigation().scrollToPage(3);
    release();
    expect(await pending).toBe(false);
    expect(nav.scroller.scrollTop).toBe(400);
    expect(nav.submit).not.toHaveBeenCalled();
    expect(nav.flash()).toBeNull();
  } finally { release(); engine.mockRestore(); nav.dispose(); }
});

for (const [stage, lookup] of [['paragraph identities', identityLookup], ['child navigation target', childLookup]] as const) {
  for (const [name, newerNavigation] of Object.entries(newerNavigations)) {
    test(`a later ${name} overtakes a paragraph lookup waiting for ${stage}`, async () => {
      const nav = paragraphNavigation();
      const held = holdParagraphRead(nav, lookup);
      try {
        const pending = nav.scroll('target');
        await held.waitUntilReading(pending);
        await newerNavigation(nav.navigation());
        held.release();
        expect(await pending).toBe(false);
        expect(nav.read.mock.calls.filter(([request]) => request.story === firstChild.story)).toHaveLength(lookup === childLookup ? 1 : 0);
        expect(nav.scroller.scrollTop).toBe(name === 'scrollToPage' ? 400 : 0);
        expect(nav.submit).not.toHaveBeenCalled();
      } finally { held.release(); nav.dispose(); }
    });
  }

  test(`out-of-range scrollToPage calls preserve a paragraph lookup waiting for ${stage}`, async () => {
    const nav = paragraphNavigation();
    const held = holdParagraphRead(nav, lookup);
    try {
      const pending = nav.scroll('target');
      await held.waitUntilReading(pending);
      nav.navigation().scrollToPage(0);
      nav.navigation().scrollToPage(999);
      expect(nav.scroller.scrollTop).toBe(0);
      held.release();
      expect(await pending).toBe(true);
      expect(nav.submit).toHaveBeenCalledTimes(1);
      expect(nav.scroller.scrollTop).toBe(406);
    } finally { held.release(); nav.dispose(); }
  });
}

test('worker paragraph lookup rejects a failure from the fallback read', async () => {
  const nav = paragraphNavigation();
  try {
    nav.read.mockImplementation(async request => {
      if (request.kind === 'paragraphIdentities') throw new Error('Worker failed');
      return nav.respond(request);
    });
    await expect(nav.scroll('target')).rejects.toThrow('Worker failed');
    expect(nav.submit).not.toHaveBeenCalled();
  } finally { nav.dispose(); }
});

test('worker paragraph lookup treats a disposed read from a replaced document as superseded', async () => {
  const nav = paragraphNavigation();
  try {
    nav.read.mockImplementation(async request => {
      if (request.kind !== 'paragraphIdentities') return nav.respond(request);
      nav.controller.opening({});
      throw Object.assign(new Error('Session was disposed'), { code: 'disposed' });
    });
    await act(async () => { expect(await nav.scroll('target')).toBe(false); });
    expect(nav.read.mock.calls).toEqual([[bodyLookup], [identityLookup]]);
    expect(nav.submit).not.toHaveBeenCalled();
  } finally { nav.dispose(); }
});

for (const [kind, story] of [['footnote', 'fn:1'], ['endnote', 'en:1'], ['header', 'hf:rIdHeader']] as const) {
  test(`worker paragraph lookup refuses a ${kind} story without submitting a selection`, async () => {
    const nav = paragraphNavigation({ ...paragraphFallback,
      paragraphIdentities: { paragraphs: [{ session: { story, paraId: 'target' } }] },
    });
    try {
      expect(await nav.scroll('target')).toBe(false);
      expect(nav.read.mock.calls).toEqual([[bodyLookup], [identityLookup]]);
      expect(nav.scroller.scrollTop).toBe(0);
      expect(nav.submit).not.toHaveBeenCalled();
    } finally { nav.dispose(); }
  });
}

test('zoom updates the page indicator without requiring a scroll event', async () => {
  const identity = { session: 'pages', incarnation: 1, epoch: 1 };
  const viewStore = createPeerlessViewStore({ identity, version: 0, throughSeq: 0, presentedThroughSeq: 0,
    workerSelection: null, anchors: null, editState: undefined, geometry: { identity, frameEpoch: 1, layoutRevision: 1,
      coversThroughSeq: 0, caret: null, selectionRects: [], pages: [0, 1, 2].map((pageIndex) => ({
        page: { pageId: String(pageIndex + 1), pageIndex }, bounds: { x: 0, y: pageIndex * 124, width: 200, height: 100 },
        transform: [1, 0, 0, 1, 0, 0],
      })) } });
  const controller = createPeerlessShellController({ zoom: 1, focus() {}, read: async () => ({} as never) });
  controller.attach({ viewStore, admission: {} } as PeerlessEditSessionBinding);
  function Harness({ zoom }: { zoom: number }) {
    const scroller = useRef<HTMLDivElement>(null);
    const host = useRef<HTMLDivElement>(null);
    const navigation = useWorkerNavigation(controller, () => null, scroller, host, zoom, {});
    return <div ref={scroller} data-testid="scroll"><div ref={host} data-testid="host" />
      <output aria-label="Current page">{navigation.pageInfo.currentPage}</output></div>;
  }
  const box = spyOn(Element.prototype, 'getBoundingClientRect').mockImplementation(function (this: Element) {
    const top = this.getAttribute('data-testid') === 'host' ? -(this.parentElement?.scrollTop ?? 0) : 0;
    return { top, bottom: top + 60, left: 0, right: 200, width: 200, height: 60, x: 0, y: top, toJSON() {} };
  });
  try {
    const view = render(<Harness zoom={1} />);
    const scroller = view.getByTestId('scroll');
    Object.defineProperty(scroller, 'clientHeight', { value: 60 });
    scroller.scrollTop = 230;
    fireEvent.scroll(scroller);
    await waitFor(() => expect(view.getByLabelText('Current page').textContent).toBe('3'));
    view.rerender(<Harness zoom={2} />);
    expect(view.getByLabelText('Current page').textContent).toBe('2');
  } finally { cleanup(); box.mockRestore(); controller.dispose(); viewStore.dispose(); }
});

for (const event of ['window resize', 'width change', 'height change', 'plain scroll'] as const) {
  test(`${event} refreshes the page indicator and only plain scrolling reveals it`, () => {
    const identity = { session: 'pages', incarnation: 1, epoch: 1 };
    const viewStore = createPeerlessViewStore({ identity, version: 0, throughSeq: 0, presentedThroughSeq: 0,
      workerSelection: null, anchors: null, editState: undefined, geometry: { identity, frameEpoch: 1, layoutRevision: 1,
        coversThroughSeq: 0, caret: null, selectionRects: [], pages: [0, 1, 2].map((pageIndex) => ({
          page: { pageId: String(pageIndex + 1), pageIndex }, bounds: { x: 0, y: pageIndex * 124, width: 200, height: 100 },
          transform: [1, 0, 0, 1, 0, 0],
        })) } });
    const controller = createPeerlessShellController({ zoom: 1, focus() {}, read: async () => ({} as never) });
    controller.attach({ viewStore, admission: {} } as PeerlessEditSessionBinding);
    let width = 200, height = 60;
    let navigation!: ReturnType<typeof useWorkerNavigation>;
    function Harness() {
      const scroller = useRef<HTMLDivElement>(null);
      const host = useRef<HTMLDivElement>(null);
      navigation = useWorkerNavigation(controller, () => null, scroller, host, 1, {});
      return <div ref={(element) => {
        scroller.current = element;
        if (element) Object.defineProperties(element, {
          clientWidth: { configurable: true, get: () => width }, clientHeight: { configurable: true, get: () => height },
        });
      }} data-testid="scroll"><div ref={host} data-testid="host" /></div>;
    }
    const box = spyOn(Element.prototype, 'getBoundingClientRect').mockImplementation(function (this: Element) {
      const top = this.getAttribute('data-testid') === 'host' ? -(this.parentElement?.scrollTop ?? 0) : 0;
      return { top, bottom: top + height, left: 0, right: width, width, height, x: 0, y: top, toJSON() {} };
    });
    jest.useFakeTimers();
    const frames = spyOn(globalThis, 'requestAnimationFrame').mockImplementation(() => 1);
    const flushFrame = () => act(() => { frames.mock.calls.at(-1)![0](0); });
    try {
      const view = render(<Harness />);
      const scroller = view.getByTestId('scroll');
      expect(navigation.pageInfo).toEqual({ currentPage: 1, totalPages: 3, visible: false, scrollLeft: 0 });
      scroller.scrollTop = 230; scroller.scrollLeft = 12;
      if (event === 'width change') width = 180;
      if (event === 'height change') height = 80;
      if (event === 'window resize') { fireEvent(window, new Event('resize')); fireEvent(window, new Event('resize')); }
      else fireEvent.scroll(scroller);
      expect(frames).toHaveBeenCalledTimes(1);
      flushFrame();
      expect(navigation.pageInfo).toEqual({ currentPage: 3, totalPages: 3, visible: event === 'plain scroll', scrollLeft: 12 });
      fireEvent.scroll(scroller);
      flushFrame();
      expect(navigation.pageInfo.visible).toBe(true);
      const shown = navigation.pageInfo;
      const geometry = viewStore.getSnapshot().geometry!;
      act(() => { viewStore.installFrameGeometry({ ...geometry, frameEpoch: geometry.frameEpoch + 1 }); });
      expect(navigation.pageInfo).toBe(shown);
      act(() => { jest.advanceTimersByTime(300); });
      if (event === 'width change') { width = 160; fireEvent.scroll(scroller); }
      else if (event === 'height change') { height = 100; fireEvent.scroll(scroller); }
      else fireEvent(window, new Event('resize'));
      flushFrame();
      expect(navigation.pageInfo.visible).toBe(true);
      act(() => { jest.advanceTimersByTime(299); });
      expect(navigation.pageInfo.visible).toBe(true);
      act(() => { jest.advanceTimersByTime(1); });
      expect(navigation.pageInfo.visible).toBe(false);
    } finally { cleanup(); frames.mockRestore(); jest.useRealTimers(); box.mockRestore(); controller.dispose(); viewStore.dispose(); }
  });
}

type Shown = { caret: { x: number; y: number; width: number; height: number } | null; selectionRects: { x: number; y: number; width: number; height: number }[] };

function reviewNavigation(targets: Record<string, unknown>, shown: Shown = { caret: { x: 10, y: 400, width: 1, height: 12 }, selectionRects: [] }, textRangeTarget: { start: YrsLoc; end: YrsLoc } | null = null) {
  const identity = { session: 'review', incarnation: 1, epoch: 1 };
  const viewStore = createPeerlessViewStore({ identity, version: 1, throughSeq: 0, presentedThroughSeq: 0,
    workerSelection: null, anchors: null, editState: undefined, geometry: { identity, frameEpoch: 1, layoutRevision: 1,
      coversThroughSeq: 0, ...shown, pages: [] } });
  const read = mock(async (request: { kind: string; target?: { kind: string; id?: number; revisionId?: string }; range?: DocxTextRange }) => ({ status: 'ok', version: 'native',
    value: request.kind === 'reviewTarget' ? targets[JSON.stringify(request.target)] ?? null
      : request.kind === 'textRangeTarget' ? textRangeTarget : null }));
  const submit = mock((_intent: unknown, _options?: unknown) => {
    const geometry = viewStore.getSnapshot().geometry!;
    if (!geometry.caret && geometry.selectionRects[0]) geometry.caret = geometry.selectionRects[0];
    return { status: 'submitted', ticket: { seq: 1, ack: Promise.resolve({ status: 'applied', seq: 1 }), presented: Promise.resolve('presented') } };
  });
  const binding = { session: { flush: async () => {} }, admission: {}, commands: { submit }, viewStore } as unknown as PeerlessEditSessionBinding;
  const controller = createPeerlessShellController({ zoom: 2, focus() {}, read: read as never, readAt: read as never });
  controller.attach(binding);
  function Harness() {
    const scroller = useRef<HTMLDivElement>(null);
    const host = useRef<HTMLDivElement>(null);
    const navigation = useWorkerNavigation(controller, () => binding, scroller, host, 2, {});
    controller.update({ zoom: 2, focus() {}, read: read as never, readAt: read as never,
      scrollToReviewTarget: navigation.scrollToReviewTarget, scrollToRange: navigation.scrollToRange });
    return <div ref={scroller} data-testid="scroll"><div ref={host} /></div>;
  }
  const view = render(<Harness />);
  return { controller, binding, viewStore, read, submit, scroller: view.getByTestId('scroll'), dispose() { controller.dispose(); viewStore.dispose(); } };
}

const textRange: DocxTextRange = {
  story: 'body:t0:r0c0', start: { paraId: 'p', offset: 1 }, end: { paraId: 'p', offset: 2 }, view: 'original',
};
const mappedTextRange = {
  start: { ...textRange.start, story: textRange.story, offset: 3 },
  end: { ...textRange.end, story: textRange.story, offset: 4 },
};

test('worker range navigation selects the mapped endpoints and scrolls the start into view', async () => {
  const { controller, read, submit, scroller, dispose } = reviewNavigation({}, undefined, mappedTextRange);
  const { start, end } = mappedTextRange;
  try {
    expect(await controller.ref.scrollToRange(textRange)).toBe(true);
    expect(read).toHaveBeenCalledWith({ kind: 'textRangeTarget', range: textRange });
    expect(submit.mock.calls).toEqual([
      [{ kind: 'select', payload: { selection: { anchor: start, focus: start } } }, { source: 'selection', fence: true }],
      [{ kind: 'select', payload: { selection: { anchor: start, focus: end } } }, { source: 'selection', fence: true }],
    ]);
    expect(scroller.scrollTop).toBe(400 * 2 - 24);
  } finally { dispose(); }
});

test('worker range navigation leaves the selection and scroll position unchanged for a missing range', async () => {
  const { controller, read, submit, scroller, dispose } = reviewNavigation({});
  try {
    expect(await controller.ref.scrollToRange(textRange)).toBe(false);
    expect(read).toHaveBeenCalledWith({ kind: 'textRangeTarget', range: textRange });
    expect(submit).not.toHaveBeenCalled();
    expect(scroller.scrollTop).toBe(0);
  } finally { dispose(); }
});

test('a worker range navigation resolves false when the target read fails', async () => {
  const { controller, read, submit, dispose } = reviewNavigation({}, undefined, mappedTextRange);
  read.mockImplementationOnce(async () => { throw new Error('engine failure'); });
  try {
    expect(await controller.ref.scrollToRange(textRange)).toBe(false);
    expect(submit).not.toHaveBeenCalled();
  } finally { dispose(); }
});

test('a newer worker range navigation overtakes an outstanding target read', async () => {
  const { controller, read, submit, dispose } = reviewNavigation({}, undefined, mappedTextRange);
  let reading!: () => void;
  const started = new Promise<void>((resolve) => { reading = resolve; });
  let release!: () => void;
  const pending = new Promise<void>((resolve) => { release = resolve; });
  read.mockImplementationOnce(async () => {
    reading();
    await pending;
    return { status: 'ok', version: 'native', value: mappedTextRange };
  });
  try {
    const first = controller.ref.scrollToRange(textRange);
    expect(await Promise.race([started.then(() => 'reading'), first.then(() => 'finished')])).toBe('reading');
    expect(await controller.ref.scrollToRange(textRange)).toBe(true);
    release();
    expect(await first).toBe(false);
    expect(submit).toHaveBeenCalledTimes(2);
  } finally { release(); dispose(); }
});

test('review navigation selects the first anchored range of a comment or revision and scrolls its caret into view', async () => {
  const range = { story: 'body', start: { paraId: 'p', offset: 3 }, end: { paraId: 'q', offset: 2 } };
  const { controller, read, submit, scroller, dispose } = reviewNavigation({
    [JSON.stringify({ kind: 'comment', id: 7 })]: { id: 'native', ranges: [range, { ...range, story: 'hf:rId1' }] },
    [JSON.stringify({ kind: 'revision', revisionId: '12' })]: { id: '12', ranges: [range] },
  });
  try {
    expect(await controller.ref.scrollToComment(7)).toBe(true);
    expect(read).toHaveBeenCalledWith({ kind: 'reviewTarget', target: { kind: 'comment', id: 7 } });
    expect(submit.mock.calls[0]).toEqual([{ kind: 'select', payload: { selection: {
      anchor: { story: 'body', paraId: 'p', offset: 3 }, focus: { story: 'body', paraId: 'p', offset: 3 } } } }, { source: 'selection', fence: true }]);
    expect(submit.mock.calls[1]).toEqual([{ kind: 'select', payload: { selection: {
      anchor: { story: 'body', paraId: 'q', offset: 2 }, focus: { story: 'body', paraId: 'p', offset: 3 } } } }, { source: 'selection', fence: true }]);
    expect(scroller.scrollTop).toBe(400 * 2 - 24);
    expect(await controller.revealReviewTarget({ kind: 'revision', revisionId: '12' })).toBe(true);
    expect(await controller.ref.scrollToChange(12)).toBe(true);
    expect(submit).toHaveBeenCalledTimes(6);
  } finally { dispose(); }
});

test('review navigation builds a start caret when a selected range initially has no caret', async () => {
  const range = { story: 'body', start: { paraId: 'p', offset: 3 }, end: { paraId: 'p', offset: 9 } };
  const { controller, scroller, dispose } = reviewNavigation({ [JSON.stringify({ kind: 'comment', id: 7 })]: { id: 'native', ranges: [range] } },
    { caret: null, selectionRects: [{ x: 10, y: 900, width: 40, height: 12 }, { x: 10, y: 914, width: 20, height: 12 }] });
  try {
    expect(await controller.ref.scrollToComment(7)).toBe(true);
    expect(scroller.scrollTop).toBe(900 * 2 - 24);
  } finally { dispose(); }
});

test('review navigation resolves false for an unknown comment or revision without moving the selection', async () => {
  const { controller, submit, scroller, dispose } = reviewNavigation({});
  try {
    expect(await controller.ref.scrollToComment(99)).toBe(false);
    expect(await controller.ref.scrollToComment(1.5)).toBe(false);
    expect(await controller.ref.scrollToChange(99)).toBe(false);
    expect(submit).not.toHaveBeenCalled();
    expect(scroller.scrollTop).toBe(0);
  } finally { dispose(); }
});


const reviewRange = { story: 'body', start: { paraId: 'p', offset: 3 }, end: { paraId: 'q', offset: 9 } };
const reviewTargets = { [JSON.stringify({ kind: 'comment', id: 7 })]: { id: 'native', ranges: [reviewRange] },
  [JSON.stringify({ kind: 'revision', revisionId: '12' })]: { id: '12', ranges: [reviewRange] } };

for (const member of ['scrollToComment', 'scrollToChange'] as const) {
  test(`${member} resolves false while opening and when typing or replacement supersedes its read`, async () => {
    const { controller, read, viewStore, dispose } = reviewNavigation(reviewTargets);
    const id = member === 'scrollToComment' ? 7 : 12;
    try {
      read.mockImplementationOnce(async () => { const view = viewStore.getSnapshot(); viewStore.acceptWorkerState(view.identity, { epoch: view.identity.epoch, version: view.version + 1, throughSeq: 0, presentedThroughSeq: 0, selection: null, editState: view.editState }); return { status: 'ok', version: 'native', value: reviewTargets[JSON.stringify({ kind: 'comment', id: 7 })] }; });
      expect(await controller.ref[member](id)).toBe(false);
      read.mockImplementationOnce(async () => { controller.opening({}); return { status: 'ok', version: 'native', value: null }; });
      expect(await controller.ref[member](id)).toBe(false);
      expect(await controller.ref[member](id)).toBe(false);
    } finally { dispose(); }
  });
}

for (const phase of ['ack', 'presented'] as const) {
  test(`review navigation resolves false when ${phase} is superseded`, async () => {
    const { controller, submit, dispose } = reviewNavigation(reviewTargets);
    try {
      submit.mockImplementationOnce(() => ({ status: 'submitted', ticket: { seq: 1,
        ack: phase === 'ack' ? Promise.reject(new WorkerReadSupersededError('Worker read was superseded')) : Promise.resolve({ status: 'applied', seq: 1 }),
        presented: phase === 'presented' ? Promise.reject(new WorkerReadSupersededError('Document was replaced')) : Promise.resolve('presented') } }));
      expect(await controller.ref.scrollToComment(7)).toBe(false);
    } finally { dispose(); }
  });
}

test('review navigation preserves unrelated worker failures', async () => {
  const { controller, read, dispose } = reviewNavigation(reviewTargets);
  try {
    read.mockRejectedValueOnce(new Error('Worker failed'));
    await expect(controller.ref.scrollToComment(7)).rejects.toThrow('Worker failed');
  } finally { dispose(); }
});

/** The worker selects what it is asked for, behind a letter that somebody else typed at its `typed` end. */
function selectBeside({ submit, viewStore }: ReturnType<typeof reviewNavigation>, typed?: 'start' | 'end') {
  const original = submit.getMockImplementation()!;
  submit.mockImplementation((intent, options) => {
    const { anchor, focus } = (intent as { payload: { selection: { anchor: YrsLoc; focus: YrsLoc } } }).payload.selection;
    const view = viewStore.getSnapshot();
    viewStore.acceptWorkerState(view.identity, { epoch: view.identity.epoch, version: view.version + 1, throughSeq: typed ? 2 : 1, presentedThroughSeq: typed ? 2 : 1,
      selection: { anchor: { ...anchor, offset: anchor.offset + Number(typed === 'end') }, focus: { ...focus, offset: focus.offset + Number(typed === 'start') } }, editState: undefined });
    return original(intent, options);
  });
}

test('review navigation to a range that was just found lets others edit until it is selected', async () => {
  const navigation = reviewNavigation(reviewTargets);
  const { controller, submit, scroller, dispose } = navigation;
  const target = { kind: 'revision', revisionId: '12' } as const;
  selectBeside(navigation, 'start');
  try {
    expect(await controller.revealReviewTarget(target)).toBe(false);
    submit.mockClear();
    expect(await controller.revealReviewTarget(target, reviewRange)).toBe(true);
    expect(submit.mock.calls.map(([intent]) => intent)).toEqual([{ kind: 'select', payload: { selection: {
      anchor: { story: 'body', paraId: 'q', offset: 9 }, focus: { story: 'body', paraId: 'p', offset: 3 } } } }]);
    expect(scroller.scrollTop).toBe(400 * 2 - 24);
  } finally { dispose(); }
});

test('a change that was just found is not reached when the selection took in a letter somebody else typed behind it', async () => {
  const navigation = reviewNavigation(reviewTargets);
  const { controller, scroller, dispose } = navigation;
  selectBeside(navigation, 'end');
  try {
    expect(await controller.revealReviewTarget({ kind: 'revision', revisionId: '12' }, reviewRange)).toBe(false);
    expect(scroller.scrollTop).toBe(0);
  } finally { dispose(); }
});

test('a change that was just found is reached although its place shows no caret', async () => {
  const navigation = reviewNavigation(reviewTargets, { caret: null, selectionRects: [] });
  const { controller, scroller, dispose } = navigation;
  selectBeside(navigation);
  try {
    expect(await controller.revealReviewTarget({ kind: 'revision', revisionId: '12' }, reviewRange)).toBe(true);
    expect(scroller.scrollTop).toBe(0);
  } finally { dispose(); }
});

test('review navigation refuses a target without start geometry', async () => {
  const { controller, dispose } = reviewNavigation(reviewTargets, { caret: null, selectionRects: [] });
  try { expect(await controller.ref.scrollToComment(7)).toBe(false); } finally { dispose(); }
});

test('review navigation builds the start before scrolling a range whose end is the only available rectangle', async () => {
  const { controller, submit, viewStore, scroller, dispose } = reviewNavigation(reviewTargets,
    { caret: null, selectionRects: [{ x: 0, y: 900, width: 20, height: 12 }] });
  const original = submit.getMockImplementation()!;
  submit.mockImplementation((intent, options) => {
    const selection = (intent as { payload: { selection: { anchor: { paraId: string }; focus: { paraId: string } } } }).payload.selection;
    if (selection.anchor.paraId === 'p' && selection.focus.paraId === 'p') {
      viewStore.getSnapshot().geometry!.caret = { x: 0, y: 200, width: 1, height: 12 };
    }
    return original(intent, options);
  });
  try {
    expect(await controller.ref.scrollToComment(7)).toBe(true);
    expect(scroller.scrollTop).toBe(200 * 2 - 24);
  } finally { dispose(); }
});


for (const phase of ['ack', 'presented'] as const) {
  test(`review navigation resolves false when replacement disposes ${phase}`, async () => {
    const { controller, submit, dispose } = reviewNavigation(reviewTargets);
    const replaced = () => { controller.opening({}); throw Object.assign(new Error('Session was disposed'), { code: 'disposed' }); };
    try {
      submit.mockImplementationOnce(() => ({ status: 'submitted', ticket: { seq: 1,
        ack: phase === 'ack' ? Promise.resolve().then(replaced) : Promise.resolve({ status: 'applied', seq: 1 }),
        presented: phase === 'presented' ? Promise.resolve().then(replaced) : Promise.resolve('presented') } }));
      expect(await controller.ref.scrollToComment(7)).toBe(false);
    } finally { dispose(); }
  });

  test(`review navigation preserves unrelated ${phase} failures`, async () => {
    const { controller, submit, dispose } = reviewNavigation(reviewTargets);
    try {
      submit.mockImplementationOnce(() => ({ status: 'submitted', ticket: { seq: 1,
        ack: phase === 'ack' ? Promise.reject(new Error('Worker failed')) : Promise.resolve({ status: 'applied', seq: 1 }),
        presented: phase === 'presented' ? Promise.reject(new Error('Worker failed')) : Promise.resolve('presented') } }));
      await expect(controller.ref.scrollToComment(7)).rejects.toThrow('Worker failed');
    } finally { dispose(); }
  });
}


test('review navigation resolves false when replacement disposes the composition read barrier', async () => {
  const { controller, binding, viewStore, read, dispose } = reviewNavigation(reviewTargets);
  const admission = createInputAdmission({ session: binding.session, viewStore, echoPainter: { disable() {} } as never });
  binding.admission = admission;
  admission.reserveComposition();
  try {
    const pending = controller.ref.scrollToComment(7);
    controller.opening({});
    admission.dispose();
    expect(await pending).toBe(false);
    expect(read).not.toHaveBeenCalled();
  } finally { admission.dispose(); dispose(); }
});

for (const destroyed of [true, false]) {
  test(`review navigation ${destroyed ? 'resolves false for teardown' : 'preserves a worker failure'} during a replacement read`, async () => {
    const { controller, read, dispose } = reviewNavigation(reviewTargets);
    const port: NonNullable<ConstructorParameters<typeof ResidentEngineWorkerClient>[0]> = {
      onmessage: null, onmessageerror: null, onerror: null, postMessage() {}, terminate() {},
    };
    const client = new ResidentEngineWorkerClient(port);
    read.mockImplementationOnce(async () => {
      const pending = client.documentRead({ kind: 'reviewTarget', target: { kind: 'comment', id: 7 } });
      controller.opening({});
      if (destroyed) client.destroy();
      else port.onerror?.({ message: 'Worker failed' } as ErrorEvent);
      return pending as never;
    });
    try {
      if (destroyed) expect(await controller.ref.scrollToComment(7)).toBe(false);
      else await expect(controller.ref.scrollToComment(7)).rejects.toThrow('Document worker failed: Worker failed');
    } finally { client.destroy(); dispose(); }
  });
}

const collapsedTargets = { [JSON.stringify({ kind: 'comment', id: 7 })]: { id: 'native',
  ranges: [{ story: 'body', start: { paraId: 'p', offset: 3 }, end: { paraId: 'p', offset: 3 } }] } };

function presentWithForeignCommand(navigation: ReturnType<typeof reviewNavigation>, at: { paraId: string; offset: number }, version = 1,
  editState?: PeerlessViewSnapshot['editState']) {
  const { submit, viewStore } = navigation;
  submit.mockImplementationOnce(() => ({ status: 'submitted', ticket: { seq: 1, ack: Promise.resolve({ status: 'applied', seq: 1 }),
    presented: Promise.resolve().then(() => {
      const view = viewStore.getSnapshot();
      viewStore.acceptWorkerState(view.identity, { epoch: view.identity.epoch, version, throughSeq: 2, presentedThroughSeq: 2,
        selection: { anchor: { story: 'body', ...at }, focus: { story: 'body', ...at } }, editState: editState ?? view.editState });
      viewStore.installFrameGeometry({ ...view.geometry!, frameEpoch: view.geometry!.frameEpoch + 1, coversThroughSeq: 2,
        caret: { x: 10, y: 600, width: 1, height: 12 } });
      return 'presented';
    }) } }));
}

test('review navigation reveals its selection when a command that keeps it is presented in the same frame', async () => {
  const navigation = reviewNavigation(collapsedTargets);
  presentWithForeignCommand(navigation, { paraId: 'p', offset: 3 });
  try {
    expect(await navigation.controller.ref.scrollToComment(7)).toBe(true);
    expect(navigation.submit).toHaveBeenCalledTimes(1);
    expect(navigation.scroller.scrollTop).toBe(600 * 2 - 24);
  } finally { navigation.dispose(); }
});

for (const [name, at, version] of [
  ['another select replaced the selection', { paraId: 'z', offset: 0 }, 1],
  ['a later command moved the caret', { paraId: 'p', offset: 5 }, 1],
  ['a later edit changed the paragraph under the same offsets', { paraId: 'p', offset: 3 }, 2],
] as const) {
  test(`review navigation resolves false without scrolling when ${name}`, async () => {
    const navigation = reviewNavigation(collapsedTargets);
    presentWithForeignCommand(navigation, at, version);
    try {
      expect(await navigation.controller.ref.scrollToComment(7)).toBe(false);
      expect(navigation.scroller.scrollTop).toBe(0);
    } finally { navigation.dispose(); }
  });
}

test('review navigation resolves false without scrolling when a table cell selection replaced its selection', async () => {
  const navigation = reviewNavigation(collapsedTargets);
  presentWithForeignCommand(navigation, { paraId: 'p', offset: 3 }, 1, { readOnly: false, toolbar: null, effectiveFormatting: null,
    storedMarks: null, canUndo: false, canRedo: false, hyperlink: null, tableContext: { story: 'body', tableIndex: 0, rowIndex: 0,
      columnIndex: 0, rowCount: 2, columnCount: 3, hasMultiCellSelection: true, canSplitCell: true } });
  try {
    expect(await navigation.controller.ref.scrollToComment(7)).toBe(false);
    expect(navigation.scroller.scrollTop).toBe(0);
  } finally { navigation.dispose(); }
});

test('review navigation scrolls a range start to where the final frame shows it after a relayout', async () => {
  const range = { story: 'body', start: { paraId: 'p', offset: 3 }, end: { paraId: 'q', offset: 2 } };
  const navigation = reviewNavigation({ [JSON.stringify({ kind: 'comment', id: 7 })]: { id: 'native', ranges: [range] } });
  const { submit, viewStore } = navigation;
  submit.mockImplementationOnce(() => ({ status: 'submitted', ticket: { seq: 1, ack: Promise.resolve({ status: 'applied', seq: 1 }),
    presented: Promise.resolve('presented') } }));
  submit.mockImplementationOnce(() => ({ status: 'submitted', ticket: { seq: 2, ack: Promise.resolve({ status: 'noop', seq: 2 }),
    presented: Promise.resolve().then(() => {
      const view = viewStore.getSnapshot();
      viewStore.acceptWorkerState(view.identity, { epoch: view.identity.epoch, version: 1, throughSeq: 3, presentedThroughSeq: 3,
        selection: { anchor: { story: 'body', ...range.end }, focus: { story: 'body', ...range.start } }, editState: view.editState });
      viewStore.installFrameGeometry({ ...view.geometry!, frameEpoch: view.geometry!.frameEpoch + 1,
        layoutRevision: view.geometry!.layoutRevision + 1, coversThroughSeq: 3, caret: { x: 10, y: 700, width: 1, height: 12 } });
      return 'presented';
    }) } }));
  try {
    expect(await navigation.controller.ref.scrollToComment(7)).toBe(true);
    expect(submit).toHaveBeenCalledTimes(2);
    expect(navigation.scroller.scrollTop).toBe(700 * 2 - 24);
  } finally { navigation.dispose(); }
});

function revealRange(throughSeq: number, final: (first: PeerlessFrameGeometry) => Partial<PeerlessFrameGeometry>, rasterScale?: number) {
  const navigation = reviewNavigation(reviewTargets);
  const { submit, viewStore } = navigation;
  const initial = viewStore.getSnapshot().geometry!;
  viewStore.installFrameGeometry({ ...initial, frameEpoch: initial.frameEpoch + 1, layoutEpoch: 4, rasterScale: 2, documentWidth: 816 });
  submit.mockImplementationOnce(() => ({ status: 'submitted', ticket: { seq: 1, ack: Promise.resolve({ status: 'applied', seq: 1 }),
    presented: Promise.resolve().then(() => {
      const view = viewStore.getSnapshot();
      viewStore.acceptWorkerState(view.identity, { epoch: view.identity.epoch, version: 1, throughSeq: 1, presentedThroughSeq: 1,
        selection: { anchor: { story: 'body', ...reviewRange.start }, focus: { story: 'body', ...reviewRange.start } }, editState: view.editState });
      viewStore.installFrameGeometry({ ...view.geometry!, frameEpoch: view.geometry!.frameEpoch + 1, coversThroughSeq: 1 });
      return 'presented';
    }) } }));
  submit.mockImplementationOnce(() => ({ status: 'submitted', ticket: { seq: 2, ack: Promise.resolve({ status: 'applied', seq: 2 }),
    presented: Promise.resolve().then(() => {
      const view = viewStore.getSnapshot();
      const first = view.geometry!;
      expect(first.coversThroughSeq).toBe(1);
      viewStore.acceptWorkerState(view.identity, { epoch: view.identity.epoch, version: 1, throughSeq, presentedThroughSeq: throughSeq,
        selection: { anchor: { story: 'body', ...reviewRange.end }, focus: { story: 'body', ...reviewRange.start } }, editState: view.editState });
      viewStore.installFrameGeometry({ ...first, frameEpoch: first.frameEpoch + 1, coversThroughSeq: throughSeq,
        caret: null, selectionFocus: null, ...final(first) });
      if (rasterScale !== undefined) viewStore.rescaleFrameGeometry!({ ...viewStore.getSnapshot().geometry!, rasterScale });
      return 'presented';
    }) } }));
  return navigation;
}

test('review navigation scrolls a range start to the selection focus the final frame shows after a relayout', async () => {
  const navigation = revealRange(2, (first) => ({ layoutRevision: first.layoutRevision + 1, layoutEpoch: 5,
    selectionFocus: { x: 10, y: 700, width: 1, height: 12 } }));
  try {
    expect(await navigation.controller.ref.scrollToComment(7)).toBe(true);
    expect(navigation.submit).toHaveBeenCalledTimes(2);
    expect(navigation.scroller.scrollTop).toBe(700 * 2 - 24);
  } finally { navigation.dispose(); }
});

for (const [name, throughSeq, final, rasterScale] of [
  ['a later command repaginated without a new layout revision', 3, { layoutEpoch: 5, layoutProvisional: true }, undefined],
  ['the raster scale changed', 2, { layoutProvisional: true }, 3],
] as const) {
  test(`review navigation resolves false without scrolling when the final frame has no range geometry and ${name}`, async () => {
    const navigation = revealRange(throughSeq, () => final, rasterScale);
    try {
      expect(await navigation.controller.ref.scrollToComment(7)).toBe(false);
      expect(navigation.submit).toHaveBeenCalledTimes(2);
      expect(navigation.viewStore.getSnapshot().geometry!.coversThroughSeq).toBe(throughSeq);
      expect(navigation.scroller.scrollTop).toBe(0);
    } finally { navigation.dispose(); }
  });
}

for (const [name, throughSeq, final, y] of [
  ['a later command kept the layout and the final frame has no range geometry', 3, { layoutProvisional: true }, 400],
  ['the final frame covers only its own selection and has no range geometry', 2, { layoutProvisional: true }, 400],
  ['the final frame covers only its own selection and shows its focus', 2, { selectionFocus: { x: 10, y: 650, width: 1, height: 12 } }, 650],
] as const) {
  test(`review navigation scrolls a range start when ${name}`, async () => {
    const navigation = revealRange(throughSeq, () => final);
    try {
      expect(await navigation.controller.ref.scrollToComment(7)).toBe(true);
      expect(navigation.submit).toHaveBeenCalledTimes(2);
      expect(navigation.scroller.scrollTop).toBe(y * 2 - 24);
    } finally { navigation.dispose(); }
  });
}

test('focused plugin navigation leaves the requested toolbar inset', async () => {
  const nav = paragraphNavigation({ ...paragraphFallback,
    navigationTarget: { loc: { story: 'body', paraId: 'target', offset: 0 }, position: 50 } });
  try {
    expect(await nav.navigation().revealParagraph('target', 'body', true, undefined, { offset: 48 })).toBe(true);
    expect(nav.scroller.scrollTop).toBe(382);
  } finally { nav.dispose(); }
});

test('focused plugin nearest navigation keeps an oversized caret start below the toolbar inset', async () => {
  const nav = paragraphNavigation({ ...paragraphFallback,
    navigationTarget: { loc: { story: 'body', paraId: 'target', offset: 0 }, position: 50 } });
  try {
    const geometry = nav.viewStore.getSnapshot().geometry!;
    nav.viewStore.installFrameGeometry({ ...geometry, frameEpoch: geometry.frameEpoch + 1,
      caret: { x: 10, y: 60, width: 1, height: 150 } });
    Object.defineProperty(nav.scroller, 'clientHeight', { value: 120 });
    expect(await nav.navigation().revealParagraph('target', 'body', true, undefined, { block: 'nearest', offset: 48 })).toBe(true);
    expect(nav.scroller.scrollTop).toBe(12);
  } finally { nav.dispose(); }
});

function revealFixture({ zoom = 1, targetPage = 20, builtThrough = 2, documentVersion = 'native', scale = 1, hidden = false,
  withEditState = false, targets, sharedSpan }: {
  zoom?: number; targetPage?: number; builtThrough?: number; documentVersion?: string; scale?: number; hidden?: boolean;
  withEditState?: boolean; targets?: Record<string, number>; sharedSpan?: { pages: number[]; span: [number, number] };
} = {}) {
  const targetPages = targets ?? { target: targetPage };
  const identity = { session: 'reveal', incarnation: 1, epoch: 1 };
  const pageCount = Math.max(targetPage, ...Object.values(targetPages), ...(sharedSpan?.pages ?? []), builtThrough) + 2;
  const pageSize = { width: 816, height: 1056 };
  const boxes = displayQueries.canvasPageStack(Array.from({ length: pageCount }, () => pageSize));
  const contentBounds = { x: 72, y: 72, width: 672, height: 912 };
  const pageEntry = (pageIndex: number, built: boolean, paragraphY: number | null = 200, docStart = pageIndex * 100): PeerlessFrameGeometry['pages'][number] => {
    const box = boxes[pageIndex]!;
    return {
      page: { pageId: String(pageIndex + 1), pageIndex },
      bounds: { x: 0, y: box.top, width: box.width, height: box.height },
      transform: [1, 0, 0, 1, 0, box.top],
      displayPage: built
        ? {
            pageIndex, width: pageSize.width, height: pageSize.height, contentBounds, unbuilt: false,
            primitives: paragraphY === null ? [] : [{ kind: 'rect', x: 72, y: paragraphY, w: 200, h: 16, fill: '#000', docStart, docEnd: docStart + 10 }],
          }
        : {
            pageIndex, width: pageSize.width, height: pageSize.height, contentBounds, unbuilt: true,
            positionSpan: sharedSpan?.pages.includes(pageIndex) ? sharedSpan.span : [pageIndex * 100, pageIndex * 100 + 99], primitives: [],
          },
    };
  };
  const pages = Array.from({ length: pageCount }, (_, pageIndex) => pageEntry(pageIndex, pageIndex <= builtThrough));
  const viewStore = createPeerlessViewStore({
    identity, version: 0, throughSeq: 0, presentedThroughSeq: 0, workerSelection: null, anchors: null,
    editState: withEditState ? { readOnly: false, documentVersion, toolbar: null, effectiveFormatting: null, storedMarks: null,
      canUndo: false, canRedo: false, hyperlink: null, tableContext: null } : undefined,
    geometry: { identity, documentVersion, frameEpoch: 1, layoutRevision: 1, coversThroughSeq: 0, caret: null, selectionRects: [], pages },
  });
  const windowWaiters: (() => void)[] = [];
  const setDisplayWindow = mock((_start: number, _end: number) => {
    for (const resolve of windowWaiters.splice(0)) resolve();
  });
  const respond = async (request: { kind?: string; paraId?: string }) => {
    if (request.kind === 'readParagraphs') {
      return { status: 'ok' as const, version: documentVersion, value: { ok: true, version: documentVersion, paragraphs: [] } };
    }
    const paraId = request.paraId ?? 'target';
    const page = targetPages[paraId] ?? targetPage;
    return { status: 'ok' as const, version: documentVersion, value: { loc: { story: 'body', paraId, offset: 0 }, position: page * 100 } };
  };
  const read = mock(respond);
  const readAt = mock((...[request]: [{ kind?: string; paraId?: string }, string]) => respond(request));
  const binding = {
    viewStore, admission: {}, session: { flush: async () => {} }, commands: { submit: mock(() => ({ status: 'ignored', reason: 'test' })) },
    setDisplayWindow,
  } as unknown as PeerlessEditSessionBinding;
  const controller = createPeerlessShellController({ zoom, focus() {}, read: read as never, readAt: readAt as never });
  controller.attach(binding);
  const engine = spyOn(displayQueries, 'loadRustDisplayListQueryEngine').mockResolvedValue({
    rangeRectsJson(json: string, from: number, to: number) {
      const list = JSON.parse(json) as displayQueries.DisplayList;
      const rects: displayQueries.DisplayListRect[] = [];
      for (const page of list.pages) {
        if (page.unbuilt) continue;
        for (const primitive of page.primitives) {
          if (primitive.kind === 'rect' && primitive.docStart !== undefined && primitive.docEnd !== undefined &&
            primitive.docStart < to && primitive.docEnd > from) {
            rects.push({ pageIndex: page.pageIndex, x: primitive.x, y: primitive.y, width: primitive.w, height: primitive.h });
          }
        }
      }
      return JSON.stringify(rects);
    },
  } as unknown as Awaited<ReturnType<typeof displayQueries.loadRustDisplayListQueryEngine>>);
  let navigation!: ReturnType<typeof useWorkerNavigation>;
  function Harness({ currentZoom }: { currentZoom: number }) {
    const scroller = useRef<HTMLDivElement>(null);
    const host = useRef<HTMLDivElement>(null);
    navigation = useWorkerNavigation(controller, () => binding, scroller, host, currentZoom, {});
    return <div ref={scroller} data-testid="scroll">
      <div ref={host} data-testid="host">
        <div data-docx-caret-host data-testid="caret-host">
          <textarea className="paged-editor__input" data-testid="input" />
          <div data-docx-pages-host data-testid="pages-host">
            {pages.slice(0, builtThrough + 1).map(({ page }) =>
              <canvas key={page.pageId} data-page-index={page.pageIndex} />)}
          </div>
        </div>
      </div>
    </div>;
  }
  const view = render(<Harness currentZoom={zoom} />);
  const scroller = view.getByTestId('scroll');
  const host = view.getByTestId('host');
  const caretHost = view.getByTestId('caret-host');
  const pagesHost = view.getByTestId('pages-host');
  const input = view.getByTestId('input');
  let scrollTop = 0, maxScrollTop: number | undefined, currentZoom = zoom;
  const scrolls: number[] = [];
  const hostHeight = 30000;
  const rectScale = hidden ? 0 : scale;
  const hostPaddingTop = 48;
  const domRect = (top: number, width: number, height: number): DOMRect =>
    ({ x: 0, y: top, left: 0, top, width, height, right: width, bottom: top + height, toJSON() {} }) as DOMRect;
  const bindCanvasRect = (canvas: HTMLCanvasElement) => {
    const index = Number(canvas.dataset.pageIndex);
    const box = boxes[index]!;
    canvas.getBoundingClientRect = () => domRect((hostPaddingTop - scrollTop + box.top * currentZoom) * rectScale,
      box.width * currentZoom * rectScale, box.height * currentZoom * rectScale);
  };
  const mountCanvas = (pageIndex: number) => {
    if (pagesHost.querySelector(`canvas[data-page-index="${pageIndex}"]`)) return;
    const canvas = pagesHost.ownerDocument.createElement('canvas');
    canvas.dataset.pageIndex = String(pageIndex);
    bindCanvasRect(canvas);
    pagesHost.append(canvas);
  };
  Object.defineProperty(scroller, 'scrollTop', {
    configurable: true,
    get: () => scrollTop,
    set: (value: number) => {
      scrollTop = maxScrollTop === undefined ? value : Math.min(value, maxScrollTop);
      scrolls.push(scrollTop);
      if (hidden) return;
      for (let i = 0; i < boxes.length; i++) {
        const top = hostPaddingTop + boxes[i]!.top * currentZoom;
        if (top + boxes[i]!.height * currentZoom >= scrollTop && top <= scrollTop + 600) mountCanvas(i);
      }
    },
  });
  Object.defineProperty(host, 'offsetWidth', { configurable: true, value: hidden ? 0 : 1000 });
  Object.defineProperty(host, 'offsetHeight', { configurable: true, value: hidden ? 0 : hostHeight });
  scroller.getBoundingClientRect = () => domRect(0, 1000 * rectScale, 600 * rectScale);
  host.getBoundingClientRect = () => domRect(-scrollTop * rectScale, 1000 * rectScale, hostHeight * rectScale);
  caretHost.getBoundingClientRect = () => domRect((hostPaddingTop - scrollTop) * rectScale, pageSize.width * currentZoom * rectScale, hostHeight * rectScale);
  pagesHost.getBoundingClientRect = () => domRect((hostPaddingTop - scrollTop) * rectScale, pageSize.width * currentZoom * rectScale, hostHeight * rectScale);
  for (const canvas of host.querySelectorAll<HTMLCanvasElement>('canvas[data-page-index]')) bindCanvasRect(canvas);
  const buildPage = (pageIndex: number, paragraphY: number | null = 600, docStart = pageIndex * 100, frameVersion?: string) => {
    const current = viewStore.getSnapshot().geometry!;
    act(() => {
      viewStore.installFrameGeometry({
        ...current,
        ...(frameVersion === undefined ? {} : { documentVersion: frameVersion }),
        frameEpoch: current.frameEpoch + 1,
        pages: current.pages.map(entry => entry.page.pageIndex === pageIndex ? pageEntry(pageIndex, true, paragraphY, docStart) : entry),
      });
    });
  };
  const waitForWindowRequest = (pending: Promise<boolean>, count = setDisplayWindow.mock.calls.length + 1) => {
    if (setDisplayWindow.mock.calls.length >= count) return Promise.resolve('requested' as const);
    const requested = new Promise<'requested'>(resolve => {
      const check = () => {
        if (setDisplayWindow.mock.calls.length >= count) resolve('requested');
        else windowWaiters.push(check);
      };
      windowWaiters.push(check);
    });
    return Promise.race([requested, pending.then(() => 'finished' as const)]);
  };
  return {
    controller, viewStore, scroller, pagesHost, input, boxes, hostPaddingTop, contentBounds, scrolls, setDisplayWindow,
    navigation: () => navigation, buildPage, waitForWindowRequest, unmount: () => view.unmount(),
    setMaxScrollTop: (limit: number) => { maxScrollTop = limit; },
    setZoom: (nextZoom: number) => { currentZoom = nextZoom; act(() => { view.rerender(<Harness currentZoom={nextZoom} />); }); },
    dispose() { view.unmount(); engine.mockRestore(); controller.dispose(); viewStore.dispose(); },
  };
}

function spyWaitResources(scroller: HTMLElement, controller: ReturnType<typeof createPeerlessShellController>) {
  const added: { type: string; signal?: AbortSignal }[] = [];
  let activeCalls = 0, armed = false, subscribed = 0, unsubscribed = 0;
  const original = scroller.addEventListener.bind(scroller);
  const scrollerSpy = spyOn(scroller, 'addEventListener').mockImplementation(((
    type: string,
    listener: EventListenerOrEventListenerObject | null,
    options?: boolean | AddEventListenerOptions,
  ) => {
    const signal = typeof options === 'object' ? options?.signal : undefined;
    added.push({ type, signal });
    const wrapped: EventListener = event => {
      if (armed) activeCalls++;
      if (typeof listener === 'function') listener(event);
      else listener?.handleEvent(event);
    };
    original(type, wrapped, options);
  }) as typeof scroller.addEventListener);
  const docSpy = spyOn(scroller.ownerDocument, 'addEventListener');
  const originalSubscribe = controller.subscribe.bind(controller);
  const subSpy = spyOn(controller, 'subscribe').mockImplementation(listener => {
    subscribed++;
    const off = originalSubscribe(listener);
    let removed = false;
    return () => { if (!removed) { removed = true; unsubscribed++; } off(); };
  });
  return {
    added,
    assertCleaned() {
      expect(added.map(entry => entry.type)).toEqual(['wheel', 'touchstart', 'pointerdown', 'keydown']);
      expect(added.every(entry => entry.signal?.aborted)).toBe(true);
      expect(docSpy).not.toHaveBeenCalled();
      expect(subscribed).toBeGreaterThan(0);
      expect(unsubscribed).toBe(subscribed);
      armed = true;
      for (const { type } of added) fireEvent(scroller, new Event(type));
      expect(activeCalls).toBe(0);
    },
    restore() { scrollerSpy.mockRestore(); docSpy.mockRestore(); subSpy.mockRestore(); },
  };
}

for (const zoom of [1, 1.5]) {
  test(`revealParagraph resolves true on an unbuilt far page guess then refines to its real box at zoom ${zoom}`, async () => {
    const nav = revealFixture({ zoom, targetPage: 20 });
    const resources = spyWaitResources(nav.scroller, nav.controller);
    try {
      const first = nav.hostPaddingTop + (nav.boxes[20]!.top + nav.contentBounds.y) * zoom - 24;
      expect(await nav.navigation().revealParagraph('target', 'body')).toBe(true);
      expect(nav.scrolls).toEqual([first]);
      expect(nav.pagesHost.querySelector('canvas[data-page-index="20"]')).not.toBeNull();
      expect(nav.setDisplayWindow).not.toHaveBeenCalled();
      nav.buildPage(20, 600);
      expect(nav.setDisplayWindow).not.toHaveBeenCalled();
      expect(nav.scrolls).toEqual([first, nav.hostPaddingTop + (nav.boxes[20]!.top + 600) * zoom - 24]);
      resources.assertCleaned();
    } finally { resources.restore(); nav.dispose(); }
  });
}

test('revealParagraph falls back to setDisplayWindow and returns false on a hidden host', async () => {
  jest.useFakeTimers();
  const nav = revealFixture({ zoom: 1, targetPage: 20, hidden: true });
  try {
    const pending = nav.navigation().revealParagraph('target', 'body');
    expect(await nav.waitForWindowRequest(pending)).toBe('requested');
    expect(nav.setDisplayWindow.mock.calls).toEqual([[20, 21]]);
    expect(nav.scrolls).toEqual([]);
    jest.advanceTimersByTime(30_000);
    expect(await pending).toBe(false);
    expect(nav.scrolls).toEqual([]);
  } finally {
    try { nav.dispose(); } finally { jest.useRealTimers(); }
  }
});

test('revealParagraph places the first scroll right under an ancestor transform 0.8 with editor zoom 0.8', async () => {
  const nav = revealFixture({ zoom: 0.8, targetPage: 20, scale: 0.8 });
  try {
    nav.scroller.scrollTop = 500;
    nav.scrolls.length = 0;
    expect(await nav.navigation().revealParagraph('target', 'body')).toBe(true);
    expect(nav.scrolls).toEqual([nav.hostPaddingTop + (nav.boxes[20]!.top + nav.contentBounds.y) * 0.8 - 24]);
  } finally { nav.dispose(); }
});

test('revealParagraph lands both scrolls right under an ancestor CSS zoom of 1.25', async () => {
  const nav = revealFixture({ zoom: 1, targetPage: 20, scale: 1.25 });
  const resources = spyWaitResources(nav.scroller, nav.controller);
  try {
    const first = nav.hostPaddingTop + (nav.boxes[20]!.top + nav.contentBounds.y) - 24;
    expect(await nav.navigation().revealParagraph('target', 'body')).toBe(true);
    expect(nav.scrolls).toEqual([first]);
    expect(nav.pagesHost.querySelector('canvas[data-page-index="20"]')).not.toBeNull();
    nav.buildPage(20, 600);
    expect(nav.scrolls).toEqual([first, nav.hostPaddingTop + (nav.boxes[20]!.top + 600) - 24]);
    resources.assertCleaned();
  } finally { resources.restore(); nav.dispose(); }
});

test('revealParagraph corrects from the unclamped aim when the first scroll clamps at the end of the document', async () => {
  const nav = revealFixture({ zoom: 1, targetPage: 20 });
  const resources = spyWaitResources(nav.scroller, nav.controller);
  try {
    const first = nav.hostPaddingTop + (nav.boxes[20]!.top + nav.contentBounds.y) - 24;
    nav.setMaxScrollTop(first - 26);
    expect(await nav.navigation().revealParagraph('target', 'body')).toBe(true);
    expect(nav.scroller.scrollTop).toBe(first - 26);
    nav.buildPage(20, 20);
    expect(nav.scrolls).toEqual([first - 26, nav.hostPaddingTop + (nav.boxes[20]!.top + 20) - 24]);
    resources.assertCleaned();
  } finally { resources.restore(); nav.dispose(); }
});

for (const seconds of [0, 14]) for (const interruption of ['wheel', 'pointerdown', 'keydown inside scroller', 'scrollToPage', 'second jump', 'plain scrollTop write'] as const) {
  test(`revealParagraph resolves true immediately and skips the second scroll after ${interruption} ${seconds} s into the wait`, async () => {
    jest.useFakeTimers();
    const nav = revealFixture({ zoom: 1, targets: { target: 20, second: 15 } });
    const resources = spyWaitResources(nav.scroller, nav.controller);
    try {
      const first = nav.hostPaddingTop + (nav.boxes[20]!.top + nav.contentBounds.y) - 24;
      expect(await nav.navigation().revealParagraph('target', 'body')).toBe(true);
      expect(nav.scrolls).toEqual([first]);
      jest.advanceTimersByTime(seconds * 1000);
      if (interruption === 'wheel') fireEvent(nav.scroller, new Event('wheel'));
      else if (interruption === 'pointerdown') fireEvent(nav.scroller, new Event('pointerdown'));
      else if (interruption === 'keydown inside scroller') fireEvent.keyDown(nav.input, { key: 'ArrowDown' });
      else if (interruption === 'scrollToPage') nav.navigation().scrollToPage(2);
      else if (interruption === 'plain scrollTop write') nav.scroller.scrollTop = 100;
      else {
        expect(await nav.navigation().revealParagraph('second', 'body')).toBe(true);
        const secondGuess = nav.hostPaddingTop + (nav.boxes[15]!.top + nav.contentBounds.y) - 24;
        nav.buildPage(20, 600);
        expect(nav.scrolls).toEqual([first, secondGuess]);
        nav.buildPage(15, 600);
        expect(nav.scrolls).toEqual([first, secondGuess, nav.hostPaddingTop + (nav.boxes[15]!.top + 600) - 24]);
        expect(nav.setDisplayWindow).not.toHaveBeenCalled();
        expect(resources.added.every(entry => entry.signal?.aborted)).toBe(true);
        return;
      }
      const expected = [...nav.scrolls];
      nav.buildPage(20, 600);
      expect(nav.scrolls).toEqual(expected);
      resources.assertCleaned();
    } finally {
      try { resources.restore(); nav.dispose(); } finally { jest.useRealTimers(); }
    }
  });
}

test('revealParagraph gives way without a second scroll when editor zoom changes while waiting', async () => {
  const nav = revealFixture({ zoom: 1, targetPage: 20 });
  try {
    const first = nav.hostPaddingTop + (nav.boxes[20]!.top + nav.contentBounds.y) - 24;
    expect(await nav.navigation().revealParagraph('target', 'body')).toBe(true);
    nav.setZoom(1.5);
    nav.buildPage(20, 600);
    expect(nav.scrolls).toEqual([first]);
  } finally { nav.dispose(); }
});

test('revealParagraph ignores an old-version frame while waiting and corrects on the current-version frame', async () => {
  const nav = revealFixture({ zoom: 1, targetPage: 20, documentVersion: 'v1', withEditState: true });
  const resources = spyWaitResources(nav.scroller, nav.controller);
  try {
    const first = nav.hostPaddingTop + (nav.boxes[20]!.top + nav.contentBounds.y) - 24;
    expect(await nav.navigation().revealParagraph('target', 'body', false, 'v1')).toBe(true);
    nav.buildPage(20, 100, undefined, 'v0');
    expect(nav.scrolls).toEqual([first]);
    expect(resources.added.every(entry => !entry.signal?.aborted)).toBe(true);
    nav.buildPage(20, 600, undefined, 'v1');
    expect(nav.scrolls).toEqual([first, nav.hostPaddingTop + (nav.boxes[20]!.top + 600) - 24]);
    resources.assertCleaned();
  } finally { resources.restore(); nav.dispose(); }
});

test('typing while waiting for an unbuilt page does not reject a plugin scrollToParagraph or scroll again', async () => {
  const nav = revealFixture({ zoom: 1, targetPage: 20, documentVersion: 'v1' });
  const resources = spyWaitResources(nav.scroller, nav.controller);
  const plugin = createWorkerPluginGeometry(
    nav.controller, () => nav.pagesHost, () => null, () => {},
    (target, focus, expectVersion) => nav.navigation().revealParagraph(target.paraId, target.story, focus, expectVersion),
  );
  try {
    const first = nav.hostPaddingTop + (nav.boxes[20]!.top + nav.contentBounds.y) - 24;
    const pending = plugin.navigation.scrollToParagraph({ story: 'body', paraId: 'target' }, { expectVersion: 'v1' });
    const typed = new Promise<void>(resolve => setTimeout(() => {
      const view = nav.viewStore.getSnapshot();
      act(() => {
        nav.viewStore.acceptWorkerState(view.identity, {
          epoch: view.identity.epoch, version: view.version + 1, throughSeq: 1, presentedThroughSeq: 0, selection: null,
          editState: { readOnly: false, documentVersion: 'v2', toolbar: null, effectiveFormatting: null, storedMarks: null,
            canUndo: false, canRedo: false, hyperlink: null, tableContext: null },
        });
      });
      resolve();
    }, 0));
    expect(await pending).toEqual({ ok: true });
    await typed;
    nav.buildPage(20, 600);
    expect(nav.scrolls).toEqual([first]);
    resources.assertCleaned();
  } finally { plugin.dispose(); resources.restore(); nav.dispose(); }
});

test('revealParagraph stays at the first position and removes every listener after the short deadline when never built', async () => {
  jest.useFakeTimers();
  const nav = revealFixture({ zoom: 1, targetPage: 20 });
  const resources = spyWaitResources(nav.scroller, nav.controller);
  try {
    const first = nav.hostPaddingTop + (nav.boxes[20]!.top + nav.contentBounds.y) - 24;
    expect(await nav.navigation().revealParagraph('target', 'body')).toBe(true);
    jest.advanceTimersByTime(14_999);
    expect(resources.added.every(entry => !entry.signal?.aborted)).toBe(true);
    jest.advanceTimersByTime(1);
    expect(nav.scrolls).toEqual([first]);
    resources.assertCleaned();
    nav.buildPage(20, 600);
    expect(nav.scrolls).toEqual([first]);
  } finally {
    try { resources.restore(); nav.dispose(); } finally { jest.useRealTimers(); }
  }
});

test('revealParagraph stays on the first guess across a split row and corrects once the target page is built', async () => {
  const nav = revealFixture({ zoom: 1, targetPage: 20, sharedSpan: { pages: [20, 21, 22], span: [2000, 2099] } });
  const resources = spyWaitResources(nav.scroller, nav.controller);
  try {
    const guess20 = nav.hostPaddingTop + (nav.boxes[20]!.top + nav.contentBounds.y) - 24;
    expect(await nav.navigation().revealParagraph('target', 'body')).toBe(true);
    expect(nav.scrolls).toEqual([guess20]);
    nav.buildPage(20, null);
    expect(nav.scrolls).toEqual([guess20]);
    nav.buildPage(22, 600, 2000);
    expect(nav.scrolls).toEqual([guess20, nav.hostPaddingTop + (nav.boxes[22]!.top + 600) - 24]);
    expect(nav.setDisplayWindow).not.toHaveBeenCalled();
    resources.assertCleaned();
  } finally { resources.restore(); nav.dispose(); }
});

for (const [zoom, scale] of [[1, 1], [1.5, 1], [1, 0.5]] as const) {
  test(`revealParagraph scrolls an already built page immediately at zoom ${zoom} and scale ${scale}`, async () => {
    const nav = revealFixture({ zoom, targetPage: 1, builtThrough: 2, scale });
    try {
      expect(await nav.navigation().revealParagraph('target', 'body')).toBe(true);
      expect(nav.setDisplayWindow).not.toHaveBeenCalled();
      expect(nav.scrolls).toEqual([(nav.hostPaddingTop + (nav.boxes[1]!.top + 200) * zoom) * scale - 24]);
    } finally { nav.dispose(); }
  });
}

test('revealParagraph leaves nothing behind when unmounted while waiting', async () => {
  jest.useFakeTimers();
  const nav = revealFixture({ zoom: 1, targetPage: 20 });
  const resources = spyWaitResources(nav.scroller, nav.controller);
  try {
    const first = nav.hostPaddingTop + (nav.boxes[20]!.top + nav.contentBounds.y) - 24;
    expect(await nav.navigation().revealParagraph('target', 'body')).toBe(true);
    nav.unmount();
    resources.assertCleaned();
    jest.advanceTimersByTime(5_000);
    nav.buildPage(20, 600);
    expect(nav.scrolls).toEqual([first]);
  } finally {
    try { resources.restore(); nav.dispose(); } finally { jest.useRealTimers(); }
  }
});

test('revealParagraph stops waiting when the guess page is built without a rect for the target', async () => {
  const nav = revealFixture({ zoom: 1, targetPage: 20 });
  const resources = spyWaitResources(nav.scroller, nav.controller);
  try {
    const first = nav.hostPaddingTop + (nav.boxes[20]!.top + nav.contentBounds.y) - 24;
    expect(await nav.navigation().revealParagraph('target', 'body')).toBe(true);
    nav.buildPage(20, null);
    expect(nav.scrolls).toEqual([first]);
    resources.assertCleaned();
    nav.buildPage(20, 600);
    expect(nav.scrolls).toEqual([first]);
  } finally { resources.restore(); nav.dispose(); }
});

test('revealParagraph cleans up without interrupting other controller subscribers when refinement throws', async () => {
  const nav = revealFixture({ zoom: 1, targetPage: 20 });
  const resources = spyWaitResources(nav.scroller, nav.controller);
  const after = mock(() => {});
  let off = () => {};
  try {
    const first = nav.hostPaddingTop + (nav.boxes[20]!.top + nav.contentBounds.y) - 24;
    expect(await nav.navigation().revealParagraph('target', 'body')).toBe(true);
    off = nav.controller.subscribe(after);
    const failing = spyOn(displayQueries, 'createDisplayListQueries').mockImplementationOnce(() => { throw new Error('boom'); });
    try { nav.buildPage(20, 600); } finally { failing.mockRestore(); }
    expect(after).toHaveBeenCalledTimes(1);
    off(); off = () => {};
    expect(nav.scrolls).toEqual([first]);
    resources.assertCleaned();
  } finally { off(); resources.restore(); nav.dispose(); }
});

function alignedPlugin(nav: ReturnType<typeof revealFixture>, viewHeight = 600) {
  Object.defineProperty(nav.scroller, 'clientHeight', { configurable: true, value: viewHeight });
  return createWorkerPluginGeometry(
    nav.controller, () => nav.pagesHost, () => null, () => {},
    (target, focus, expectVersion, alignment) => nav.navigation().revealParagraph(target.paraId, target.story, focus, expectVersion, alignment),
  );
}

const alignments = [
  { options: { block: 'start', offset: 48 }, from: 0, place: (top: number) => top - 48 },
  { options: { offset: 48 }, from: 0, place: (top: number) => top - 48 },
  { options: { block: 'center', offset: 48 }, from: 0, place: (top: number, height: number) => top - 48 - (600 - 48 - height) / 2 },
  { options: { block: 'nearest', offset: 48 }, from: 0, place: (top: number, height: number) => top + height - 600 },
  { options: { block: 'nearest', offset: 48 }, from: 27000, place: (top: number) => top - 48 },
] as const;

for (const { options, from, place } of alignments) {
  test(`plugin scrollToParagraph with ${JSON.stringify(options)} from ${from} aligns an undrawn page's paragraph once the page is drawn`, async () => {
    const nav = revealFixture({ zoom: 1.5, targetPage: 12 });
    const plugin = alignedPlugin(nav);
    try {
      nav.scroller.scrollTop = from;
      nav.scrolls.length = 0;
      const top = (y: number) => nav.hostPaddingTop + (nav.boxes[12]!.top + y) * 1.5;
      expect(await plugin.navigation.scrollToParagraph({ story: 'body', paraId: 'target' }, { expectVersion: 'native', ...options })).toEqual({ ok: true });
      expect(nav.scrolls).toEqual([place(top(nav.contentBounds.y), 0)]);
      nav.buildPage(12, 600);
      expect(nav.scrolls).toEqual([place(top(nav.contentBounds.y), 0), place(top(600), 16 * 1.5)]);
    } finally { plugin.dispose(); nav.dispose(); }
  });
}

for (const scale of [1, 0.8, 1.25]) {
  test(`plugin scrollToParagraph keeps the requested inset on a drawn page in a container scaled by ${scale}`, async () => {
    const nav = revealFixture({ targetPage: 2, scale });
    const plugin = alignedPlugin(nav);
    try {
      nav.scroller.scrollTop = 500;
      expect(await plugin.navigation.scrollToParagraph({ story: 'body', paraId: 'target' }, { expectVersion: 'native', block: 'start', offset: 48 })).toEqual({ ok: true });
      expect(nav.scroller.scrollTop).toBeCloseTo(nav.hostPaddingTop + nav.boxes[2]!.top + 200 - 48, 6);
    } finally { plugin.dispose(); nav.dispose(); }
  });
}

test('focused plugin navigation measures the inset from the page column, not from the padding above it', async () => {
  const nav = paragraphNavigation({ ...paragraphFallback,
    navigationTarget: { loc: { story: 'body', paraId: 'target', offset: 0 }, position: 50 } });
  try {
    const column = document.createElement('div');
    column.dataset.docxCaretHost = '';
    nav.scroller.firstElementChild!.append(column);
    column.getBoundingClientRect = () => new DOMRect(0, 48 - nav.scroller.scrollTop, 200, 600);
    expect(await nav.navigation().revealParagraph('target', 'body', true, undefined, { offset: 48 })).toBe(true);
    expect(nav.scroller.scrollTop).toBe(430);
  } finally { nav.dispose(); }
});

test('focused nearest navigation is judged from where the view was before the caret was followed', async () => {
  const nav = paragraphNavigation({ ...paragraphFallback,
    navigationTarget: { loc: { story: 'body', paraId: 'target', offset: 0 }, position: 50 } });
  try {
    nav.scroller.firstElementChild!.getBoundingClientRect = () => new DOMRect(0, -nav.scroller.scrollTop, 200, 600);
    Object.defineProperty(nav.scroller, 'clientHeight', { value: 450 });
    nav.submit.mockImplementation(() => {
      nav.scroller.scrollTop = 18;
      return { status: 'submitted', ticket: { ack: Promise.resolve({ status: 'applied' }), presented: Promise.resolve('presented') } };
    });
    expect(await nav.navigation().revealParagraph('target', 'body', true, undefined, { block: 'nearest' })).toBe(true);
    expect(nav.scroller.scrollTop).toBe(0);
  } finally { nav.dispose(); }
});
