import { expect, spyOn, test } from 'bun:test';
import type { DisplayList, DisplayPage } from '../layout/render/displayList';
import { createDisplayListQueries, type DisplayListQueries } from '../layout/render/displayListQueries';
import { loadRustDisplayListQueryEngine } from '../layout/render/rustDisplayList';
import {
  RESIDENT_QUERY_STORE_PAGES,
  releaseResidentCaretQueries,
  releaseResidentDisplayListQueries,
  residentCaretQueries,
  residentDisplayListQueries,
  type DrawnPages,
} from './residentDisplayListQueries';

const shown = (displayList: DisplayList, frameEpoch = 1) => ({ displayList, frameEpoch });

function textPage(pageIndex: number): DisplayPage {
  return {
    pageIndex,
    width: 816,
    height: 1056,
    primitives: [{
      kind: 'text', text: `Page ${pageIndex}`, x: 100, baselineY: 100, width: 80, font: '400 16px Arial',
      color: '#000000', docStart: pageIndex * 20 + 1, docEnd: pageIndex * 20 + 8,
    } as DisplayPage['primitives'][number]],
  };
}

async function countedStore() {
  const engine = await loadRustDisplayListQueryEngine();
  const original = { open: engine.openDisplayList, update: engine.updateDisplayList, close: engine.closeDisplayList };
  const calls = { open: 0, close: 0 };
  const parsed = new Map<number, Set<number>>();
  engine.openDisplayList = (json: string) => {
    calls.open += 1;
    const handle = original.open!.call(engine, json);
    parsed.set(handle, new Set((JSON.parse(json) as { pages: DisplayPage[] }).pages
      .flatMap((page, index) => page.primitives.length ? [index] : [])));
    return handle;
  };
  engine.updateDisplayList = (handle: number, json: string) => {
    original.update!.call(engine, handle, json);
    const update = JSON.parse(json) as { keep?: boolean; replace?: [number, DisplayPage][]; reuse?: [number, number][] };
    const before = parsed.get(handle) ?? new Set<number>();
    const after = update.keep ? before : new Set((update.reuse ?? []).flatMap(([next, from]) => before.has(from) ? [next] : []));
    for (const [index, page] of update.replace ?? []) {
      if (page.primitives.length) after.add(index);
      else after.delete(index);
    }
    parsed.set(handle, after);
  };
  engine.closeDisplayList = (handle: number) => {
    calls.close += 1;
    parsed.delete(handle);
    original.close!.call(engine, handle);
  };
  const restore = () => {
    engine.openDisplayList = original.open;
    engine.updateDisplayList = original.update;
    engine.closeDisplayList = original.close;
  };
  return { calls, parsed, restore };
}

test('a session keeps one query engine per display list, builds the next from it and closes it on release', async () => {
  const store = await countedStore();
  try {
    const owner = {};
    const pages = [0, 1, 2].map(textPage);
    const list = { pages };
    const first = residentDisplayListQueries(owner, shown(list));
    first.rangeRects(2, 5);
    expect(residentDisplayListQueries(owner, shown(list))).toBe(first);
    const next = residentDisplayListQueries(owner, shown({ pages: [...pages] }));
    expect(next).not.toBe(first);
    expect(next.rangeRects(2, 5)).toEqual(first.rangeRects(2, 5));
    expect(store.calls.open).toBe(1);
    expect([...store.parsed.values()].map((indices) => [...indices])).toEqual([[0]]);
    releaseResidentDisplayListQueries(owner);
    expect(store.calls.close).toBe(1);
    expect(store.parsed.size).toBe(0);
  } finally { store.restore(); }
});

test('a session parses at most its page cap of a long document', async () => {
  const store = await countedStore();
  try {
    const owner = {};
    const pages = Array.from({ length: RESIDENT_QUERY_STORE_PAGES * 3 }, (_, index) => textPage(index));
    let list = { pages };
    for (let index = 0; index < pages.length; index += 1) {
      list = { pages: [...pages] };
      expect(residentDisplayListQueries(owner, shown(list)).rangeRects(index * 20 + 2, index * 20 + 5)).toHaveLength(1);
      const held = [...store.parsed.values()];
      expect(held).toHaveLength(1);
      expect(held[0]!.size).toBeLessThanOrEqual(RESIDENT_QUERY_STORE_PAGES);
      expect(held[0]!.has(index)).toBe(true);
    }
    releaseResidentDisplayListQueries(owner);
    expect(store.parsed.size).toBe(0);
  } finally { store.restore(); }
});

function malformedPage(pageIndex: number): DisplayPage {
  const page = textPage(pageIndex);
  return { ...page, primitives: page.primitives.map((primitive) => ({ ...primitive, table: { tableId: 't0' } }) as DisplayPage['primitives'][number]) };
}

test('a session closes a query engine whose read failed and answers the next query from a fresh one', async () => {
  await loadRustDisplayListQueryEngine();
  const built: { queries: DisplayListQueries; donor: DisplayListQueries | null | undefined; disposed: boolean }[] = [];
  const create: typeof createDisplayListQueries = (...args) => {
    const queries = createDisplayListQueries(...args);
    const entry = { queries, donor: args[2], disposed: false };
    const dispose = queries.dispose;
    queries.dispose = () => {
      entry.disposed = true;
      dispose();
    };
    built.push(entry);
    return queries;
  };
  const owner = {};
  const list = { pages: [textPage(0), malformedPage(1)] };
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const failed = residentDisplayListQueries(owner, shown(list), create);
    expect(failed.rangeRects(22, 25)).toEqual([]);
    expect(failed.sourceState().status).toBe('error');
    const again = residentDisplayListQueries(owner, shown(list), create);
    expect(again).not.toBe(failed);
    expect(built.map((entry) => [entry.donor ?? null, entry.disposed])).toEqual([[null, true], [null, false]]);
    expect(again.rangeRects(22, 25)).toEqual([]);
    expect(again.sourceState().status).toBe('error');
    const healthy = residentDisplayListQueries(owner, shown(list), create);
    expect(healthy).not.toBe(again);
    expect(built.map((entry) => [entry.donor ?? null, entry.disposed])).toEqual([[null, true], [null, true], [null, false]]);
    expect(healthy.rangeRects(2, 5)).toHaveLength(1);
    expect(healthy.sourceState().status).toBe('ready');
    expect(residentDisplayListQueries(owner, shown(list), create)).toBe(healthy);
    expect(built).toHaveLength(3);
  } finally {
    warn.mockRestore();
    releaseResidentDisplayListQueries(owner);
  }
});

test('a session answers a hit on a page of its list after eight later lists opened in the same store', async () => {
  await loadRustDisplayListQueryEngine();
  const owner = {};
  const list = { pages: [textPage(0), textPage(1)] };
  const others = Array.from({ length: 8 }, () => ({}));
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const first = residentDisplayListQueries(owner, shown(list));
    expect(first.rangeRects(2, 5)).toHaveLength(1);
    for (const other of others) {
      expect(residentDisplayListQueries(other, shown({ pages: [textPage(0)] })).rangeRects(2, 5)).toHaveLength(1);
    }
    const hit = first.hitTestRegions(1, 120, 95);
    expect(hit?.region).toBe('body');
    expect(hit?.pos).toBeGreaterThanOrEqual(21);
    expect(hit?.pos).toBeLessThanOrEqual(28);
    expect(first.sourceState().status).toBe('ready');
    expect(residentDisplayListQueries(owner, shown(list))).toBe(first);
  } finally {
    warn.mockRestore();
    for (const other of others) releaseResidentDisplayListQueries(other);
    releaseResidentDisplayListQueries(owner);
  }
});

test('the engine answers for the frame it drew last, and every other frame is answered from the store', async () => {
  const store = await countedStore();
  const asked: string[] = [];
  let epoch = 1;
  const own = (name: string, answer: string) => () => { asked.push(name); return answer; };
  const drawnPages: DrawnPages = {
    frameEpoch: () => epoch,
    displayHitTestRegionsJson: own('hit', '{"region":"body","pos":7,"target":"text"}'),
    displayVerticalMoveJson: own('move', '{"position":9,"goalX":1}'),
    displayRangeRectsOnPagesJson: (_from, _to, first, last) => {
      asked.push(`range on pages ${first} to ${last}`);
      return '[{"pageIndex":0,"x":1,"y":2,"width":3,"height":4}]';
    },
    displayRangeRectsRegionJson: own('region', '[]'),
  };
  const owner = { drawnPages };
  try {
    const first = shown({ pages: [textPage(0)] });
    const queries = residentDisplayListQueries(owner, first);
    expect(queries.hitTestRegions(0, 120, 95)?.pos).toBe(7);
    expect(queries.verticalMove(2, 'down')?.position).toBe(9);
    expect(queries.rangeRects(2, 5)).toEqual([{ pageIndex: 0, x: 1, y: 2, width: 3, height: 4 }]);
    expect(queries.rangeRects(400, 410), 'positions no page holds').toEqual([]);
    queries.rangeRectsOnPages?.(2, 5, 0, 0);
    queries.hfRangeRects('header', 'rId1', 0, 3);
    expect(asked).toEqual(['hit', 'move', 'range on pages 0 to 0', 'range on pages 0 to 0', 'region']);
    expect(store.calls.open, 'pages sent for the frame the engine drew last').toBe(0);

    epoch = 0;
    expect(queries.rangeRects(2, 5)[0]?.x, 'a drawing the engine has not finished').toBe(100 + 80 / 6);
    epoch = 2;
    expect(queries.rangeRects(2, 5)[0]?.x, 'a frame older than the drawing').toBe(100 + 80 / 6);
    expect(asked).toHaveLength(5);
    expect(store.calls.open).toBe(1);
    const next = residentDisplayListQueries(owner, shown({ pages: [textPage(0)] }, 2));
    expect(next.rangeRects(2, 5)[0]?.x).toBe(1);
  } finally {
    releaseResidentDisplayListQueries(owner);
    store.restore();
  }
  expect(store.parsed.size).toBe(0);
});

test('a question the engine refuses is asked of the store, and an engine that trapped is asked no more', async () => {
  const store = await countedStore();
  const quiet = [spyOn(console, 'warn').mockImplementation(() => {}), spyOn(console, 'error').mockImplementation(() => {})];
  const failing = (error: Error): DrawnPages => {
    const fail = () => { throw error; };
    return { frameEpoch: () => 1, displayHitTestRegionsJson: fail, displayVerticalMoveJson: fail,
      displayRangeRectsOnPagesJson: fail, displayRangeRectsRegionJson: fail };
  };
  const refusing = { drawnPages: failing(new Error('resident display list is not built')) };
  const trapped = { drawnPages: failing(new WebAssembly.RuntimeError('unreachable')) };
  try {
    const refused = residentDisplayListQueries(refusing, shown({ pages: [textPage(0), malformedPage(1)] }));
    expect(refused.rangeRects(2, 5)).toHaveLength(1);
    expect(refused.sourceState().status).toBe('ready');
    expect(store.calls.open).toBe(1);
    expect(refused.rangeRects(22, 25)).toEqual([]);
    expect(refused.sourceState().status, 'a question the store refuses as well').toBe('error');
    const dead = residentDisplayListQueries(trapped, shown({ pages: [textPage(0)] }));
    expect(dead.rangeRects(2, 5)).toEqual([]);
    expect(dead.rangeRects(2, 5)).toEqual([]);
    expect(dead.sourceState().status).toBe('error');
    expect(store.calls.open, 'pages sent into an engine that trapped').toBe(1);
  } finally {
    releaseResidentDisplayListQueries(refusing);
    releaseResidentDisplayListQueries(trapped);
    for (const spy of quiet) spy.mockRestore();
    store.restore();
  }
});

test('a caller that keeps the queries of an older frame gets the same answers with and without the pages of the engine', async () => {
  const store = await countedStore();
  const lists = [{ pages: [textPage(0), textPage(1)] }, { pages: [textPage(2), textPage(0)] }];
  /** An engine that drew `lists[drawn() - 1]` last, or nothing that a frame shows. */
  const engine = (drawn: () => number): DrawnPages => {
    const answer = (read: (queries: DisplayListQueries) => unknown) => {
      const queries = createDisplayListQueries(lists[drawn() - 1]!);
      try { return JSON.stringify(read(queries)); } finally { queries.dispose(); }
    };
    return {
      frameEpoch: drawn,
      displayHitTestRegionsJson: (page, x, y) => answer((queries) => queries.hitTestRegions(page, x, y)),
      displayVerticalMoveJson: (position, direction, x) => answer((queries) => queries.verticalMove(position, direction, x)),
      displayRangeRectsOnPagesJson: (from, to, first, last) => answer((queries) => queries.rangeRectsOnPages!(from, to, first, last)),
      displayRangeRectsRegionJson: () => '[]',
    };
  };
  const answers = (owner: object, draw: (epoch: number) => void = () => {}) => {
    const ask = (queries: DisplayListQueries) =>
      [queries.rangeRects(2, 5), queries.rangeRects(22, 25), queries.hitTestRegions(0, 120, 95), queries.sourceState().status];
    draw(1);
    const older = residentDisplayListQueries(owner, shown(lists[0]!, 1));
    const all = [ask(older)];
    draw(2);
    for (let turn = 0; turn < 2; turn += 1) {
      all.push(ask(residentDisplayListQueries(owner, shown(lists[1]!, 2))));
      all.push(ask(older));
    }
    releaseResidentDisplayListQueries(owner);
    return all;
  };
  try {
    const without = answers({});
    expect(without[0]![0]).toHaveLength(1);
    expect(without[2], 'the older queries hand on to the newer ones').toEqual(without[1]!);
    expect(without[1]).not.toEqual(without[0]!);
    let drawn = 0;
    expect(answers({ drawnPages: engine(() => drawn) }, (epoch) => { drawn = epoch; }), 'drawn').toEqual(without);
    expect(answers({ drawnPages: engine(() => 0) }), 'never the drawn frame').toEqual(without);
  } finally { store.restore(); }
});

test('queries of an older frame that are disposed leave the newer ones their stored list', async () => {
  const store = await countedStore();
  const engine = await loadRustDisplayListQueryEngine();
  const unasked = () => { throw new Error('asked although its frame is not the drawn one'); };
  const drawnPages: DrawnPages = { frameEpoch: () => 0, displayHitTestRegionsJson: unasked, displayVerticalMoveJson: unasked,
    displayRangeRectsOnPagesJson: unasked, displayRangeRectsRegionJson: unasked };
  const owner = { drawnPages };
  const whole = spyOn(engine, 'rangeRectsJson');
  try {
    const older = residentDisplayListQueries(owner, shown({ pages: [textPage(0)] }, 1));
    older.rangeRects(2, 5);
    const newer = residentDisplayListQueries(owner, shown({ pages: [textPage(0), textPage(1)] }, 2));
    expect(newer.rangeRects(22, 25)).toHaveLength(1);
    expect([older.pageCount(), older.displayList.pages.length], 'the pages an older frame speaks of').toEqual([2, 2]);
    older.dispose();
    expect(store.parsed.size).toBe(1);
    expect(newer.rangeRects(22, 25)).toHaveLength(1);
    expect(older.rangeRects(22, 25)).toHaveLength(1);
    expect(whole, 'questions that take the whole list along').not.toHaveBeenCalled();
    newer.dispose();
    expect(store.parsed.size).toBe(0);
    expect(newer.rangeRects(22, 25), 'asked again after it was disposed').toHaveLength(1);
    expect(whole).not.toHaveBeenCalled();
  } finally {
    releaseResidentDisplayListQueries(owner);
    whole.mockRestore();
    store.restore();
  }
  expect(store.parsed.size).toBe(0);
});

test('the store that answered for another frame is closed by the next answer from the drawn pages', async () => {
  const store = await countedStore();
  let epoch = 1;
  const drawnPages: DrawnPages = { frameEpoch: () => epoch, displayHitTestRegionsJson: () => 'null',
    displayVerticalMoveJson: () => 'null', displayRangeRectsOnPagesJson: () => '[]', displayRangeRectsRegionJson: () => '[]' };
  const owner = { drawnPages };
  try {
    const first = residentDisplayListQueries(owner, shown({ pages: [textPage(0)] }, 1));
    epoch = 2;
    expect(first.rangeRects(2, 5)).toHaveLength(1);
    expect(store.parsed.size).toBe(1);
    residentDisplayListQueries(owner, shown({ pages: [textPage(0)] }, 2)).rangeRects(2, 5);
    expect(store.parsed.size, 'lists left in the store').toBe(0);
    epoch = 3;
    expect(first.rangeRects(2, 5), 'asked again after its store was closed').toHaveLength(1);
  } finally {
    releaseResidentDisplayListQueries(owner);
    store.restore();
  }
  expect(store.parsed.size).toBe(0);
});

test('after a trap no frame asks the engine again, neither directly nor through the store', async () => {
  const store = await countedStore();
  const quiet = [spyOn(console, 'warn').mockImplementation(() => {}), spyOn(console, 'error').mockImplementation(() => {})];
  let epoch = 1;
  let asked = 0;
  let broken = false;
  const answer = (text: string) => () => {
    asked += 1;
    if (broken) throw new WebAssembly.RuntimeError('unreachable');
    return text;
  };
  const drawnPages: DrawnPages = { frameEpoch: () => epoch, displayHitTestRegionsJson: answer('null'),
    displayVerticalMoveJson: answer('null'), displayRangeRectsOnPagesJson: answer('[]'), displayRangeRectsRegionJson: answer('[]') };
  const owner = { drawnPages };
  try {
    const older = residentDisplayListQueries(owner, shown({ pages: [textPage(0)] }, 1));
    const caret = residentCaretQueries(owner, shown({ pages: [textPage(0)] }, 1));
    older.rangeRects(2, 5);
    epoch = 2;
    const newer = residentDisplayListQueries(owner, shown({ pages: [textPage(1)] }, 2));
    broken = true;
    expect(newer.rangeRects(22, 25)).toEqual([]);
    expect(asked).toBe(2);
    for (const queries of [older, newer, caret, residentDisplayListQueries(owner, shown({ pages: [textPage(2)] }, 2))]) {
      expect(queries.rangeRects(2, 5)).toEqual([]);
      expect(queries.sourceState().status).toBe('error');
    }
    expect(asked, 'questions to the engine after it trapped').toBe(2);
    expect(store.calls.open).toBe(0);

    broken = false;
    epoch = 0;
    const next = { drawnPages: { ...drawnPages } };
    const stored = residentDisplayListQueries(next, shown({ pages: [textPage(0)] }, 1));
    const storedCaret = residentCaretQueries(next, shown({ pages: [textPage(0)] }, 1));
    expect([stored.rangeRects(2, 5), storedCaret.rangeRects(2, 5)].map((rects) => rects.length)).toEqual([1, 1]);
    expect(store.parsed.size, 'lists open in the store').toBe(2);
    residentDisplayListQueries(next, shown({ pages: [textPage(1)] }, 2));
    epoch = 2;
    broken = true;
    const calls = { ...store.calls };
    for (let turn = 0; turn < 3; turn += 1) {
      expect(stored.rangeRects(22, 25), 'an older frame hands on to the one that traps').toEqual([]);
      expect(stored.sourceState().status).toBe('error');
      expect(storedCaret.rangeRects(2, 5)).toEqual([]);
    }
    releaseResidentDisplayListQueries(next);
    releaseResidentCaretQueries(next);
    expect(store.calls, 'lists opened or closed in the engine after it trapped').toEqual(calls);
  } finally {
    releaseResidentDisplayListQueries(owner);
    releaseResidentCaretQueries(owner);
    for (const spy of quiet) spy.mockRestore();
    store.restore();
  }
});
