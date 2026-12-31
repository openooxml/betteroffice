import { isWorkerEngineTrap } from '@betteroffice/shared/office-session/trap';
import type { DisplayList } from '../layout/render/displayList';
import {
  abandonDisplayListQueriesLine,
  createDisplayListQueries,
  displayListQueriesHoldParsedList,
  endDisplayListQueriesLine,
  pagesTouchingPositions,
  type DisplayListQueries,
  type ResidentDisplayListQueryEngine,
} from '../layout/render/displayListQueries';
import type { RetainedFrame } from '../layout/render/frameDelta';
import { loadedRustDisplayListQueryEngine, type RustDisplayListQueryEngine } from '../layout/render/rustDisplayList';

/** Pages a session's query engine keeps parsed in the wasm store; the others are parsed again when a query reads them. */
export const RESIDENT_QUERY_STORE_PAGES = 12;

interface HeldQueries {
  list: DisplayList;
  engine: RustDisplayListQueryEngine | null;
  queries: DisplayListQueries;
}

const held = new WeakMap<object, HeldQueries>();

/** The pages an engine drew last, and the epoch of their frame: 0 while no frame shows them. */
export interface DrawnPages extends Required<Omit<ResidentDisplayListQueryEngine, 'displayRangeRectsJson'>> {
  frameEpoch(): number;
}

type DrawnFrame = Pick<RetainedFrame, 'displayList' | 'frameEpoch'>;

const drawnQueries = new WeakMap<DisplayList, DisplayListQueries>();
/** The queries each line was asked for last. The ones before hand every question on to them. */
const newest = new WeakMap<object, { list: DisplayList; queries: DisplayListQueries }>();
/** The queries in which an engine trapped: they tell its error for every frame and ask it nothing. */
const trapped = new WeakMap<DrawnPages, DisplayListQueries>();
const caretLines = new WeakMap<object, object>();

/**
 * The queries over `frame` on a `line` of the session `owner`. Its engine answers from the pages it drew
 * while they are the ones `frame` shows; the pages of any other frame are sent to the wasm store of
 * `stored`, which also answers a question the engine refuses and is closed by the next answer from the
 * drawn pages.
 */
function drawnOrStored(
  owner: object, line: object, frame: DrawnFrame, create: typeof createDisplayListQueries, stored: () => DisplayListQueries
): DisplayListQueries {
  const { displayList, frameEpoch } = frame;
  const { drawnPages: pages } = owner as { drawnPages?: DrawnPages };
  if (!pages) return stored();
  const own = drawnQueries.get(displayList) ?? create(displayList, {
    ...pages,
    displayRangeRectsJson: (from, to) => {
      const touched = pagesTouchingPositions(displayList, from, to);
      return touched.length === 0 ? '[]' : pages.displayRangeRectsOnPagesJson(from, to, touched[0]!, touched.at(-1)!);
    },
  });
  drawnQueries.set(displayList, own);
  let store: DisplayListQueries | undefined;
  const ownAnswers = (): boolean =>
    !trapped.has(pages) && own.sourceState().status !== 'error' && pages.frameEpoch() === frameEpoch;
  const successor = (): DisplayListQueries | null => {
    const last = newest.get(line);
    return last && last.list !== displayList && !ownAnswers() ? last.queries : null;
  };
  const trappedIn = (queries: DisplayListQueries): boolean => {
    const state = queries.sourceState?.();
    if (state?.status !== 'error' || !isWorkerEngineTrap(state.error)) return false;
    trapped.set(pages, queries);
    for (const open of [owner, caretLines.get(owner)]) if (open) abandonDisplayListQueriesLine(open);
    return true;
  };
  const ask = (name: string | symbol, args: unknown[]): unknown => {
    const next = successor();
    if (next) return Reflect.get(next, name)(...args);
    const dead = trapped.get(pages);
    if (dead) return Reflect.get(dead, name)(...args);
    if (ownAnswers()) {
      const answer = Reflect.get(own, name)(...args);
      if (trappedIn(own)) return answer;
      if (!ownAnswers()) return ask(name, args);
      if (held.has(line)) closeStore(line);
      return answer;
    }
    // One that failed stays the one that is asked, so that its error is seen.
    if (!store || held.get(line)?.queries !== store) store = stored();
    const answer = Reflect.get(store, name)(...args);
    trappedIn(store);
    return answer;
  };
  const queries = new Proxy(own, {
    get: (_, name) => {
      if (name === 'dispose') return () => { if (!successor()) closeStore(line); };
      const value = Reflect.get(successor() ?? own, name);
      return typeof value === 'function' ? (...args: unknown[]) => ask(name, args) : value;
    },
  });
  newest.set(line, { list: displayList, queries });
  return queries;
}

/**
 * The query engine over `list` for the session `owner`: one per display list, built by `create`
 * from the previous one so the parsed pages both lists share stay parsed. One that recorded a source
 * error is closed and the next is built fresh.
 */
function storedQueries(
  owner: object, list: DisplayList, create: typeof createDisplayListQueries
): DisplayListQueries {
  const engine = loadedRustDisplayListQueryEngine();
  const current = held.get(owner);
  const failed = current?.queries.sourceState?.().status === 'error';
  if (current && !failed && current.list === list && current.engine === engine) return current.queries;
  const donor = current && !failed && current.engine === engine ? current.queries : null;
  const queries = create(list, engine ?? undefined, donor, owner, RESIDENT_QUERY_STORE_PAGES);
  if (donor && displayListQueriesHoldParsedList(donor)) queries.prime();
  current?.queries.dispose();
  held.set(owner, { list, engine, queries });
  return queries;
}

/** The queries over the drawn `frame` for the session `owner`. */
export function residentDisplayListQueries(
  owner: object, frame: DrawnFrame, create: typeof createDisplayListQueries = createDisplayListQueries
): DisplayListQueries {
  return drawnOrStored(owner, owner, frame, create, () => storedQueries(owner, frame.displayList, create));
}

function closeStore(line: object): void {
  held.get(line)?.queries.dispose();
  held.delete(line);
  endDisplayListQueriesLine(line);
}

/** Closes the query engine of the session `owner` and the wasm store pages it holds. */
export function releaseResidentDisplayListQueries(owner: object): void {
  closeStore(owner);
  newest.delete(owner);
}

/**
 * The query engine over the `list` a caret moves in, on the caret's own `line` beside the one of the
 * drawn list, which a caret does not always move in. One that recorded a source error serves its list
 * until the next one, so a page that does not parse is not tried again for every key.
 */
function storedCaretQueries(
  line: object, list: DisplayList, create: typeof createDisplayListQueries
): DisplayListQueries {
  const current = held.get(line);
  if (current?.list === list && current.engine === loadedRustDisplayListQueryEngine()) return current.queries;
  return storedQueries(line, list, create);
}

/** The queries over the `frame` a caret moves in for the session `owner`. */
export function residentCaretQueries(
  owner: object, frame: DrawnFrame, create: typeof createDisplayListQueries = createDisplayListQueries
): DisplayListQueries {
  let line = caretLines.get(owner);
  if (!line) caretLines.set(owner, line = {});
  const own = line;
  return drawnOrStored(owner, own, frame, create, () => storedCaretQueries(own, frame.displayList, create));
}

export function releaseResidentCaretQueries(owner: object): void {
  const line = caretLines.get(owner);
  if (line) releaseResidentDisplayListQueries(line);
}
