import type { DisplayList } from '../layout/render/displayList';
import {
  createDisplayListQueries,
  displayListQueriesHoldParsedList,
  endDisplayListQueriesLine,
  type DisplayListQueries,
} from '../layout/render/displayListQueries';
import { loadedRustDisplayListQueryEngine, type RustDisplayListQueryEngine } from '../layout/render/rustDisplayList';

/** Pages a session's query engine keeps parsed in the wasm store; the others are parsed again when a query reads them. */
export const RESIDENT_QUERY_STORE_PAGES = 12;

interface HeldQueries {
  list: DisplayList;
  engine: RustDisplayListQueryEngine | null;
  queries: DisplayListQueries;
}

const held = new WeakMap<object, HeldQueries>();

/**
 * The query engine over `list` for the session `owner`: one per display list, built by `create`
 * from the previous one so the parsed pages both lists share stay parsed. One that recorded a source
 * error is closed and the next is built fresh.
 */
export function residentDisplayListQueries(
  owner: object, list: DisplayList, create: typeof createDisplayListQueries = createDisplayListQueries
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

/** Closes the query engine of the session `owner` and the wasm store pages it holds. */
export function releaseResidentDisplayListQueries(owner: object): void {
  held.get(owner)?.queries.dispose();
  held.delete(owner);
  endDisplayListQueriesLine(owner);
}

const caretLines = new WeakMap<object, object>();

/**
 * The query engine over the `list` a caret moves in for the session `owner`. Held beside the one of
 * the drawn list, which a caret does not always move in. One that recorded a source error serves its
 * list until the next one, so a page that does not parse is not tried again for every key.
 */
export function residentCaretQueries(
  owner: object, list: DisplayList, create: typeof createDisplayListQueries = createDisplayListQueries
): DisplayListQueries {
  let line = caretLines.get(owner);
  if (!line) caretLines.set(owner, line = {});
  const current = held.get(line);
  if (current?.list === list && current.engine === loadedRustDisplayListQueryEngine()) return current.queries;
  return residentDisplayListQueries(line, list, create);
}

export function releaseResidentCaretQueries(owner: object): void {
  const line = caretLines.get(owner);
  if (line) releaseResidentDisplayListQueries(line);
}
