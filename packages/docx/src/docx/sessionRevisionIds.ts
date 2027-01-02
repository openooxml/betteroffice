/** Word revision ids for the tracked changes a session made, assigned as the save serializes. */

const MAX_ID = 2 ** 31;
const COMMENT_MARKERS = new Set(['commentRangeStart', 'commentRangeEnd', 'commentReference']);
const ANNOTATIONS = new Set([
  ...COMMENT_MARKERS,
  'bookmarkStart',
  'bookmarkEnd',
  'moveFromRangeStart',
  'moveFromRangeEnd',
  'moveToRangeStart',
  'moveToRangeEnd',
]);
const XML_ID = /\bw:id\s*=\s*["']\s*([+-]?\d+)\s*["']/g;
/** The id of a tracked change. */
const XML_CHANGE_ID = /<w:(?:ins|del|move\w+|cellIns|cellDel|cellMerge|\w+Change)\s[^>]*?\bw:id\s*=\s*["']\s*([+-]?\d+)\s*["']/g;

const sessionInfos = new WeakSet<object>();
let marked = false;

/** Whether the writer will assign this revision an ID. @internal */
export function isSessionRevisionInfo(info: object): boolean {
  return sessionInfos.has(info);
}

/** Notes `info` for the save; a `session` info's id is a placeholder until then. @internal */
export function markRevisionInfo<T extends object>(info: T, session: boolean): T {
  if (session) sessionInfos.add(info);
  marked = true;
  return info;
}

/** Marks in `copy`, `tree` read back from its JSON, each info that is a session's in `tree`. @internal */
export function markCopiedRevisionInfos(tree: unknown, copy: unknown): void {
  if (tree === null || typeof tree !== 'object' || copy === null || typeof copy !== 'object') return;
  if (sessionInfos.has(tree)) markRevisionInfo(copy, true);
  for (const key of Object.keys(tree)) {
    markCopiedRevisionInfos((tree as Record<string, unknown>)[key], (copy as Record<string, unknown>)[key]);
  }
}

const copiedGridChanges = new WeakSet<object>();

/** Notes that the source XML in `table.gridChange` is a copy: the save gives its change an id of its own. @internal */
export function markCopiedGridChange(table: { gridChange?: string }): void {
  copiedGridChanges.add(table);
  marked = true;
}

interface Site {
  holder: Record<string | number, unknown>;
  key: string | number;
  /** The placeholder that all sites of one revision share. */
  placeholder: unknown;
  write(id: number): unknown;
}

/**
 * Runs `write` with each session revision in `tree` given one Word id, shared
 * by all its elements, then restores the placeholders. Ids are numbered in
 * document order above every non-comment annotation id the tree holds,
 * skipping any id already in use and wrapping to the lowest free id past 2^31 - 1.
 * The ids of tracked changes in the XML of `kept`, which the tree may lack, count as well.
 * @internal
 */
export function withSessionRevisionIds<T>(tree: object, write: () => T, kept?: () => string[]): T {
  if (!marked) return write();
  const sites: Site[] = [];
  let max = 0;
  const used = new Set<number>();
  const note = (id: unknown, raisesBase = true): void => {
    if (typeof id !== 'number' || !Number.isInteger(id) || id < 0 || id >= MAX_ID) return;
    used.add(id);
    if (raisesBase && id > max) max = id;
  };
  const visit = (value: unknown, holder: Site['holder'], key: string | number): void => {
    if (typeof value === 'string') {
      if (value.includes('w:id')) for (const [, id] of value.matchAll(XML_ID)) note(Number(id));
      return;
    }
    if (value === null || typeof value !== 'object' || ArrayBuffer.isView(value)) return;
    if (sessionInfos.has(value)) {
      sites.push({ holder, key, placeholder: (value as { id?: unknown }).id, write: (id) => ({ ...value, id }) });
      return;
    }
    if (Array.isArray(value)) {
      value.forEach((entry, index) => visit(entry, value as unknown as Site['holder'], index));
      return;
    }
    const record = value as Record<string, unknown>;
    if (copiedGridChanges.has(value)) {
      const change = String(record.gridChange);
      const write = (id: number) => change.replace(/ w:id="[^"]*"/, ` w:id="${id}"`);
      sites.push({ holder: record, key: 'gridChange', placeholder: value, write });
    }
    if (typeof record.author === 'string') {
      const comment = Array.isArray(record.content);
      note(record.id, !comment);
      note(record.revisionId, !comment);
    } else if (typeof record.type === 'string' && ANNOTATIONS.has(record.type)) {
      note(record.id, !COMMENT_MARKERS.has(record.type));
    }
    // The opened parts that a save looks something up in take no id: they are not written.
    for (const child of Object.keys(record)) if (child !== 'openedFields') visit(record[child], record, child);
  };
  visit(tree, {}, '');
  if (sites.length === 0) return write();
  for (const xml of kept?.() ?? []) for (const [, id] of xml.matchAll(XML_CHANGE_ID)) note(Number(id));
  let next = max;
  const ids = new Map<unknown, number>();
  for (const { placeholder } of sites) {
    if (ids.has(placeholder)) continue;
    do {
      next = next + 1 < MAX_ID ? next + 1 : 1;
      if (next === max) throw new RangeError('no Word revision ids left in range');
    } while (used.has(next));
    ids.set(placeholder, next);
  }
  const placeholders = sites.map(({ holder, key }) => holder[key]);
  for (const site of sites) site.holder[site.key] = site.write(ids.get(site.placeholder)!);
  try {
    return write();
  } finally {
    sites.forEach(({ holder, key }, index) => { holder[key] = placeholders[index]; });
  }
}
