import { isEngineTrap } from '@betteroffice/shared/office-session/trap';
import { yrsIdToNumericId } from '../layout/render/yrsSidebarProjection';
import type { TrackedChangeEntry } from '../utils/comments';
import type { YrsRevisionInfo, YrsStorySegment } from './index';
import type { ResidentEngineSession } from './residentEngineSession';
import { endnoteStoryId, footnoteStoryId } from './storyAttributes';

type ListedEngine = Pick<ResidentEngineSession, 'geometryReader' | 'proposalEngine' | 'paragraphUnit' | 'paragraphSegments'>;

/** The lists of tracked changes a page was given, and what somebody else changed in them since. */
interface ReviewLists {
  /** The number of each list, by the document version it was read at. */
  numbers: Map<string, number>;
  last: number;
  /** Each change as last looked at, with the last list that may show it otherwise; null until others edit. */
  known: Map<string, { content: string; altered: number }> | null;
  /** The changes somebody else decided, with the last list that may show them. */
  gone: Map<string, number>;
  /** The two halves of each replacement that one card showed, by their numeric ids, for each list and in the latest one. */
  cards: Map<string, ReadonlyMap<number, number>>;
  shown: ReadonlyMap<number, number>;
  /** Whether others edited the document since that look. */
  pending: boolean;
  /** The version at that look or right after the last edit of others. */
  at: string;
}

const REMEMBERED_LISTS = 10_000;
/** Kept on the engine: the worker and the session it drives may each run their own copy of this module. */
const REVIEW_LISTS: unique symbol = Symbol.for('betteroffice.docx.reviewLists');
const keeper = (engine: ListedEngine) => engine.geometryReader as { [REVIEW_LISTS]?: ReviewLists };

/** Remembers that a page is given the tracked changes as they are now. */
export function rememberReviewList(engine: ListedEngine): void {
  const version = engine.proposalEngine.version();
  const lists = keeper(engine)[REVIEW_LISTS] ??= { numbers: new Map(), last: 0, known: null, gone: new Map(), cards: new Map(), shown: new Map(), pending: false, at: version };
  if (lists.pending) look(engine, lists, true);
  if (lists.numbers.has(version)) return;
  lists.numbers.set(version, ++lists.last);
  if (lists.numbers.size > REMEMBERED_LISTS) {
    const oldest = lists.numbers.keys().next().value!;
    lists.numbers.delete(oldest);
    lists.cards.delete(oldest);
  }
}

/** Remembers which changes the cards of the current list show together: one press decides both. */
export function rememberReviewCards(engine: ListedEngine, entries: readonly TrackedChangeEntry[]): void {
  const lists = keeper(engine)[REVIEW_LISTS];
  const version = engine.proposalEngine.version();
  if (!lists?.numbers.has(version)) return;
  const halves = entries.flatMap(({ revisionId, insertionRevisionId }) =>
    insertionRevisionId == null ? [] : [[revisionId, insertionRevisionId], [insertionRevisionId, revisionId]] as const);
  // Most lists show the cards of the one before.
  if (halves.length !== lists.shown.size || halves.some(([half, other]) => lists.shown.get(half) !== other)) lists.shown = new Map(halves);
  lists.cards.set(version, lists.shown);
}

/** Runs `merge`, an edit of somebody else, apart from the edits made here before it. */
export function mergeBesideReviewLists<T>(engine: ListedEngine, merge: () => T): T {
  const lists = keeper(engine)[REVIEW_LISTS];
  if (!lists) return merge();
  const version = engine.proposalEngine.version();
  if (!lists.known || (!lists.pending && lists.at !== version)) look(engine, lists, false);
  try {
    return merge();
  } finally {
    const merged = engine.proposalEngine.version();
    if (merged !== version) {
      lists.pending = true;
      lists.at = merged;
    }
  }
}

/** Why a decision on a change seen in the list of `version` must not be made, or null when nobody else altered it, or what its card shows with it, since. */
export function refuseUnseenChange(engine: ListedEngine, revisionId: string, version: string): string | null {
  if (version === engine.proposalEngine.version()) return null;
  const lists = keeper(engine)[REVIEW_LISTS];
  if (lists?.pending) look(engine, lists, true);
  const seen = lists?.numbers.get(version);
  if (!lists || seen === undefined) return 'stale-version';
  const altered = (id: string) => seen <= (lists.known?.get(id)?.altered ?? lists.gone.get(id) ?? 0);
  const half = lists.cards.get(version)?.get(yrsIdToNumericId(revisionId));
  const halves = half === undefined ? [] : [...lists.known?.keys() ?? [], ...lists.gone.keys()].filter((id) => yrsIdToNumericId(id) === half);
  return [revisionId, ...halves].some(altered) ? 'changed-revision' : null;
}

function look(engine: ListedEngine, lists: ReviewLists, byOthers: boolean): void {
  const known: NonNullable<ReviewLists['known']> = new Map();
  try {
    for (const [revisionId, content] of changeContents(engine)) {
      const before = lists.known?.get(revisionId);
      const altered = byOthers && before?.content !== content ? lists.last : before?.altered ?? 0;
      known.set(revisionId, { content, altered });
      lists.gone.delete(revisionId);
    }
    if (byOthers) for (const revisionId of lists.known?.keys() ?? []) if (!known.has(revisionId)) lists.gone.set(revisionId, lists.last);
  } catch (error) {
    if (isEngineTrap(error)) throw error;
    // Without the contents no older list can be vouched for.
    known.clear();
    lists.numbers.clear();
  }
  Object.assign(lists, { known, pending: false, at: engine.proposalEngine.version() });
}

/** Everything each tracked change holds, without the marks of other changes on it. One that cannot be read never reads the same twice. */
function changeContents(engine: ListedEngine): Map<string, string> {
  const revisions = engine.geometryReader.listRevisions();
  const paragraphs = new Map<string, Map<number, YrsStorySegment[]>>();
  const placed = revisions.map((revision) => {
    const { story, range } = revision;
    const first = engine.paragraphUnit(story, range.start.paraId);
    const last = Math.max(first, isParagraphChange(revision) ? first : engine.paragraphUnit(story, range.end.paraId));
    const units = paragraphs.get(story) ?? new Map<number, YrsStorySegment[]>();
    paragraphs.set(story, units);
    for (let index = first; index <= last && index >= 0; index += 1) units.set(index, []);
    return { revision, first, last };
  });
  for (const [story, units] of paragraphs) {
    const indices = [...units.keys()].sort((left, right) => left - right);
    engine.paragraphSegments(story, indices).forEach((segments, at) => units.set(indices[at]!, segments));
  }
  const sites = new Map<string, unknown[]>();
  for (const { revision, first, last } of placed) {
    const { revisionId, kind, author, story, range } = revision;
    let parts: YrsStorySegment[] = [];
    for (let index = first; index <= last && index >= 0; index += 1) {
      const segments = paragraphs.get(story)!.get(index)!;
      parts.push(...isParagraphChange(revision) ? segments.slice(-1)
        : cut(segments, index === first ? range.start.offset : 0, index === last ? range.end.offset : Infinity));
    }
    if (isRowChange(revision)) {
      const marked = (segment: YrsStorySegment) => segment.kind !== 'text' && segment.kind !== 'pilcrow' && markedRows(segment.payload, revisionId).length > 0;
      parts = parts.filter(marked);
      // A table behind the last paragraph of its story belongs to no paragraph.
      if (!parts.length) parts = engine.geometryReader.storySegments(story).filter(marked);
    }
    const held: Piece[] = parts.length ? [] : [['unread', engine.proposalEngine.version()]];
    parts.forEach((segment) => addPiece(held, engine, segment, revision));
    const site = [kind, author, story, held];
    const known = sites.get(revisionId);
    if (known) known.push(site);
    else sites.set(revisionId, [site]);
  }
  return new Map([...sites].map(([revisionId, held]) => [revisionId, stable(held)]));
}

type Piece = [attributes: string, content: string];

const isParagraphChange = ({ kind }: YrsRevisionInfo) => kind === 'pPrIns' || kind === 'pPrDel' || kind === 'pPrChange';
const isRowChange = ({ kind }: YrsRevisionInfo) => kind === 'trIns' || kind === 'trDel' || kind === 'tableIns' || kind === 'tableDel';

/** The part of a paragraph's segments from `from` to `to`, in story units. */
function cut(segments: readonly YrsStorySegment[], from: number, to: number): YrsStorySegment[] {
  const part: YrsStorySegment[] = [];
  let offset = 0;
  for (const segment of segments) {
    const length = segment.kind === 'text' ? segment.text.length : 1;
    if (offset < to && offset + length > from) {
      part.push(segment.kind === 'text' ? { ...segment, text: segment.text.slice(Math.max(0, from - offset), to - offset) } : segment);
    }
    offset += length;
  }
  return part;
}

function addPiece(pieces: Piece[], engine: ListedEngine, segment: YrsStorySegment, revision: YrsRevisionInfo): void {
  const attributes = stable(withoutOtherMarks(segment.attributes, revision.revisionId));
  if (segment.kind === 'text') {
    const last = pieces.at(-1);
    if (last?.[0] === attributes) last[1] += segment.text;
    else pieces.push([attributes, segment.text]);
    return;
  }
  const payload = segment.kind === 'pilcrow' ? withoutOtherMarks(segment.properties, revision.revisionId)
    : revision.kind === 'trIns' || revision.kind === 'trDel' ? { rows: markedRows(segment.payload, revision.revisionId) } : segment.payload;
  // An object ends the text before it, so its attributes never equal those of text.
  pieces.push([`${segment.kind} ${attributes}`, stable([payload, heldStories(payload).map((story) => storyContent(engine, story))])]);
}

/** Everything `story`, met inside `outer`, holds; null for one that is not there or that holds itself. */
function storyContent(engine: ListedEngine, story: string, outer: readonly string[] = []): unknown {
  if (outer.includes(story) || !engine.geometryReader.hasStory(story)) return null;
  return engine.geometryReader.storySegments(story).map((segment) =>
    segment.kind === 'text' ? segment
      : segment.kind === 'pilcrow' ? { ...segment, paraId: undefined }
      : [segment, heldStories(segment.payload).map((held) => storyContent(engine, held, [...outer, story]))]);
}

/** The stories of the cells, the block control or the note that `payload` holds. */
function heldStories(payload: unknown): string[] {
  if (Array.isArray(payload)) return payload.flatMap(heldStories);
  if (!payload || typeof payload !== 'object') return [];
  return Object.entries(payload).flatMap(([key, value]) => {
    if (key === 'story' && typeof value === 'string') return [value];
    if (key === 'footnoteRefId') return [footnoteStoryId(String(value))];
    return key === 'endnoteRefId' ? [endnoteStoryId(String(value))] : heldStories(value);
  });
}

const MARKS = ['ins', 'del', 'rPrChange', 'pPrIns', 'pPrDel', 'pPrChange'];

function markId(mark: unknown): string | undefined {
  const named = mark && typeof mark === 'object' ? ((mark as { info?: unknown }).info ?? mark) as { id?: unknown; revisionId?: unknown } : undefined;
  const id = named?.id ?? named?.revisionId;
  return id === undefined || id === null ? undefined : String(id);
}

function withoutOtherMarks(attributes: Record<string, unknown>, revisionId: string): Record<string, unknown> {
  return Object.fromEntries(Object.entries(attributes).flatMap(([key, value]) => {
    if (!MARKS.includes(key)) return [[key, value]];
    if (Array.isArray(value)) {
      const own = value.filter((mark) => markId(mark) === revisionId);
      return own.length ? [[key, own]] : [];
    }
    return markId(value) === revisionId ? [[key, true]] : [];
  }));
}

function markedRows(payload: Record<string, unknown>, revisionId: string): unknown[] {
  const rows = Array.isArray(payload.rows) ? payload.rows as Array<{ trPr?: Record<string, unknown> }> : [];
  return rows.filter(({ trPr }) => markId(trPr?.trIns) === revisionId || markId(trPr?.trDel) === revisionId);
}

/** JSON whose object keys are in order, so that equal values read equal. */
function stable(value: unknown): string {
  return JSON.stringify(value, (_key, held: unknown) => (held && typeof held === 'object' && !Array.isArray(held)
    ? Object.fromEntries(Object.entries(held).sort(([left], [right]) => (left < right ? -1 : 1))) : held));
}
