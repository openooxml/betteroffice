import type { Document } from '../types/document';
import type { YrsLoc, YrsStorySegment } from './index';
import type { ResidentEngineSession } from './residentEngineSession';
import { ensurePartDocument, type ResidentPartTarget } from './residentParts';
import { footnoteStoryId } from './storyAttributes';

const rootOf = (story: string): string => story.split(':')[0]!;

/** The id of the document's style with Word's built-in `name`, whose id differs per language. */
export function noteStyleId(document: Document, name: 'footnote text' | 'footnote reference'): string {
  return document.package.styles?.styles.find(style => style.name?.toLowerCase() === name)?.styleId
    ?? (name === 'footnote text' ? 'FootnoteText' : 'FootnoteReference');
}

const noteIdOf = (segment: YrsStorySegment): number | null =>
  segment.kind === 'embed' && segment.embedKind === 'noteRef' && segment.payload.footnoteRefId !== undefined
    ? Number(segment.payload.footnoteRefId) : null;

/** Whether the file has footnotes that were not read, as with `parseNotes: false`. A list with a new one would replace them. */
export function hasUnreadFootnotes(document: Document): boolean {
  return document.package.footnotes === undefined &&
    [...document.package.relationships?.values() ?? []].some(({ type }) => type.endsWith('/relationships/footnotes'));
}

/** Whether the file gives footnote `id` a mark of its own, which stands as text behind the reference. Known once `engine.loadFootnotes` has run. */
export function hasOwnMark(engine: ResidentEngineSession, id: number): boolean {
  if (engine.openedFootnotes.ownMarks.includes(id)) return true;
  const marked = (value: unknown): boolean => {
    if (!value || typeof value !== 'object') return false;
    if (Array.isArray(value)) return value.some(marked);
    const node = value as { type?: unknown; id?: unknown; customMarkFollows?: unknown };
    if (node.type === 'footnoteRef') return node.id === id && node.customMarkFollows === true;
    return Object.values(value).some(entry => typeof entry === 'object' && marked(entry));
  };
  return marked(engine.partDocument().package.document.content);
}

interface PlacedFootnote { id: number; reference: YrsLoc }

/** The first footnote reference of `story` that `matches`. */
function findReference(engine: ResidentEngineSession, story: string, matches: (id: number, offset: number, paraId: () => string) => boolean): PlacedFootnote | null {
  const segments = engine.storySegments(story);
  let offset = 0;
  for (const [index, segment] of segments.entries()) {
    if (segment.kind === 'pilcrow') { offset = 0; continue; }
    const paraId = () => {
      const end = segments.slice(index).find(entry => entry.kind === 'pilcrow');
      return end?.kind === 'pilcrow' ? end.paraId : '';
    };
    const id = noteIdOf(segment);
    if (id !== null && matches(id, offset, paraId)) return { id, reference: { story, paraId: paraId(), offset } };
    offset += segment.kind === 'text' ? segment.text.length : 1;
  }
  return null;
}

/** The footnote `at` is in, or the one whose reference is right before or after `at`. */
export function footnoteAt(engine: ResidentEngineSession, at: YrsLoc): PlacedFootnote | null {
  if (at.story.startsWith('fn:')) {
    const note = Number(at.story.split(':')[1]);
    for (const story of engine.geometryReader.storyIds().filter(story => rootOf(story) === 'body')) {
      const found = findReference(engine, story, id => id === note);
      if (found) return found;
    }
    return null;
  }
  if (rootOf(at.story) !== 'body') return null;
  for (const offset of [at.offset - 1, at.offset]) {
    const found = findReference(engine, at.story, (_, start, paraId) => start === offset && paraId() === at.paraId);
    if (found) return found;
  }
  return null;
}

/** Word's highest note id. */
const MAX_NOTE_ID = 32767;

/** A note id that is not in `used`. `shared` takes one at random, as another person may add a note at the same moment. */
function freeNoteId(used: ReadonlySet<number>, shared: boolean): number {
  for (let tries = 0; shared && tries < 100; tries++) {
    const id = crypto.getRandomValues(new Uint16Array(1))[0]! % MAX_NOTE_ID + 1;
    if (!used.has(id)) return id;
  }
  const next = Math.max(0, ...used) + 1;
  if (next <= MAX_NOTE_ID) return next;
  let id = 1;
  while (used.has(id)) id++;
  return id;
}

/** Adds an empty footnote with its reference at `at`, and returns the note and its caret. Takes a free id once `engine.loadFootnotes` has run. */
export function insertFootnote(engine: ResidentEngineSession, at: YrsLoc, shared: boolean): { target: ResidentPartTarget; caret: YrsLoc } {
  const taken = engine.geometryReader.storyIds().filter(story => story.startsWith('fn:')).map(story => Number(story.split(':')[1]));
  const { footnotes, footnoteSeparators } = engine.partDocument().package;
  const noteId = freeNoteId(new Set([...[...footnotes ?? [], ...footnoteSeparators ?? []].map(note => note.id), ...engine.openedFootnotes.ids, ...taken]), shared);
  const target = { kind: 'footnote', section: 'final', page: 0, noteId } as const;
  const document = ensurePartDocument(engine, { ...target, expectVersion: '' })!;
  const reference = noteStyleId(document, 'footnote reference');
  let index = at.offset;
  for (const paragraph of engine.geometryReader.paragraphSpans(at.story)) {
    if (paragraph.paraId === at.paraId) break;
    index += paragraph.length + 1;
  }
  engine.setPartDocument(document);
  const story = footnoteStoryId(noteId);
  const start = { paraId: engine.geometryReader.paragraphSpans(story)[0]!.paraId, offset: 0 };
  engine.applyParagraphStyle({ story, start, end: start }, noteStyleId(document, 'footnote text'));
  engine.setParagraphAttrs({ story, start, end: start }, { alignment: null });
  engine.applyRawOps(story, [{ op: 'insert', index: 0, text: ' ' }]);
  engine.applyRawOps(at.story, [{ op: 'insertEmbed', index, kind: 'noteRef', payload: { footnoteRefId: noteId }, attrs: { runStyle: { styleId: reference } } }]);
  return { target: { ...target, story }, caret: { story, paraId: start.paraId, offset: 1 } };
}
