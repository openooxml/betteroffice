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

/** The first footnote reference of `story` that `matches`. */
function findReference(engine: ResidentEngineSession, story: string, matches: (id: number, offset: number, paraId: () => string) => boolean): YrsLoc | null {
  const segments = engine.storySegments(story);
  let offset = 0;
  for (const [index, segment] of segments.entries()) {
    if (segment.kind === 'pilcrow') { offset = 0; continue; }
    const paraId = () => {
      const end = segments.slice(index).find(entry => entry.kind === 'pilcrow');
      return end?.kind === 'pilcrow' ? end.paraId : '';
    };
    const id = noteIdOf(segment);
    if (id !== null && matches(id, offset, paraId)) return { story, paraId: paraId(), offset };
    offset += segment.kind === 'text' ? segment.text.length : 1;
  }
  return null;
}

/** The reference of the footnote `at` is in, or the one right before or after `at`. */
export function footnoteReferenceAt(engine: ResidentEngineSession, at: YrsLoc): YrsLoc | null {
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

/** Adds an empty footnote with its reference at `at`, and returns the note and its caret. Takes a free id once `engine.loadFootnoteIds` has run. */
export function insertFootnote(engine: ResidentEngineSession, at: YrsLoc): { target: ResidentPartTarget; caret: YrsLoc } {
  const taken = engine.geometryReader.storyIds().filter(story => story.startsWith('fn:')).map(story => Number(story.split(':')[1]));
  const noteId = Math.max(0, ...(engine.partDocument().package.footnotes ?? []).map(note => note.id), ...engine.openedFootnoteIds, ...taken) + 1;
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
  engine.applyRawOps(at.story, [{ op: 'insertEmbed', index, kind: 'noteRef', payload: { footnoteRefId: noteId, keepsRunStyle: true }, attrs: { runStyle: { styleId: reference } } }]);
  return { target: { ...target, story }, caret: { story, paraId: start.paraId, offset: 1 } };
}
