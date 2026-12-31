import type { Document } from '../types/document';

const RELATIONSHIP_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes';

const idsOf = (document: Document) => new Set((document.package.footnotes ?? []).map(({ id }) => id));

/** Whether `story` is the text of a footnote that `opened` does not have. @internal */
export function isAddedFootnote(story: string, opened: Document): boolean {
  return /^fn:\d+$/.test(story) && !opened.package.footnotes?.some(({ id }) => footnoteId(story) === id);
}

const footnoteId = (story: string) => Number(story.slice('fn:'.length));

/** On a footnote that `withAddedFootnotes` found added. Neither the shared document nor a file holds it. */
const ADDED = Symbol('added footnote');

/** The ids of the footnotes in `document` that were added since its file was opened. @internal */
export function addedFootnoteIds(document: Document): ReadonlySet<number> {
  return new Set((document.package.footnotes ?? []).flatMap((note) => (ADDED in note ? [note.id] : [])));
}

/**
 * `document` with exactly the footnotes added since `opened` whose text is one of `stories`. The shared
 * document keeps its list of notes as one value, which loses a note when two people add one at the same moment.
 * @internal
 */
export function withAddedFootnotes(document: Document, opened: Document, stories: readonly string[]): Document {
  const own = idsOf(opened);
  const live = new Set(stories.filter((story) => isAddedFootnote(story, opened)).map(footnoteId));
  const listed = document.package.footnotes ?? [];
  const kept = listed.filter(({ id }) => own.has(id) || live.has(id));
  const missing = [...live].filter((id) => !kept.some((note) => note.id === id)).sort((a, b) => a - b);
  if (!live.size && kept.length === listed.length) return document;
  const relationships = new Map(document.package.relationships);
  if (missing.length && ![...relationships.values()].some(({ type }) => type === RELATIONSHIP_TYPE)) {
    const id = 'rIdPartFootnotes';
    relationships.set(id, { id, type: RELATIONSHIP_TYPE, target: 'footnotes.xml' });
  }
  return { ...document, package: { ...document.package, relationships,
    footnotes: [...kept, ...missing.map((id) => ({ type: 'footnote' as const, id, noteType: 'normal' as const, content: [] }))]
      .map((note) => (own.has(note.id) ? note : { ...note, [ADDED]: true })) } };
}

/** `document` without the footnotes added since `opened` that its text no longer refers to. @internal */
export function withoutUnusedFootnotes(document: Document, opened: Document, referred: ReadonlySet<string>): Document {
  const own = idsOf(opened);
  const footnotes = document.package.footnotes?.filter(({ id }) => own.has(id) || referred.has(`footnote:${id}`));
  return { ...document, package: { ...document.package, footnotes } };
}
