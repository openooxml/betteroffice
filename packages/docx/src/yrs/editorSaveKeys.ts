import type { Comment } from '../types/content';
import type { Document, Endnote, Footnote } from '../types/document';
import { withoutWatermarkPaint } from '../docx/layoutWatermarks';
import { stableStringify } from './yrsToDocument';

/** @internal */
export function editorSaveKeys(
  document: Document,
  comments?: readonly Comment[]
): { metadata: string; comments: string; commentIds: number[] } {
  const withoutContent = <T extends { content: unknown }>(part: T) => {
    const { content, ...metadata } = part;
    return metadata;
  };
  const parts = (map: Document['package']['headers']) =>
    [...(map ?? [])].map(([id, part]) => [id, withoutContent(withoutWatermarkPaint(part))]);
  const notes = (entries: (Footnote | Endnote)[] | undefined) =>
    (entries ?? []).map((note) => {
      const { verbatimXml, sourceOrdinal, ...metadata } = withoutContent(note);
      return metadata;
    });
  const { package: pkg } = document;
  const metadata = {
    finalSectionProperties: pkg.document.finalSectionProperties,
    sections: pkg.document.sections?.map(withoutContent),
    headers: parts(pkg.headers),
    footers: parts(pkg.footers),
    footnotes: notes(pkg.footnotes),
    endnotes: notes(pkg.endnotes),
    relationships: [...(pkg.relationships ?? [])],
  };
  const saved = comments ?? pkg.document.comments ?? [];
  return {
    metadata: stringify(metadata),
    comments: stringify(saved),
    commentIds: saved.map((comment) => comment.id),
  };
}

/** Whether `document` has the metadata of `opened` apart from footnotes added since. @internal */
export function addsOnlyFootnotes(document: Document, opened: string): boolean {
  const { footnotes, relationships } = JSON.parse(opened) as { footnotes: { id: number }[]; relationships: [string, unknown][] };
  const { package: pkg } = document;
  const ids = new Set(footnotes.map((note) => note.id));
  const related = new Set(relationships.map(([id]) => id));
  if (!pkg.footnotes?.some((note) => !ids.has(note.id))) return false;
  const added = editorSaveKeys({ ...document, package: {
    ...pkg,
    footnotes: pkg.footnotes.filter((note) => ids.has(note.id)),
    relationships: new Map([...(pkg.relationships ?? [])].filter(([id, { type }]) => related.has(id) || !type.endsWith('/footnotes'))),
  } }).metadata;
  return stableStringify(JSON.parse(added)) === stableStringify(JSON.parse(opened));
}

/** @internal */
export function noteSeparatorKeys(document: Document): { footnotes: string; endnotes: string } {
  return {
    footnotes: stringify(document.package.footnoteSeparators ?? []),
    endnotes: stringify(document.package.endnoteSeparators ?? []),
  };
}

function stringify(value: unknown): string {
  return JSON.stringify(value, (_key, entry) => (entry instanceof Map ? [...entry] : entry));
}
