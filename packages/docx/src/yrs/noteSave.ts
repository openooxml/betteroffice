import { partText, rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../docx/wasm';
import type { BlockContent, Document } from '../types/document';
import { mainDocument } from './headerFooterSave';

const KINDS = [['footnotes', 'footnote'], ['endnotes', 'endnote']] as const;

/** The ids of the notes the model of `document` refers to, as `footnote:1`. */
function modelReferences(content: readonly BlockContent[]): Set<string> {
  const found = new Set<string>();
  const visit = (value: unknown): void => {
    if (!value || typeof value !== 'object') return;
    if (Array.isArray(value)) { value.forEach(visit); return; }
    const { type, id } = value as { type?: unknown; id?: unknown };
    if (type === 'footnoteRef' || type === 'endnoteRef') found.add(`${type.slice(0, -3)}:${id}`);
    else for (const entry of Object.values(value)) if (entry && typeof entry === 'object') visit(entry);
  };
  visit(content);
  return found;
}

const packageParts = (bytes: ArrayBuffer | undefined) =>
  bytes ? new Map(Object.entries(unzipContainer(new Uint8Array(bytes)))) : new Map<string, Uint8Array>();

const notesPart = (bytes: ArrayBuffer | undefined, key: string) => (bytes && mainDocument(bytes).partOf(key)) ?? `word/${key}.xml`;

/** The ids of every footnote in the package `opened`, the separators included. */
export function openedFootnoteIds(opened: ArrayBuffer | undefined): number[] {
  if (!opened) return [];
  const { text, partOf } = mainDocument(opened);
  const path = partOf('footnotes');
  return path ? [...text(path).matchAll(/<(?:[\w.-]+:)?footnote\s[^>]*?\bid\s*=\s*["'](-?\d+)["']/g)].map(([, id]) => Number(id)) : [];
}

/** Whether a part of `parts` other than the notes parts refers to a note. The glossary has notes of its own. */
function refersTo(parts: ReadonlyMap<string, Uint8Array>, name: string, id: number): boolean {
  const reference = new RegExp(`<(?:[\\w.-]+:)?${name}Reference\\s[^>]*?\\bid\\s*=\\s*["']${id}["']`);
  return [...parts].some(([path, bytes]) => /\.xml$/i.test(path) && !/(?:^|\/)(?:glossary\/.*|(?:foot|end)notes\.xml)$/i.test(path) &&
    reference.test(partText(bytes) ?? ''));
}

/**
 * The package `saved` without the notes whose reference was deleted since `opened`. A note without
 * a reference in `opened` stays. `known` collects the notes of every save, which `saved` can still
 * hold when undo took them out of `document`.
 */
export function withoutUnreferencedNotes(saved: ArrayBuffer, document: Document, opened: ArrayBuffer | undefined, known: Set<string>): ArrayBuffer {
  const pkg = document.package;
  for (const [key, name] of KINDS) {
    for (const note of pkg[key] ?? []) if ((note.noteType ?? 'normal') === 'normal') known.add(`${name}:${note.id}`);
  }
  if (!known.size) return saved;
  const referred = modelReferences(pkg.document.content);
  const missing = KINDS.flatMap(([key, name]) => [...known]
    .filter(note => note.startsWith(`${name}:`) && !referred.has(note))
    .map(note => ({ key, name, id: Number(note.slice(name.length + 1)) })));
  if (!missing.length) return saved;
  const parts = packageParts(saved);
  const source = packageParts(opened);
  let changed = false;
  const paths = new Map(KINDS.map(([key]) => [key, { saved: notesPart(saved, key), opened: notesPart(opened, key) }]));
  for (const { key, name, id } of missing) {
    const path = paths.get(key)!;
    if (refersTo(parts, name, id)) continue;
    const note = new RegExp(`<((?:[\\w.-]+:)?${name})(?=\\s)(?:[^>]*?\\s)?(?:[\\w.-]+:)?id\\s*=\\s*["']${id}["'][^>]*?(?:/>|>[\\s\\S]*?</\\1\\s*>)`);
    if (note.test(partText(source.get(path.opened)) ?? '') && !refersTo(source, name, id)) continue;
    const before = partText(parts.get(path.saved)) ?? '';
    const after = before.replace(note, '');
    if (after === before) continue;
    parts.set(path.saved, toBytes(after));
    changed = true;
  }
  return changed ? rezipPartsToArrayBuffer(parts) : saved;
}
