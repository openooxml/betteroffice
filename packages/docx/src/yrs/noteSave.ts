import { replaceModelSaveMember } from '../docx/modelSave';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../docx/wasm';
import type { BlockContent, Document } from '../types/document';
import { mainDocument } from './headerFooterSave';

const KINDS = [['footnotes', 'footnote'], ['endnotes', 'endnote']] as const;

/** The references of the blocks seen so far. A save projects only the blocks that changed since the last one anew. */
const blockReferences = new WeakMap<BlockContent, ReadonlySet<string>>();

function referencesOf(block: BlockContent): ReadonlySet<string> {
  const found = new Set<string>();
  const visit = (value: unknown): void => {
    if (!value || typeof value !== 'object') return;
    if (Array.isArray(value)) { value.forEach(visit); return; }
    const { type, id } = value as { type?: unknown; id?: unknown };
    if (type === 'footnoteRef' || type === 'endnoteRef') found.add(`${type.slice(0, -3)}:${id}`);
    else for (const entry of Object.values(value)) if (entry && typeof entry === 'object') visit(entry);
  };
  visit(block);
  return found;
}

/** The ids of the notes the model of `document` refers to, as `footnote:1`. */
export function modelReferences(content: readonly BlockContent[]): Set<string> {
  const found = new Set<string>();
  for (const block of content) {
    const references = blockReferences.get(block) ?? referencesOf(block);
    blockReferences.set(block, references);
    for (const note of references) found.add(note);
  }
  return found;
}

/** The ids of every footnote in the package `opened`, the separators included, and of those with a mark of their own. */
export function openedFootnotes(opened: ArrayBuffer | undefined): { ids: number[]; ownMarks: number[] } {
  if (!opened) return { ids: [], ownMarks: [] };
  const { text, partOf, xml } = mainDocument(opened);
  const marked = Array.from(xml.matchAll(/<(?:[\w.-]+:)?footnoteReference\s([^<>]*)/g), ([, attributes]) => attributes!)
    .filter((attributes) => /\bcustomMarkFollows\s*=\s*["'](?:1|true|on)["']/.test(attributes));
  return { ids: notesIn(text(partOf('footnotes') ?? ''), 'footnote'),
    ownMarks: marked.flatMap((attributes) => /\bid\s*=\s*["'](-?\d+)["']/.exec(attributes)?.[1] ?? []).map(Number) };
}

/** The ids of the notes in the XML of a notes part. */
const notesIn = (xml: string, name: string): number[] =>
  Array.from(xml.matchAll(new RegExp(`<(?:[\\w.-]+:)?${name}\\s[^>]*?\\bid\\s*=\\s*["'](-?\\d+)["']`, 'g')), ([, id]) => Number(id));

/** The notes that the XML of a main document refers to, as `footnote:1`. */
const referencesIn = (xml: string): Set<string> =>
  new Set(Array.from(xml.matchAll(/<(?:[\w.-]+:)?(footnote|endnote)Reference\s[^<>]*?\bid\s*=\s*["'](-?\d+)["']/g), ([, name, id]) => `${name}:${id}`));

const openedOrphans = new WeakMap<ArrayBuffer, ReadonlySet<string>>();

/** The notes of the package `opened` that its text does not refer to, read once. */
function orphansOf(opened: ArrayBuffer): ReadonlySet<string> {
  let orphans = openedOrphans.get(opened);
  if (!orphans) {
    const { xml, text, partOf } = mainDocument(opened);
    const referred = referencesIn(xml);
    orphans = new Set(KINDS.flatMap(([key, name]) => notesIn(text(partOf(key) ?? `word/${key}.xml`), name).map((id) => `${name}:${id}`))
      .filter((note) => !referred.has(note)));
    openedOrphans.set(opened, orphans);
  }
  return orphans;
}

/**
 * The package `saved` without the notes whose reference was deleted since `base` was opened. A note
 * without a reference in the file of `base` stays, and so does every note of a `base` without a file.
 * `known` collects the notes of every save, which `saved` can still hold when undo took them out of
 * `document`. Reads the notes and the text of `saved` alone, and copies the other parts as they are packed.
 */
export function withoutUnreferencedNotes(
  saved: ArrayBuffer, document: Document, base: Document | null, known: Set<string>, main = () => mainDocument(saved)
): ArrayBuffer {
  const pkg = document.package;
  const opened = base?.originalBuffer;
  for (const [key, name] of KINDS) {
    for (const note of pkg[key] ?? []) if ((note.noteType ?? 'normal') === 'normal') known.add(`${name}:${note.id}`);
  }
  if (!known.size) return saved;
  const referred = modelReferences(pkg.document.content);
  const missing = [...known].filter((note) => !referred.has(note));
  if (!missing.length) return saved;
  const kept = opened ? orphansOf(opened) : new Set(KINDS.flatMap(([key, name]) => (base?.package[key] ?? []).map(({ id }) => `${name}:${id}`)));
  const { text, partOf, xml } = main();
  let result = saved;
  for (const [key, name] of KINDS) {
    const path = partOf(key) ?? `word/${key}.xml`;
    const before = text(path);
    const written = new Set(notesIn(before, name).map((id) => `${name}:${id}`));
    const gone = missing.filter((note) => written.has(note) && !kept.has(note));
    if (!gone.length) continue;
    const inText = referencesIn(xml);
    const after = gone.filter((note) => !inText.has(note)).reduce((notes, note) => notes.replace(new RegExp(
      `<((?:[\\w.-]+:)?${name})(?=\\s)(?:[^>]*?\\s)?(?:[\\w.-]+:)?id\\s*=\\s*["']${note.slice(name.length + 1)}["'][^>]*?(?:/>|>[\\s\\S]*?</\\1\\s*>)`), ''), before);
    if (after === before) continue;
    result = replaceModelSaveMember(result, path, toBytes(after)) ??
      rezipPartsToArrayBuffer(new Map(Object.entries(unzipContainer(new Uint8Array(result)))).set(path, toBytes(after)));
  }
  return result;
}
