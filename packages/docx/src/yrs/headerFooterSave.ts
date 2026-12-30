import { readModelSaveDirectory, readModelSaveMember } from '../docx/modelSave';
import { partText, rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../docx/wasm';
import type { SectionProperties } from '../types/document';
import { resolvedRelationshipTarget } from './listDefinitionSave';

/** The header and footer references a section has to name. @internal */
export type SectionReferences = Required<Pick<SectionProperties, 'headerReferences' | 'footerReferences'>>;

/** The headers and footers of a package by relationship id; unknown when absent. @internal */
export type HeadersFooters = { [kind in 'headers' | 'footers']?: ReadonlyMap<string, unknown> };

const element = (name: string) => new RegExp(`<(?:[\\w.-]+:)?(?:${name})(?=[\\s/>])(?:[^>"']|"[^"]*"|'[^']*')*?(?:/>|>\\s*</(?:[\\w.-]+:)?(?:${name})\\s*>)`, 'g');
const RELATIONSHIP = element('Relationship');
const OVERRIDE = element('Override');
const REFERENCE = element('headerReference|footerReference');
/** Finds every tag with attributes that `REFERENCE` finds, without stopping at every tag of a long document. */
const REFERENCE_NAME = /(?:header|footer)Reference(\s[^<>]*)/g;
const SECTION_CHANGE = /<((?:[\w.-]+:)?sectPrChange)(?=[\s>])(?:[^>"']|"[^"]*"|'[^']*')*(?<!\/)>[\s\S]*?<\/\1\s*>/g;
const PARAGRAPH_OR_SECTION = /<(\/?)((?:[\w.-]+:)?)(p|sectPr)(?=[\s/>])(?:[^>"']|"[^"]*"|'[^']*')*>/g;
const PLAIN_ID = /^[\w.-]+$/;
const ROOT = /<[\w.-]+(?::[\w.-]+)?(?:[^>"']|"[^"]*"|'[^']*')*>/;
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const STRICT_RELATIONSHIPS = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
const RELATIONSHIPS_PREFIX = new RegExp(`xmlns:([\\w.-]+)\\s*=\\s*["'](?:${RELATIONSHIPS}|${STRICT_RELATIONSHIPS})["']`);
const ENTITIES: Record<string, string> = { '&lt;': '<', '&gt;': '>', '&quot;': '"', '&apos;': "'", '&amp;': '&' };

const attribute = (tag: string, name: string) => {
  const match = new RegExp(`[\\s:]${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(tag);
  return (match?.[1] ?? match?.[2] ?? '').replace(/&(?:lt|gt|quot|apos|amp);/g, entity => ENTITIES[entity]!);
};

/** The relationships part of the part at `path`. */
const relationshipsOf = (path: string) => path.replace(/([^/]*)$/, '_rels/$1.rels');

/** The main document of the package `saved`, and the relationships of it that lead to a part. Unpacks only the parts it reads. */
function mainDocument(saved: ArrayBuffer) {
  let unpacked: Map<string, Uint8Array> | undefined;
  const parts = () => unpacked ??= new Map(Object.entries(unzipContainer(new Uint8Array(saved))));
  const directory = readModelSaveDirectory(saved);
  const names = new Map([...(directory ?? parts()).keys()].map(name => [name.toLowerCase(), name]));
  const text = (name: string) => {
    if (directory && !directory.has(name)) return '';
    const member = directory?.get(name);
    return partText((member && readModelSaveMember(new DataView(saved), member)) ?? parts().get(name)) ?? '';
  };
  const targetOf = (owner: string, tag: string) => {
    if (attribute(tag, 'TargetMode') === 'External') return undefined;
    try {
      return names.get(resolvedRelationshipTarget(owner, attribute(tag, 'Target')).toLowerCase());
    } catch { return undefined; }
  };

  const main = (text('_rels/.rels').match(RELATIONSHIP) ?? []).find(tag => attribute(tag, 'Type').endsWith('/officeDocument'));
  const document = (main && targetOf('_rels/.rels', main)) ?? 'word/document.xml';
  const relationships = relationshipsOf(document);
  const present = () => new Set((text(relationships).match(RELATIONSHIP) ?? []).filter(tag => targetOf(relationships, tag)).map(tag => attribute(tag, 'Id')));
  return { parts, document, xml: text(document), present, names, relationships, text, targetOf };
}

/** At least the headers and footers outside `opened` that the main document of `saved` names without having their relationship or part. */
export function missingHeadersFooters(saved: ArrayBuffer, opened: ReadonlySet<string>): Set<string> {
  const { xml, present } = mainDocument(saved);
  const added = new Set([...xml.matchAll(REFERENCE_NAME)].map(([, attributes]) => attribute(attributes!, 'id')).filter(id => !opened.has(id)));
  if (added.size) for (const id of present()) added.delete(id);
  return added;
}

/**
 * The package `saved` without the references to headers and footers in `ids` whose relationship or part it does not have,
 * and without the headers and footers in `removed`. Its sections name those of `lacking` as well.
 */
export function withoutMissingHeadersFooters(
  saved: ArrayBuffer, ids: ReadonlySet<string>, removed: ReadonlySet<string> = new Set(), lacking: readonly SectionReferences[] | null = null,
): ArrayBuffer {
  const { parts, document, xml, present, names, relationships, text, targetOf } = mainDocument(saved), held = present();
  const dropped = !removed.size && [...ids].every(id => held.has(id)) ? xml : xml.replace(REFERENCE, tag => {
    const id = attribute(tag, 'id');
    return removed.has(id) || (ids.has(id) && !held.has(id)) ? '' : tag;
  });
  const after = lacking ? withReferences(dropped, lacking, held) : dropped;
  const tags = removed.size ? text(relationships).match(RELATIONSHIP) ?? [] : [];
  const gone = tags.filter(tag => removed.has(attribute(tag, 'Id')) && /\/(?:header|footer)$/.test(attribute(tag, 'Type')));
  if (after === xml && !gone.length) return saved;
  const next = parts();
  if (after !== xml) next.set(document, toBytes(after));
  if (gone.length) {
    const kept = new Set(tags.filter(tag => !gone.includes(tag)).map(tag => targetOf(relationships, tag)));
    const unused = new Set(gone.map(tag => targetOf(relationships, tag)).filter(name => name !== undefined && !kept.has(name)));
    const types = names.get('[content_types].xml')!;
    const paths = new Set([...unused].map(name => `/${name}`.toLowerCase()));
    next.set(types, toBytes(text(types).replace(OVERRIDE, tag => paths.has(attribute(tag, 'PartName').toLowerCase()) ? '' : tag)));
    next.set(relationships, toBytes(text(relationships).replace(RELATIONSHIP, tag => gone.includes(tag) ? '' : tag)));
    for (const name of unused) for (const part of [name!, names.get(relationshipsOf(name!).toLowerCase())]) if (part) next.delete(part);
  }
  return rezipPartsToArrayBuffer(next);
}

/**
 * The headers and footers of `opened` that `listed` lacks and whose text is gone. One that several of the opened `sections` name themselves
 * stays, because it was taken away in one of them only.
 */
export function removedHeadersFooters(
  opened: HeadersFooters,
  listed: HeadersFooters,
  sections: readonly (SectionProperties | null | undefined)[],
  storyOf: (rId: string) => string,
  hasStory: (story: string) => boolean,
): Set<string> {
  const removed = new Set<string>();
  for (const [kind, key] of [['headers', 'headerReferences'], ['footers', 'footerReferences']] as const) {
    for (const id of listed[kind] ? opened[kind]?.keys() ?? [] : []) {
      const story = storyOf(id);
      if (listed[kind]!.has(id) || hasStory(story)) continue;
      if (sections.filter(section => section?.[key]?.some(({ rId }) => storyOf(rId) === story)).length < 2) removed.add(id);
    }
  }
  return removed;
}

/**
 * For each of `sections`, in order: the references to the `added` headers and footers that `shown` gives it by the id of the paragraph that
 * closes it and that its own settings lack. A header a section takes over from the one before stays taken over. Null when no section lacks one.
 */
export function lackingReferences(
  sections: readonly { closingParagraphId: string; authored: SectionProperties }[],
  shown: ReadonlyMap<string | undefined, SectionProperties>,
  added: ReadonlySet<string>,
  lives: (rId: string) => boolean,
): SectionReferences[] | null {
  const before = new Map<string, string>();
  const lacking = sections.map(({ closingParagraphId, authored }) => {
    const of = (key: keyof SectionReferences) => {
      const named = (authored[key] ?? []).filter(({ rId }) => lives(rId));
      const missing = (shown.get(closingParagraphId)?.[key] ?? []).filter(({ type, rId }) =>
        added.has(rId) && before.get(key + type) !== rId && !named.some(ref => ref.type === type));
      for (const { type, rId } of [...named, ...missing]) before.set(key + type, rId);
      return missing;
    };
    return { headerReferences: of('headerReferences'), footerReferences: of('footerReferences') };
  });
  return lacking.some(({ headerReferences, footerReferences }) => headerReferences.length || footerReferences.length) ? lacking : null;
}

/** The settings `xml` has on paragraphs, in order, without what they were before a tracked change. */
function closingSections(xml: string) {
  const plain = xml.replace(SECTION_CHANGE, change => ' '.repeat(change.length));
  const sections: { at: number; tag: string; prefix: string; end: number }[] = [];
  let inParagraph = false;
  for (const match of plain.matchAll(PARAGRAPH_OR_SECTION)) {
    const [tag, close, prefix, name] = match as unknown as [string, string, string, string];
    if (name === 'p') inParagraph = !close && !tag.endsWith('/>');
    else if (!close && inParagraph) {
      const start = match.index! + tag.length;
      sections.push({ at: match.index!, tag, prefix, end: tag.endsWith('/>') ? start : plain.indexOf(`</${prefix}sectPr`, start) });
    }
  }
  return sections;
}

/**
 * `xml` with each section that a paragraph closes naming its headers and footers of `sections` as well, in place of one of the same kind and
 * type, and every other character as it is. One that is not in `held` is left out, and all are when `xml` does not have as many such sections.
 */
function withReferences(xml: string, sections: readonly SectionReferences[], held: ReadonlySet<string>): string {
  const closing = closingSections(xml);
  if (closing.length !== sections.length) return xml;
  const root = ROOT.exec(xml)?.[0] ?? '';
  const bound = RELATIONSHIPS_PREFIX.exec(root)?.[1];
  const declared = bound ? '' : ` xmlns:r="${root.includes('http://purl.oclc.org/ooxml/wordprocessingml/main') ? STRICT_RELATIONSHIPS : RELATIONSHIPS}"`;
  let after = '', from = 0;
  for (const [index, { at, tag, prefix, end }] of closing.entries()) {
    const added = (['header', 'footer'] as const).flatMap(kind =>
      sections[index]![`${kind}References`].filter(({ rId }) => held.has(rId) && PLAIN_ID.test(rId)).map(({ type, rId }) => ({ kind, type, rId })));
    if (!added.length || !prefix || end < 0 || !bound && prefix === 'r:') continue;
    const start = at + tag.length;
    const settings = xml.slice(start, end).replace(REFERENCE, reference => {
      const type = attribute(reference, 'type') || 'default';
      return added.some(ref => ref.type === type && reference.includes(`${ref.kind}Reference`)) ? '' : reference;
    });
    const named = added.map(({ kind, type, rId }) => `<${prefix}${kind}Reference${declared} ${prefix}type="${type}" ${bound ?? 'r'}:id="${rId}"/>`).join('');
    after += xml.slice(from, at) + (tag.endsWith('/>') ? `${tag.slice(0, -2)}>${named}</${prefix}sectPr>` : tag + named + settings);
    from = end;
  }
  return after + xml.slice(from);
}
