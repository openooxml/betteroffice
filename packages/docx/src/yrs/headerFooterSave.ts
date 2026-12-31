import { readModelSaveDirectory, readModelSaveMember } from '../docx/modelSave';
import { partText, rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../docx/wasm';
import type { Document, HeaderFooterType, SectionProperties } from '../types/document';
import { resolvedRelationshipTarget } from './listDefinitionSave';
import type { ResidentPartMetadata } from './residentParts';

/** The header and footer references a section has to name. @internal */
export type SectionReferences = Required<Pick<SectionProperties, 'headerReferences' | 'footerReferences'>>;

/** The headers and footers of a package by relationship id; unknown when absent. @internal */
export type HeadersFooters = { [kind in 'headers' | 'footers']?: ReadonlyMap<string, unknown> };

/** @internal */
export interface XmlElement {
  name: string;
  /** With its colon, empty without one. */
  prefix: string;
  tag: string;
  start: number;
  /** Where the start tag ends. */
  inner: number;
  /** Where the end tag starts; `inner` without one. */
  close: number;
  end: number;
  parent: XmlElement | undefined;
}

/** Finds every tag with attributes that is a reference, without stopping at every tag of a long document. */
const REFERENCE_NAME = /(?:header|footer)Reference(\s[^<>]*)/g;
const REFERENCES = 'headerReference|footerReference';
/** What holds sections that are none of the body, which the page does not list. */
const OUTSIDE = 'AlternateContent|sdt|tc|txbxContent|sectPrChange|pPrChange|ins|del|moveFrom|moveTo';
const ATTRIBUTE = /([\w.-]+(?::[\w.-]+)?)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
const PLAIN_ID = /^[\w.-]+$/;
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const STRICT_RELATIONSHIPS = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
const WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const STRICT_WORD = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
const ENTITIES: Record<string, string> = { lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' };

const decoded = (value: string) => value.replace(/&(?:#x([\da-f]{1,6})|#(\d{1,7})|(lt|gt|quot|apos|amp));/gi, (entity, hex?: string, decimal?: string, name?: string) => {
  if (name) return ENTITIES[name] ?? entity;
  const code = hex ? Number.parseInt(hex, 16) : Number(decimal);
  return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : entity;
});

/** The attributes of the start tag `tag`, by the names as written. */
const attributes = (tag: string) => Array.from(tag.matchAll(ATTRIBUTE), ([, name, double, single]) => [name!, decoded(double ?? single ?? '')] as const);
const attribute = (tag: string, name: string) => attributes(tag).find(([written]) => written.slice(written.indexOf(':') + 1) === name)?.[1] ?? '';

/** `xml` with comments, instructions and character data blanked: what is left of it stands where it stood. */
const markup = (xml: string) => xml.replace(/<!--[^]*?-->|<\?[^]*?\?>|<!\[CDATA\[[^]*?\]\]>/g, skipped => ' '.repeat(skipped.length));

/** The elements of `xml` with one of the local `names`, in order; null when their tags do not pair. */
function elements(xml: string, names: string): XmlElement[] | null {
  const found: XmlElement[] = [], open: XmlElement[] = [];
  for (const { 0: tag, 1: slash, 2: prefix, 3: name, index } of markup(xml).matchAll(new RegExp(`<(/?)((?:[\\w.-]+:)?)(${names})(?=[\\s/>])(?:[^>"']|"[^"]*"|'[^']*')*>`, 'g'))) {
    const end = index + tag.length;
    if (slash) {
      const element = open.pop();
      if (element?.name !== name) return null;
      Object.assign(element, { close: index, end });
      continue;
    }
    const element = { name: name!, prefix: prefix!, tag, start: index, inner: end, close: end, end, parent: open.at(-1) };
    found.push(element);
    if (!tag.endsWith('/>')) open.push(element);
  }
  return open.length ? null : found;
}

const inBody = ({ parent }: XmlElement): boolean => !parent || !OUTSIDE.split('|').includes(parent.name) && inBody(parent);

/** `xml` without those of the elements `gone` that hold nothing but comments. */
function without(xml: string, gone: readonly XmlElement[]): string {
  let kept = '', from = 0;
  for (const { start, inner, close, end } of gone) {
    if (markup(xml.slice(inner, close)).trim()) continue;
    kept += xml.slice(from, start);
    from = end;
  }
  return kept + xml.slice(from);
}

/** The relationships part of the part at `path`. */
const relationshipsOf = (path: string) => path.replace(/([^/]*)$/, '_rels/$1.rels');

/** The main document of the package `saved`, and the relationships of it that lead to a part. Unpacks only the parts it reads. */
export function mainDocument(saved: ArrayBuffer) {
  let unpacked: Map<string, Uint8Array> | undefined;
  const parts = () => unpacked ??= new Map(Object.entries(unzipContainer(new Uint8Array(saved))));
  const directory = readModelSaveDirectory(saved);
  const names = new Map([...(directory ?? parts()).keys()].map(name => [name.toLowerCase(), name]));
  const texts = new Map<string, string>();
  const text = (name: string) => {
    if (directory && !directory.has(name)) return '';
    const member = directory?.get(name);
    if (!texts.has(name)) texts.set(name, partText((member && readModelSaveMember(new DataView(saved), member)) ?? parts().get(name)) ?? '');
    return texts.get(name)!;
  };
  const targetOf = (owner: string, tag: string) => {
    if (attribute(tag, 'TargetMode') === 'External') return undefined;
    try {
      return names.get(resolvedRelationshipTarget(owner, attribute(tag, 'Target')).toLowerCase());
    } catch { return undefined; }
  };

  const relationshipsIn = (path: string) => elements(text(path), 'Relationship') ?? [];
  const main = relationshipsIn('_rels/.rels').find(({ tag }) => attribute(tag, 'Type').endsWith('/officeDocument'));
  const document = (main && targetOf('_rels/.rels', main.tag)) ?? 'word/document.xml';
  const relationships = relationshipsOf(document);
  const present = () => new Set(relationshipsIn(relationships).filter(({ tag }) => targetOf(relationships, tag)).map(({ tag }) => attribute(tag, 'Id')));
  /** The path of the part that the main document names by a type ending in `kind`. */
  const partOf = (kind: string) => {
    const found = relationshipsIn(relationships).find(({ tag }) => targetOf(relationships, tag) && attribute(tag, 'Type').endsWith(`/${kind}`));
    return found && targetOf(relationships, found.tag);
  };
  return { parts, document, xml: text(document), present, names, relationships, relationshipsIn, text, targetOf, partOf };
}

/** The headers and footers each section of the body of `file` names itself, whatever prefixes it calls Word by. */
export function namedReferences(file: ArrayBuffer): SectionReferences[] {
  const { xml } = mainDocument(file), sections = new Map<XmlElement | undefined, SectionReferences>();
  const word = new Set(Array.from(markup(xml).matchAll(/\sxmlns(?::([\w.-]+))?\s*=\s*(?:"([^"]*)"|'([^']*)')/g))
    .filter(([, , double, single]) => [WORD, STRICT_WORD].includes(double ?? single ?? '')).map(([, prefix]) => prefix ? `${prefix}:` : ''));
  for (const element of elements(xml, `${OUTSIDE}|sectPr|${REFERENCES}`) ?? []) {
    const { name, prefix, tag, parent } = element;
    if (!word.has(prefix)) continue;
    if (name === 'sectPr' && inBody(element)) sections.set(element, { headerReferences: [], footerReferences: [] });
    if (name.endsWith('Reference')) sections.get(parent)?.[name === 'headerReference' ? 'headerReferences' : 'footerReferences']
      .push({ type: (attribute(tag, 'type') || 'default') as HeaderFooterType, rId: attribute(tag, 'id') });
  }
  return [...sections.values()];
}

/** At least the headers and footers outside `opened` that the main document of `saved` names without having their relationship or part. */
export function missingHeadersFooters(saved: ArrayBuffer, opened: ReadonlySet<string>, { xml, present } = mainDocument(saved)): Set<string> {
  const added = new Set([...xml.matchAll(REFERENCE_NAME)].map(([, attributes]) => attribute(attributes!, 'id')).filter(id => !opened.has(id)));
  if (added.size) for (const id of present()) added.delete(id);
  const named = added.size ? elements(xml, REFERENCES) : null;
  return named ? new Set(named.map(({ tag }) => attribute(tag, 'id')).filter(id => added.has(id))) : added;
}

/** Those of `ids` whose part in `file` has content, which is more than empty paragraphs. */
export function writtenHeadersFooters(file: ArrayBuffer, ids: readonly string[], main = () => mainDocument(file)): Set<string> {
  if (!ids.length) return new Set();
  const { relationships, relationshipsIn, text, targetOf } = main();
  return new Set(relationshipsIn(relationships).filter(({ tag }) => ids.includes(attribute(tag, 'Id')) &&
    /<(?:[\w.-]+:)?r[\s/>]/.test(markup(text(targetOf(relationships, tag) ?? '')))).map(({ tag }) => attribute(tag, 'Id')));
}

/**
 * The package `saved` without the references to headers and footers in `ids` whose relationship or part it does not have, `missing` when there
 * was one, and with no section of the body naming a header or footer in `removed`, whose part goes when nothing else names it. Its sections name
 * those of `lacking` as well. A part of `spare` goes when nothing names it then. Nothing changes in a document whose tags do not pair.
 */
export function correctedHeadersFooters(
  saved: ArrayBuffer, ids: ReadonlySet<string>, removed: ReadonlySet<string> = new Set(), lacking: readonly SectionReferences[] | null = null,
  spare: ReadonlySet<string> = new Set(),
): { file: ArrayBuffer; missing: boolean } {
  const { parts, document, xml, present, names, relationships, relationshipsIn, text, targetOf } = mainDocument(saved), held = present();
  const absent = [...ids].some(id => !held.has(id));
  const references = absent || removed.size ? elements(xml, `${OUTSIDE}|sectPr|${REFERENCES}`)?.filter(({ name }) => name.endsWith('Reference')) : [];
  if (!references) return { file: saved, missing: false };
  const lost = references.filter(({ tag }) => ids.has(attribute(tag, 'id')) && !held.has(attribute(tag, 'id')));
  const dropped = without(xml, references.filter(reference => lost.includes(reference) || removed.has(attribute(reference.tag, 'id')) &&
    reference.parent?.name === 'sectPr' && reference.parent.prefix === reference.prefix && inBody(reference.parent)));
  const after = lacking ? withReferences(dropped, lacking, held) : dropped;
  const leaving = new Set([...removed, ...spare]), related = leaving.size ? relationshipsIn(relationships) : [];
  const named = new Set(related.length ? Array.from(markup(after).matchAll(REFERENCE_NAME), ([, tag]) => attributes(tag!).map(([, value]) => value)).flat() : []);
  const gone = related.filter(({ tag }) => leaving.has(attribute(tag, 'Id')) && !named.has(attribute(tag, 'Id')) && /\/(?:header|footer)$/.test(attribute(tag, 'Type')));
  if (after === xml && !gone.length) return { file: saved, missing: false };
  const next = parts();
  if (after !== xml) next.set(document, toBytes(after));
  if (gone.length) {
    // A part the glossary or another part leads to as well stays.
    const kept = new Set(related.filter(relationship => !gone.includes(relationship)).map(({ tag }) => targetOf(relationships, tag)));
    for (const path of names.values()) {
      if (path !== relationships && path !== '_rels/.rels' && /\.rels$/i.test(path)) for (const { tag } of relationshipsIn(path)) kept.add(targetOf(path, tag));
    }
    const unused = new Set(gone.map(({ tag }) => targetOf(relationships, tag)).filter(name => name !== undefined && !kept.has(name)));
    const types = names.get('[content_types].xml')!, listed = text(types);
    const paths = new Set([...unused].map(name => `/${name}`.toLowerCase()));
    next.set(types, toBytes(without(listed, (elements(listed, 'Override') ?? []).filter(({ tag }) => paths.has(attribute(tag, 'PartName').toLowerCase())))));
    next.set(relationships, toBytes(without(text(relationships), gone)));
    for (const name of unused) for (const part of [name!, names.get(relationshipsOf(name!).toLowerCase())]) if (part) next.delete(part);
  }
  return { file: rezipPartsToArrayBuffer(next), missing: lost.length > 0 };
}

export const withoutMissingHeadersFooters = (...input: Parameters<typeof correctedHeadersFooters>): ArrayBuffer => correctedHeadersFooters(...input).file;

/**
 * `listed` with the headers and footers of `opened` whose text is there, of a kind it says nothing about: a program that sets up the page of the
 * last section, or puts a section break in, stores that section alone.
 */
export function withLivingHeadersFooters(listed: HeadersFooters, opened: HeadersFooters, hasStory: (rId: string) => boolean): HeadersFooters {
  const living = (kind: 'headers' | 'footers') => listed[kind] ?? (opened[kind] && new Map([...opened[kind]].filter(([rId]) => hasStory(rId))));
  return { headers: living('headers'), footers: living('footers') };
}

/**
 * The headers and footers of `opened` that `listed` lacks and whose text is gone. One that several of the opened `sections` name themselves
 * stays, because it was taken away in one of them only.
 */
export function removedHeadersFooters(
  opened: HeadersFooters,
  listed: HeadersFooters,
  sections: () => readonly (SectionProperties | null | undefined)[],
  storyOf: (rId: string) => string,
  hasStory: (story: string) => boolean,
): Set<string> {
  const removed = new Set<string>();
  let named: ReturnType<typeof sections> | undefined;
  for (const [kind, key] of [['headers', 'headerReferences'], ['footers', 'footerReferences']] as const) {
    for (const id of listed[kind] ? opened[kind]?.keys() ?? [] : []) {
      const story = storyOf(id);
      if (listed[kind]!.has(id) || hasStory(story)) continue;
      named ??= sections();
      if (named.filter(section => section?.[key]?.some(({ rId }) => storyOf(rId) === story)).length < 2) removed.add(id);
    }
  }
  return removed;
}

/** Whether the text of an opened document ends in a section break in its file: its list of sections has no entry for the end of the text then. */
export function endsInSectionBreak({ originalBuffer, package: { document } }: Document): boolean {
  const { content, sections, finalSectionProperties } = document;
  const closing = content.length || !originalBuffer ? content.filter(block => block.type === 'paragraph' && block.sectionProperties).length
    : namedReferences(originalBuffer).length - (finalSectionProperties ? 1 : 0);
  return !!sections && closing > 0 && closing >= sections.length;
}

/**
 * What `body` lists for its sections, by the id of the paragraph that closes each. The last one listed can have such an id and be the end of the
 * text all the same, when a content control holds a section: a reference the end names too is not that section's own.
 */
export function listedSections({ sections, finalSectionProperties }: ResidentPartMetadata['body']): Map<string | undefined, SectionProperties> {
  const own = (properties: SectionProperties): SectionProperties => {
    const keep = (key: keyof SectionReferences) => properties[key]?.filter(({ rId }) => !finalSectionProperties?.[key]?.some(ref => ref.rId === rId));
    return { ...properties, headerReferences: keep('headerReferences'), footerReferences: keep('footerReferences') };
  };
  return new Map((sections ?? []).map(({ id, properties }, index, all) => [id, index === all.length - 1 ? own(properties) : properties]));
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
        added.has(rId) && lives(rId) && before.get(key + type) !== rId && !named.some(ref => ref.type === type));
      for (const { type, rId } of [...named, ...missing]) before.set(key + type, rId);
      return missing;
    };
    return { headerReferences: of('headerReferences'), footerReferences: of('footerReferences') };
  });
  return lacking.some(({ headerReferences, footerReferences }) => headerReferences.length || footerReferences.length) ? lacking : null;
}

/**
 * `xml` with each section that a paragraph of the body closes naming its headers and footers of `sections` as well, in place of one of the same kind and
 * type, and every other character as it is. One that is not in `held` is left out, and all are when `xml` does not have as many such sections.
 */
function withReferences(xml: string, sections: readonly SectionReferences[], held: ReadonlySet<string>): string {
  const found = elements(xml, `${OUTSIDE}|p|pPr|sectPr|${REFERENCES}`) ?? [];
  const closing = found.filter(({ name, parent }) => name === 'sectPr' && parent?.name === 'pPr' && parent.parent?.name === 'p' && inBody(parent));
  if (closing.length !== sections.length) return xml;
  const plain = markup(xml), root = /<[\w.-]+(?::[\w.-]+)?(?:[^>"']|"[^"]*"|'[^']*')*>/.exec(plain)?.[0] ?? '';
  const namespaces = attributes(root).filter(([, uri]) => uri === RELATIONSHIPS || uri === STRICT_RELATIONSHIPS);
  const bound = namespaces.find(([name, uri]) => name.startsWith('xmlns:') &&
    attributes((plain.match(new RegExp(`${name}\\s*=\\s*(?:"[^"]*"|'[^']*')`, 'g')) ?? []).join(' ')).every(([, other]) => other === uri))?.[0].slice('xmlns:'.length);
  let after = '', from = 0;
  for (const [index, section] of closing.entries()) {
    const { prefix, tag, start, inner, close } = section;
    const added = (['header', 'footer'] as const).flatMap(kind =>
      sections[index]![`${kind}References`].filter(({ rId }) => held.has(rId) && PLAIN_ID.test(rId)).map(({ type, rId }) => ({ name: `${kind}Reference`, type, rId })));
    if (!added.length || !prefix) continue;
    const relation = bound ?? (prefix === 'r:' ? 'rel' : 'r');
    const declared = bound ? '' : ` xmlns:${relation}="${root.includes(STRICT_WORD) ? STRICT_RELATIONSHIPS : RELATIONSHIPS}"`;
    const named = added.map(({ name, type, rId }) => `<${prefix}${name}${declared} ${prefix}type="${type}" ${relation}:id="${rId}"/>`).join('');
    after += xml.slice(from, start) + (tag.endsWith('/>') ? `${tag.slice(0, -2)}>${named}</${prefix}sectPr>` : tag + named);
    from = inner;
    for (const reference of found) {
      if (reference.parent !== section || reference.prefix !== prefix || !added.some(ref => ref.name === reference.name && ref.type === (attribute(reference.tag, 'type') || 'default'))) continue;
      after += xml.slice(from, reference.start);
      from = reference.end;
    }
    after += xml.slice(from, close);
    from = close;
  }
  return after + xml.slice(from);
}
