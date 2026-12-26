import { readModelSaveDirectory, readModelSaveMember } from '../docx/modelSave';
import { partText, rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../docx/wasm';
import { resolvedRelationshipTarget } from './listDefinitionSave';

const element = (name: string) => new RegExp(`<(?:[\\w.-]+:)?(?:${name})(?=[\\s/>])(?:[^>"']|"[^"]*"|'[^']*')*?(?:/>|>\\s*</(?:[\\w.-]+:)?(?:${name})\\s*>)`, 'g');
const RELATIONSHIP = element('Relationship');
const OVERRIDE = element('Override');
const REFERENCE = element('headerReference|footerReference');
/** Finds every tag with attributes that `REFERENCE` finds, without stopping at every tag of a long document. */
const REFERENCE_NAME = /(?:header|footer)Reference(\s[^<>]*)/g;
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
 * and without the headers and footers in `removed`.
 */
export function withoutMissingHeadersFooters(saved: ArrayBuffer, ids: ReadonlySet<string>, removed: ReadonlySet<string> = new Set()): ArrayBuffer {
  const { parts, document, xml, present, names, relationships, text, targetOf } = mainDocument(saved), held = present();
  const after = xml.replace(REFERENCE, tag => {
    const id = attribute(tag, 'id');
    return removed.has(id) || (ids.has(id) && !held.has(id)) ? '' : tag;
  });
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
