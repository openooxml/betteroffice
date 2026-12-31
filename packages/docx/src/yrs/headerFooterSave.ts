import { readModelSaveDirectory, readModelSaveMember } from '../docx/modelSave';
import { partText, rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../docx/wasm';
import { resolvedRelationshipTarget } from './listDefinitionSave';

const element = (name: string) => new RegExp(`<(?:[\\w.-]+:)?(?:${name})(?=[\\s/>])[^>]*?(?:/>|>\\s*</(?:[\\w.-]+:)?(?:${name})\\s*>)`, 'g');
const RELATIONSHIP = element('Relationship');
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

  const main = (text('_rels/.rels').match(RELATIONSHIP) ?? []).find(tag => attribute(tag, 'Type').endsWith('/officeDocument'));
  const document = (main && targetOf('_rels/.rels', main)) ?? 'word/document.xml';
  const relationships = relationshipsOf(document);
  const related = () => (text(relationships).match(RELATIONSHIP) ?? []).filter(tag => targetOf(relationships, tag));
  const present = () => new Set(related().map(tag => attribute(tag, 'Id')));
  /** The path of the part that the main document names by a type ending in `kind`. */
  const partOf = (kind: string) => {
    const found = related().find(tag => attribute(tag, 'Type').endsWith(`/${kind}`));
    return found && targetOf(relationships, found);
  };
  return { parts, document, text, xml: text(document), present, partOf };
}

/** At least the headers and footers outside `opened` that the main document of `saved` names without having their relationship or part. */
export function missingHeadersFooters(saved: ArrayBuffer, opened: ReadonlySet<string>, { xml, present } = mainDocument(saved)): Set<string> {
  const added = new Set([...xml.matchAll(REFERENCE_NAME)].map(([, attributes]) => attribute(attributes!, 'id')).filter(id => !opened.has(id)));
  if (added.size) for (const id of present()) added.delete(id);
  return added;
}

/** The package `saved` without the references to headers and footers in `ids` whose relationship or part it does not have. */
export function withoutMissingHeadersFooters(saved: ArrayBuffer, ids: ReadonlySet<string>): ArrayBuffer {
  const { parts, document, xml, present } = mainDocument(saved), held = present();
  const after = xml.replace(REFERENCE, tag => ids.has(attribute(tag, 'id')) && !held.has(attribute(tag, 'id')) ? '' : tag);
  if (after === xml) return saved;
  return rezipPartsToArrayBuffer(parts().set(document, toBytes(after)));
}
