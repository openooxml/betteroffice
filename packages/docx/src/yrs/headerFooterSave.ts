import { partText, rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../docx/wasm';
import { resolvedRelationshipTarget } from './listDefinitionSave';

const element = (name: string) => new RegExp(`<(?:[\\w.-]+:)?(?:${name})(?=[\\s/>])[^>]*?(?:/>|>\\s*</(?:[\\w.-]+:)?(?:${name})\\s*>)`, 'g');
const RELATIONSHIP = element('Relationship');
const REFERENCE = element('headerReference|footerReference');
const ENTITIES: Record<string, string> = { '&lt;': '<', '&gt;': '>', '&quot;': '"', '&apos;': "'", '&amp;': '&' };

const attribute = (tag: string, name: string) => {
  const match = new RegExp(`[\\s:]${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(tag);
  return (match?.[1] ?? match?.[2] ?? '').replace(/&(?:lt|gt|quot|apos|amp);/g, entity => ENTITIES[entity]!);
};

/** The relationships part of the part at `path`. */
const relationshipsOf = (path: string) => path.replace(/([^/]*)$/, '_rels/$1.rels');

/** The package `saved` without the references to headers and footers in `ids` whose relationship or part it does not have. */
export function withoutMissingHeadersFooters(saved: ArrayBuffer, ids: ReadonlySet<string>): ArrayBuffer {
  const parts = new Map(Object.entries(unzipContainer(new Uint8Array(saved))));
  const names = new Map([...parts.keys()].map(name => [name.toLowerCase(), name]));
  const text = (name: string) => partText(parts.get(name)) ?? '';
  const targetOf = (owner: string, tag: string) => {
    if (attribute(tag, 'TargetMode') === 'External') return undefined;
    try {
      return names.get(resolvedRelationshipTarget(owner, attribute(tag, 'Target')).toLowerCase());
    } catch { return undefined; }
  };

  const main = (text('_rels/.rels').match(RELATIONSHIP) ?? []).find(tag => attribute(tag, 'Type').endsWith('/officeDocument'));
  const document = (main && targetOf('_rels/.rels', main)) ?? 'word/document.xml';
  const relationships = relationshipsOf(document);
  const present = new Set((text(relationships).match(RELATIONSHIP) ?? []).filter(tag => targetOf(relationships, tag)).map(tag => attribute(tag, 'Id')));
  const before = text(document);
  const after = before.replace(REFERENCE, tag => ids.has(attribute(tag, 'id')) && !present.has(attribute(tag, 'id')) ? '' : tag);
  if (after === before) return saved;
  parts.set(document, toBytes(after));
  return rezipPartsToArrayBuffer(parts);
}
