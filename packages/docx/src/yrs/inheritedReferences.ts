import type { BlockContent, Document, Paragraph, SectionProperties } from '../types/document';
import type { DocxParagraphIdentitySnapshot } from './paragraphIdentity';
import { ownProjectedParagraphs, projectedSessionKey } from './yrsToDocument';

const KINDS = ['headerReferences', 'footerReferences'] as const;

/** Walks sections in order: `close` gives the headers and footers a section takes over from the one before, by kind and type, those it names among them. */
function following() {
  const handedOn = new Map<string, string>();
  return (properties: SectionProperties | undefined): Map<string, string> => {
    const before = new Map(handedOn);
    for (const kind of KINDS) for (const { type, rId } of properties?.[kind] ?? []) handedOn.set(`${kind} ${type}`, rId);
    return before;
  };
}

interface OpenedSection {
  properties: SectionProperties;
  /** What it takes over from the one before and does not name. */
  takenOver: Map<string, string>;
}

/** The sections in the text of `source`, by the session's id of the paragraph that closes each, and what the last one takes over. */
export function openedSections({ package: { document } }: Readonly<Document>, identities: DocxParagraphIdentitySnapshot) {
  const close = following(), byOrdinal = new Map<number, OpenedSection>();
  const takenOver = (properties: SectionProperties | undefined): Map<string, string> => {
    const before = close(properties);
    for (const kind of KINDS) for (const { type } of properties?.[kind] ?? []) before.delete(`${kind} ${type}`);
    return before;
  };
  let index = 0;
  const visit = (blocks: readonly BlockContent[]): void => {
    for (const block of blocks) {
      if (block.type === 'paragraph') {
        if (block.sectionProperties) byOrdinal.set(block.sourceOrdinal ?? index, { properties: block.sectionProperties, takenOver: takenOver(block.sectionProperties) });
        index += 1;
      } else if (block.type === 'table') for (const row of block.rows) for (const cell of row.cells) visit(cell.content);
      else if (block.type === 'blockSdt') visit(block.content);
    }
  };
  visit(document.content);
  const closing = new Map<string, OpenedSection>();
  for (const { session, source: at } of identities.paragraphs) {
    const section = session?.story === 'body' && at ? byOrdinal.get(at.paragraphOrdinal) : undefined;
    if (section) closing.set(session!.paraId, section);
  }
  return { closing, last: takenOver(document.finalSectionProperties) };
}

/**
 * `document` whose sections do not name a header or footer they take over from the section before, where the opened `source` took over
 * the same one without naming it: a section that names it no longer follows when the one before gets another.
 * @internal
 */
export function withoutInheritedReferences(document: Document, source: () => Readonly<Document> | null, identities: DocxParagraphIdentitySnapshot): Document {
  const body = document.package.document;
  if (!body.content.some((block) => block.type === 'blockSdt' || block.type === 'paragraph' && block.sectionProperties)) return document;
  let sections: ReturnType<typeof openedSections> | null | undefined;
  const opened = () => {
    if (sections === undefined) {
      const from = source();
      sections = from && openedSections(from, identities);
    }
    return sections;
  };
  const close = following();
  const own = (properties: SectionProperties, takenOver: () => Map<string, string> | undefined): SectionProperties => {
    const before = close(properties);
    let result = properties;
    for (const kind of KINDS) {
      const named = properties[kind] ?? [];
      const rest = named.filter(({ type, rId }) => before.get(`${kind} ${type}`) !== rId || takenOver()?.get(`${kind} ${type}`) !== rId);
      if (rest.length < named.length) result = { ...result, [kind]: rest.length ? rest : undefined };
    }
    return result;
  };
  const inControl = (blocks: readonly BlockContent[]): void => {
    for (const block of blocks) {
      if (block.type === 'blockSdt') inControl(block.content);
      else if (block.type === 'paragraph') close(block.sectionProperties);
    }
  };
  let content = body.content;
  body.content.forEach((block, index) => {
    if (block.type === 'blockSdt') inControl(block.content);
    if (block.type !== 'paragraph' || !block.sectionProperties) return;
    const sectionProperties = own(block.sectionProperties, () => opened()?.closing.get(projectedSessionKey(block) ?? '')?.takenOver);
    if (sectionProperties === block.sectionProperties) return;
    if (content === body.content) content = [...body.content];
    const [copy] = ownProjectedParagraphs([block]) as [Paragraph];
    copy.sectionProperties = sectionProperties;
    content[index] = copy;
  });
  const last = body.finalSectionProperties;
  const finalSectionProperties = last && own(last, () => opened()?.last);
  if (content === body.content && finalSectionProperties === last) return document;
  return { ...document, package: { ...document.package, document: { ...body, content, finalSectionProperties } } };
}
