import type { Document, SectionProperties, HeaderFooterType, HeaderFooter, Footnote, Endnote, Relationship } from '../types/document';
import type { ResidentEngineSession } from './residentEngineSession';
import type { RetainedFrame } from '../layout/render/frameDelta';
import { resolvedFinalSectionProperties, updateFinalSectionProperties } from '../editor/finalSection';

export interface DocxPartTarget {
  kind: 'header' | 'footer' | 'footnote' | 'endnote';
  section: string;
  /** Without a page, a header or footer is taken by `variant`, `default` when absent, on the first page of the section that shows it. */
  page?: number;
  variant?: HeaderFooterType;
  noteId?: number;
  expectVersion: string;
}

export interface ResidentPartTarget extends Omit<DocxPartTarget, 'expectVersion' | 'page'> { page: number; story: string }
export interface ResidentPartGeometry {
  kind: DocxPartTarget['kind'];
  story: string;
  pageIndex: number;
  pageId: string;
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface ResidentPartMetadata {
  body: Pick<Document['package']['document'], 'sections' | 'finalSectionProperties'>;
  headers?: [string, HeaderFooter][];
  footers?: [string, HeaderFooter][];
  footnotes?: Footnote[];
  endnotes?: Endnote[];
  relationships?: [string, Relationship][];
}

export function partMetadata(document: Document): ResidentPartMetadata {
  const pkg = document.package;
  return { body: { sections: pkg.document.sections?.map(section => ({ ...section, content: [] })), finalSectionProperties: pkg.document.finalSectionProperties },
    headers: pkg.headers ? [...pkg.headers].map(([id, part]) => [id, { ...part, content: [] }]) : undefined,
    footers: pkg.footers ? [...pkg.footers].map(([id, part]) => [id, { ...part, content: [] }]) : undefined,
    footnotes: pkg.footnotes?.map(note => ({ ...note, content: [] })),
    endnotes: pkg.endnotes?.map(note => ({ ...note, content: [] })),
    relationships: pkg.relationships ? [...pkg.relationships] : undefined };
}

export function withPartMetadata(document: Document, metadata: ReturnType<typeof partMetadata>): Document {
  const value = metadata;
  return { ...document, package: { ...document.package, document: { ...document.package.document, ...value.body },
    headers: value.headers ? new Map(value.headers) : undefined, footers: value.footers ? new Map(value.footers) : undefined,
    footnotes: value.footnotes, endnotes: value.endnotes, relationships: value.relationships ? new Map(value.relationships) : undefined } };
}

export function validPartTarget(value: unknown): value is DocxPartTarget {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return false;
  const p = value as Record<string, unknown>;
  return Object.keys(p).every(key => ['kind', 'section', 'page', 'variant', 'noteId', 'expectVersion'].includes(key)) &&
    ['header', 'footer', 'footnote', 'endnote'].includes(String(p.kind)) && typeof p.section === 'string' &&
    (p.page === undefined ? p.kind === 'header' || p.kind === 'footer' : Number.isSafeInteger(p.page) && Number(p.page) >= 0) && typeof p.expectVersion === 'string' &&
    (p.variant === undefined || ['default', 'first', 'even'].includes(String(p.variant))) &&
    (p.noteId === undefined || Number.isSafeInteger(p.noteId) && Number(p.noteId) > 0);
}

function findSection(document: Document, section: string) {
  return section === 'final' ? undefined
    : document.package.document.sections?.find(entry => entry.id === section || entry.properties.sectionId === section);
}

function properties(document: Document, section: string): SectionProperties | null {
  return section === 'final' ? resolvedFinalSectionProperties(document.package.document) ?? {} : findSection(document, section)?.properties ?? null;
}

interface PartPage { sectionIndex?: number; sectionPageIndex?: number; sectionPageNumber?: number; number: number }

const partPages = (engine: ResidentEngineSession) =>
  (JSON.parse(engine.retainedLayoutJson()) as { layout: { pages: PartPage[] } }).layout.pages;

function evenPages(engine: ResidentEngineSession, properties: SectionProperties): boolean {
  return (properties.evenAndOddHeaders || engine.partDocument().package.settings?.evenAndOddHeaders) === true;
}

function pageVariant(engine: ResidentEngineSession, pages: PartPage[], index: number, properties: SectionProperties): HeaderFooterType {
  const page = pages[index]!;
  const localPage = page.sectionPageIndex ?? pages.slice(0, index).filter(other => other.sectionIndex === page.sectionIndex).length;
  const number = page.sectionPageNumber ?? page.number;
  return properties.titlePg && localPage === 0 ? 'first' : evenPages(engine, properties) && number % 2 === 0 ? 'even' : 'default';
}

function partVariant(engine: ResidentEngineSession, target: DocxPartTarget & { page: number }, properties: SectionProperties): HeaderFooterType | null {
  const pages = partPages(engine);
  return pages[target.page] ? target.variant ?? pageVariant(engine, pages, target.page, properties) : null;
}

/** `target` on the first page that shows its variant; for a section that starts no page, on one of the section before it. */
function placedTarget(engine: ResidentEngineSession, target: DocxPartTarget): DocxPartTarget & { page: number } {
  if (target.page !== undefined) return { ...target, page: target.page };
  const document = engine.partDocument();
  const sections = document.package.document.sections ?? [];
  const last = Math.max(0, sections.length - 1);
  const pages = partPages(engine);
  const variant = target.variant ?? 'default';
  let index = target.section === 'final' ? last : sections.indexOf(findSection(document, target.section)!);
  if (index < 0) return { ...target, variant, page: 0 };
  const section = index === last ? 'final' : sections[index]!.id ?? target.section;
  while (index > 0 && !pages.some(page => (page.sectionIndex ?? 0) === index)) index -= 1;
  const own = (index === last ? properties(document, 'final') : sections[index]!.properties) ?? {};
  const shown = variant === 'first' ? { ...own, titlePg: true } : own;
  const fitting = pages.flatMap((page, at) => (page.sectionIndex ?? 0) === index ? [at] : []);
  return { ...target, section, variant,
    page: fitting.find(at => pageVariant(engine, pages, at, shown) === variant) ?? fitting[0] ?? 0 };
}

/**
 * Whether `document` lists fewer sections than the text has, so that its last entry stands for the end of the text and for one before it as well:
 * the text ended in a section break when it was opened, also once somebody writes behind it, or a content control holds one.
 */
function endSharesItsSection(engine: ResidentEngineSession, document: Document): boolean {
  const closing = engine.paragraphs('body').filter(({ properties }) => properties.sectPr ?? properties._sectionProperties);
  return closing.length >= Math.max(1, document.package.document.sections?.length ?? 0);
}

/** Why a header or footer named without a page cannot be taken, or null. */
export function partRefusal(engine: ResidentEngineSession, target: DocxPartTarget): 'inactive-variant' | 'unsupported-part' | null {
  if (target.page !== undefined) return null;
  const document = engine.partDocument();
  if (endSharesItsSection(engine, document)) return 'unsupported-part';
  if (target.variant !== 'even') return null;
  // Opening reads the settings under their usual name only, so of others nothing is known.
  if ([...document.package.relationships?.values() ?? []].some(({ type, target: path }) => type.endsWith('/settings') && !/^(?:\/word\/|\.\/)?settings\.xml$/i.test(path))) return null;
  const own = properties(document, target.section);
  return own && !evenPages(engine, own) ? 'inactive-variant' : null;
}

export function resolvePart(engine: ResidentEngineSession, input: DocxPartTarget): ResidentPartTarget | null {
  const target = placedTarget(engine, input);
  const document = engine.partDocument();
  const props = properties(document, target.section);
  if (!props) return null;
  if (target.kind === 'footnote' || target.kind === 'endnote') {
    const story = `${target.kind === 'footnote' ? 'fn' : 'en'}:${target.noteId}`;
    return target.noteId !== undefined && engine.geometryReader.hasStory(story) ? { ...target, story } : null;
  }
  const variant = partVariant(engine, target, props);
  if (!variant) return null;
  const key = target.kind === 'header' ? 'headerReferences' : 'footerReferences';
  const missing = new Set<string>();
  const find = (current: SectionProperties) => {
    for (const ref of current[key] ?? []) {
      if (ref.type !== variant || missing.has(ref.rId)) continue;
      const story = engine.partStory(ref.rId);
      if (engine.geometryReader.hasStory(story)) return { ...target, variant, story };
      missing.add(ref.rId);
    }
  };
  const section = findSection(document, target.section)?.id;
  const own = find(props) ?? (section === undefined ? undefined : find(engine.inheritedReferences(section)));
  if (own) return own;
  if (!props[key]?.some(ref => ref.type === variant)) return null;
  const sections = document.package.document.sections ?? [];
  for (let i = sections.findIndex(entry => entry.properties === props) - 1; i >= 0; i--) {
    const inherited = find(sections[i]!.properties);
    if (inherited) return inherited;
  }
  return null;
}

/**
 * Whether adding a new first page header or footer to `section` also sets that page apart. Beside other people it does so at the end of the text only:
 * the settings of an earlier section are a single value, and there a change a colleague makes at the same time goes first.
 */
const setsFirstPageApart = (engine: ResidentEngineSession, document: Document, section: string, shared: boolean) =>
  section === 'final' ? !endSharesItsSection(engine, document) : !shared;

function withSection(document: Document, section: string, change: (properties: SectionProperties) => SectionProperties): Document {
  const body = document.package.document;
  const target = findSection(document, section);
  return { ...document, package: { ...document.package, document: section === 'final' ? updateFinalSectionProperties(body, change)
    : { ...body, sections: body.sections?.map(entry => entry === target ? { ...entry, properties: change(entry.properties) } : entry) } } };
}

export function ensurePartDocument(engine: ResidentEngineSession, input: DocxPartTarget, shared = false): Document | null {
  const target = placedTarget(engine, input);
  const document = engine.partDocument();
  const props = properties(document, target.section);
  if (!props) return null;
  if (target.kind === 'footnote' || target.kind === 'endnote') {
    if (target.noteId === undefined) return null;
    const key = target.kind === 'footnote' ? 'footnotes' : 'endnotes';
    const notes = document.package[key] ?? [];
    const relationships = new Map(document.package.relationships);
    const type = `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${key}`;
    if (![...relationships.values()].some(relationship => relationship.type === type)) {
      const id = `rIdPart${crypto.randomUUID().replaceAll('-', '')}`;
      relationships.set(id, { id, type, target: `${key}.xml` });
    }
    return { ...document, package: { ...document.package, relationships,
      [key]: [...notes.filter(note => note.id !== target.noteId), { type: target.kind, id: target.noteId, noteType: 'normal', content: [] }] } };
  }
  const variant = partVariant(engine, target, props);
  if (!variant) return null;
  const id = `rIdPart${crypto.randomUUID().replaceAll('-', '')}`;
  const name = target.kind === 'header' ? 'headers' : 'footers';
  const refKey = target.kind === 'header' ? 'headerReferences' : 'footerReferences';
  const parts = new Map(document.package[name]);
  parts.set(id, { type: target.kind, hdrFtrType: variant, content: [] });
  const refs = [...(props[refKey] ?? []).filter(({ type }) => type !== variant), { type: variant, rId: id }];
  const next = withSection(document, target.section, properties => ({ ...properties, [refKey]: refs, ...(target.variant === 'first' && setsFirstPageApart(engine, document, target.section, shared) ? { titlePg: true } : {}) }));
  const relationships = new Map(document.package.relationships);
  relationships.set(id, { id, type: `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${target.kind}`, target: `${target.kind}-${id}.xml` });
  return { ...next, package: { ...next.package, [name]: parts, relationships } };
}

export function removePartDocument(engine: ResidentEngineSession, target: DocxPartTarget): Document | null {
  const part = resolvePart(engine, target);
  if (!part) return null;
  const document = engine.partDocument();
  if (target.kind === 'footnote' || target.kind === 'endnote') {
    const key = target.kind === 'footnote' ? 'footnotes' : 'endnotes';
    return { ...document, package: { ...document.package, [key]: document.package[key]?.filter(note => note.id !== target.noteId) } };
  }
  const refKey = target.kind === 'header' ? 'headerReferences' : 'footerReferences';
  const strip = (props: SectionProperties) => ({ ...props, [refKey]: props[refKey]?.filter(ref => engine.partStory(ref.rId) !== part.story) });
  const body = { ...document.package.document, sections: document.package.document.sections?.map(section => ({ ...section, properties: strip(section.properties) })),
    finalSectionProperties: strip(document.package.document.finalSectionProperties ?? {}) };
  const name = target.kind === 'header' ? 'headers' : 'footers';
  const parts = new Map(document.package[name]);
  const relationships = new Map(document.package.relationships);
  for (const id of parts.keys()) if (engine.partStory(id) === part.story) { parts.delete(id); relationships.delete(id); }
  return { ...document, package: { ...document.package, [name]: parts, relationships, document: body } };
}

export function readPartGeometry(engine: ResidentEngineSession, frame: RetainedFrame): ResidentPartGeometry[] {
  const result: ResidentPartGeometry[] = [];
  let aliases: ReadonlyMap<string, string> | undefined;
  const partStory = (id: string) => {
    if (!engine.geometryReader.headerFooterAliases) return engine.partStory(id);
    aliases ??= engine.geometryReader.headerFooterAliases();
    return `hf:${aliases.get(id) ?? id}`;
  };
  for (const page of frame.pages) {
    if (page.page.unbuilt) continue;
    for (const part of [page.page.header, page.page.footer]) if (part) {
      result.push({ kind: part.kind, story: partStory(part.rId),
        pageIndex: page.pageIndex, pageId: page.pageId.toString(), x: 0, y: part.y, width: page.page.width, height: part.height });
    }
    for (const area of page.page.noteAreas ?? []) for (const id of area.noteIds ?? area.notes?.flatMap(note => note.id === undefined ? [] : [note.id]) ?? []) result.push({ kind: area.kind ?? 'footnote',
      story: `${area.kind === 'endnote' ? 'en' : 'fn'}:${id}`, pageIndex: page.pageIndex, pageId: page.pageId.toString(),
      x: area.x ?? 0, y: area.y ?? 0, width: area.width ?? page.page.width, height: area.height ?? 0 });
  }
  return result;
}
