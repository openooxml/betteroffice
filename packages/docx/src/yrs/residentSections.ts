import type { Document, Section, SectionProperties } from '../types/document';
import type { ResidentEngineSession } from './residentEngineSession';
import type { YrsLoc, YrsParagraphAttrs, YrsParagraphTabStop } from './index';
import { resolvedFinalSectionProperties } from '../editor/finalSection';

export type DocxSectionMargins = Partial<Pick<SectionProperties,
  'marginLeft' | 'marginRight' | 'marginTop' | 'marginBottom' | 'headerDistance' | 'footerDistance' | 'gutter'>>;

export interface ResidentSectionSnapshot {
  version: string;
  sections: { section: string; properties: SectionProperties }[];
  paragraphs: { story: string; paraId: string; tabs: NonNullable<YrsParagraphAttrs['tabs']> }[];
}

const tabAlignments: readonly YrsParagraphTabStop['alignment'][] = ['left', 'center', 'right', 'decimal', 'bar', 'clear', 'num'];
const tabLeaders: readonly NonNullable<YrsParagraphTabStop['leader']>[] = ['none', 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot'];

export function nativeTabStops(value: unknown): NonNullable<YrsParagraphAttrs['tabs']> {
  if (value === undefined || value === null) return [];
  if (!Array.isArray(value)) throw new Error('Invalid native tab stops');
  return value.map(tab => {
    if (!tab || typeof tab !== 'object' || Array.isArray(tab)) throw new Error('Invalid native tab stop');
    const position = tab.position ?? tab.pos;
    const rawAlignment = tab.alignment ?? tab.val;
    const alignment = tabAlignments.find(value => value === (rawAlignment === 'start' ? 'left' : rawAlignment === 'end' ? 'right' : rawAlignment));
    const leader = tabLeaders.find(value => value === tab.leader);
    if (typeof position !== 'number' || !Number.isFinite(position) || alignment === undefined ||
      (tab.leader != null && leader === undefined)) throw new Error('Invalid native tab stop');
    return { position, alignment, ...(leader === undefined ? {} : { leader }) };
  });
}

export function validSectionMargins(value: unknown): value is DocxSectionMargins {
  return !!value && typeof value === 'object' && !Array.isArray(value) &&
    (Object.getPrototypeOf(value) === Object.prototype || Object.getPrototypeOf(value) === null) &&
    Object.entries(value).every(([key, entry]) => ['marginLeft', 'marginRight', 'marginTop', 'marginBottom', 'headerDistance', 'footerDistance', 'gutter'].includes(key) &&
      typeof entry === 'number' && Number.isFinite(entry) && entry >= 0);
}

export function residentSectionPropertiesAt(engine: ResidentEngineSession, at: YrsLoc): SectionProperties | null {
  if (at.story !== 'body') return null;
  const snapshot = engine.sectionProperties();
  const paragraphs = snapshot.paragraphs.filter(paragraph => paragraph.story === 'body');
  const ordinal = paragraphs.findIndex(paragraph => paragraph.paraId === at.paraId);
  if (ordinal < 0) return null;
  return snapshot.sections.find(section => section.section === 'final' ||
    paragraphs.findIndex(paragraph => paragraph.paraId === section.section) >= ordinal)?.properties ?? null;
}

export function sectionMarkKey(mark: unknown): string {
  const sorted = (value: unknown): unknown => {
    if (Array.isArray(value)) return value.map(sorted);
    if (value !== null && typeof value === 'object') {
      return Object.fromEntries(Object.keys(value).sort().map(key =>
        [key, sorted((value as Record<string, unknown>)[key])]));
    }
    return value;
  };
  return JSON.stringify(sorted(mark));
}

/** Limits a section snapshot's `paragraphs` to these paragraphs. */
export type ResidentSectionParagraphs = readonly { story: string; paraId: string }[];

/**
 * Adding or removing a part changes the stored section only, so a changed mark takes over what became of parts added since opening.
 * A removed part has lost its story; one that is only missing from `base` lost out to a colleague's change.
 */
function sessionReferences(engine: ResidentEngineSession, mark: SectionProperties, stored: SectionProperties, base: Document, opened: Document): Partial<SectionProperties> {
  const changed: Partial<SectionProperties> = {};
  const live = (rId: string) => engine.geometryReader.hasStory(engine.partStory(rId));
  for (const [key, parts] of [['headerReferences', 'headers'], ['footerReferences', 'footers']] as const) {
    const own = mark[key] ?? [];
    const known = stored[key] ?? [];
    const added = known.filter(({ type, rId }) => base.package[parts]?.has(rId) && !opened.package[parts]?.has(rId) && live(rId) &&
      !own.some(ref => ref.rId === rId || (ref.type === type && live(ref.rId))));
    const kept = own.filter(({ type, rId }) => !added.some(ref => ref.type === type) &&
      (opened.package[parts]?.has(rId) || base.package[parts]?.has(rId) || known.some(ref => ref.rId === rId) || live(rId)));
    if (added.length || kept.length !== own.length) changed[key] = [...kept, ...added];
  }
  return changed;
}

/** Without `opened`, changed marks read as they are stored, leaving out parts added or removed since opening. */
export function readSectionSnapshot(engine: ResidentEngineSession, base: Document, opened: Document | undefined, margins: Record<string, DocxSectionMargins>, seeded: ReadonlyMap<string, string>, nativeSections = false, only?: ResidentSectionParagraphs): ResidentSectionSnapshot {
  const sections: ResidentSectionSnapshot['sections'] = [];
  const paragraphs: ResidentSectionSnapshot['paragraphs'] = [];
  const storedSections = new Map(base.package.document.sections?.map(section => [section.id, section.properties]));
  const wanted = only && new Set(only.map(({ story, paraId }) => `${story}\n${paraId}`));
  const stories = only && new Set(['body', ...only.map(({ story }) => story)]);
  for (const story of engine.geometryReader.storyIds()) {
    if (stories && !stories.has(story)) continue;
    for (const paragraph of engine.paragraphs(story)) {
      if (!wanted || wanted.has(`${story}\n${paragraph.paraId}`)) {
        paragraphs.push({ story, paraId: paragraph.paraId, tabs: nativeTabStops(paragraph.properties.tabs) });
      }
      const properties = (paragraph.properties.sectPr ?? paragraph.properties._sectionProperties) as SectionProperties | undefined;
      if (story === 'body' && properties) {
        const stored = storedSections.get(paragraph.paraId);
        const source = !nativeSections && seeded.get(paragraph.paraId) === sectionMarkKey(properties) ? stored
          : stored && opened && sessionReferences(engine, properties, stored, base, opened);
        sections.push({ section: paragraph.paraId,
          properties: { ...properties, ...source, ...margins[paragraph.paraId] } });
      }
    }
  }
  sections.push({ section: 'final', properties: { ...resolvedFinalSectionProperties(base.package.document), ...margins.final } });
  return { version: engine.proposalEngine.version(), sections, paragraphs };
}

/** `document` with each section keyed by the body paragraph that closes it in the freshly seeded session. */
export function withSectionIds(document: Document, closing: readonly string[]): Document {
  const body = document.package.document;
  if (!body.sections || closing.length === 0) return document;
  return { ...document, package: { ...document.package, document: { ...body,
    sections: body.sections.map((section, index) => index < closing.length ? { ...section, id: closing[index] } : section),
  } } };
}

/** A paragraph that closes a section, and what its mark says. */
export interface SectionMark { paraId: string; mark: SectionProperties }

/** `document` with its earlier sections as their marks say. Which headers and footers each shows is what the list says. */
export function withSectionMarks(document: Document, closing: readonly SectionMark[]): Document {
  const body = document.package.document, marks = new Map(closing.map(({ paraId, mark }) => [paraId, mark]));
  if (!body.sections || marks.size === 0) return document;
  return { ...document, package: { ...document.package, document: { ...body,
    sections: body.sections.map((section, index, all) => {
      const mark = index === all.length - 1 || section.id === undefined ? undefined : marks.get(section.id);
      const { headerReferences, footerReferences } = section.properties;
      return mark ? { ...section, properties: { ...mark, headerReferences, footerReferences } } : section;
    }),
  } } };
}

/** `document` with the sections of its text: those that `closing` closes with their marks, and the end. Each takes over the headers and footers it does not name. */
export function withTextSections(document: Document, closing: readonly SectionMark[]): Document {
  const body = document.package.document;
  const sections: Section[] = [];
  const assumed: SectionProperties = { ...body.sections?.at(-1)?.properties, headerReferences: undefined, footerReferences: undefined };
  for (const { id, properties } of [...closing.map(({ paraId, mark }) => ({ id: paraId, properties: mark })), { id: undefined, properties: body.finalSectionProperties ?? assumed }]) {
    const before = sections.at(-1)?.properties, takenOver: Partial<SectionProperties> = {};
    for (const key of ['headerReferences', 'footerReferences'] as const) {
      const missing = before?.[key]?.filter(({ type }) => !properties[key]?.some(ref => ref.type === type));
      if (missing?.length) takenOver[key] = [...properties[key] ?? [], ...missing];
    }
    sections.push({ ...(id === undefined ? {} : { id }), properties: { ...properties, ...takenOver }, content: [] });
  }
  return { ...document, package: { ...document.package, document: { ...body, sections } } };
}

export function withSectionNames(document: Document, names: ReadonlyMap<string, string>): Document {
  const body = document.package.document;
  if (!body.sections || names.size === 0) return document;
  return { ...document, package: { ...document.package, document: { ...body,
    sections: body.sections.map(section => section.id !== undefined && names.has(section.id) ? { ...section, id: names.get(section.id) } : section),
  } } };
}

export function withSectionSnapshot(document: Document, snapshot: ResidentSectionSnapshot): Document {
  const body = document.package.document;
  const finalSectionProperties = snapshot.sections.at(-1)!.properties;
  const live = new Map(snapshot.sections.map(({ section, properties }) => [section, properties]));
  const sections = body.sections?.map((section, index, all) => ({ ...section,
    properties: (section.id === undefined ? undefined : live.get(section.id))
      ?? (index === all.length - 1 ? finalSectionProperties : section.properties),
  }));
  return { ...document, package: { ...document.package, document: { ...body,
    ...(sections ? { sections } : {}), finalSectionProperties,
  } } };
}
