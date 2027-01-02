// @betteroffice/docx declaration yrs/residentSections.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { Document, SectionProperties } from '../types/document';
import type { ResidentEngineSession } from './residentEngineSession';
import type { YrsLoc, YrsParagraphAttrs } from './index';
export type DocxSectionMargins = Partial<Pick<SectionProperties, 'marginLeft' | 'marginRight' | 'marginTop' | 'marginBottom' | 'headerDistance' | 'footerDistance' | 'gutter'>>;
export interface ResidentSectionSnapshot {
    version: string;
    sections: {
        section: string;
        properties: SectionProperties;
    }[];
    paragraphs: {
        story: string;
        paraId: string;
        tabs: NonNullable<YrsParagraphAttrs['tabs']>;
    }[];
}
export declare function nativeTabStops(value: unknown): NonNullable<YrsParagraphAttrs['tabs']>;
export declare function validSectionMargins(value: unknown): value is DocxSectionMargins;
export declare function residentSectionPropertiesAt(engine: ResidentEngineSession, at: YrsLoc): SectionProperties | null;
export declare function sectionMarkKey(mark: unknown): string;
/** Limits a section snapshot's `paragraphs` to these paragraphs. */
export type ResidentSectionParagraphs = readonly {
    story: string;
    paraId: string;
}[];
/** Without `opened`, changed marks read as they are stored, leaving out parts added or removed since opening. */
export declare function readSectionSnapshot(engine: ResidentEngineSession, base: Document, opened: Document | undefined, margins: Record<string, DocxSectionMargins>, seeded: ReadonlyMap<string, string>, nativeSections?: boolean, only?: ResidentSectionParagraphs): ResidentSectionSnapshot;
/** `document` with each section keyed by the body paragraph that closes it in the freshly seeded session. */
export declare function withSectionIds(document: Document, closing: readonly string[]): Document;
/** A paragraph that closes a section, and what its mark says. */
export interface SectionMark {
    paraId: string;
    mark: SectionProperties;
}
/** `document` with its earlier sections as their marks say. Which headers and footers each shows is what the list says. */
export declare function withSectionMarks(document: Document, closing: readonly SectionMark[]): Document;
/** `document` with the sections of its text: those that `closing` closes with their marks, and the end. Each takes over the headers and footers it does not name. */
export declare function withTextSections(document: Document, closing: readonly SectionMark[]): Document;
export declare function withSectionNames(document: Document, names: ReadonlyMap<string, string>): Document;
export declare function withSectionSnapshot(document: Document, snapshot: ResidentSectionSnapshot): Document;
