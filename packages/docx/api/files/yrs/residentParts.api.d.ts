// @betteroffice/docx declaration yrs/residentParts.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { Document, HeaderFooterType, HeaderFooter, Footnote, Endnote, Relationship } from '../types/document';
import type { ResidentEngineSession } from './residentEngineSession';
import type { RetainedFrame } from '../layout/render/frameDelta';
export interface DocxPartTarget {
    kind: 'header' | 'footer' | 'footnote' | 'endnote';
    section: string;
    /** Without a page, a header or footer is taken by `variant`, `default` when absent, on the first page of the section that shows it. */
    page?: number;
    variant?: HeaderFooterType;
    noteId?: number;
    expectVersion: string;
}
export interface ResidentPartTarget extends Omit<DocxPartTarget, 'expectVersion' | 'page'> {
    page: number;
    story: string;
}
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
export declare function partMetadata(document: Document): ResidentPartMetadata;
export declare function withPartMetadata(document: Document, metadata: ReturnType<typeof partMetadata>): Document;
export declare function validPartTarget(value: unknown): value is DocxPartTarget;
/** Why `variant` of a section cannot be shown, or null. */
export declare function partRefusal(engine: ResidentEngineSession, target: DocxPartTarget): 'inactive-variant' | null;
export declare function resolvePart(engine: ResidentEngineSession, input: DocxPartTarget): ResidentPartTarget | null;
/** The document with the first page of the target's section set apart, or null when it is, or `first` is not asked for, or beside other people. */
export declare function firstPageDocument(engine: ResidentEngineSession, input: DocxPartTarget, shared?: boolean): Document | null;
export declare function ensurePartDocument(engine: ResidentEngineSession, input: DocxPartTarget, shared?: boolean): Document | null;
export declare function removePartDocument(engine: ResidentEngineSession, target: DocxPartTarget): Document | null;
export declare function readPartGeometry(engine: ResidentEngineSession, frame: RetainedFrame): ResidentPartGeometry[];
