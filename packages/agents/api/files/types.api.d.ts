// @betteroffice/agents declaration types.d.ts
// Regenerate: bun scripts/api-surface.ts --write agents
import type { DocxProposalRecord, DocxProposalRequest, DocxProposalResult, DocxProposalStateRequest, DocxProposalWithdrawRequest, YrsRevisionInfo, YrsSession } from '@betteroffice/docx/yrs';
import type { CommentSnapshot, PresentationHandle } from '@betteroffice/pptx';
import type { WorkbookHandle } from '@betteroffice/xlsx';
import type { DocxAgentDocument } from './document';
import type { DocxEditOutcome } from './docx-schema';
import type { compareDocxStructure } from './docx-structure';
import type { CellsPage } from './xlsx';
import type { writeXlsx } from './xlsx-operations';
export type EngineChoice = 'auto' | 'native' | 'wasm';
export type OfficeFormat = 'docx' | 'xlsx' | 'pptx';
export interface OpenOptions {
    engine?: EngineChoice;
    format?: OfficeFormat;
    name?: string;
}
type SlideReference = {
    ref: string;
    slide: number;
    slideId: string;
    shapeId: string;
    story: string;
};
type TextWindow = {
    text: string;
    start: number;
    end: number;
    length: number;
    nextStart: number | null;
};
type SearchPage<Match, Version> = {
    matches: Match[];
    nextCursor: string | null;
    version: Version;
};
type SearchLimit = {
    truncated: boolean;
    warning?: string;
};
export type GrepResult<F extends OfficeFormat = OfficeFormat> = {
    docx: SearchPage<GrepMatch, number>;
    xlsx: SearchPage<{
        ref: string;
        sheet: string;
        a1: string;
        text: string;
        length: number;
        cell: string;
    }, string> & SearchLimit;
    pptx: SearchPage<SlideReference & {
        start: number;
        text: string;
        context: string;
        match: string;
    }, string> & SearchLimit;
}[F];
type SlideText = SlideReference & {
    editable: boolean;
};
type SlideComment = Pick<CommentSnapshot, 'id' | 'author' | 'initials' | 'parentId' | 'resolved' | 'slideId'> & {
    ref: string;
    story: string;
    date: CommentSnapshot['created'];
    status: string | null;
    position: {
        x: number;
        y: number;
    };
    slide: number;
    editable: boolean;
};
export type ReadResult<F extends OfficeFormat = OfficeFormat> = {
    docx: ParagraphRead;
    xlsx: CellsPage['cells'][number] & TextWindow & {
        field: 'displayText' | 'formula' | 'value';
    };
    pptx: (SlideText | SlideComment) & TextWindow & {
        version: string;
    };
}[F];
type ReopenReport = {
    reopened: boolean;
    bytes: number;
    checks: string[];
    unchecked: string[];
};
type DocxVerifyReport = ReopenReport & {
    paragraphs: number;
    structureDropped: ReturnType<DocxAgentDocument['exportStructureDropped']>;
    keptUnchanged: ReturnType<DocxAgentDocument['exportKeptUnchanged']>;
} & ({
    structure?: undefined;
} | {
    structure: Awaited<ReturnType<typeof compareDocxStructure>>;
});
export type VerifyReport<F extends OfficeFormat = OfficeFormat> = {
    docx: DocxVerifyReport;
    xlsx: ReopenReport;
    pptx: ReopenReport;
}[F];
type ProposalSummary = Pick<Proposal, 'id' | 'author' | 'note' | 'status'> & {
    changes: number;
};
export type ProposalList<F extends OfficeFormat = OfficeFormat> = {
    docx: Array<ProposalSummary & Pick<Proposal, 'records'>>;
    xlsx: Array<ProposalSummary & {
        stale: boolean;
    }>;
    pptx: Array<ProposalSummary & {
        stale: boolean;
    }>;
}[F];
type ProposalAcceptance = {
    id: string;
    status: 'accepted';
    receipt: unknown;
};
export type AcceptResult<F extends OfficeFormat = OfficeFormat> = {
    docx: {
        id: string;
        status: 'accepted' | 'rejected';
        tracked: boolean;
        changes: number;
    };
    xlsx: ProposalAcceptance;
    pptx: ProposalAcceptance;
}[F];
export type RejectResult<F extends OfficeFormat = OfficeFormat> = {
    docx: {
        id: string;
        status: 'accepted' | 'rejected';
    };
    xlsx: {
        id: string;
        status: 'rejected';
    };
    pptx: {
        id: string;
        status: 'rejected';
    };
}[F];
export type EditReceipt<F extends OfficeFormat = OfficeFormat> = {
    docx: {
        applied: true;
        version: number;
        results: DocxEditOutcome[];
    };
    xlsx: ReturnType<typeof writeXlsx>;
    pptx: {
        applied: boolean;
        version: string;
        results: Array<Record<string, unknown>>;
    };
}[F];
export type MarkdownExport<F extends OfficeFormat = OfficeFormat> = {
    docx: ReturnType<YrsSession['exportMarkdown']>;
    xlsx: ReturnType<WorkbookHandle['exportMarkdown']>;
    pptx: ReturnType<PresentationHandle['exportMarkdown']>;
}[F];
export interface ParagraphRef {
    ref: string;
    revision: number;
    story: string;
    paragraph: number;
}
export interface TextRun {
    start: number;
    end: number;
    formatting: Record<string, unknown>;
    protected: boolean;
    kind?: string;
}
export interface DocxRunPage {
    version: number;
    paragraphs: Array<{
        ref: string;
        revision: number;
        text: string;
        runs: Array<{
            id: string;
            text: string;
            f?: string;
        } | {
            id: string;
            kind: string;
        }>;
    }>;
    formats: Record<string, Record<string, unknown>>;
    nextOffset: number | null;
    total: number;
}
/** A table cell paragraph's place: parent story, one-based table index, row and column, the table's size, and the cell's spans when merged. */
export interface TableCellPosition {
    story: string;
    index: number;
    row: number;
    column: number;
    rows: number;
    columns: number;
    rowSpan?: number;
    colSpan?: number;
}
export interface ParagraphRead extends ParagraphRef {
    text: string;
    start: number;
    end: number;
    length: number;
    nextStart: number | null;
    style: string | null;
    runs: TextRun[];
    table?: TableCellPosition;
}
export interface GrepOptions {
    query: string;
    caseSensitive?: boolean;
    story?: string;
    limit?: number;
    cursor?: string;
}
export interface GrepMatch extends ParagraphRef {
    match: string;
    start: number;
    end: number;
    text: string;
    context: string;
    contextStart: number;
}
export interface ExactTextEdit {
    ref: string;
    revision: number;
    oldText: string;
    newText: string;
    start?: number;
}
/** Text typed into an empty DOCX paragraph, which grep cannot match: its ref and revision from an outline or read. */
export interface ParagraphTextEdit {
    paragraph: string;
    revision: number;
    newText: string;
}
export type TextEdit = ExactTextEdit | {
    match: string;
    newText: string;
} | ParagraphTextEdit;
export interface ProposalChange extends ParagraphRef {
    start: number;
    oldText: string;
    newText: string;
}
export interface Proposal {
    id: string;
    author: string;
    note: string;
    status: 'pending' | 'accepted' | 'rejected';
    changes: ProposalChange[];
    staleRefs: string[];
    records?: DocxProposalRecordStatus[];
}
export interface RenderedPage {
    png: Uint8Array;
    page: number;
    pageCount: number;
    width: number;
    height: number;
    warnings: string[];
}
export type DocumentRenderer = (session: YrsSession, page: number) => Promise<RenderedPage>;
export interface DocxProposalPeer {
    proposeChanges(request: DocxProposalRequest): Promise<DocxProposalResult>;
    setProposalStates(request: DocxProposalStateRequest): Promise<DocxProposalResult>;
    withdrawProposals(request: DocxProposalWithdrawRequest): Promise<DocxProposalResult>;
}
export interface DocumentOptions {
    name?: string;
    maxEdits?: number;
    renderer?: DocumentRenderer;
    editPeer?: DocxProposalPeer;
}
export declare function unknownMatchError(value: string, example: string, shape: RegExp, expiredMessage: string): DocumentToolError;
export declare class DocumentToolError extends Error {
    readonly code: string;
    readonly details?: Record<string, unknown> | undefined;
    constructor(code: string, message: string, details?: Record<string, unknown> | undefined);
}
export type DocxRevisionConflict = Pick<YrsRevisionInfo, 'revisionId' | 'author' | 'kind' | 'range'> & {
    ref: string;
};
export declare class TrackedRevisionConflictError extends DocumentToolError {
    readonly conflicts: DocxRevisionConflict[];
    constructor(conflicts: DocxRevisionConflict[]);
}
export declare class AcceptDateUnsupportedError extends DocumentToolError {
    constructor();
}
export type DocxProposalRecordStatus = Pick<DocxProposalRecord, 'id' | 'state'>;
export declare class ProposalDecidedInEditorError extends DocumentToolError {
    readonly records: DocxProposalRecordStatus[];
    constructor(records: DocxProposalRecordStatus[]);
}
export {};
