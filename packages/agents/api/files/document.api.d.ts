// @betteroffice/agents declaration document.d.ts
// Regenerate: bun scripts/api-surface.ts --write agents
import type { DocxDroppedStructure, DocxExportOptions, DocxKeptParagraph, DocxMarkdownOptions, YrsSession } from '@betteroffice/docx/yrs';
import { type DocxAgentBatchInput } from './docx-schema';
import { type DocumentOptions, type EngineChoice, type DocxRunPage, type GrepOptions, type ReadResult, type GrepResult, type EditReceipt, type ProposalList, type AcceptResult, type RejectResult, type VerifyReport, type MarkdownExport, type ParagraphRef, type Proposal, type TableCellPosition, type TextEdit } from './types';
interface OutlinePage<T> {
    version: number;
    items: T[];
    nextOffset: number | null;
    total: number;
}
interface CommentSummary {
    id: string;
    parentId: string | null;
    done: boolean;
    author: string;
    date: string;
    text: string;
    length: number;
    anchor: string | null;
}
type ParagraphSummary = ParagraphRef & {
    style: string | null;
    headingLevel: number | null;
    text: string;
    length: number;
    table?: TableCellPosition;
    list?: {
        level: number;
    };
};
interface SectionSummary {
    number: number;
    firstParagraph: string | null;
    lastParagraph: string | null;
    orientation: 'portrait' | 'landscape';
    pageWidth: number;
    pageHeight: number;
    margins: {
        [name: string]: number;
    };
}
interface SectionPage {
    items: SectionSummary[];
    nextOffset: number | null;
    total: number;
}
export type DocxOutlinePage<T extends 'paragraphs' | 'comments' = 'paragraphs' | 'comments'> = T extends 'comments' ? OutlinePage<CommentSummary> : OutlinePage<ParagraphSummary> & {
    sections: SectionPage;
};
export declare class DocxAgentDocument {
    readonly session: YrsSession;
    private readonly options;
    private readonly ownsSession;
    readonly format: "docx";
    readonly name: string;
    private get attached();
    private get proposalPeer();
    private epoch;
    private indexedEpoch;
    private proposalOperation?;
    private proposalSnapshot?;
    private readonly ownStateVersions;
    private readonly ownWithdrawals;
    private readonly editorDecisionRevisions;
    private paragraphs;
    private paragraphsByRef;
    private readonly identities;
    private readonly runRevisions;
    private readonly proposals;
    private readonly matches;
    private readonly cursors;
    private readonly unsubscribe;
    private readonly unsubscribeProposals;
    private readonly prefix;
    /** For the ids that are stored in the document, which others may hold too. */
    private readonly proposalPrefix;
    private nextRef;
    private nextProposal;
    private nextCursor;
    private nextMatch;
    private closed;
    private paragraphStyles?;
    private commentPartCheck?;
    private commentPackageBaseline?;
    private resolvedComments;
    private deletedComments;
    private commentSaveIdentities;
    private commentSaveBaseline?;
    private commentSaveBaselineVersion?;
    private readonly textEditedComments;
    private readonly maxEdits;
    private sourceCounts?;
    constructor(session: YrsSession, options?: DocumentOptions, ownsSession?: boolean);
    overview(options?: {
        offset?: number;
        limit?: number;
    }): {
        name: string;
        format: "docx";
        version: number;
        paragraphs: number;
        stories: {
            story: string;
            paragraphs: number;
        }[];
        nextOffset: number | null;
        capabilities: {
            grep: string;
            proposals: boolean;
            atomicEdits: boolean;
            render: boolean;
            export: boolean;
        };
        workflow: string;
    };
    list(options: {
        story: 'comments';
        offset?: number;
        limit?: number;
        headingsOnly?: boolean;
    }): DocxOutlinePage<'comments'>;
    list(options?: {
        story?: string;
        offset?: number;
        limit?: number;
        headingsOnly?: boolean;
        sectionOffset?: number;
        sectionLimit?: number;
    }): DocxOutlinePage<'paragraphs'>;
    private commentOutline;
    private paragraphOutline;
    grep(options: GrepOptions): GrepResult<'docx'>;
    read(ref: string, options?: {
        start?: number;
        length?: number;
    }): ReadResult<'docx'>;
    readRuns(options?: {
        story?: string;
        offset?: number;
        limit?: number;
        maxChars?: number;
    }): DocxRunPage;
    edit(input: DocxAgentBatchInput): Promise<EditReceipt<'docx'>>;
    private prepareChanges;
    propose(input: {
        author: string;
        note?: string;
        edits: TextEdit[];
    }): Proposal;
    proposeAsync(input: {
        author: string;
        note?: string;
        edits: TextEdit[];
    }): Promise<Proposal>;
    private prepareProposal;
    private recordProposal;
    review(id: string): Proposal;
    listProposals(): ProposalList<'docx'>;
    private acceptHeadless;
    accept(id: string, options?: {
        tracked?: boolean;
        date?: string;
    }): Promise<AcceptResult<'docx'>>;
    private setLocalDecision;
    private acceptAttached;
    reject(id: string): RejectResult<'docx'>;
    rejectAsync(id: string): Promise<RejectResult<'docx'>>;
    discardAsync(id: string): Promise<void>;
    discard(id: string): void;
    render(page?: number, proposalId?: string): Promise<import("./types").RenderedPage>;
    export(proposalId?: string): Promise<Uint8Array>;
    exportMarkdown(options?: Partial<DocxExportOptions>, markdownOptions?: DocxMarkdownOptions): Promise<MarkdownExport<'docx'>>;
    /** Paragraphs the last export wrote as their source bytes, see `DocxSavedDocument.keptUnchanged`. */
    exportKeptUnchanged(): {
        structure: number;
        paragraphs: Array<DocxKeptParagraph & {
            ref?: string;
        }>;
    } | undefined;
    private lastKeptUnchanged;
    /** Story parts the last export wrote whole with less structure, see `DocxSavedDocument.structureDropped`. */
    exportStructureDropped(): (Omit<DocxDroppedStructure, "paragraphs"> & {
        paragraphs: Array<DocxDroppedStructure["paragraphs"][number] & {
            ref?: string;
        }>;
    })[] | undefined;
    private lastStructureDropped;
    private exportBytes;
    verify(proposalId?: string, options?: {
        structure?: boolean;
    }): Promise<VerifyReport<'docx'>>;
    close(): void;
    private index;
    private reference;
    private get;
    private checkStory;
    private proposal;
    private pending;
    private checkPending;
    private staleRefs;
    private stale;
    private fork;
    private forkForAdoption;
    private adoptDraft;
    private runRevision;
    private captureReferences;
    private preserveReferences;
    private revisionConflicts;
    private proposalResult;
    private synchronizeProposals;
    private finishProposalOperation;
    private forgetProposalOwnership;
    private removeProposal;
    private checkEditorDecision;
    private checkDecisionReferences;
    private settledStatus;
    private observeProposals;
    private proposalDecision;
    private proposalRollback;
    private decideProposal;
    private decideProposalAsync;
    private agentDecisionChanges;
    private previewDecisions;
    private projectSegments;
    private acceptedOffset;
    private projectProposals;
    private apply;
    private previewOffset;
    private commit;
    private plan;
    /** `bytes` with the part names a save gives, which a source may not have. */
    private underUsualPartNames;
    private checkCommentPart;
    private commentBaselineBytes;
    private tableStyles;
    private languageStyles;
    private styles;
}
export declare function openDocx(bytes: Uint8Array, options?: DocumentOptions & {
    engine?: EngineChoice;
}): Promise<DocxAgentDocument>;
export declare function attachDocx(session: YrsSession, options?: DocumentOptions): DocxAgentDocument;
export {};
