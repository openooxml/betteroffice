// @betteroffice/agents declaration pptx.d.ts
// Regenerate: bun scripts/api-surface.ts --write agents
import { type PptxAgentBatch, type PptxProposalEdit } from './pptx-schema';
import type { PptxEditStep, PptxExportOptions, PptxMarkdownOptions, PresentationHandle, ShapeFill, ShapeSnapshot, SlideTransition, StorySnapshot } from '@betteroffice/pptx';
import { type AcceptResult, type EditReceipt, type EngineChoice, type GrepOptions, type GrepResult, type MarkdownExport, type ProposalList, type ReadResult, type RejectResult, type TextEdit, type RenderedPage } from './types';
import { PrototypeDocument, type PrototypeOptions, type AgentProposal } from './prototype';
/** What a slide proposal changes. The texts are empty where no text changes; `before` and `after` hold only what differs, in the words of `pptx_outline` and `pptx_read_slide`. */
export interface SlideTextChange {
    ref: string;
    slide: number;
    story: string;
    start: number;
    oldText: string;
    newText: string;
    kind?: 'content' | 'inserted' | 'deleted' | 'moved' | 'resized' | 'reordered' | 'changed' | 'layout' | 'background' | 'hidden' | 'shown';
    before?: SlideChangeState;
    after?: SlideChangeState;
    slideId?: string;
    beforeIndex?: number | null;
    afterIndex?: number | null;
}
interface SlideChangeState {
    title?: string;
    layoutId?: string | null;
    layoutName?: string | null;
    background?: ShapeFill | null;
    transition?: SlideTransition | null;
    placeholders?: {
        shape: string;
        layoutPlaceholder: string;
    }[];
    name?: string;
    type?: ShapeSnapshot['kind'];
    geometry?: string | null;
    position?: {
        points: Partial<Rectangle>;
    };
    rotationDeg?: number;
    flipH?: boolean;
    flipV?: boolean;
    fill?: string | ShapeFill | null;
    outline?: {
        color?: string | null;
        widthPt?: number | null;
    } | null;
    adjustments?: Record<string, number | null> | null;
    table?: {
        rows?: number;
        columns?: number;
    };
    childCount?: number;
    parentId?: string | null;
    paragraphs?: {
        id: string;
        alignment?: string | null;
        level?: number;
        bullet?: string | null;
        runs?: {
            text: string;
            formatting: Partial<StorySnapshot['paragraphs'][number]['runs'][number]['style']>;
        }[];
        runCount?: number;
    }[];
    paragraphCount?: number;
}
type Rectangle = {
    x: number;
    y: number;
    width: number;
    height: number;
};
type Position = {
    emu: Rectangle;
    points: Rectangle;
};
type ShapeSummary = {
    id: string;
    type: ShapeSnapshot['kind'];
    table: {
        rows: number;
        columns: number;
    } | undefined;
    name: string;
    nameTruncated: boolean;
    geometry: string;
    parentId: string | null;
    depth: number;
    childCount: number;
    placeholder: ShapeSnapshot['placeholder'];
    position: Position;
    coordinateSpace: string;
    text: {
        text: string;
        length: number;
        truncated: boolean;
    };
};
type Layout = ReturnType<PresentationHandle['layouts']>[number];
export type PptxOutline = {
    version: string;
    size: Position;
    slides: Array<{
        index: number;
        id: string;
        layoutId: string | null;
        layoutName: string | null;
        title: string;
        titleTruncated: boolean;
        shapes: ShapeSummary[];
        shapeCount: number;
        nextShapeOffset: number | null;
    }>;
    total: number;
    nextOffset: number | null;
    layouts: Array<Omit<Layout, 'placeholders'> & {
        nameTruncated: boolean;
        placeholders: Array<Layout['placeholders'][number] & {
            nameTruncated: boolean;
        }>;
        placeholderCount: number;
        nextPlaceholderOffset: number | null;
    }>;
    nextLayoutOffset: number | null;
    ids: string;
};
export declare class PptxAgentPresentation extends PrototypeDocument<SlideTextChange, PptxEditStep> {
    private readonly handle;
    readonly name: string;
    private readonly owned;
    private readonly themeFonts?;
    readonly format: "pptx";
    private readonly refs;
    private readonly matches;
    private readonly slideProposals;
    private nextMatch;
    private nextRef;
    private cachedLayouts?;
    /** The version of a deck this document opened, before any edit. */
    private readonly sourceVersion?;
    private constructor();
    static open(bytes: Uint8Array, options?: PrototypeOptions & {
        maxEdits?: number;
        engine?: EngineChoice;
    }): Promise<PptxAgentPresentation>;
    static attach(handle: PresentationHandle, options?: {
        name?: string;
        maxEdits?: number;
    }): PptxAgentPresentation;
    overview(): {
        name: string;
        format: "pptx";
        version: string;
        slides: number;
        paragraphs: number;
        capabilities: {
            outline: boolean;
            readSlide: boolean;
            atomicEdits: boolean;
            render: boolean;
            export: boolean;
            attachment: string;
            proposals: string;
            prototype: boolean;
        };
        workflow: string;
    };
    list(options?: {
        story?: string;
        offset?: number;
        limit?: number;
        headingsOnly?: boolean;
    }): {
        version: string;
        flavor: import("@betteroffice/pptx").CommentFlavor;
        items: {
            text: string;
            start: number;
            end: number;
            length: number;
            nextStart: number | null;
            id: string;
            ref: string;
            story: string;
            author: string;
            initials: string;
            date: string | null;
            parentId: string | null;
            resolved: boolean;
            status: string | null;
            position: {
                x: number;
                y: number;
            };
            slideId: string;
            slide: number;
            editable: boolean;
        }[];
        total: number;
        nextOffset: number | null;
    } | {
        version: string;
        items: {
            text: string;
            length: number;
            editable: boolean;
            ref: string;
            slide: number;
            slideId: string;
            shapeId: string;
            story: string;
        }[];
        total: number;
        nextOffset: number | null;
        flavor?: undefined;
    };
    grep(options: GrepOptions): GrepResult<'pptx'>;
    read(ref: string, options?: {
        start?: number;
        length?: number;
    }): ReadResult<'pptx'>;
    propose(input: {
        author: string;
        note?: string;
        edits: (TextEdit | PptxProposalEdit)[];
    }): AgentProposal<SlideTextChange>;
    private slideChanges;
    private stageSlideProposal;
    review(id: string): AgentProposal<SlideTextChange>;
    listProposals(): ProposalList<'pptx'>;
    accept(id: string, options?: {
        tracked?: boolean;
        date?: string;
    }): Promise<AcceptResult<'pptx'>>;
    reject(id: string): RejectResult<'pptx'>;
    discard(id: string): void;
    export(id?: string): Promise<Uint8Array>;
    outline(options?: {
        offset?: number;
        limit?: number;
        shapeOffset?: number;
        shapeLimit?: number;
        layoutOffset?: number;
        layoutPlaceholderOffset?: number;
    }): PptxOutline;
    readSlide(options: {
        slide?: string | number;
        shape?: string;
        story?: string;
        offset?: number;
        limit?: number;
        storyOffset?: number;
        paragraphOffset?: number;
        runOffset?: number;
        textStart?: number;
        textLength?: number;
        notesStart?: number;
    }): {
        shapes: {
            rotationDeg: number;
            flipH: boolean;
            flipV: boolean;
            hidden: boolean;
            fill: string | null;
            outline: string | null;
            mediaPartPath: string | null;
            stories: {
                paragraphs: {
                    id: string;
                    start: number;
                    end: number;
                    alignment: string | null;
                    level: number;
                    bullet: string | null;
                    runs: {
                        start: number;
                        end: number;
                        text: string;
                        formatting: {
                            fontFamily: string | null;
                            underline: string | null;
                            bold: boolean | null;
                            italic: boolean | null;
                            fontSizePt: number | null;
                            color: string | null;
                            strike?: string | null;
                            spacingPt?: number | null;
                            baselinePct?: number | null;
                            kernPt?: number | null;
                            caps?: "none" | "small" | "all" | null;
                        };
                    }[];
                    runCount: number;
                    nextRunOffset: number | null;
                }[];
                paragraphCount: number;
                nextParagraphOffset: number | null;
                text: string;
                start: number;
                end: number;
                length: number;
                nextStart: number | null;
                id: string;
            }[];
            storyCount: number;
            nextStoryOffset: number | null;
            id: string;
            type: import("@betteroffice/pptx").ShapeKind;
            table: {
                rows: number;
                columns: number;
            } | undefined;
            name: string;
            nameTruncated: boolean;
            geometry: string;
            parentId: string | null;
            depth: number;
            childCount: number;
            placeholder: unknown;
            position: {
                emu: {
                    x: number;
                    y: number;
                    width: number;
                    height: number;
                };
                points: {
                    x: number;
                    y: number;
                    width: number;
                    height: number;
                };
            };
            coordinateSpace: string;
            text: {
                text: string;
                length: number;
                truncated: boolean;
            };
        }[];
        shapeCount: number;
        nextOffset: number | null;
        notes: {
            text: string;
            start: number;
            end: number;
            length: number;
            nextStart: number | null;
        };
        index: number;
        id: string;
        layoutId: string | null;
        layoutName: string | null;
        title: string;
        titleTruncated: boolean;
        version: string;
    };
    edit(input: PptxAgentBatch): EditReceipt<'pptx'>;
    preview(slideId: string | number, options?: {
        scale?: number;
    }): Promise<RenderedPage>;
    exportMarkdown(options?: PptxExportOptions, markdownOptions?: PptxMarkdownOptions): Promise<MarkdownExport<'pptx'>>;
    render(page?: number, proposal?: string): Promise<RenderedPage>;
    private applyOperation;
    private replacementRuns;
    private imageBytes;
    private exactName;
    private get layouts();
    private snapshot;
    private bounded;
    private summary;
    private rect;
    private flatten;
    private shapeSummary;
    private commentSummary;
    private slideSummary;
    private slide;
    private shapeSlide;
    private shape;
    private distance;
    protected currentVersion(): string;
    protected validate(steps: PptxEditStep[], version: string): void;
    protected apply(steps: PptxEditStep[], version: string): {
        applied: boolean;
        version: string;
        changedSlides: number;
        changedStories: number;
    };
    protected save(steps?: PptxEditStep[]): Promise<Uint8Array<ArrayBufferLike>>;
    /**
     * Saves an unedited deck as it is, and otherwise with the bundled faces of
     * every slide so edited autofit text is fitted. The faces are loaded for the
     * version that is saved: an edit made while they load loads them again, and
     * a document closed meanwhile is not saved.
     */
    private saveFitted;
    protected reopen(bytes: Uint8Array): Promise<void>;
    private reopenEngine;
    protected dispose(): void;
    private content;
    private reference;
    private checkStory;
    private paragraphs;
}
export declare function openPptx(bytes: Uint8Array, options?: PrototypeOptions & {
    maxEdits?: number;
    engine?: EngineChoice;
}): Promise<PptxAgentPresentation>;
export declare function attachPptx(handle: PresentationHandle, options?: {
    name?: string;
    maxEdits?: number;
}): PptxAgentPresentation;
export {};
