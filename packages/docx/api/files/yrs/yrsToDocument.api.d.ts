// @betteroffice/docx declaration yrs/yrsToDocument.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { Document, BlockContent, Paragraph, ParagraphContent, Run, RunContent, TextFormatting, HyperlinkContent, ComplexField } from '../types/document';
import type { YrsSession } from './index';
type Attrs = Record<string, unknown>;
/** @internal */
export declare function stableStringify(value: unknown): string;
/** @internal */
export declare function stableStringifyWithout(value: Attrs, omitted: ReadonlySet<string>): string;
/** @internal */
export declare function runContentForText(text: string, formatting: TextFormatting | (() => TextFormatting)): RunContent[];
/** Serialized ids for a session revision's deletion and insertion. */
export interface RevisionNumbers {
    insertion?: number;
    deletion?: number;
}
/** `_kind` of the embed a kept inline element holding content seeds as. @internal */
export declare const RAW_INLINE_KIND = "rawInline";
/** @internal */
export declare function marksKeyToYrsAttrs(marksKey: string | undefined): Record<string, unknown> | null;
/**
 * Encodes live Yrs run attributes into the `marksKey` accepted by {@link marksKeyToYrsAttrs},
 * returning `undefined` when any attribute cannot round-trip verbatim.
 * @internal
 */
export declare function yrsAttrsToMarksKey(attrs: Record<string, unknown>): string | undefined;
type FlowBreak = Extract<RunContent, {
    type: 'break';
}>;
/** The page and column breaks of `content` in order, each with how many story units stand before it. @internal */
export declare function flowBreaks(content: readonly ParagraphContent[]): Array<{
    entry: FlowBreak;
    at: number;
}>;
type PlacedBreak = {
    kind: FlowBreak['breakType'];
    at: number;
};
/** `content` without the breaks in `goes`, and with those of `comes` in their places. @internal */
export declare function withFlowBreaks(content: ParagraphContent[], goes: ReadonlySet<FlowBreak>, comes: readonly PlacedBreak[]): ParagraphContent[];
export declare function assertCommentBookmarkReplacement(blocks: readonly BlockContent[]): void;
export declare function restoreBlockBookmarks(projected: BlockContent[], base: readonly BlockContent[], storyId: string): BlockContent[];
/** Editable runs preceding the page reference of an unlinked spanning TOC. @internal */
export declare function unlinkedTocEntryRuns(field: ComplexField): Run[] | undefined;
/**
 * The page reference whose runs start `children` of a hyperlink: as a field, the run its result
 * shows, and how many runs it takes. One whose result is more than text of one look stays text.
 * @internal
 */
export declare function linkedPageReference(children: readonly HyperlinkContent[], start?: number): {
    field: ComplexField;
    shown: Run;
    runs: number;
} | undefined;
/** The session key of the pilcrow a projected paragraph was built from. @internal */
export declare function projectedSessionKey(paragraph: Paragraph): string | undefined;
/**
 * `blocks` with paragraphs of their own, in table cells too, each still the
 * session paragraph it was projected from: a save edits these, not the
 * projection the next one reuses. @internal
 */
export declare function ownProjectedParagraphs(blocks: readonly BlockContent[]): BlockContent[];
type BlockBreakKind = 'page' | 'column';
type FlowToken = BlockBreakKind | 'visible';
/** The page and column breaks of `content` and what stands between them, in order. @internal */
export declare function flowTokens(content: readonly ParagraphContent[], tokens?: FlowToken[]): FlowToken[];
/** Stories a committed op touched; `all` invalidates the whole session. */
export declare function noteYrsStoriesDirty(session: YrsSession, stories: 'all' | string | Iterable<string>): void;
/**
 * Rebuild all yrs-owned editable stories into the serializer-facing Document
 * while preserving every package part the editor does not own.
 */
export interface YrsToDocumentOptions {
    /**
     * Root stories to project. Omit to rebuild every editable story. A `body`
     * projection includes its nested table/content-control stories.
     */
    storyIds?: ReadonlySet<string>;
    /**
     * The session comment id of each comment in `base` whose OOXML id is not
     * that id, such as one added with {@link YrsSession.addComment}. @internal
     */
    commentIds?: ReadonlyMap<number, string>;
}
export declare function yrsToDocument(session: YrsSession, base: Document, options?: YrsToDocumentOptions): Document;
/**
 * {@link yrsToDocument} of the body alone, writing each session revision with the serialized
 * ids `revisionIds` gives its deletion and insertion.
 */
export declare function yrsBodyToDocumentWithRevisionIds(session: YrsSession, base: Document, revisionIds: ReadonlyMap<string, RevisionNumbers>): Document;
export {};
