// @betteroffice/docx declaration yrs/residentEngineSession.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { YrsReplaceReceipt, YrsSession, YrsStorySegment, YrsStoryRange, YrsLoc, YrsCellLoc, YrsInlineFormatDelta, YrsTableLoc, YrsTableReceipt } from './index';
import type { DocxEditRefusal, DocxTextRange } from './edits';
import type { DocxParagraphIdentitySnapshot } from './paragraphIdentity';
import type { DocxSidebarReader } from './sidebarReads';
import type { ProposalGeometryReader, ProposalGeometryRevision } from './proposalGeometry';
import type { DocxProposalSession } from './proposals';
import type { DocxPageExportOptions } from './pagedExport';
import type { ResidentSaveRecord } from './residentSave';
import type { Comment } from '../types/content';
import type { Document, SectionProperties } from '../types/document';
import type { DocxCommentPatch } from './residentReview';
import type { DocxRowFormat, DocxRowHeight, DocxSvgMedia } from './residentCommandProtocol';
import { type ResidentCommentRecoveryState, type ResidentCommentProjection } from './residentCommentProjection';
import { type ResidentPartGeometry } from './residentParts';
import { type RetainedFrame } from '../layout/render/frameDelta';
import type { DrawnPages } from './residentDisplayListQueries';
import type { DisplayListHitRegion, DisplayListRect } from '../layout/render/displayListQueries';
import type { ResidentControlTarget, ResidentControlPosition } from './residentControls';
import { type DocxSectionMargins, type ResidentSectionParagraphs, type ResidentSectionSnapshot } from './residentSections';
/** @internal */
export interface ResidentExactPrefixLayout {
    provisional: boolean;
    pages: number;
    /** The widest page of the whole document, while only a prefix is laid out. */
    documentWidth?: number;
}
export type ResidentEngineSession = Pick<YrsSession, 'clientId' | 'applyDelete' | 'applyDeleteProfiled' | 'applyInput' | 'applyInputProfiled' | 'applyRawOps' | 'applyUpdate' | 'applyUpdateChunks' | 'paragraphs' | 'selectionContext' | 'storySegments' | 'contentLocked' | 'openParts' | 'paragraphParts' | 'cellSelection' | 'setCellSelection' | 'insertRow' | 'insertColumn' | 'deleteRow' | 'deleteColumn' | 'deleteTable' | 'mergeCells' | 'splitCell' | 'setCellShading' | 'setCellBorders' | 'setTableProperties' | 'setCellTextFormat' | 'setTableHeaderRows' | 'insertTable' | 'insertTableFragment' | 'validateTableFragment' | 'insertImage' | 'insertPageBreak' | 'insertSectionBreak' | 'tablePayload' | 'setHyperlink' | 'setImageGeometryAt' | 'setColumnWidth' | 'setRowHeight' | 'insertText' | 'insertLineBreak' | 'insertShape' | 'setShape' | 'shapeProperties' | 'insertEquation' | 'replaceRange' | 'deleteRange' | 'splitParagraph' | 'toggleMark' | 'formatRange' | 'clearFormatting' | 'setParagraphAttrs' | 'applyParagraphStyle' | 'beginUndoCapture' | 'addUndoBoundary' | 'canUndo' | 'canRedo' | 'undo' | 'redo' | 'addComment' | 'setCommentRanges' | 'listComments' | 'acceptChange' | 'rejectChange' | 'beginRegionLayout' | 'buildDisplayListFrame' | 'buildDisplayPagesFrame' | 'releaseDisplayPagesFrame' | 'clearFonts' | 'destroy' | 'encodeSelection' | 'encodeStateAsUpdate' | 'encodeStateAsUpdateChunks' | 'encodeStateVector' | 'findContentControls' | 'listContentControls' | 'layoutDocumentJson' | 'layoutFontRequirementsJson' | 'layoutDocumentWithRegionsRetainedJson' | 'layoutDocumentWithRegionsRetainedMeta' | 'retainedLayoutJson' | 'loadMediaSources' | 'loadNoteSeparators' | 'loadState' | 'setPartialDocument' | 'measureParagraphJson' | 'onUpdate' | 'outlineGlyphJson' | 'registerFont' | 'updateFontOutlines' | 'registerSubstituteFont' | 'residentCaretSnapshot' | 'residentDeletedUnits' | 'resumeRegionLayout' | 'selection' | 'selectionText' | 'resolveComment' | 'searchText' | 'encodeStickyPosition' | 'encodeStickySelection' | 'resolveStickySelection' | 'resolveStickyPosition' | 'setDisplayRetainBuiltPages' | 'setDisplayWindow' | 'setSelection' | 'readStories' | 'listStories' | 'storiesChangedSince' | 'yrsBlocksForStory'> & {
    /** Whether the table style keeps the text of a cell from wrapping. The cell's own setting comes first. */
    styleNoWrap(at: YrsCellLoc): boolean;
    /** Whether a table formats its first row as a header, by its own look or else that of its style. */
    tableHasHeaderRow(table: YrsTableLoc): boolean;
    /** The rows of a table that a bookmark, comment, field or permission with an end in one of them covers beyond that row. */
    tableRowsSharingRanges(table: YrsTableLoc): number[];
    /** Puts the rows of a table in `order`, their current indexes in the new order. */
    reorderTableRows(table: YrsTableLoc, order: readonly number[]): YrsTableReceipt;
    /**
     * The heights that paint rows `first` to `last` of a table as high as the tallest of them, each
     * with the exact height in twips that does the same.
     * `undefined` while the layout is not of the current document, `null` for a table it does not hold.
     */
    equalRowHeights(table: YrsTableLoc, first: number, last: number): [row: number, height: DocxRowHeight, exact: number][] | null | undefined;
    /** Whether the style of a table keeps a row on one page. The row's own setting comes first. */
    styleCantSplit(table: YrsTableLoc, first: number, last: number): boolean[];
    /** The width in twips each column of a table is laid out at. `undefined` and `null` as for `equalRowHeights`. */
    shownColumnWidths(table: YrsTableLoc): number[] | null | undefined;
    /** Sets the widths of the first grid columns of a table in one change. */
    setColumnWidths(table: YrsTableLoc, widths: readonly number[]): YrsTableReceipt;
    /** Formats rows of a table in one change; an omitted property keeps its value. */
    setRowFormats(table: YrsTableLoc, formats: readonly DocxRowFormat[]): YrsTableReceipt;
    /** Internal: the pages the engine drew last, which the worker's queries read. */
    drawnPages?: DrawnPages;
    /** Moves an inline embed in one transaction. Internal: concurrent moves would duplicate it, so collaboration never reaches it. */
    moveEmbed(at: YrsLoc, to: YrsLoc): YrsReplaceReceipt;
    /**
     * Internal: the worker's input-method typing path, not for hosts.
     * Types `text` over `range` (inserts it at a collapsed one) with the cursor formatting `delta`
     * as one edit, leaving what `replaceRange` or `insertText` and then `formatRange` of the typed
     * text with `delta` would. `null`, changing nothing, where it cannot (an edit spanning
     * paragraphs, one whose paragraph resident input is not ready, a delta that sets nothing or is
     * refused): the caller then types and formats as two edits.
     */
    typeWithCaretMarks?(range: YrsStoryRange, text: string, delta: YrsInlineFormatDelta): YrsReplaceReceipt | null;
    setUndoInputTime(span: readonly [first: number, last: number] | null): void;
    /** Grid widths that fit a table to its content: empty when it already is, `null` until the current document is laid out. */
    fittedColumnWidths(table: YrsTableLoc): number[] | null;
    fitTableColumns(table: YrsTableLoc, widths: readonly number[]): YrsTableReceipt;
    /** Replaces a table with the text of its cells; throws a coded refusal when the text could not keep something. */
    tableToText(table: YrsTableLoc, separator: string, nestedTables: boolean): YrsTableReceipt;
    /** Replaces the paragraphs from `first` to `last` with a table; throws a coded refusal when cells could not keep something. */
    textToTable(story: string, first: string, last: string, separator: string, columns?: number): YrsTableReceipt;
    splitSection(at: YrsLoc, properties: SectionProperties, start: NonNullable<SectionProperties['sectionStart']>): YrsLoc;
    /**
     * Display ranges of the paragraphs, tables and block controls of `root` that `ranges` touch.
     * A paragraph's `length` counts story units; its inline `controls` give each node's story
     * offset and display range. `selection` maps both ends to display positions.
     */
    storyGeometry(root: string, ranges: Array<[number, number]>, selection?: [YrsLoc, YrsLoc]): {
        paragraphs: Array<{
            story: string;
            paraId: string;
            index: number;
            from: number;
            to: number;
            leading: number;
            length: number;
            controls?: Array<{
                offset: number;
                from: number;
                to: number;
            }>;
        }>;
        tables: Array<{
            story: string;
            tableIndex: number;
            from: number;
            to: number;
            at: YrsLoc;
            cells: Array<{
                story: string;
                paraId: string;
                row: number;
                column: number;
                rowspan: number;
                colspan: number;
                from: number;
                to: number;
            }>;
        }>;
        controls: Array<{
            story: string;
            contentStory: string;
            from: number;
            to: number;
        }>;
        selection: [number, number] | null;
    };
    /** Rects of the resident display list for each `[from, to)` range of one region, in order. */
    storyRangeRects(region: DisplayListHitRegion, partId: string, ranges: readonly (readonly [number, number])[]): DisplayListRect[][];
    clearCellSelection(): YrsLoc | null;
    /**
     * @internal A key that changes whenever an embed, a table's rows, cells or cell stories, or
     * the set of stories changes, and with every document instance, seed or loaded state. Text
     * deleted inside one paragraph leaves it as it was.
     */
    cellStructureKey?(): string;
    controlTargets(): ResidentControlTarget[];
    repeatControlAt(at: ResidentControlPosition, remove: boolean): boolean;
    setControlValue(at: ResidentControlPosition, value: import('./index').YrsContentControlValue): void;
    partDocument(): Document;
    /** The header and footer references a section of the opened file takes over from earlier ones, which its mark does not list; empty until margins change. */
    inheritedReferences(section: string): Pick<SectionProperties, 'headerReferences' | 'footerReferences'>;
    /**
     * Whether `section` surely names one entry of the list of sections, as found when the document was opened. None does in a text that ended in a
     * section break, whose last entry is the end of the text too; there headers and footers go by their page. Where a content control holds a
     * section, which the list does not, only `final` does.
     */
    namesSection(section: string): boolean;
    /** False once margins changed and this section's mark did too: in a shared document it takes no first header or footer then. */
    storesAddedReferences(section: string): boolean;
    setPartDocument(document: Document, removeStories?: string[]): boolean;
    /** The ids of every footnote in the opened package, the separators included, and of those with a mark of their own; empty until `loadFootnotes` has run. */
    readonly openedFootnotes: {
        ids: readonly number[];
        ownMarks: readonly number[];
    };
    loadFootnotes(): Promise<void>;
    partStory(relationshipId: string): string;
    partGeometry(frame: RetainedFrame): ResidentPartGeometry[];
    propertyDocument(): Document;
    /** The `w:next` style a paragraph break at `at` gives the new paragraph, or null to keep the split's own. */
    nextParagraphStyle(at: YrsLoc): string | null;
    setPropertyDocument(document: Document): boolean;
    /** Every section, with the tab stops of `paragraphs`, or of every paragraph when omitted. */
    sectionProperties(paragraphs?: ResidentSectionParagraphs): ResidentSectionSnapshot;
    setSectionMargins(section: string, margins: DocxSectionMargins): boolean;
    updateComment(id: string, patch: DocxCommentPatch): void;
    commentProjection(fresh?: boolean): ResidentCommentProjection | null;
    /** Seeds the opened package's comment metadata, unless the session joined from a peer's state. */
    initializeComments(recovery?: ResidentCommentRecoveryState): void;
    commentRecoveryState?(): ResidentCommentRecoveryState;
    /** The list a paragraph goes on for Bullets or Numbering; an engine without it refuses the list toggle. */
    ensureListDefinition?: YrsSession['ensureListDefinition'];
    /** Whether the style a paragraph has now numbers it; without it the flag stored at load decides. */
    paragraphStyleNumbers?: YrsSession['paragraphStyleNumbers'];
    mediaDataUrl(token: string): string | null;
    /** The pictures whose display copy is SVG, which a worker cannot decode. */
    svgMedia?(): DocxSvgMedia[];
    /**
     * @internal Typing echo model of one font at one shaping size, shaped with `language`; see
     * `echo_glyph_set_json`. With `known`, its pairs are only those with a character of
     * `alphabet` from `known` on, for a caller holding the pairs of the first `known`.
     */
    echoGlyphSetJson(fontId: number, size: number, kern: boolean, alphabet: string, language?: string, known?: number): string;
    /**
     * @internal The faces the typing echo needs for the line `[lineStart, lineEnd)` of the paragraph
     * whose text run holds display position `position`; see `echo_faces_json`. Undefined before a
     * region pass or where no text run holds `position`.
     */
    echoFacesJson?(position: number, alphabet: string, lineStart: number, lineEnd: number): string | undefined;
    refreshPageNumbers(): {
        ok: true;
        changed: number;
        skipped?: string[];
    } | {
        ok: false;
        reason: 'no-source' | 'no-layout' | 'unsettled' | 'read-only';
    };
    isInContents(story: string, paragraphId: string): boolean;
    /** @internal */
    proposalEngine: DocxProposalSession & Pick<YrsSession, 'validateEdits'> & {
        /** Replaces many places as one step, all or none; `kept` counts those that cannot be changed. */
        replacePlaces(request: {
            expectVersion: string;
            targets: DocxTextRange[];
            text: string;
            suggest?: {
                author: string;
                date: string;
            };
        }): {
            ok: true;
            version: string;
            applied: boolean;
            replaced: number;
            kept: number;
            changedStories: string[];
        } | DocxEditRefusal;
    };
    /** @internal */
    pageTextsJson(pages: Uint32Array): string;
    /** @internal */
    geometryReader: ProposalGeometryReader & DocxSidebarReader;
    /** @internal The segments of the story's paragraphs at `indices`, each ending with its pilcrow. */
    paragraphSegments(story: string, indices: readonly number[]): YrsStorySegment[][];
    /** @internal Index of the first paragraph of `story` with `paraId`, in `paragraphSpans` order, or -1. */
    paragraphUnit(story: string, paraId: string): number;
    /** @internal Ids of the tracked changes of `at.story` whose range holds `at`, in `listRevisions` order. */
    revisionIdsAt(at: YrsLoc): string[];
    /** @internal */
    paragraphIdentities(): DocxParagraphIdentitySnapshot;
    /** @internal Marks Word paragraph ids as saved, as a save does. */
    recordSavedParagraphIds(saved: readonly (readonly [owner: string, paraId: string])[]): void;
    /** @internal How many steps can be undone, one after the other. */
    undoSteps(): number;
    /** @internal */
    exportStructuredWithPagesJson(options: DocxPageExportOptions, currentRequest: string): string;
    /** The region layout of only as much of the body as fills `pages` pages. */
    layoutDocumentWithRegionsPrefixRetainedJson(input: string, pages: number): string;
    /**
     * @internal The retained region layout of exactly the first `pages` pages when nothing later
     * can change them (`provisional`), or of the whole document.
     */
    layoutDocumentWithRegionsExactPrefixRetained(input: string, pages: number): ResidentExactPrefixLayout;
    /** Limit incremental rebuilds to the display window and caret pages. Off by default. */
    setWindowedIncrementalBuilds(enabled: boolean): void;
    /** @internal */
    setDirectBatches(enabled: boolean): void;
    /** @internal */
    directBatchesApplied(): number;
    /** @internal */
    markProjectionStories(stories: readonly string[]): void;
    /** Whether a remote update is held until the one it depends on arrives. */
    hasPendingUpdate(): boolean;
    /** Parses and seeds a DOCX; returns the host metadata JSON the main thread decodes. */
    openDocx(bytes: Uint8Array, digest?: string, generation?: string, seedStories?: boolean): string;
    /** With `initialUpdate`, the shared state replaces the package's stories. */
    openSourceDocx(bytes: Uint8Array, options: {
        digest?: string;
        generation?: string;
        mediaTokens?: boolean;
        initialUpdate?: Uint8Array;
        state?: Uint8Array;
    }): string;
    decodeFont(bytes: Uint8Array): Uint8Array;
    takeBaseLatinMiss?(): boolean;
    openDocument(document: Document, options: {
        generation?: string;
        mediaTokens?: boolean;
        initialUpdate?: Uint8Array;
    }): void;
    readDocument(record: ResidentSaveRecord, source: {
        bytes: ArrayBuffer;
        hostJson: string;
    } | null, projection: {
        host?: Document;
        comments?: Comment[];
        commentIds?: ReadonlyMap<number, string>;
    }): Promise<Document>;
    saveDocument(host: Document | undefined, comments: Comment[], record: ResidentSaveRecord): Promise<ArrayBuffer>;
    /** Caches save seed states while unchanged, within a paragraph and inflated package budget. */
    primeSaveSeedStates(maxParagraphs: number, maxInflatedBytes: number): boolean;
    /** One slice of {@link primeSaveSeedStates} digesting about `maxBytes` bytes: 0 known, 1 more to do, 2 declined. */
    primeSaveSeedStatesSlice(maxParagraphs: number, maxInflatedBytes: number, maxBytes: number): number;
    /** What the last {@link primeSaveSeedStatesSlice} call charged against its `maxBytes`. */
    primeLastSliceCost(): number;
    /** Opens a display-only preview with a block limit and optional paragraph budget; null when refused. */
    openDocxPreview(bytes: Uint8Array, blocks: number, paragraphBudget?: number): string | null;
    /** The whole document state as one yrs v1 update. */
    encodeState(): Uint8Array;
    encodePeerMetadata?(): Uint8Array;
    /** Tracked changes in the document, leaving out the revisions in `excluding`. */
    revisionCount(excluding?: ReadonlySet<string>): number;
    /** The retained region layout pass without serializing its reply. */
    layoutDocumentWithRegionsRetained(input: string): void;
    /** The region pass after one edit, resident when that edit was a plain text edit. */
    layoutDocumentWithRegionsAfterEdit(input: string): void;
    /** The retained region layout's `headersFooters` JSON, when it has any. */
    retainedHeadersFootersJson(): string | undefined;
    /** @internal */
    save(source: Uint8Array, hostJson: string, host: Document | undefined, comments: Comment[], record: ResidentSaveRecord, stories?: readonly string[], yieldSave?: () => Promise<void>): Promise<ArrayBuffer>;
};
export declare function createResidentEngineSession(heapLimitBytes?: number, clientId?: number): Promise<ResidentEngineSession>;
export declare function createResidentSaveWarmupSession(): ResidentEngineSession;
export declare function readLegacyProposalRevisions(reader: ProposalGeometryReader, ids: readonly string[]): ProposalGeometryRevision[];
