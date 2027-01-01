/* tslint:disable */
/* eslint-disable */
export interface DecodedFontFace { font: Uint8Array; payload?: Uint8Array; }

export interface ShapeRectPreviewRequest {
    slideId: string;
    shapeId: string;
    x: number;
    y: number;
    width: number;
    height: number;
}


export class PptxDocument {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    acceptProposalJson(args: string): string;
    addCommentJson(args: string): string;
    addLineJson(args: string): string;
    addPictureJson(args: string): string;
    addShapeJson(args: string): string;
    addTableJson(args: string): string;
    addTextBoxJson(args: string): string;
    addTextBoxProfiledJson(args: string): string;
    addUndoBoundary(): void;
    adoptPeerIdentity(): void;
    /**
     * Anchors a caret offset so that later edits, undo and remote updates move it.
     */
    anchorCaretJson(args: string): string;
    /**
     * Applies a batch all-or-nothing: `{"ok":true,"baseVersion","version","applied","source",
     * "changedSlides","changedStories","receipts"}`.
     */
    applyEditsJson(request: string): string;
    applyUpdateJson(update: Uint8Array): string;
    bringShapeForwardJson(args: string): string;
    bringShapeToFrontJson(args: string): string;
    canRedo(): boolean;
    canUndo(): boolean;
    checkTableEditJson(args: string): void;
    clearUpdateObservation(): void;
    commentsJson(): string;
    deleteSlideJson(args: string): string;
    deleteTableColumnJson(args: string): string;
    deleteTableRowJson(args: string): string;
    deleteTextJson(args: string): string;
    deleteTextProfiledJson(args: string): string;
    /**
     * The session-scoped version token of the committed deck state.
     */
    documentVersion(): string;
    drainUpdateEvent(): Uint8Array;
    duplicateSlideJson(args: string): string;
    encodeDiff(remote_state_vector: Uint8Array): Uint8Array;
    encodeStateAsUpdate(): Uint8Array;
    encodeStateVector(): Uint8Array;
    /**
     * Markdown export of the committed deck with `maxBytes` applied to the Markdown text.
     * `{"ok":true,"version","content":{"markdown","anchors","diagnostics","truncated"}}`.
     */
    exportMarkdownJson(options: string, markdown_options?: string | null): string;
    /**
     * Structured export of the committed deck: `{"includeHiddenSlides"?,"includeHiddenShapes"?,
     * "includeNotes"?,"includeComments"?,"includeFormatting"?,"maxBlocks"?,"maxBytes"?}` ->
     * `{"ok":true,"version","content"}` or `{"ok":false,"version","failure"}`. Nothing changes.
     */
    exportStructuredJson(options: string): string;
    /**
     * `{"text","within"?,"limit"?}` -> `{"ok":true,"version","matches","truncated"}`.
     */
    findTextJson(request: string): string;
    formatTextJson(args: string): string;
    groupShapesJson(args: string): string;
    insertParagraphBreakJson(args: string): string;
    insertSlideJson(args: string): string;
    insertSlideProfiledJson(args: string): string;
    insertTableColumnJson(args: string): string;
    insertTableRowJson(args: string): string;
    insertTextJson(args: string): string;
    insertTextProfiledJson(args: string): string;
    listProposalsJson(): string;
    mediaBytes(part_path: string): Uint8Array;
    metafileSvg(part_path: string): Uint8Array | undefined;
    moveShapeJson(args: string): string;
    moveShapeProfiledJson(args: string): string;
    moveSlideJson(args: string): string;
    /**
     * `source` is the file the update was seeded from; when it matches the
     * recorded fingerprint the session keeps its part bytes and can save, and
     * failing to reattach it throws.
     * Any other bytes fall back to the bare update session, whose `saveBytes`
     * fails — joining a room must not depend on carrying the right file.
     */
    static openCollaborativeFromUpdate(update: Uint8Array, client_id: number, source?: Uint8Array | null): PptxDocument;
    /**
     * Opens a session that can exchange updates. It is not marked collaborative until
     * `setCollaborative` is called.
     */
    static openCollaborative(bytes: Uint8Array, client_id: number): PptxDocument;
    static openPeerDeckJson(source: Uint8Array, identity_json: string, initial_update?: Uint8Array | null): PptxDocument;
    static openReplayBaseline(source: Uint8Array, client_id?: number | null, initial_update?: Uint8Array | null): PptxDocument;
    peerHydrationJson(fonts_json: string): string;
    previewProposalJson(args: string): string;
    proposalSlideStripJson(id: string): string;
    proposeJson(args: string): string;
    readCommandContentJson(request: string): string;
    /**
     * `{"slideIds"?}` -> `{"ok":true,"version","slides","stories"}`.
     */
    readContentJson(request: string): string;
    redoJson(): string;
    redoReceiptJson(): string;
    registerPeerFontsJson(fonts_json: string): void;
    rejectProposalJson(args: string): string;
    removeCommentJson(args: string): string;
    removeShapeJson(args: string): string;
    replayJson(envelope: string): string;
    replyToCommentJson(args: string): string;
    resizeShapeJson(args: string): string;
    /**
     * The current offset of an anchor from `anchorCaretJson`, or `null` once its story is gone.
     */
    resolveCaretAnchorJson(args: string): string;
    /**
     * Serializes the deck back to `.pptx` bytes, edits included.
     */
    saveBytes(): Uint8Array;
    searchTextJson(args: string): string;
    sendShapeBackwardJson(args: string): string;
    sendShapeToBackJson(args: string): string;
    sessionMetadataJson(): string;
    setCollaborative(): void;
    setCommentFlavorJson(args: string): string;
    setCommentPositionJson(args: string): string;
    setCommentStatusJson(args: string): string;
    setParagraphAlignmentJson(args: string): string;
    setParagraphBulletJson(args: string): string;
    setShapeAdjustJson(args: string): string;
    setShapeFillJson(args: string): string;
    setShapeRectJson(args: string): string;
    setShapeRotationJson(args: string): string;
    setShapeStrokeJson(args: string): string;
    setSlideHiddenJson(args: string): string;
    setSlideLayoutJson(args: string): string;
    setSlideNotesJson(args: string): string;
    setSlideSizeJson(args: string): string;
    setSlideTransitionJson(args: string): string;
    setStoryParagraphsJson(args: string): string;
    setUndoCaptureMode(mode: string): void;
    snapshotJson(): string;
    startUpdateObservation(): void;
    storyFormattingJson(args: string): string;
    storyJson(args: string): string;
    undoCaptureMode(): string;
    undoJson(): string;
    /**
     * `undoJson` timed at its undo, snapshot and serialize boundaries, as
     * `{"receipt": ..., "profile": {"undoMs", "snapshotMs", "serializeMs"}}`.
     */
    undoProfiledJson(): string;
    undoReceiptJson(): string;
    ungroupShapesJson(args: string): string;
    /**
     * Runs every check of `applyEditsJson`, staging included, without changing anything:
     * `{"ok":true,"baseVersion","wouldApply","previews"}`.
     */
    validateEditsJson(request: string): string;
    validateProposalJson(args: string): string;
    static version(): string;
    readonly clientId: number;
}

export class PptxRenderer {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Writes the deck as vector PDF pages: `{ bytes, warnings }`.
     */
    exportPdf(document: PptxDocument, options_json: string): any;
    /**
     * `layoutSlideJson` for an export: hit testing keeps the slide it had.
     */
    exportSlideJson(document: PptxDocument, slide_index: number): string;
    hitTestJson(x: number, y: number): string;
    hitTestSlideJson(document: PptxDocument, id: string, x: number, y: number): string;
    layoutProposalDiffSlideByIdJson(document: PptxDocument, id: string, slide_id: string): string;
    layoutProposalDiffSlideJson(document: PptxDocument, id: string, slide_index: number): string;
    layoutProposalSlideJson(document: PptxDocument, id: string, slide_index: number): string;
    layoutSlideJson(document: PptxDocument, slide_index: number): string;
    /**
     * `layoutSlideJson` with its stages timed, returned as
     * `{"layout": ..., "profile": {"scopeMs", "layoutMs", "serializeMs"}}`.
     */
    layoutSlideProfiledJson(document: PptxDocument, slide_index: number): string;
    constructor();
    previewShapeRectJson(document: PptxDocument, request: ShapeRectPreviewRequest): string;
    registerFallbackFont(family: string, bold: boolean, italic: boolean, bytes: Uint8Array): number;
    registerFont(family: string, bold: boolean, italic: boolean, bytes: Uint8Array): number;
    /**
     * Requested faces with optional script coverage buckets, before layout.
     */
    requestedFontFacesJson(document: PptxDocument, slide_id?: string | null): string;
    saveBytes(document: PptxDocument): Uint8Array;
    setActiveSlide(document: PptxDocument, id: string, key: string): boolean;
    /**
     * Enables browser metrics for uncovered characters. Off by default.
     */
    setBrowserCoverageFallback(enabled: boolean): void;
    slideLayoutKey(document: PptxDocument, slide_index: number): string;
    snapshotWithLayoutKeysJson(document: PptxDocument): string;
}

export function compileSlideJson(slide_json: string): string;

/**
 * Decodes one font pack face (codec "zstd" or "woff2t+zstd") with this engine's linked decoder.
 * Returns owned bytes and an optional transformed payload. Non-zstd input passes through.
 * The default output limit is 64 MiB; woff2t decoding is always capped at 64 MiB.
 */
export function decodeFontFace(bytes: Uint8Array, codec: string, dict?: Uint8Array | null, maxOutput?: number | null): DecodedFontFace;

export function decodeTiffPng(data: Uint8Array): Uint8Array;

/**
 * Exports PPTX bytes as Markdown with snapshot anchors.
 */
export function exportPptxMarkdownJson(data: Uint8Array, options: string, markdown_options?: string | null): string;

/**
 * Structured export of PPTX bytes as a snapshot, with the options of
 * `PptxDocument.exportStructuredJson`: `{"ok":true,"content"}` or `{"ok":false,"failure"}`.
 * Bytes that are not a readable PPTX throw.
 */
export function exportPptxStructuredJson(data: Uint8Array, options: string): string;

export function parsePptxJson(data: Uint8Array): string;

export function parsePptxJsonWithoutMedia(data: Uint8Array): string;

/**
 * Renders schema-version-1 structured content as Markdown.
 */
export function renderPptxMarkdownJson(content: string, options: string): string;

export function rendererVersion(): string;

export type InitInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

export interface InitOutput {
    readonly __externref_table_alloc: () => number;
    readonly __externref_table_dealloc: (a: number) => void;
    readonly __wbg_pptxdocument_free: (a: number, b: number) => void;
    readonly __wbg_pptxrenderer_free: (a: number, b: number) => void;
    readonly __wbindgen_exn_store: (a: number) => void;
    readonly __wbindgen_externrefs: WebAssembly.Table;
    readonly __wbindgen_free: (a: number, b: number, c: number) => void;
    readonly __wbindgen_malloc: (a: number, b: number) => number;
    readonly __wbindgen_realloc: (a: number, b: number, c: number, d: number) => number;
    readonly __wbindgen_start: () => void;
    readonly compileSlideJson: (a: number, b: number) => [number, number, number, number];
    readonly decodeFontFace: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number) => [number, number, number];
    readonly decodeTiffPng: (a: number, b: number) => [number, number, number, number];
    readonly exportPptxMarkdownJson: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number, number, number];
    readonly exportPptxStructuredJson: (a: number, b: number, c: number, d: number) => [number, number, number, number];
    readonly memory: WebAssembly.Memory;
    readonly parsePptxJson: (a: number, b: number) => [number, number, number, number];
    readonly parsePptxJsonWithoutMedia: (a: number, b: number) => [number, number, number, number];
    readonly pptxdocument_acceptProposalJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addCommentJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addLineJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addPictureJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addShapeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addTableJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addTextBoxJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addTextBoxProfiledJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addUndoBoundary: (a: number) => void;
    readonly pptxdocument_adoptPeerIdentity: (a: number) => [number, number];
    readonly pptxdocument_anchorCaretJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_applyEditsJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_applyUpdateJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_applyUpdates: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly pptxdocument_bringShapeForwardJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_bringShapeToFrontJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_canRedo: (a: number) => number;
    readonly pptxdocument_canUndo: (a: number) => number;
    readonly pptxdocument_changeSnapshotJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_checkTableEditJson: (a: number, b: number, c: number) => [number, number];
    readonly pptxdocument_clearUpdateObservation: (a: number) => void;
    readonly pptxdocument_clientId: (a: number) => number;
    readonly pptxdocument_commentsJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_deleteSlideJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_deleteTableColumnJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_deleteTableRowJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_deleteTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_deleteTextProfiledJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_documentVersion: (a: number) => [number, number];
    readonly pptxdocument_drainUpdateEvent: (a: number) => [number, number];
    readonly pptxdocument_duplicateSlideJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_encodeDiff: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_encodeStateAsUpdate: (a: number) => [number, number];
    readonly pptxdocument_encodeStateVector: (a: number) => [number, number];
    readonly pptxdocument_exportMarkdownJson: (a: number, b: number, c: number, d: number, e: number) => [number, number, number, number];
    readonly pptxdocument_exportStructuredJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_findTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_formatTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_groupShapesJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_insertParagraphBreakJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_insertSlideJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_insertSlideProfiledJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_insertTableColumnJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_insertTableRowJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_insertTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_insertTextProfiledJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_listProposalsJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_mediaBytes: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_metafileSvg: (a: number, b: number, c: number) => [number, number];
    readonly pptxdocument_moveShapeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_moveShapeProfiledJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_moveSlideJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_openCollaborative: (a: number, b: number, c: number) => [number, number, number];
    readonly pptxdocument_openCollaborativeFromUpdate: (a: number, b: number, c: number, d: number, e: number) => [number, number, number];
    readonly pptxdocument_openPeerDeckJson: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number, number];
    readonly pptxdocument_openReplayBaseline: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number, number];
    readonly pptxdocument_peerHydrationJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_previewProposalJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_proposalSlideStripJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_proposeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_readCommandContentJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_readContentJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_redoJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_redoReceiptJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_registerPeerFontsJson: (a: number, b: number, c: number) => [number, number];
    readonly pptxdocument_rejectProposalJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_removeCommentJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_removeShapeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_replayJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_replyToCommentJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_resizeShapeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_resolveCaretAnchorJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_saveBytes: (a: number) => [number, number, number, number];
    readonly pptxdocument_searchTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_sendShapeBackwardJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_sendShapeToBackJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_sessionMetadataJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_setCollaborative: (a: number) => [number, number];
    readonly pptxdocument_setCommentFlavorJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setCommentPositionJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setCommentStatusJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setParagraphAlignmentJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setParagraphBulletJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setShapeAdjustJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setShapeFillJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setShapeRectJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setShapeRotationJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setShapeStrokeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setSlideHiddenJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setSlideLayoutJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setSlideNotesJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setSlideSizeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setSlideTransitionJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setStoryParagraphsJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setUndoCaptureMode: (a: number, b: number, c: number) => [number, number];
    readonly pptxdocument_snapshotJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_startUpdateObservation: (a: number) => [number, number];
    readonly pptxdocument_storyFormattingJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_storyJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_undoCaptureMode: (a: number) => [number, number];
    readonly pptxdocument_undoJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_undoProfiledJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_undoReceiptJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_ungroupShapesJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_validateEditsJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_validateProposalJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_version: () => [number, number];
    readonly pptxrenderer_exportPdf: (a: number, b: number, c: number, d: number) => [number, number, number];
    readonly pptxrenderer_exportSlideJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxrenderer_hitTestJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxrenderer_hitTestSlideJson: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number, number, number];
    readonly pptxrenderer_layoutProposalDiffSlideByIdJson: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number, number, number];
    readonly pptxrenderer_layoutProposalDiffSlideJson: (a: number, b: number, c: number, d: number, e: number) => [number, number, number, number];
    readonly pptxrenderer_layoutProposalSlideJson: (a: number, b: number, c: number, d: number, e: number) => [number, number, number, number];
    readonly pptxrenderer_layoutSlideJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxrenderer_layoutSlideProfiledJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxrenderer_new: () => number;
    readonly pptxrenderer_previewShapeRectJson: (a: number, b: number, c: any) => [number, number, number, number];
    readonly pptxrenderer_registerFallbackFont: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number, number];
    readonly pptxrenderer_registerFont: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number, number];
    readonly pptxrenderer_requestedFontFacesJson: (a: number, b: number, c: number, d: number) => [number, number, number, number];
    readonly pptxrenderer_saveBytes: (a: number, b: number) => [number, number, number, number];
    readonly pptxrenderer_setActiveSlide: (a: number, b: number, c: number, d: number, e: number, f: number) => number;
    readonly pptxrenderer_setBrowserCoverageFallback: (a: number, b: number) => void;
    readonly pptxrenderer_slideLayoutKey: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxrenderer_snapshotWithLayoutKeysJson: (a: number, b: number) => [number, number, number, number];
    readonly renderPptxMarkdownJson: (a: number, b: number, c: number, d: number) => [number, number, number, number];
    readonly rendererVersion: () => [number, number];
}

export type SyncInitInput = BufferSource | WebAssembly.Module;

/**
 * Instantiates the given `module`, which can either be bytes or
 * a precompiled `WebAssembly.Module`.
 *
 * @param {{ module: SyncInitInput }} module - Passing `SyncInitInput` directly is deprecated.
 *
 * @returns {InitOutput}
 */
export function initSync(module: { module: SyncInitInput } | SyncInitInput): InitOutput;

/**
 * If `module_or_path` is {RequestInfo} or {URL}, makes a request and
 * for everything else, calls `WebAssembly.instantiate` directly.
 *
 * @param {{ module_or_path: InitInput | Promise<InitInput> }} module_or_path - Passing `InitInput` directly is deprecated.
 *
 * @returns {Promise<InitOutput>}
 */
export default function __wbg_init (module_or_path?: { module_or_path: InitInput | Promise<InitInput> } | InitInput | Promise<InitInput>): Promise<InitOutput>;
