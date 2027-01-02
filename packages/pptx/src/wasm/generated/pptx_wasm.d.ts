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
    addUndoBoundary(): void;
    adoptPeerIdentity(): void;
    /**
     * The position of a caret as text; later edits, undo and remote updates move it.
     */
    anchorCaret(story_id: string, index: number): string;
    /**
     * The first and the last unit of a range and the state it was made in, or `seen` for a range
     * that is anchored anew.
     */
    anchorRange(story_id: string, from: number, to: number, seen?: string | null): string[];
    /**
     * The units of a story by their ids, as client, clock and length of each run.
     */
    anchorUnits(story_id: string): Float64Array | undefined;
    /**
     * Applies a batch all-or-nothing: `{"ok":true,"baseVersion","version","applied","source",
     * "changedSlides","changedStories","receipts"}`.
     */
    applyEditsJson(request: string): string;
    /**
     * Applies a colleague's update and answers with the deck after it as a Hyperfly message.
     */
    applyUpdateMessage(update: Uint8Array): Uint8Array;
    canRedo(): boolean;
    canUndo(): boolean;
    /**
     * The deck as a change to the one this was asked for last.
     */
    changeMessage(): Uint8Array;
    clearUpdateObservation(): void;
    /**
     * Runs the command of a Hyperfly message and answers with its receipt as another.
     */
    commandMessage(message: Uint8Array, profiled?: boolean | null): Uint8Array;
    /**
     * The session-scoped version token of the committed deck state.
     */
    documentVersion(): string;
    drainUpdateEvent(): Uint8Array;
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
    listProposalsJson(): string;
    mediaBytes(part_path: string): Uint8Array;
    metafileSvg(part_path: string): Uint8Array | undefined;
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
    registerPeerFontsJson(fonts_json: string): void;
    rejectProposalJson(args: string): string;
    replayJson(envelope: string): string;
    /**
     * The offset of a position from `anchorCaret`, or nothing once its story is gone.
     */
    resolveCaret(story_id: string, position: string): number | undefined;
    /**
     * Where a range from `anchorRange` stands. Its ends meet where nothing of it is left. `within`
     * is the range between the two places it was made from, as they stand now.
     */
    resolveRange(story_id: string, first: string, last: string, seen: string, within?: Uint32Array | null): Uint32Array | undefined;
    /**
     * The offset of each of these units, and -1 for one that is gone.
     */
    resolveUnits(story_id: string, units: Float64Array, places: Float64Array): Float64Array;
    /**
     * Serializes the deck back to `.pptx` bytes, edits included.
     */
    saveBytes(): Uint8Array;
    searchTextJson(args: string): string;
    sessionMetadataMessage(): Uint8Array;
    setCollaborative(): void;
    setUndoCaptureMode(mode: string): void;
    /**
     * The deck with only this slide and without unsaved picture texts.
     */
    slideSnapshotMessage(slide_id: string): Uint8Array;
    /**
     * The deck as a Hyperfly message.
     */
    snapshotMessage(): Uint8Array;
    startUpdateObservation(): void;
    undoCaptureMode(): string;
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
     * `layoutSlideMessage` for an export: hit testing keeps the slide it had.
     */
    exportSlideMessage(document: PptxDocument, slide_index: number): Uint8Array;
    hitTestMessage(x: number, y: number): Uint8Array;
    hitTestSlideMessage(document: PptxDocument, id: string, x: number, y: number): Uint8Array;
    layoutProposalDiffSlideByIdJson(document: PptxDocument, id: string, slide_id: string): string;
    layoutProposalDiffSlideJson(document: PptxDocument, id: string, slide_index: number): string;
    layoutProposalSlideMessage(document: PptxDocument, id: string, slide_index: number): Uint8Array;
    layoutSlideMessage(document: PptxDocument, slide_index: number): Uint8Array;
    /**
     * The message of `layoutSlideMessage` with the times of its stages.
     */
    layoutSlideProfiledMessage(document: PptxDocument, slide_index: number): Uint8Array;
    constructor();
    previewShapeRectMessage(document: PptxDocument, request: ShapeRectPreviewRequest): Uint8Array;
    registerFallbackFont(family: string, bold: boolean, italic: boolean, bytes: Uint8Array): number;
    registerFont(family: string, bold: boolean, italic: boolean, bytes: Uint8Array): number;
    /**
     * Requested faces with optional script coverage buckets, before layout.
     */
    requestedFontFacesMessage(document: PptxDocument, slide_id?: string | null): Uint8Array;
    saveBytes(document: PptxDocument): Uint8Array;
    setActiveSlide(document: PptxDocument, id: string, key: string): boolean;
    /**
     * Enables browser metrics for uncovered characters. Off by default.
     */
    setBrowserCoverageFallback(enabled: boolean): void;
    /**
     * The pictures on the slide laid out last, by the names `mediaBytes` takes.
     */
    shownPictures(): string[];
    slideLayoutKey(document: PptxDocument, slide_index: number): string;
    snapshotWithLayoutKeysMessage(document: PptxDocument): Uint8Array;
}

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
    readonly __externref_drop_slice: (a: number, b: number) => void;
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
    readonly decodeFontFace: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number) => [number, number, number];
    readonly decodeTiffPng: (a: number, b: number) => [number, number, number, number];
    readonly exportPptxMarkdownJson: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number, number, number];
    readonly exportPptxStructuredJson: (a: number, b: number, c: number, d: number) => [number, number, number, number];
    readonly memory: WebAssembly.Memory;
    readonly parsePptxJson: (a: number, b: number) => [number, number, number, number];
    readonly parsePptxJsonWithoutMedia: (a: number, b: number) => [number, number, number, number];
    readonly pptxdocument_acceptProposalJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addUndoBoundary: (a: number) => void;
    readonly pptxdocument_adoptPeerIdentity: (a: number) => [number, number];
    readonly pptxdocument_anchorCaret: (a: number, b: number, c: number, d: number) => [number, number, number, number];
    readonly pptxdocument_anchorRange: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number, number, number];
    readonly pptxdocument_anchorUnits: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_applyEditsJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_applyUpdateMessage: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_applyUpdates: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly pptxdocument_canRedo: (a: number) => number;
    readonly pptxdocument_canUndo: (a: number) => number;
    readonly pptxdocument_changeMessage: (a: number) => [number, number, number, number];
    readonly pptxdocument_clearUpdateObservation: (a: number) => void;
    readonly pptxdocument_clientId: (a: number) => number;
    readonly pptxdocument_commandMessage: (a: number, b: number, c: number, d: number) => [number, number, number, number];
    readonly pptxdocument_documentVersion: (a: number) => [number, number];
    readonly pptxdocument_drainUpdateEvent: (a: number) => [number, number];
    readonly pptxdocument_encodeDiff: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_encodeStateAsUpdate: (a: number) => [number, number];
    readonly pptxdocument_encodeStateVector: (a: number) => [number, number];
    readonly pptxdocument_exportMarkdownJson: (a: number, b: number, c: number, d: number, e: number) => [number, number, number, number];
    readonly pptxdocument_exportStructuredJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_findTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_listProposalsJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_mediaBytes: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_metafileSvg: (a: number, b: number, c: number) => [number, number];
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
    readonly pptxdocument_registerPeerFontsJson: (a: number, b: number, c: number) => [number, number];
    readonly pptxdocument_rejectProposalJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_replayJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_resolveCaret: (a: number, b: number, c: number, d: number, e: number) => [number, number, number];
    readonly pptxdocument_resolveRange: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number, j: number, k: number) => [number, number, number, number];
    readonly pptxdocument_resolveUnits: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number];
    readonly pptxdocument_saveBytes: (a: number) => [number, number, number, number];
    readonly pptxdocument_searchTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_sessionMetadataMessage: (a: number) => [number, number, number, number];
    readonly pptxdocument_setCollaborative: (a: number) => [number, number];
    readonly pptxdocument_setUndoCaptureMode: (a: number, b: number, c: number) => [number, number];
    readonly pptxdocument_slideSnapshotMessage: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_snapshotMessage: (a: number) => [number, number, number, number];
    readonly pptxdocument_startUpdateObservation: (a: number) => [number, number];
    readonly pptxdocument_undoCaptureMode: (a: number) => [number, number];
    readonly pptxdocument_validateEditsJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_validateProposalJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_version: () => [number, number];
    readonly pptxrenderer_exportPdf: (a: number, b: number, c: number, d: number) => [number, number, number];
    readonly pptxrenderer_exportSlideMessage: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxrenderer_hitTestMessage: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxrenderer_hitTestSlideMessage: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number, number, number];
    readonly pptxrenderer_layoutProposalDiffSlideByIdJson: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number, number, number];
    readonly pptxrenderer_layoutProposalDiffSlideJson: (a: number, b: number, c: number, d: number, e: number) => [number, number, number, number];
    readonly pptxrenderer_layoutProposalSlideMessage: (a: number, b: number, c: number, d: number, e: number) => [number, number, number, number];
    readonly pptxrenderer_layoutSlideMessage: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxrenderer_layoutSlideProfiledMessage: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxrenderer_new: () => number;
    readonly pptxrenderer_previewShapeRectMessage: (a: number, b: number, c: any) => [number, number, number, number];
    readonly pptxrenderer_registerFallbackFont: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number, number];
    readonly pptxrenderer_registerFont: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number, number];
    readonly pptxrenderer_requestedFontFacesMessage: (a: number, b: number, c: number, d: number) => [number, number, number, number];
    readonly pptxrenderer_saveBytes: (a: number, b: number) => [number, number, number, number];
    readonly pptxrenderer_setActiveSlide: (a: number, b: number, c: number, d: number, e: number, f: number) => number;
    readonly pptxrenderer_setBrowserCoverageFallback: (a: number, b: number) => void;
    readonly pptxrenderer_shownPictures: (a: number) => [number, number];
    readonly pptxrenderer_slideLayoutKey: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxrenderer_snapshotWithLayoutKeysMessage: (a: number, b: number) => [number, number, number, number];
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
