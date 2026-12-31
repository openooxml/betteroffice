// @betteroffice/vsdx "." public API surface
// Regenerate: bun scripts/api-surface.ts --write vsdx
// ---- collaboration/index.d.ts ----
export { CollaborationProvider } from './provider';
export { CollaborationError, type CollaborationUser, type CollaborationErrorCode, type CollaborationErrorListener, type CollaborationProviderOptions, type CollaborationReplica, type CollaborationStatus, type CollaborationStatusChange, type CollaborationStatusListener, type CollaborationTransport, type CollaborationTransportEvent, type CollaborationUpdateOrigin, type VsdxPresence, type VsdxPresenceCursor, type VsdxPresenceListener, type VsdxPresencePeer, type VsdxPresenceState, type VsdxPresenceUser, } from './types';
export { PRESENCE_LABEL_DURATION_MS, presenceColorForClientId } from './presence';

// ---- collaboration/presence.d.ts ----
import type { VsdxPresenceCursor, VsdxPresencePeer, VsdxPresenceState, VsdxPresenceUser } from './types';
export declare const PRESENCE_CURSOR_INTERVAL_MS = 80;
export declare const PRESENCE_HEARTBEAT_MS = 20000;
export declare const PRESENCE_EXPIRY_MS = 45000;
export declare const PRESENCE_CLOCK_RETENTION_MS: number;
export declare const PRESENCE_LABEL_DURATION_MS = 3000;
export declare const MAX_AWARENESS_STRING_LENGTH = 1024;
/** Full stores evict the least recently accepted client id first. */
export declare const MAX_TRACKED_PRESENCE_IDS = 4096;
export declare const PRESENCE_COLORS: readonly ["#B3261E", "#7B1FA2", "#3949AB", "#00796B", "#2E7D32", "#A84400", "#C2185B", "#00695C"];
export interface AwarenessUpdateEntry {
    clientId: number;
    clock: number;
    state: VsdxPresenceState | null;
}
export interface PresencePeersOptions {
    maxTrackedIds?: number;
}
export declare function presenceColorForClientId(clientId: number): string;
export declare function sanitizePresenceColor(clientId: number, color: unknown): string;
export declare function presenceUser(clientId: number, user?: {
    name: string;
    color?: string;
}): VsdxPresenceUser;
export declare function samePresenceCursor(left: VsdxPresenceCursor | null, right: VsdxPresenceCursor | null): boolean;
export declare class PresencePeers {
    private readonly localClientId;
    private readonly states;
    private readonly clocks;
    private readonly maxTrackedIds;
    constructor(localClientId: number, options?: PresencePeersOptions);
    get peers(): readonly VsdxPresencePeer[];
    get trackedIdCount(): number;
    get nextExpiryAt(): number | undefined;
    apply(entries: readonly AwarenessUpdateEntry[], now: number): boolean;
    expire(now: number, maxAge?: number): boolean;
    clear(): boolean;
    private evictOldest;
}

// ---- collaboration/provider.d.ts ----
import { type CollaborationErrorListener, type CollaborationProviderOptions, type CollaborationReplica, type CollaborationStatus, type CollaborationStatusChange, type CollaborationStatusListener, type CollaborationTransport, type VsdxPresenceCursor, type VsdxPresenceListener, type VsdxPresencePeer } from './types';
import type { AsyncDiagramSession } from '../session/protocol';
type AsyncReplica = Pick<AsyncDiagramSession, 'clientId' | 'encodeStateVector' | 'encodeStateAsUpdate' | 'encodeDiff' | 'onUpdate' | 'onResync' | 'failure' | 'onFailure'> & {
    applyUpdate(update: Uint8Array): Promise<unknown>;
};
export declare function createAsyncCollaborationProvider(replica: AsyncReplica, transport: CollaborationTransport, options?: CollaborationProviderOptions): CollaborationProvider;
export declare class CollaborationProvider {
    private readonly replica;
    private readonly asyncReplica?;
    private readonly transport;
    private readonly maxFrameBytes;
    private readonly maxMessagesPerFrame;
    private readonly maxPendingBytes;
    private readonly localClientId;
    private readonly localUser;
    private readonly remotePresence;
    private readonly statusListeners;
    private readonly errorListeners;
    private readonly presenceListeners;
    private readonly pendingFrames;
    private unsubscribeReplica;
    private unsubscribeResync;
    private unsubscribeFailure?;
    private unsubscribeTransport;
    private hasTransportSubscription;
    private connectionStatus;
    private isSynced;
    private connectionEnded;
    private statusRevision;
    private wantsConnection;
    private isOpen;
    private isDestroyed;
    private epoch;
    private connectAttempt;
    private nextListenerId;
    private queuedBytes;
    private isFlushing;
    private localClock;
    private reportedClockExhaustion;
    private localCursor;
    private lastAwarenessSentAt;
    private cursorTimer;
    private heartbeatTimer;
    private expiryTimer;
    private readonly replicaQueue;
    private replicaQueueBytes;
    private replicaGeneration;
    private replicaRunning;
    private handshakeComplete;
    private pendingHandshakeFrame?;
    constructor(replica: CollaborationReplica, transport: CollaborationTransport, options?: CollaborationProviderOptions);
    get status(): CollaborationStatus;
    get synced(): boolean;
    get ended(): CollaborationStatusChange['ended'];
    get pendingBytes(): number;
    get peers(): readonly VsdxPresencePeer[];
    setCursor(cursor: VsdxPresenceCursor | null): void;
    connect(): void;
    disconnect(): void;
    destroy(): void;
    onStatus(listener: CollaborationStatusListener): () => void;
    onError(listener: CollaborationErrorListener): () => void;
    onPresence(listener: VsdxPresenceListener): () => void;
    private isCurrent;
    private invalidateReplicaTurns;
    private queueReplicaTurn;
    private drainReplicaTurns;
    private failConnection;
    private takeTransportSubscription;
    private cleanupTransport;
    private handleTransportEvent;
    private handleOpen;
    private handleAsyncOpen;
    private handleAsyncMessage;
    private handleMessage;
    private respondToSyncStep1;
    private applyRemoteUpdate;
    private forwardLocalUpdate;
    private resyncReplica;
    private scheduleCursorBroadcast;
    private broadcastLocalPresence;
    private sendLeaveFrameBestEffort;
    private startPresenceTimers;
    private stopPresenceTimers;
    private schedulePresenceExpiry;
    private clearRemotePresence;
    private emitPresence;
    private sendFrame;
    private queueFrame;
    private flushPending;
    private clearPending;
    private setStatus;
    private report;
}
export {};

// ---- collaboration/types.d.ts ----
export type CollaborationUpdateOrigin = 'local' | 'remote';
export interface CollaborationReplica {
    readonly clientId: number;
    encodeStateVector(): Uint8Array;
    encodeStateAsUpdate(remoteStateVector?: Uint8Array): Uint8Array;
    applyUpdate(update: Uint8Array): unknown;
    onUpdate(listener: (update: Uint8Array, origin: CollaborationUpdateOrigin) => void): () => void;
    onResync?(listener: () => void): () => void;
}
export type CollaborationTransportEvent = {
    type: 'open';
} | {
    type: 'message';
    data: Uint8Array;
} | {
    type: 'close';
    reason?: string;
} | {
    type: 'error';
    error: unknown;
} | {
    type: 'drain';
};
export interface CollaborationTransport {
    /** Starts one connection attempt; transports may also reopen while still subscribed. */
    connect(): void | Promise<void>;
    disconnect(): void | Promise<void>;
    /** Returns true only when the owned frame was accepted; false requires a later drain event. */
    send(data: Uint8Array): boolean;
    onEvent(listener: (event: CollaborationTransportEvent) => void): () => void;
}
export type CollaborationStatus = 'disconnected' | 'connecting' | 'connected' | 'destroyed';
export interface CollaborationStatusChange {
    status: CollaborationStatus;
    synced: boolean;
    /** When sharing ends, call `connect()` for `retry` or reload the page for `reload`. */
    ended?: 'retry' | 'reload';
}
export type CollaborationErrorCode = 'backpressure' | 'protocol' | 'replica' | 'transport';
export declare class CollaborationError extends Error {
    readonly code: CollaborationErrorCode;
    readonly cause: unknown;
    constructor(code: CollaborationErrorCode, message: string, cause?: unknown);
}
export interface CollaborationProviderOptions {
    maxFrameBytes?: number;
    maxMessagesPerFrame?: number;
    maxPendingBytes?: number;
    user?: CollaborationUser;
}
export type CollaborationStatusListener = (change: CollaborationStatusChange) => void;
export type CollaborationErrorListener = (error: CollaborationError) => void;
export interface CollaborationUser {
    name: string;
    color?: string;
}
export interface VsdxPresenceUser {
    name: string;
    color: string;
}
export interface VsdxPresenceCursor {
    pageId: string;
    shapeId?: string;
}
export interface VsdxPresenceState {
    clientId: number;
    clock: number;
    user: VsdxPresenceUser;
    cursor: VsdxPresenceCursor | null;
}
export interface VsdxPresencePeer {
    state: VsdxPresenceState;
    lastSeen: number;
    cursorMovedAt: number;
}
export type VsdxPresenceListener = (peers: readonly VsdxPresencePeer[]) => void;
export interface VsdxPresence {
    readonly peers: readonly VsdxPresencePeer[];
    setCursor(cursor: VsdxPresenceCursor | null): void;
    onPresence(listener: VsdxPresenceListener): () => void;
}

// ---- index.d.ts ----
export { canvasPointToModel, effectiveDprForSurface, modelPointToCanvas, paintPage, sizeCanvasForPage } from './render/canvas';
export { MAX_CANVAS_AREA, MAX_CANVAS_DIMENSION } from './render/canvas';
export type { CanvasImageResolver, ModelPoint, PageCanvasLike, PaintPageOptions } from './render/canvas';
export { formatOptions, isShapeDataValueEditable, quoteShapeDataValue, shapeDataRows, shapeDataTypeFromValue, shapeDataValueFormula, unquoteFormula, visibleShapeDataRows } from './shapeData';
export type { ShapeDataRow, ShapeDataType } from './shapeData';
export { CollaborationError, CollaborationProvider } from './collaboration';
export type { CollaborationErrorCode, CollaborationErrorListener, CollaborationProviderOptions, CollaborationReplica, CollaborationStatus, CollaborationStatusChange, CollaborationStatusListener, CollaborationTransport, CollaborationTransportEvent, CollaborationUser, VsdxPresence, VsdxPresenceCursor, VsdxPresenceListener, VsdxPresencePeer, VsdxPresenceState, VsdxPresenceUser } from './collaboration';
export { PRESENCE_LABEL_DURATION_MS, presenceColorForClientId } from './collaboration';
export { PngExportError } from '../../../shared/office-session/pngExportError';
export type { PngExportCode } from '../../../shared/office-session/pngExportError';
export { initWasm, decodeFontFace, isWasmAvailable, openDiagram, wasmVersion } from './wasm/loader';
export type { CellFormulaWrite, CollaborationResync, DiagramHandle, OpenDiagramOptions, RenderPngOptions, ShapeDelete, ShapeMove, WasmInitInput } from './wasm/loader';
export type * from './types';

// ---- render/canvas.d.ts ----
import type { Affine, PageDisplayList, TextRun } from '../types';
export type CanvasImageResolver = (assetId: string) => CanvasImageSource | Promise<CanvasImageSource | null> | null;
export interface PaintPageOptions {
    resolveImage?: CanvasImageResolver;
    signal?: AbortSignal;
    outlineMissingImages?: boolean;
    textFace?: (run: TextRun) => TextFace | undefined;
}
/** The face an export paints a run with: its installed family and its underline metrics in ems. */
export interface TextFace {
    family: string;
    underlinePosition: number;
    underlineThickness: number;
}
export interface PageCanvasLike {
    width: number;
    height: number;
    style: {
        width: string;
        height: string;
    };
}
export declare function sizeCanvasForPage(canvas: PageCanvasLike, list: Pick<PageDisplayList, 'width' | 'height'>, dpr: number, scale?: number): number;
/** Conservative backing-store side limit. */
export declare const MAX_CANVAS_DIMENSION = 8192;
/** 128 MiB RGBA budget per canvas. */
export declare const MAX_CANVAS_AREA: number;
/** Clamp DPR to the backing-store budgets. */
export declare function effectiveDprForSurface(cssWidth: number, cssHeight: number, dpr: number): number;
export interface ModelPoint {
    x: number;
    y: number;
}
export declare function canvasPointToModel(paintTransform: Affine, x: number, y: number, scale?: number): ModelPoint;
export declare function modelPointToCanvas(paintTransform: Affine, x: number, y: number, scale?: number): ModelPoint;
export declare function paintPage(ctx: CanvasRenderingContext2D, list: PageDisplayList, dpr?: number, scale?: number, options?: PaintPageOptions): Promise<void>;
/** The canvas font string a text run paints with. */
export declare function canvasFontFor(run: Pick<TextRun, 'family' | 'bold' | 'italic'>, sizePx: number): string;

// ---- session/protocol.d.ts ----
import type { Promisified, SessionFailure } from '../../../../shared/office-session/types';
import type { CollaborationUpdateOrigin } from '../types';
import type { CollaborationResync, DiagramHandle, OpenDiagramOptions } from '../wasm/loader';
type Subscriptions = Pick<DiagramHandle, 'onUpdate' | 'onResync' | 'dispose'>;
type DiagramMethods = Omit<DiagramHandle, keyof Subscriptions | 'clientId'>;
export type AsyncDiagramSession = Promisified<DiagramMethods> & Subscriptions & {
    readonly clientId: number;
    readonly failure: SessionFailure | undefined;
    onFailure(listener: (failure: SessionFailure) => void): () => void;
};
export interface DiagramMirror {
    readonly canUndo: boolean;
    readonly canRedo: boolean;
}
export type DiagramWorkerMethods = Omit<DiagramMethods, 'renderPng'> & {
    open(bytes: Uint8Array, options: OpenDiagramOptions): DiagramMirror & {
        clientId: number;
    };
    subscribe(event: 'update' | 'resync'): void;
    unsubscribe(event: 'update' | 'resync'): void;
    renderPng(target: Parameters<DiagramHandle['renderPng']>[0], scale?: number, abort?: MessagePort): Uint8Array;
};
export type DiagramEvents = {
    changed: DiagramMirror;
    update: {
        update: Uint8Array;
        origin: CollaborationUpdateOrigin;
    };
    resync: CollaborationResync;
};
export declare const diagramOperations: {
    readonly snapshot: "read";
    readonly masters: "read";
    readonly registerFont: "read";
    readonly layoutPage: "read";
    readonly exportPdf: "read";
    readonly exportSvg: "read";
    readonly pageLayers: "read";
    readonly validate: "read";
    readonly validatePage: "read";
    readonly setLayerVisible: "read";
    readonly clearLayerVisibility: "read";
    readonly hitTest: "read";
    readonly mediaBytes: "read";
    readonly setCellFormula: "change";
    readonly probeCellWrites: "read";
    readonly setCellFormulas: "change";
    readonly setShapeData: "change";
    readonly setControlHandle: "change";
    readonly moveShape: "change";
    readonly moveShapes: "change";
    readonly setShapeBounds: "change";
    readonly resizeLocPin: "read";
    readonly resizeShape: "change";
    readonly deleteShapes: "change";
    readonly reorderShape: "change";
    readonly reorderPage: "change";
    readonly addShape: "change";
    readonly addShapeWithText: "change";
    readonly addShapeTree: "change";
    readonly subtreeGlue: "read";
    readonly addConnector: "change";
    readonly addFreeConnector: "change";
    readonly addConnectedShape: "change";
    readonly setConnectorRoute: "change";
    readonly deleteShape: "change";
    readonly shapeText: "read";
    readonly setShapeText: "change";
    readonly save: "read";
    readonly canUndo: "read";
    readonly canRedo: "read";
    readonly undo: "change";
    readonly redo: "change";
    readonly encodeStateVector: "read";
    readonly encodeStateAsUpdate: "read";
    readonly encodeDiff: "read";
    readonly applyUpdate: "change";
};
export declare const diagramOperationNames: Array<keyof typeof diagramOperations>;
export {};

// ---- shapeData.d.ts ----
import type { ShapeSnapshot } from './types';
export type ShapeDataType = 'string' | 'fixed-list' | 'number' | 'boolean' | 'variable-list' | 'date' | 'duration' | 'currency';
export interface ShapeDataRow {
    rowName: string | null;
    rowIndex: number | null;
    sectionIndex?: number;
    label: string;
    prompt: string | null;
    type: ShapeDataType;
    format: string | null;
    formula: string | null;
    value: string | null;
    displayValue: string;
    sortKey: string | null;
    invisible: boolean;
    ask: boolean;
}
export declare function shapeDataTypeFromValue(value: string | null | undefined): ShapeDataType;
export declare function unquoteFormula(formula: string | null | undefined): string | null;
export declare function quoteShapeDataValue(text: string): string;
/** True when the panel can encode this row's value without changing its meaning. */
export declare function isShapeDataValueEditable(row: Pick<ShapeDataRow, 'type' | 'formula'>): boolean;
export declare function formatOptions(format: string | null | undefined): string[];
export declare function shapeDataValueFormula(type: ShapeDataType, input: string): string;
export declare function shapeDataRows(shape: ShapeSnapshot | null | undefined): ShapeDataRow[];
export declare function visibleShapeDataRows(shape: ShapeSnapshot | null | undefined): ShapeDataRow[];

// ---- shared/office-session/fontDecoder.d.ts ----
export type FontDecoder = (bytes: ArrayBuffer | Uint8Array, options: {
    codec: string;
    dict?: ArrayBuffer | Uint8Array;
    maxOutput?: number;
}) => Promise<{
    font: ArrayBuffer;
    payload?: ArrayBuffer;
}>;
export type FontDecodeResult = Awaited<ReturnType<FontDecoder>>;
export type FontDecoderMethods = {
    decodeFontFace(bytes: ArrayBuffer, options: Parameters<FontDecoder>[1], wasm?: ArrayBuffer | WebAssembly.Module): FontDecodeResult;
};
export declare function rpcFontDecoder(call: (bytes: ArrayBuffer, options: Parameters<FontDecoder>[1], transfer: Transferable[]) => Promise<FontDecodeResult>): FontDecoder;
export declare function fontBytes(bytes: ArrayBuffer | Uint8Array): Uint8Array<ArrayBuffer>;
export declare function copyDecodedFace(face: {
    font: Uint8Array;
    payload?: Uint8Array;
}): FontDecodeResult;

// ---- shared/office-session/pngExportError.d.ts ----
export type PngExportCode = 'canvas-unavailable' | 'canvas-too-large' | 'font-unavailable' | 'picture-unavailable';
export declare class PngExportError extends Error {
    readonly code: PngExportCode;
    constructor(code: PngExportCode, message: string);
}
/** Why a picture was left as a placeholder. */
export type PngPictureUnavailableReason = 'missing' | 'unsupported' | 'decode-failed' | 'metafile' | 'too-large' | 'budget';
/** A picture a PNG export drew as a placeholder. `limit` and `actual` say by how much a size or budget limit was passed. */
export interface PngUnavailablePicture {
    /** The engine's reference for the picture; empty for one whose relationship has no part, which has nothing to name it by. */
    id: string;
    reason: PngPictureUnavailableReason;
    limit?: number;
    actual?: number;
    unit?: 'pixels' | 'bytes' | 'work';
}
/**
 * The kinds of effect a PNG export can leave off a page:
 * - `text.outline`: a run's classic hollow outline.
 * - `text.emphasisMark`: the dots, commas or circles marking emphasised characters.
 * - `text.effect`: a legacy animated text effect such as a blinking background.
 * - `text.modernEffects`: a run's glow, shadow, reflection, fill or outline text effects.
 * - `text.shadow`: a run's classic shadow, emboss or engrave.
 * - `text.leaderGlyphs`: the dots or dashes a tab leader repeats.
 * - `shape.effects`: a shape's effects, such as a soft edge or a second shadow.
 * - `image.filter`: a picture's colour filter, such as a watermark washout.
 * - `image.effects`: a picture's colour or blur effects.
 *
 * A page reports a kind when it carries at least one drawing primitive with an
 * effect of that kind that the engine does not draw on its normal path. A
 * picture whose bytes cannot be loaded or decoded reports `picture-unavailable`
 * and nothing else. Kinds come in the order listed here.
 *
 * The report describes each engine's normal path, not the pixels of one page.
 * A degenerate primitive that carries an effect, such as an empty crop, a run
 * of spaces or a leader with no advance, still reports it.
 */
export declare const PNG_SKIPPED_EFFECT_KINDS: readonly ["text.outline", "text.emphasisMark", "text.effect", "text.modernEffects", "text.shadow", "text.leaderGlyphs", "shape.effects", "image.filter", "image.effects"];
export type PngSkippedEffectKind = (typeof PNG_SKIPPED_EFFECT_KINDS)[number];
/** Pictures a PNG export drew as a placeholder. */
export interface PngPictureUnavailableDiagnostic {
    code: 'picture-unavailable';
    pictures: PngUnavailablePicture[];
}
/**
 * Effects a PNG export left off a page, sent at most once per page and only
 * when `effects` is not empty. `page` is zero-based, as the export target is.
 * `effects` names each kind once, in {@link PNG_SKIPPED_EFFECT_KINDS} order.
 */
export interface PngEffectsSkippedDiagnostic {
    code: 'effects-skipped';
    page: number;
    effects: PngSkippedEffectKind[];
}
/** A problem a PNG export worked around: the page still exports. */
export type PngDiagnostic = PngPictureUnavailableDiagnostic | PngEffectsSkippedDiagnostic;

// ---- shared/office-session/protocol.d.ts ----
import type { SessionFailureCode } from './types';
export type ClientMessage = {
    protocol: 1;
    kind: 'wasm-compile';
    /** The client is fetching the engine and will send it: wait for it instead of fetching. */
    pending?: true;
    /** The engine's response body, fetched by the client; the worker compiles it as it streams. */
    stream?: ReadableStream<Uint8Array>;
    /** The engine's bytes, where the stream could not be transferred; the worker compiles them. */
    bytes?: ArrayBuffer;
} | {
    protocol: 1;
    kind: 'call';
    id: number;
    method: string;
    args: unknown[];
} | {
    protocol: 1;
    kind: 'dispose';
};
export interface ReplyError {
    name: string;
    message: string;
    code?: string;
    refusal?: unknown;
}
export type HostMessage = 
/** The worker waits for the engine body the client announced as pending; old workers never send it. */
{
    protocol: 1;
    kind: 'wasm-accept';
} | {
    protocol: 1;
    kind: 'wasm-module';
    url: string;
    module: WebAssembly.Module;
    hydration?: string;
    version?: string;
    sequence?: number;
} | {
    protocol: 1;
    kind: 'reply';
    id: number;
    ok: true;
    value: unknown;
} | {
    protocol: 1;
    kind: 'reply';
    id: number;
    ok: false;
    error: ReplyError;
} | {
    protocol: 1;
    kind: 'event';
    name: string;
    payload: unknown;
} | {
    protocol: 1;
    kind: 'progress';
    id: number;
} | {
    protocol: 1;
    kind: 'failure';
    code: SessionFailureCode;
    message: string;
    diagnostics?: string;
};
declare const TRANSFER: unique symbol;
declare const DEFERRED: unique symbol;
export interface DeferredReply<T> {
    readonly [DEFERRED]: true;
    readonly promise: Promise<T | TransferResult<T>>;
}
/** Releases the foreground lane while a reply is pending. */
export declare function deferReply<T>(promise: Promise<T | TransferResult<T>>): DeferredReply<T>;
export declare function isDeferredReply(value: unknown): value is DeferredReply<unknown>;
export interface TransferResult<T> {
    readonly [TRANSFER]: true;
    readonly value: T;
    readonly transfer: Transferable[];
}
/** Transfers ownership of a handler result when replying. */
export declare function transferable<T>(value: T, transfer: Transferable[]): TransferResult<T>;
export declare function isTransferResult(value: unknown): value is TransferResult<unknown>;
/** `Object.hasOwn` for ES2020 targets. */
export declare function hasOwn(value: object, key: PropertyKey): boolean;
export declare function isClientMessage(value: unknown): value is ClientMessage;
export declare function isHostMessage(value: unknown): value is HostMessage;
export {};

// ---- shared/office-session/scheduler.d.ts ----
export type SchedulerLane = 'input' | 'collab' | 'interactive' | 'background';
declare const FOREGROUND_LANES: readonly ["input", "collab", "interactive"];
type ForegroundLane = (typeof FOREGROUND_LANES)[number];
export declare const INPUT_SLICE_MS = 8;
export declare const IDLE_SLICE_MS = 24;
export declare const INPUT_ACTIVE_MS = 1000;
export interface SchedulerMessage {
    lane: ForegroundLane;
    run(): Promise<void> | void;
    userInput?: boolean;
    holdsIdleTasks?: boolean;
    reorderable?: boolean;
    mutates?: boolean;
    reframes?: boolean;
    key?: string;
    replaceableBy?: string;
    supersede?(): void;
}
export type TaskStep = 'done' | 'yield';
export interface SchedulerTask {
    kind: string;
    version: number;
    generation: number;
    run(budgetMs: number): Promise<TaskStep> | TaskStep;
    idleAfterInputMs?: number;
    onStale?(): 'cancel' | 'continue';
    cancel?(): void;
    fail?(error: unknown): void;
}
export interface PureTask<Input = unknown, Result = unknown> {
    kind: string;
    version: number;
    generation: number;
    input: Input;
    transfer?: Transferable[];
    compute(input: Input): Result;
    install(result: Result): Promise<void> | void;
    cancel?(reason?: unknown): void;
}
export interface TaskExecutor {
    run<Input, Result>(job: {
        kind: string;
        input: Input;
        transfer?: Transferable[];
    }): Promise<Result>;
}
export interface SchedulerHost {
    now(): number;
    turn(callback: () => void): void;
    timer(callback: () => void, ms: number): () => void;
    executor?: TaskExecutor;
    failed?(error: unknown): void;
}
export interface ResidentScheduler {
    submit(message: SchedulerMessage): void;
    schedule(task: SchedulerTask): void;
    dispatch<Input, Result>(task: PureTask<Input, Result>): void;
    budget(): number;
    readonly version: number;
    readonly generation: number;
    bump(changes: {
        version?: boolean;
        generation?: boolean;
    }): void;
    pending(): {
        foreground: number;
        background: number;
    };
}
export declare function createResidentScheduler(host: SchedulerHost): ResidentScheduler;
export {};

// ---- shared/office-session/types.d.ts ----
import type { DeferredReply, TransferResult } from './protocol';
import type { ResidentScheduler } from './scheduler';
export declare const SESSION_SUPERSEDED = "SessionSuperseded";
export type SessionScheduler = Pick<ResidentScheduler, 'schedule' | 'dispatch' | 'bump' | 'budget' | 'pending' | 'version' | 'generation'>;
/** Format-owned, structured-cloneable methods. */
export type SessionMethods = Record<string, (...args: any[]) => unknown>;
export type Promisified<M extends SessionMethods> = {
    [K in keyof M]: (...args: Parameters<M[K]>) => Promise<Awaited<ReturnType<M[K]>>>;
};
export type MethodHandlers<M extends SessionMethods, C> = {
    [K in keyof M]: (context: C, ...args: Parameters<M[K]>) => Awaited<ReturnType<M[K]>> | TransferResult<Awaited<ReturnType<M[K]>>> | DeferredReply<Awaited<ReturnType<M[K]>>> | Promise<Awaited<ReturnType<M[K]>> | TransferResult<Awaited<ReturnType<M[K]>>> | DeferredReply<Awaited<ReturnType<M[K]>>>>;
};
export interface MethodPolicy {
    lane: 'input' | 'collab' | 'interactive';
    mutates?: boolean;
    reframes?: boolean;
    reorderable?: boolean;
    key?: string;
    replaceableBy?: string;
    userInput?: boolean;
    holdsIdleTasks?: boolean;
}
export type MethodPolicies<M extends SessionMethods> = {
    [K in keyof M]: MethodPolicy | ((...args: Parameters<M[K]>) => MethodPolicy);
};
export type SessionEvents = Record<string, unknown>;
export interface SessionState {
    format: string;
    stage: 'preview' | 'ready';
    version: number;
    dirty: boolean;
}
export type SessionFailureCode = 'crash' | 'trap' | 'out-of-memory' | 'message' | 'silence' | 'disposed';
/** A terminal session failure. */
export declare class SessionFailure extends Error {
    readonly code: SessionFailureCode;
    readonly diagnostics?: string | undefined;
    constructor(code: SessionFailureCode, message: string, diagnostics?: string | undefined);
}

// ---- types.d.ts ----
export interface Affine {
    a: number;
    b: number;
    c: number;
    d: number;
    e: number;
    f: number;
}
export interface CellLocator {
    section?: string;
    sectionIndex?: number;
    rowIndex?: number;
    rowName?: string;
    cellName: string;
}
export type SnapshotCellSheet = 'document' | {
    page: number;
} | {
    master: number;
};
export type SnapshotCellRow = {
    index: number;
} | {
    name: string;
};
export interface SnapshotCellLocator {
    sheet: SnapshotCellSheet;
    shapeId: number | null;
    section: string | null;
    sectionIndex?: number | null;
    row: SnapshotCellRow | null;
    cellName: string;
}
export interface CellSnapshot {
    locator: SnapshotCellLocator;
    name: string;
    formula: string | null;
    value: string | null;
    rowType?: string;
}
export interface ShapeSnapshot {
    id: string;
    sourceId: number;
    name: string | null;
    master?: number | null;
    cells: CellSnapshot[];
    children: ShapeSnapshot[];
    copySourceId?: number | null;
    copySourcePageId?: number | null;
    copyRefusal?: string | null;
}
export interface PageLayer {
    index: number;
    name: string;
    visible: boolean;
    print: boolean;
    lock: boolean;
    active: boolean;
    color: string;
    status: string;
}
export interface DocumentMaster {
    id: number;
    name: string | null;
    display: PageDisplayList | null;
}
export interface ShapeTreeGlue {
    connectorSource: string;
    endpoint: string;
    targetSource: string;
    toCell: string;
}
export interface FormulaShapeTreeGlue {
    connectorSource: string;
    endpoint: string;
    targetSource: string;
    toCell: string;
}
export interface FormulaShapeTreeDraft {
    name?: string;
    cells: Array<{
        locator: CellLocator & {
            rowType?: string;
        };
        name?: string;
        formula?: string;
        value?: string;
    }>;
    text?: string;
    copySourceId?: number | null;
    copySourcePageId?: number | null;
    sourceShapeId?: string | null;
    sourceId?: number | null;
    copyRefusal?: string | null;
    glue?: FormulaShapeTreeGlue[];
    children?: FormulaShapeTreeDraft[];
}
export type ValidationSeverity = 'error' | 'warning';
export interface RawValidationIssue {
    id: string;
    rule: string;
    severity: ValidationSeverity;
    pagePart: string;
    pageId: number | null;
    shapeId: number;
    otherShapeId: number | null;
    endpoint: string | null;
    row: string | null;
}
export interface ValidationIssue {
    id: string;
    rule: string;
    severity: ValidationSeverity;
    pageId: string;
    shapeId: string;
    otherShapeId: string | null;
    endpoint: string | null;
    row: string | null;
}
export interface PageSnapshot {
    id: string;
    sourcePartPath: string;
    name: string | null;
    shapes: ShapeSnapshot[];
}
export interface DiagramSnapshot {
    pages: PageSnapshot[];
}
export interface CellFormulaReceipt {
    pageId: string;
    shapeId: string;
    cellName: string;
    before: string | null;
    after: string;
}
/** One `Property` row value to write; give a rowName or a rowIndex, not both. */
export interface ShapeDataWrite {
    rowName?: string;
    rowIndex?: number;
    sectionIndex?: number;
    formula: string;
}
/** Per-row outcome of a shape-data batch; `refusal` is set when the row was not written. */
export interface ShapeDataReceipt {
    pageId: string;
    shapeId: string;
    rowName: string | null;
    rowIndex: number | null;
    sectionIndex: number | null;
    before: string | null;
    after: string | null;
    refusal: string | null;
}
/** The user action a probe asks about; the cell name picks one when absent. */
export type MutationGesture = 'cellEdit' | 'moveX' | 'moveY' | 'resizeWidth' | 'resizeHeight' | 'resizeAspect' | 'rotate' | 'textEdit' | 'format' | 'delete';
/** One cell to probe, with the gesture to probe it as. */
export interface CellWriteQuery extends CellLocator {
    gesture?: MutationGesture;
}
/** What the engine's mutation policy would do with a write to one cell, without writing it. */
export interface CellWriteProbe {
    cellName: string;
    allowed: boolean;
    targetCellName: string | null;
    refusal: 'guard' | 'lock' | 'unsupported' | null;
    reason: string | null;
}
export interface ShapeReceipt {
    pageId: string;
    shapeId: string;
    fromIndex: number | null;
    toIndex: number | null;
}
export interface TextReceipt {
    pageId: string;
    shapeId: string;
    before: string;
    after: string;
}
export interface ConnectedShapeReceipt {
    shape: ShapeReceipt;
    connector: ShapeReceipt;
}
export interface ConnectorRoutePoint {
    x: number;
    y: number;
}
export interface ConnectorRouteReceipt {
    pageId: string;
    shapeId: string;
    points: number;
}
export interface FormulaShapeDraft {
    name?: string;
    master?: number;
    cells: Array<{
        locator: CellLocator & {
            rowType?: string;
        };
        name?: string;
        formula?: string;
        value?: string;
    }>;
}
export interface ConnectorGlue {
    shapeId: string;
    toCell?: string;
}
export interface VsdxFontFace {
    family: string;
    bold?: boolean;
    italic?: boolean;
    bytes: Uint8Array;
}
export type Paint = {
    kind: 'solid';
    color: string;
} | {
    kind: 'gradient';
    angleDeg?: number;
    stops: Array<{
        position: number;
        color: string;
    }>;
};
export interface Stroke {
    color: string;
    width: number;
    dashed?: boolean;
}
export interface GeometryPathCommand {
    type: string;
    [key: string]: number | string;
}
export interface TextDiagnostic {
    category: 'integrity' | 'fidelity';
    code: string;
    detail: string;
}
export interface TextRun {
    text: string;
    family: string;
    sizeIn: number;
    bold: boolean;
    italic: boolean;
    underline: boolean;
    smallCaps: boolean;
    superscript: boolean;
    subscript: boolean;
    letterSpacing: number;
    color: string;
    diagnostics?: TextDiagnostic[];
}
export interface TextParagraph {
    runs: TextRun[];
}
export interface PositionedLine {
    x: number;
    y: number;
    width: number;
    height: number;
    start: number;
    end: number;
    caretStops: Array<{
        position: number;
        x: number;
        y: number;
    }>;
    glyphRuns?: Array<{
        fontId: number;
        start: number;
        end: number;
        sizeIn: number;
        color: string;
        glyphs: Array<{
            id: number;
            x: number;
            y: number;
            cluster: number;
            advance: number;
        }>;
        syntheticBold: boolean;
        syntheticItalic: boolean;
        underline?: {
            x: number;
            y: number;
            width: number;
            height: number;
        };
    }>;
}
interface PrimitiveBase {
    id: string;
    zOrder: number;
}
export interface ShapeShadow {
    color: string;
    blurIn: number;
    offsetXIn: number;
    offsetYIn: number;
}
export interface ShapePrimitive extends PrimitiveBase {
    kind: 'shape';
    path: GeometryPathCommand[];
    fill?: Paint;
    stroke?: Stroke;
    shadow?: ShapeShadow;
    transform?: Affine;
    diagnostics?: TextDiagnostic[];
}
export interface ImagePrimitive extends PrimitiveBase {
    kind: 'image';
    assetId: string;
    x: number;
    y: number;
    width: number;
    height: number;
    transform?: Affine;
}
export interface TextBoxPrimitive extends PrimitiveBase {
    kind: 'textBox';
    x: number;
    y: number;
    width: number;
    height: number;
    paragraphs: TextParagraph[];
    lines: PositionedLine[];
    transform?: Affine;
}
export interface PlaceholderPrimitive extends PrimitiveBase {
    kind: 'placeholder';
    x: number;
    y: number;
    width: number;
    height: number;
    reason: string;
}
export interface GroupPrimitive extends PrimitiveBase {
    kind: 'group';
    primitives: PagePrimitive[];
    transform?: Affine;
}
export type PagePrimitive = ShapePrimitive | ImagePrimitive | TextBoxPrimitive | PlaceholderPrimitive | GroupPrimitive;
export interface PageDisplayList {
    contractVersion: 7;
    width: number;
    height: number;
    printWidth: number;
    printHeight: number;
    paintTransform: Affine;
    primitives: PagePrimitive[];
    connectors?: ConnectorChrome[];
}
export type ConnectorEndpointGlue = 'free' | 'shape' | 'point';
export interface ConnectorChrome {
    id: string;
    begin: ConnectorEndpointGlue;
    end: ConnectorEndpointGlue;
    routable: boolean;
}
export type HitTestResult = {
    kind: 'shape';
    shapeId: string;
} | {
    kind: 'text';
    shapeId: string;
    position: number;
};
export interface HistoryResult {
    applied: boolean;
    snapshot: DiagramSnapshot;
}
export type CollaborationUpdateOrigin = 'local' | 'remote';
export {};

// ---- wasm/generated/vsdx_wasm.d.ts ----
/* tslint:disable */
/* eslint-disable */
export interface DecodedFontFace { font: Uint8Array; payload?: Uint8Array; }


export class VsdxDocument {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    addConnectedShapeJson(args: string): string;
    addConnectorJson(args: string): string;
    addFreeConnectorJson(args: string): string;
    addShapeJson(args: string): string;
    addShapeTreeJson(args: string): string;
    addShapeWithTextJson(args: string): string;
    applyUpdateJson(update: Uint8Array): string;
    canRedo(): boolean;
    canUndo(): boolean;
    clearUpdateObservation(): void;
    deleteShapeJson(args: string): string;
    deleteShapesJson(args: string): string;
    /**
     * Returns `[2]` after overflow; discard queued observations and resync from a state vector.
     */
    drainUpdateEvent(): Uint8Array;
    encodeDiff(remote_state_vector: Uint8Array): Uint8Array;
    encodeStateAsUpdate(): Uint8Array;
    encodeStateVector(): Uint8Array;
    mediaBytes(part_path: string): Uint8Array;
    moveShapeJson(args: string): string;
    moveShapesJson(args: string): string;
    static openCollaborativeFromUpdate(update: Uint8Array, client_id: number): VsdxDocument;
    static openCollaborative(bytes: Uint8Array, client_id: number): VsdxDocument;
    probeCellWritesJson(args: string): string;
    redoJson(): string;
    reorderPageJson(args: string): string;
    reorderShapeJson(args: string): string;
    resizeLocPin(page_id: string, shape_id: string, width: number, height: number): Float64Array;
    resizeShapeJson(args: string): string;
    save(): Uint8Array;
    setCellFormulaJson(args: string): string;
    setCellFormulasJson(args: string): string;
    setConnectorRouteJson(args: string): string;
    setControlHandleJson(args: string): string;
    setShapeBoundsJson(args: string): string;
    setShapeDataJson(args: string): string;
    setShapeTextJson(args: string): string;
    shapeTextJson(args: string): string;
    snapshotJson(): string;
    startUpdateObservation(): void;
    subtreeGlueJson(args: string): string;
    undoJson(): string;
    static version(): string;
    readonly clientId: number;
}

export class VsdxRenderer {
    free(): void;
    [Symbol.dispose](): void;
    clearLayerVisibility(): void;
    exportPdf(document: VsdxDocument): Uint8Array;
    exportSvgJson(document: VsdxDocument): string;
    hitTestJson(x: number, y: number): string;
    layoutPageJson(document: VsdxDocument, page_index: number): string;
    /**
     * Lays every document master out once per materialized package.
     */
    masterPreviewsJson(document: VsdxDocument): string;
    constructor();
    /**
     * Internal to the diagram raster crate, not a stable interface.
     */
    outlineGlyphJson(font_id: number, glyph_id: number, synthetic_bold?: boolean | null): string;
    /**
     * The page's display list, leaving the page `hitTestJson` reads untouched.
     */
    pageDisplayListJson(document: VsdxDocument, page_index: number): string;
    pageLayersJson(document: VsdxDocument, page_index: number): string;
    registerFont(family: string, bold: boolean, italic: boolean, bytes: Uint8Array): number;
    setLayerVisible(page_part: string, index: number, visible: boolean): void;
    validateJson(document: VsdxDocument): string;
    validatePageJson(document: VsdxDocument, page_index: number): string;
}

/**
 * Decodes one font pack face (codec "zstd" or "woff2t+zstd") with this engine's linked decoder.
 * Returns owned bytes and an optional transformed payload. Non-zstd input passes through.
 * The default output limit is 64 MiB; woff2t decoding is always capped at 64 MiB.
 */
export function decodeFontFace(bytes: Uint8Array, codec: string, dict?: Uint8Array | null, maxOutput?: number | null): DecodedFontFace;

export function parseVsdxJson(data: Uint8Array): string;

export function rendererVersion(): string;

export type InitInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

export interface InitOutput {
    readonly __externref_table_alloc: () => number;
    readonly __externref_table_dealloc: (a: number) => void;
    readonly __wbg_vsdxdocument_free: (a: number, b: number) => void;
    readonly __wbg_vsdxrenderer_free: (a: number, b: number) => void;
    readonly __wbindgen_exn_store: (a: number) => void;
    readonly __wbindgen_externrefs: WebAssembly.Table;
    readonly __wbindgen_free: (a: number, b: number, c: number) => void;
    readonly __wbindgen_malloc: (a: number, b: number) => number;
    readonly __wbindgen_realloc: (a: number, b: number, c: number, d: number) => number;
    readonly __wbindgen_start: () => void;
    readonly decodeFontFace: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number) => [number, number, number];
    readonly memory: WebAssembly.Memory;
    readonly parseVsdxJson: (a: number, b: number) => [number, number, number, number];
    readonly rendererVersion: () => [number, number];
    readonly vsdxdocument_addConnectedShapeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_addConnectorJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_addFreeConnectorJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_addShapeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_addShapeTreeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_addShapeWithTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_applyUpdateJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_canRedo: (a: number) => number;
    readonly vsdxdocument_canUndo: (a: number) => number;
    readonly vsdxdocument_clearUpdateObservation: (a: number) => void;
    readonly vsdxdocument_clientId: (a: number) => number;
    readonly vsdxdocument_deleteShapeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_deleteShapesJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_drainUpdateEvent: (a: number) => [number, number];
    readonly vsdxdocument_encodeDiff: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_encodeStateAsUpdate: (a: number) => [number, number];
    readonly vsdxdocument_encodeStateVector: (a: number) => [number, number];
    readonly vsdxdocument_mediaBytes: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_moveShapeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_moveShapesJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_openCollaborative: (a: number, b: number, c: number) => [number, number, number];
    readonly vsdxdocument_openCollaborativeFromUpdate: (a: number, b: number, c: number) => [number, number, number];
    readonly vsdxdocument_probeCellWritesJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_redoJson: (a: number) => [number, number, number, number];
    readonly vsdxdocument_reorderPageJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_reorderShapeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_resizeLocPin: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number, number, number];
    readonly vsdxdocument_resizeShapeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_save: (a: number) => [number, number, number, number];
    readonly vsdxdocument_setCellFormulaJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_setCellFormulasJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_setConnectorRouteJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_setControlHandleJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_setShapeBoundsJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_setShapeDataJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_setShapeTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_shapeTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_snapshotJson: (a: number) => [number, number, number, number];
    readonly vsdxdocument_startUpdateObservation: (a: number) => [number, number];
    readonly vsdxdocument_subtreeGlueJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxdocument_undoJson: (a: number) => [number, number, number, number];
    readonly vsdxdocument_version: () => [number, number];
    readonly vsdxrenderer_clearLayerVisibility: (a: number) => void;
    readonly vsdxrenderer_exportPdf: (a: number, b: number) => [number, number, number, number];
    readonly vsdxrenderer_exportSvgJson: (a: number, b: number) => [number, number, number, number];
    readonly vsdxrenderer_hitTestJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxrenderer_layoutPageJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxrenderer_masterPreviewsJson: (a: number, b: number) => [number, number, number, number];
    readonly vsdxrenderer_new: () => number;
    readonly vsdxrenderer_outlineGlyphJson: (a: number, b: number, c: number, d: number) => [number, number, number, number];
    readonly vsdxrenderer_pageDisplayListJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxrenderer_pageLayersJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly vsdxrenderer_registerFont: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number, number];
    readonly vsdxrenderer_setLayerVisible: (a: number, b: number, c: number, d: number, e: number) => void;
    readonly vsdxrenderer_validateJson: (a: number, b: number) => [number, number, number, number];
    readonly vsdxrenderer_validatePageJson: (a: number, b: number, c: number) => [number, number, number, number];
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

// ---- wasm/loader.d.ts ----
import { type FontDecoder } from '../../../../shared/office-session/fontDecoder';
export declare const decodeFontFace: FontDecoder;
import type { InitInput } from './generated/vsdx_wasm.js';
import type { CellLocator, CellFormulaReceipt, CellWriteProbe, CellWriteQuery, CollaborationUpdateOrigin, ConnectedShapeReceipt, ConnectorGlue, ConnectorRoutePoint, ConnectorRouteReceipt, DiagramSnapshot, DocumentMaster, FormulaShapeDraft, FormulaShapeTreeDraft, HistoryResult, HitTestResult, PageDisplayList, PageLayer, ShapeDataReceipt, ShapeDataWrite, ShapeReceipt, ShapeTreeGlue, TextReceipt, ValidationIssue, VsdxFontFace } from '../types';
export type WasmInitInput = InitInput | Promise<InitInput>;
export interface RenderPngOptions {
    scale?: number;
    signal?: AbortSignal;
}
export interface OpenDiagramOptions {
    clientId?: number;
    fonts?: ReadonlyArray<VsdxFontFace>;
    initialUpdate?: Uint8Array;
}
export interface CollaborationResync {
    update: Uint8Array;
}
export interface ShapeMove {
    pageId: string;
    shapeId: string;
    xFormula: string;
    yFormula: string;
}
export interface ShapeDelete {
    pageId: string;
    shapeId: string;
}
export interface CellFormulaWrite {
    pageId: string;
    shapeId: string;
    cellName: string;
    formula: string;
}
export interface DiagramHandle {
    readonly clientId: number;
    snapshot(): DiagramSnapshot;
    masters(): DocumentMaster[];
    registerFont(face: VsdxFontFace): number;
    layoutPage(pageIndex: number): PageDisplayList;
    exportPdf(): Uint8Array;
    exportSvg(): string[];
    renderPng(target: {
        page: number;
    }, options?: RenderPngOptions): Promise<Uint8Array>;
    pageLayers(pageIndex: number): PageLayer[];
    validate(): ValidationIssue[];
    validatePage(pageIndex: number): ValidationIssue[];
    setLayerVisible(pagePartPath: string, layerIndex: number, visible: boolean): void;
    clearLayerVisibility(): void;
    hitTest(x: number, y: number): HitTestResult | null;
    mediaBytes(assetId: string): Uint8Array;
    setCellFormula(pageId: string, shapeId: string, locator: CellLocator, formula: string): CellFormulaReceipt;
    probeCellWrites(pageId: string, shapeId: string, probes: readonly CellWriteQuery[]): CellWriteProbe[];
    setCellFormulas(writes: ReadonlyArray<CellFormulaWrite>): CellFormulaReceipt[];
    setShapeData(pageId: string, shapeId: string, writes: ReadonlyArray<ShapeDataWrite>): ShapeDataReceipt[];
    setControlHandle(pageId: string, shapeId: string, row: string, xFormula: string | null, yFormula: string | null): CellFormulaReceipt[];
    moveShape(pageId: string, shapeId: string, xFormula: string, yFormula: string): [CellFormulaReceipt, CellFormulaReceipt];
    moveShapes(moves: ReadonlyArray<ShapeMove>): Array<[CellFormulaReceipt, CellFormulaReceipt]>;
    setShapeBounds(pageId: string, shapeId: string, xFormula: string, yFormula: string, widthFormula: string, heightFormula: string): [CellFormulaReceipt, CellFormulaReceipt, CellFormulaReceipt, CellFormulaReceipt];
    resizeLocPin(pageId: string, shapeId: string, width: number, height: number): {
        x: number;
        y: number;
    };
    resizeShape(pageId: string, shapeId: string, widthFormula: string, heightFormula: string): [CellFormulaReceipt, CellFormulaReceipt];
    deleteShapes(deletes: ReadonlyArray<ShapeDelete>): ShapeReceipt[];
    reorderShape(pageId: string, shapeId: string, toIndex: number): ShapeReceipt;
    reorderPage(pageId: string, toIndex: number): ShapeReceipt;
    addShape(pageId: string, draft: FormulaShapeDraft): ShapeReceipt;
    addShapeWithText(pageId: string, draft: FormulaShapeDraft, text: string): ShapeReceipt;
    addShapeTree(pageId: string, draft: FormulaShapeTreeDraft): ShapeReceipt;
    subtreeGlue(pageId: string, shapeId: string): ShapeTreeGlue[];
    addConnector(pageId: string, draft: FormulaShapeDraft, from: ConnectorGlue, to: ConnectorGlue): ShapeReceipt;
    addFreeConnector(pageId: string, draft: FormulaShapeDraft, from: ConnectorGlue): ShapeReceipt;
    addConnectedShape(pageId: string, shapeDraft: FormulaShapeDraft, connectorDraft: FormulaShapeDraft, from: ConnectorGlue, toCell?: string): ConnectedShapeReceipt;
    setConnectorRoute(pageId: string, shapeId: string, points: ConnectorRoutePoint[]): ConnectorRouteReceipt;
    deleteShape(pageId: string, shapeId: string): ShapeReceipt;
    shapeText(pageId: string, shapeId: string): string;
    setShapeText(pageId: string, shapeId: string, text: string): TextReceipt;
    save(): Uint8Array;
    canUndo(): boolean;
    canRedo(): boolean;
    undo(): HistoryResult;
    redo(): HistoryResult;
    encodeStateVector(): Uint8Array;
    encodeStateAsUpdate(remoteStateVector?: Uint8Array): Uint8Array;
    encodeDiff(vector: Uint8Array): Uint8Array;
    applyUpdate(update: Uint8Array): DiagramSnapshot;
    onUpdate(listener: (update: Uint8Array, origin: CollaborationUpdateOrigin) => void): () => void;
    onResync(listener: (resync: CollaborationResync) => void): () => void;
    dispose(): void;
}
export declare function initWasm(input?: WasmInitInput): Promise<void>;
export declare function isWasmAvailable(): boolean;
export declare function wasmVersion(): string;
export declare function openDiagram(bytes: Uint8Array, options?: OpenDiagramOptions): DiagramHandle;
