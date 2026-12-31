import type { FontDecoderMethods } from '@betteroffice/shared/office-session/fontDecoder';
import type { FontCdnConfiguration } from '@betteroffice/shared/office-session/fontCdn';
import type { PipeCommandPayload, PipeOutputBatch } from '@betteroffice/shared/collaboration-pipe/protocol';
import type { PptxPresenceCursor, PptxPresencePeer } from '../collaboration/types';
import type { SessionFailure } from '@betteroffice/shared/office-session/types';
import type { PresentationHandle, SavePresentationOptions } from '../wasm/loader';
import type { PptxPngOptions, PptxPngTarget } from '../wasm/pngOptions';
import type { PptxEditRequest, PptxEditResult, PptxReadRequest, PptxReadResult, PptxStoryTarget } from '../edits';
import type { DeckSnapshot, ParagraphAlignment, ParagraphBullet, ShapeRect, ShapeDraft, PresetShapeDraft, ShapeReceipt, SlideDisplayList, TextStyle, TextStyleSnapshot } from '../types';
import type {
  PresentationSessionOpenOptions, PresentationSlideLayoutSummary, PresentationSlideSummary, PresentationWireFrame,
} from './methods';
import type { SlicedFontRead } from './commandSlicedFonts';
import type { DefaultFontFace } from '@betteroffice/shared/pptxDefaultFonts';

/** @internal */
export const PRESENTATION_COMMAND_ACCESS_METHODS = Object.freeze([
  'snapshot', 'story', 'findText', 'validateEdits', 'exportStructured', 'exportMarkdown', 'searchText', 'listProposals',
  'comments', 'previewProposal', 'layoutProposalSlide', 'layoutProposalDiffSlide', 'layoutProposalDiffSlideById',
  'proposalSlideStrip', 'layoutSlide', 'encodeStateVector', 'encodeStateAsUpdate', 'isProposalsAvailable',
  'anchorCaret', 'resolveCaretAnchor', 'mediaBytes', 'readCommandContent', 'layouts', 'metafileSvg',
  'replaceExportFace',
] as const satisfies readonly (keyof PresentationHandle)[]);
export type PresentationCommandAccessMethods = Pick<PresentationHandle, Exclude<(typeof PRESENTATION_COMMAND_ACCESS_METHODS)[number], 'replaceExportFace'>> & {
  /** Replaces the PNG export bytes of the family's currently registered faces. */
  replaceExportFace(family: string, bytes: Uint8Array): void;
};
export type PresentationCommandAccessMethod = keyof PresentationCommandAccessMethods;
export type PresentationCommandAccessResult = ReturnType<PresentationCommandAccessMethods[PresentationCommandAccessMethod]>;

export const PRESENTATION_COMMAND_MUTATIONS = ['insertTableRow', 'deleteTableRow', 'insertTableColumn', 'deleteTableColumn', 'setShapeFill', 'setShapeStroke', 'setShapeAdjust', 'setShapeRotation', 'removeShape',
  'bringShapeToFront', 'sendShapeToBack', 'bringShapeForward', 'sendShapeBackward', 'insertSlide', 'deleteSlide', 'moveSlide', 'duplicateSlide', 'setSlideNotes', 'setSlideSize', 'setSlideHidden', 'setSlideTransition', 'addComment', 'replyToComment', 'setCommentStatus', 'setCommentPosition', 'removeComment', 'setCommentFlavor', 'propose', 'acceptProposal', 'rejectProposal',
  'setStoryParagraphs', 'insertParagraphBreak', 'addTextBox', 'addShape', 'addLine', 'addPicture', 'addTable', 'groupShapes', 'ungroupShapes', 'insertText', 'setSlideLayout'] as const satisfies readonly (keyof PresentationHandle)[];
export type PresentationCommandMutationMethods = Pick<PresentationHandle, (typeof PRESENTATION_COMMAND_MUTATIONS)[number]>;

export type PresentationCommandMutation = { [K in keyof PresentationCommandMutationMethods]: {
  method: K; args: Parameters<PresentationCommandMutationMethods[K]>;
} }[keyof PresentationCommandMutationMethods];

export interface PresentationCommandIdentity {
  session: string;
  incarnation: string;
}

export interface PresentationCommandBasis {
  epoch: number;
  version: string;
}

export interface PresentationCommandSelection extends PptxStoryTarget {
  kind?: 'shape';
  anchor: number;
  focus: number;
  affinity: 'upstream' | 'downstream';
  goalX?: number;
  /** Whether the selected story's owning shape is an eligible top-level resize target. */
  canResize?: boolean;
}

export interface PresentationCommandObjectSelection extends Omit<PresentationCommandSelection, 'kind'> {
  kind: 'object';
  token: string;
  bounds: ShapeRect;
  rect: ShapeRect | null;
  canMove: boolean;
  canResize: boolean;
  aspectRatioLocked?: boolean;
  units: { x: number; y: number };
}

export type PresentationCommandSelected = PresentationCommandSelection | PresentationCommandObjectSelection;

export interface PresentationCommandObjectTarget {
  slideId: string;
  shapeId: string;
  token: string;
}

export type PresentationCommandSelectionReference =
  | { source: 'confirmed'; selection: PresentationCommandSelection }
  | { source: 'afterSeq'; seq: number };

export type PresentationCommandMotion = 'left' | 'right' | 'wordLeft' | 'wordRight'
  | 'lineStart' | 'lineEnd' | 'storyStart' | 'storyEnd' | 'up' | 'down' | 'nextCell' | 'previousCell';

export type PresentationCommandResizeHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';

export type PresentationCommandFrameTag = Pick<PresentationCommandFrame,
  'slideId' | 'slideRevision' | 'coversThroughSeq' | 'documentEpoch' | 'incarnation'>;

export interface PresentationCommandInput {
  inputTime: number;
  undoGroup: string;
}

export interface PresentationCommandTextInput extends PresentationCommandInput {
  at: PresentationCommandSelectionReference;
}

export type PresentationCommandPayloads = {
  setChangeObserver: PresentationCommandInput & { enabled: boolean };
  invoke: PresentationCommandInput & PresentationCommandMutation;
  /** An array applies every update in order as one command. */
  applyRemoteUpdate: PresentationCommandInput & { bytes: ArrayBuffer | readonly ArrayBuffer[] };
  collabPipe: PresentationCommandInput & PipeCommandPayload<PptxPresenceCursor>;
  applyEdits: PresentationCommandInput & { request: PptxEditRequest };
  registerFont: PresentationCommandInput & { font: { family: string; bytes: ArrayBuffer; bold?: boolean; italic?: boolean }; fallback?: boolean };
  insertSlide: PresentationCommandInput & {
    index: number;
    layoutPartPath?: string;
  };
  insertTextBox: PresentationCommandInput & { slideId: string; draft: ShapeDraft };
  insertShape: PresentationCommandInput & { slideId: string; draft: PresetShapeDraft };
  insertPicture: PresentationCommandInput & {
    slideId: string; name: string; rect: ShapeRect; contentType: string; bytes: ArrayBuffer;
  };
  selectObject: PresentationCommandInput & {
    frame: PresentationCommandFrameTag;
  } & ({ x: number; y: number; scale: number } | { shapeId: string });
  moveShape: PresentationCommandInput & {
    frame: PresentationCommandFrameTag;
  } & ({ target: PresentationCommandObjectTarget; x: number; y: number }
    | { at: PresentationCommandSelectionReference; shapeId: string; delta: { x: number; y: number } });
  setShapeRect: PresentationCommandInput & {
    frame: PresentationCommandFrameTag;
  } & ({ target: PresentationCommandObjectTarget; rect: ShapeRect }
    | { at: PresentationCommandSelectionReference; shapeId: string; handle: PresentationCommandResizeHandle;
      delta: { x: number; y: number } });
  undo: PresentationCommandInput;
  redo: PresentationCommandInput;
  activateSlide: Partial<PresentationCommandInput> & { slideId: string };
  insertText: PresentationCommandTextInput & { text: string; style?: TextStyle };
  replaceText: PresentationCommandTextInput & { text: string; style?: TextStyle };
  formatText: PresentationCommandTextInput & { patch: TextStyle; toggle?: 'bold' | 'italic' | 'underline' | 'strikethrough';
    fontSizeStep?: { direction: 'increase' | 'decrease'; sizes: readonly number[] } };
  setParagraphAlignment: PresentationCommandTextInput & { alignment: ParagraphAlignment | null };
  setParagraphBullet: PresentationCommandTextInput & { bullet: ParagraphBullet | null };
  deleteBackward: PresentationCommandTextInput & { unit: 'codePoint'; count?: number };
  deleteForward: PresentationCommandTextInput & { unit: 'codePoint'; count?: number };
  paragraphBreak: PresentationCommandTextInput;
  moveSelection: PresentationCommandTextInput & { motion: PresentationCommandMotion; extend: boolean };
  selectAtPoint: PresentationCommandInput & {
    at?: PresentationCommandSelectionReference;
    frame: PresentationCommandFrameTag; x: number; y: number; extend: boolean;
    granularity?: 'character' | 'word' | 'paragraph'; drag?: boolean;
  };
  setSelection: PresentationCommandInput & {
    selection: PresentationCommandSelection | null; at?: PresentationCommandSelectionReference;
  };
  compositionStart: PresentationCommandTextInput & { compositionId: string };
  compositionEnd: PresentationCommandInput & {
    compositionId: string; cancelled?: boolean; at?: PresentationCommandSelectionReference;
  };
  compositionCommit: PresentationCommandTextInput & { compositionId: string; text: string; style?: TextStyle };
  setReadOnly: PresentationCommandInput & { readOnly: boolean };
};

export type PresentationCommandKind = keyof PresentationCommandPayloads;

export type PresentationCommandAdmission = 'view' | 'read' | 'local-write' | 'remote-update' | 'mode';

export const PRESENTATION_COMMAND_ADMISSION = Object.freeze({
  setChangeObserver: 'mode', invoke: 'local-write',
  applyRemoteUpdate: 'remote-update', collabPipe: 'remote-update',
  applyEdits: 'local-write', registerFont: 'local-write',
  insertSlide: 'local-write', insertTextBox: 'local-write', insertShape: 'local-write', insertPicture: 'local-write',
  moveShape: 'local-write', setShapeRect: 'local-write', undo: 'local-write', redo: 'local-write',
  insertText: 'local-write', replaceText: 'local-write', formatText: 'local-write',
  setParagraphAlignment: 'local-write', setParagraphBullet: 'local-write', deleteBackward: 'local-write', deleteForward: 'local-write',
  paragraphBreak: 'local-write', compositionStart: 'local-write', compositionCommit: 'local-write',
  activateSlide: 'view', selectObject: 'view', moveSelection: 'view', selectAtPoint: 'view',
  setSelection: 'view', compositionEnd: 'view', setReadOnly: 'mode',
} as const satisfies Record<PresentationCommandKind, PresentationCommandAdmission>);

export type PresentationCommandIntent = {
  [K in PresentationCommandKind]: { kind: K; payload: PresentationCommandPayloads[K] }
}[PresentationCommandKind];

export type PresentationCommandEnvelope = PresentationCommandIdentity & {
  seq: number;
  basis: PresentationCommandBasis;
  afterSeq?: number;
} & PresentationCommandIntent;

export type PresentationCommandRefusalReason =
  | 'bad-target'
  | 'invalid-offset'
  | 'stale-basis'
  | 'read-only'
  | 'dependency-refused'
  | 'invalid-composition'
  | 'invalid-payload'
  | 'unsupported'
  | 'unknown-outcome';

export class CommandOutcomeUnknown extends Error {
  readonly refusal: { seq: number; reason: 'unknown-outcome' };

  constructor(readonly seq: number, message: string) {
    super(message);
    this.name = 'CommandOutcomeUnknown';
    this.refusal = { seq, reason: 'unknown-outcome' };
  }
}

/** Opening needed more than an engine budget allows (today: more than 256 distinct font faces). */
export class PptxResourceLimitError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'PptxResourceLimitError';
  }
}

export type PresentationCommandFailure = CommandOutcomeUnknown | SessionFailure | PptxResourceLimitError;

export interface PresentationCommandOutcome {
  seq: number;
  status: 'applied' | 'noop' | 'refused' | 'cancelled';
  reason?: PresentationCommandRefusalReason;
  staleProposalTargets?: string[];
  committed: boolean;
}

export interface PresentationCommandToolbarContext {
  target: PptxStoryTarget | null;
  textContext?: 'caret' | 'range' | 'shape' | null;
  storedMarks: TextStyle;
  formatting: TextStyleSnapshot | null;
  alignment: ParagraphAlignment | null;
  hyperlink: { url: string } | null;
  table: { shapeId: string; row: number; column: number } | null;
  canEditText: boolean;
  echoRun?: 'before' | 'after' | null;
}

export interface PresentationCommandEditState {
  readOnly: boolean;
  notes?: { slideId: string; text: string } | null;
  proposals?: import('../proposals').Proposal[];
  object?: { formattable: boolean; geometry: string | null; fill: string | null; stroke: string | null;
    strokeWidth: number | null; adjustments: Record<string, number>; order: { index: number; count: number } | null } | null;
  canUndo: boolean;
  canRedo: boolean;
  toolbar: PresentationCommandToolbarContext;
}

export interface PresentationCommandFrame extends PresentationWireFrame {
  slideId: string;
  slideRevision: number;
  coversThroughSeq: number;
  documentEpoch: number;
  incarnation: string;
}

export interface PresentationCommandAck extends PresentationCommandIdentity {
  /** Families whose outlines load as text needs them; a paint prepares its text through `readCoverageFont`. */
  slicedFamilies?: string[];
  /** The styles of those families that draw under their own name, as `family|bold|italic`. */
  slicedPlainStyles?: string[];
  epoch: number;
  throughSeq: number;
  version: string;
  selection: PresentationCommandSelected | null;
  editState: PresentationCommandEditState;
  outcomes: PresentationCommandOutcome[];
  dirtySlideIds: string[];
  mutationResult?: unknown;
  change?: PresentationCommandIdentity & { throughSeq: number; version: string; snapshot: DeckSnapshot };
  updates?: { bytes: ArrayBuffer; origin: 'local' | 'remote' }[];
  creation?: ShapeReceipt;
  editResult?: PptxEditResult;
  fontId?: number;
  activeSlideId?: string | null;
  historyThroughSeq?: number;
  slides?: PresentationSlideSummary[];
  size?: { width: number; height: number };
  frame?: PresentationCommandFrame | null;
}

export interface PresentationCommandOpenOptions
  extends PresentationSessionOpenOptions, PresentationCommandIdentity {
  readOnly?: boolean;
  activeSlideIndex?: number;
  collaboration?: boolean;
  observeChanges?: boolean;
  defaultFonts?: boolean;
  slicedFonts?: boolean;
  /** The main thread answers `fontFaceRequest` events before default fonts load. @internal */
  hostFontFaces?: boolean;
}

export interface PresentationCommandOpenResult extends PresentationCommandAck {
  recoveryBaseline?: 'source' | 'update';
  recoveryEngine?: string;
  recoveryUpdate?: ArrayBuffer;
  slides: PresentationSlideSummary[];
  layouts?: PresentationSlideLayoutSummary[];
  size: { width: number; height: number };
  activeSlideId: string | null;
  frame: PresentationCommandFrame | null;
}

export interface PresentationCommandFence extends PresentationCommandIdentity {
  seq: number;
}

export interface PresentationCommandThumbnailRequest extends PresentationCommandIdentity {
  slideId: string;
  knownRevision?: number;
}

export interface PresentationShapeRectPreviewRequest extends PresentationCommandIdentity {
  basis: PresentationCommandBasis;
  frame: PresentationCommandFrameTag;
  target: PresentationCommandObjectTarget;
  rect: ShapeRect;
}

export type PresentationCommandThumbnailResult = PresentationCommandIdentity & {
  epoch: number;
  slideId: string;
  slideRevision: number;
} & (
  | { status: 'unchanged' }
  | { status: 'refused'; reason: 'bad-target' }
  | { status: 'frame'; frame: PresentationCommandFrame }
);

export interface PresentationCommandSaveResult extends PresentationCommandIdentity {
  epoch: number;
  throughSeq: number;
  version: string;
  bytes: ArrayBuffer;
  recoveryUpdate?: ArrayBuffer;
}

export interface PresentationCommandReadResult extends PresentationCommandAck {
  result: PptxReadResult;
}

export type PresentationCommandMethods = FontDecoderMethods & {
  /** Starts fetching the regular coverage face of each script (`cjk-jp`, `cjk-kr`, `cjk-sc`, `cjk-tc`) before the editor opens. */
  prefetchCoverageFonts(scripts: string[], sliced?: boolean, fontCdn?: FontCdnConfiguration): void;
  /** A sliced face with `text` loaded, unless the caller's revision `have` is still current; null for other families. */
  readCoverageFont(family: string, text: string, have: number | null): SlicedFontRead | null;
  /** The complete sliced faces, for paints that do not prepare their text. */
  wholeCoverageFonts(have: string[]): DefaultFontFace[];
  openCommandEditor(bytes: ArrayBuffer, options: PresentationCommandOpenOptions): PresentationCommandOpenResult;
  command(envelope: PresentationCommandEnvelope): PresentationCommandAck;
  previewShapeRect(request: PresentationShapeRectPreviewRequest): ArrayBuffer;
  thumbnailFrame(request: PresentationCommandThumbnailRequest): PresentationCommandThumbnailResult;
  flushCommandEditor(fence: PresentationCommandFence): PresentationCommandAck;
  saveCommandEditor(fence: PresentationCommandFence, options?: SavePresentationOptions): PresentationCommandSaveResult;
  /** Draws a slide as PNG bytes in the worker, after the fenced commands. */
  renderCommandPng(fence: PresentationCommandFence, target: PptxPngTarget, options: Omit<PptxPngOptions, 'signal'>): ArrayBuffer;
  accessCommandEditor(fence: PresentationCommandFence, method: PresentationCommandAccessMethod, args: unknown[]): PresentationCommandAccessResult;
  checkpointCommandEditor(fence: PresentationCommandFence, options?: { rebase?: boolean }): PresentationCommandSaveResult;
  prepareCommandPicture(fence: PresentationCommandFence, bytes: ArrayBuffer): ArrayBuffer;
  readEditor(fence: PresentationCommandFence, request?: PptxReadRequest): PresentationCommandReadResult;
};

export type PresentationCommandEvents = {
  ack: PresentationCommandAck;
  collaborationPipe: PipeOutputBatch<PptxPresencePeer>[];
};

/** @internal An intent the worker had not acknowledged, for replay after a crash. */
export interface PresentationPendingIntent {
  seq: number;
  intent: PresentationCommandIntent;
  afterSeq?: number;
}

export interface PresentationCommandClient {
  readonly state: PresentationCommandOpenResult;
  readCoverageFont?(family: string, text: string, have: number | null): Promise<SlicedFontRead | null>;
  wholeCoverageFonts?(have: string[]): Promise<DefaultFontFace[]>;
  dispatch(intent: PresentationCommandIntent, basis?: PresentationCommandBasis): Promise<PresentationCommandAck>;
  flush(seq?: number): Promise<PresentationCommandAck>;
  save(options?: SavePresentationOptions): Promise<Uint8Array>;
  /** Draws a slide as PNG bytes in the worker, after the commands sent so far. */
  renderPng?(target: PptxPngTarget, options?: PptxPngOptions): Promise<Uint8Array>;
  access?<K extends PresentationCommandAccessMethod>(method: K, ...args: Parameters<PresentationCommandAccessMethods[K]>): Promise<ReturnType<PresentationCommandAccessMethods[K]>>;
  takeRecoveryUpdate?(): ArrayBuffer | undefined;
  /** @internal Intents sent to the worker whose acknowledgement has not arrived, in send order, with the command each one follows. */
  pendingIntents?(): PresentationPendingIntent[];
  checkpoint?(options?: { rebase?: boolean }): Promise<PresentationCommandSaveResult>;
  preparePicture?(bytes: ArrayBuffer): Promise<ArrayBuffer>;
  read(request?: PptxReadRequest): Promise<PresentationCommandReadResult>;
  previewShapeRect(
    frame: PresentationCommandFrameTag, target: PresentationCommandObjectTarget, rect: ShapeRect,
  ): Promise<SlideDisplayList>;
  thumbnail(slideId: string, knownRevision?: number): Promise<PresentationCommandThumbnailResult>;
  subscribe(listener: (ack: PresentationCommandAck) => void): () => void;
  subscribeFrame(listener: (frame: PresentationCommandFrame) => void): () => void;
  subscribeMedia(listener: (media: PresentationCommandFrame['media']) => void): () => void;
  subscribeUpdate?(listener: (update: Uint8Array, origin: 'local' | 'remote') => void): () => void;
  subscribeFailure(listener: (error: PresentationCommandFailure) => void): () => void;
  dispose(): Promise<void>;
}

export const PRESENTATION_COMMAND_METHODS = {
  decodeFontFace: true,
  prefetchCoverageFonts: true,
  readCoverageFont: true,
  wholeCoverageFonts: true,
  openCommandEditor: true,
  command: true,
  previewShapeRect: true,
  thumbnailFrame: true,
  flushCommandEditor: true,
  saveCommandEditor: true,
  renderCommandPng: true,
  readEditor: true,
  prepareCommandPicture: true,
  accessCommandEditor: true,
  checkpointCommandEditor: true,
} satisfies { readonly [K in keyof PresentationCommandMethods]-?: true };
