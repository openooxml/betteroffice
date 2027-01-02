import { upgradeExportFaces } from './exportFaces';
import { fontFaceBytes } from './fontFaceBytes';
import initWasmModule, {
  decodeFontFace as decodePackedFontFace,
  decodeTiffPng,
  engineKind,
  exportPptxMarkdownJson,
  exportPptxStructuredJson,
  hitTest,
  hitTestSlide,
  parsePptxJson,
  parsePptxJsonWithoutMedia,
  PptxDocument,
  PptxRenderer,
  renderPptxMarkdownJson,
  rendererVersion,
} from './engine';
import type { InitInput } from './generated/pptx_wasm.js';
import { wasmAssetUrl } from './asset';
import { packagedWasmError, packagedWasmInput } from '../../../../shared/office-session/readWasmAsset';
import { engineStartError } from '../../../../shared/office-session/engineSupport';
import { copyDecodedFace, fontBytes, type FontDecoder } from '../../../../shared/office-session/fontDecoder';
import type { PngFontFace } from '../../../../shared/office-session/pngFonts';
import { isVectorMetafile, metafileImageBytes } from '../render/browserImage';
import { MAX_TIFF_BYTES, isTiff } from '../../../../shared/media';
import { releasePng, renderPng as renderEnginePng } from './enginePng';
import { exportPictureBytes } from '../render/png';
import type { PptxPngOptions, PptxPngTarget } from './pngOptions';
export type { PptxPngOptions, PptxPngTarget } from './pngOptions';
import { frameAssetIds } from '../session/frame';
import { presentationContexts } from './presentationContext';

export const decodeFontFace: FontDecoder = async (bytes, { codec, dict, maxOutput }) => {
  await initWasm();
  return copyDecodedFace(decodePackedFontFace(fontBytes(bytes), codec,
    dict === undefined ? undefined : fontBytes(dict), maxOutput));
};
import { OPEN_SYNC_CLIENT } from '../collaboration/protocol';
import { ProposalPictureMediaTooLargeError, StaleProposalError } from '../proposals';
import { PptxExportError } from '../structuredExport';
import type {
  PptxExportFailure,
  PptxExportOptions,
  PptxExportResult,
  PptxMarkdownContent,
  PptxMarkdownOptions,
  PptxStructuredContent,
} from '../structuredExport';
import type { Proposal, ProposalAcceptance, ProposalDiffSlide, ProposalEdit, ProposalPreview, ProposalStripEntry } from '../proposals';
import type {
  PptxEditRequest,
  PptxEditResult,
  PptxFindRequest,
  PptxFindResult,
  PptxReadRequest,
  PptxReadResult,
  PptxTextField,
  PptxValidationResult,
} from '../edits';
import type {
  CollaborationReplica,
  CollaborationUpdateOrigin,
} from '../collaboration/types';
import type {
  CommentFlavor,
  CommentReceipt,
  CommentSnapshot,
  DeckSnapshot,
  HistoryProfile,
  HistoryResult,
  HitTestResult,
  LineDraft,
  ParagraphAlignment,
  ParagraphBullet,
  PictureDraft,
  TableDraft,
  PresetShapeDraft,
  Profiled,
  ProfiledLayout,
  PptxFontFace,
  PptxCaretAnchor,
  PptxTextMatch,
  PptxTextSearchOptions,
  ShapeAdjustReceipt,
  UngroupReceipt,
  ShapeDraft,
  ShapeFillReceipt,
  ShapeReceipt,
  ShapeRect,
  ShapeRotationReceipt,
  ShapeStroke,
  ShapeStrokeReceipt,
  ShapeZOrderReceipt,
  SlideDisplayList,
  SlideHiddenReceipt,
  SlideReceipt,
  SlideSizeReceipt,
  SlideTransition,
  SlideTransitionReceipt,
  StorySnapshot,
  TextReceipt,
  TextParagraphDraft,
  TextStyle,
  TextStylePatch,
  TransformReceipt,
  TableReceipt,
} from '../types';

export type WasmInitInput = InitInput | Promise<InitInput>;

export interface InspectPresentationOptions {
  includeMedia?: boolean;
}

/**
 * Faces a save lays out text with, in a renderer of its own, so the saved
 * bytes do not depend on the faces earlier renders registered with the handle.
 */
export interface SavePresentationOptions {
  fonts: ReadonlyArray<PptxFontFace>;
  /** Faces drawn only for characters the run's own face has no glyph for. */
  fallbackFonts?: ReadonlyArray<PptxFontFace>;
}

export interface OpenPresentationOptions {
  clientId?: number;
  fonts?: ReadonlyArray<PptxFontFace>;
  /** Faces drawn only for characters the run's own face has no glyph for, e.g. a script's Noto face. */
  fallbackFonts?: ReadonlyArray<PptxFontFace>;
  /**
   * Opens from a collaboration update instead of parsing the file bytes.
   * When the bytes are the file the update was seeded from, the session
   * keeps them and `save()` works; any other bytes open without a source
   * and `save()` throws.
   */
  initialUpdate?: Uint8Array;
  /** @internal Retains the source bytes for `fork()` and `layouts()`; worker sessions pass false. */
  retainSource?: boolean;
}

export type UndoCaptureMode = 'auto' | 'manual';

export interface PresentationHistoryReceipt {
  applied: boolean;
  changedSlideIds: string[];
  deckSizeChanged: boolean;
  slideOrderChanged: boolean;
}

export type PresentationCommandReadResult = Extract<PptxReadResult, { ok: false }> | (
  Extract<PptxReadResult, { ok: true }> & { sources: { storyId: string; paragraphs: {
    paragraphId: string; text: string; fields: PptxTextField[]; editable: boolean;
  }[] }[] }
);

export interface PresentationHandle extends CollaborationReplica {
  /**
   * Draws a slide as PNG bytes with the editor's painter on a canvas, with the
   * faces layout measured with. Rejects with `PngExportError` rather than
   * paint a substitute font, and where no canvas exists names
   * `@betteroffice/pptx-native`.
   */
  renderPng(target: PptxPngTarget, options?: PptxPngOptions): Promise<Uint8Array>;
  /** @internal */
  exportPdf?(optionsJson: string): Promise<{ bytes: Uint8Array; warnings: Array<{ page: number | null; kind: 'text_shadow_dropped' | 'effect_dropped' | 'picture_rasterized' | 'image_undecodable' | 'font_substituted' | 'font_collection_index_ignored' | 'font_variation_ignored' | 'font_embedded_whole' | 'link_scheme_rejected' | 'destination_missing' | 'vertical_text_unsupported' | 'op_unsupported' | 'text_unmapped' | 'visibility_unknown' | 'other'; name: string | null }> }>;
  isProposalsAvailable(): boolean;
  propose(agentId: string, note: string | null, edits: readonly ProposalEdit[]): Proposal;
  listProposals(): Proposal[];
  previewProposal(id: string): ProposalPreview;
  layoutProposalSlide(id: string, slideIndex: number): SlideDisplayList;
  layoutProposalDiffSlide(id: string, slideIndex: number): ProposalDiffSlide;
  layoutProposalDiffSlideById(id: string, slideId: string): ProposalDiffSlide;
  proposalSlideStrip(id: string): ProposalStripEntry[];
  acceptProposal(id: string, options?: { force?: boolean }): ProposalAcceptance;
  rejectProposal(id: string): boolean;
  readonly clientId: number;
  fork(): PresentationHandle;
  /** Joins a shared session: table row and column insert/delete are refused from now on. Call it before the first edit on a handle that joins a shared session. */
  setCollaborative(): void;
  isCollaborative(): boolean;
  layouts(): Array<{ id: string; name: string | null; type: string | null; masterId: string | null; placeholders: Array<{ id: string; name: string; type: string | null; idx: number | null }> }>;
  snapshot(): DeckSnapshot;
  story(storyId: string): StorySnapshot;
  /** Anchors the UTF-16 caret `index` of a story so later edits move it along. */
  anchorCaret(storyId: string, index: number): PptxCaretAnchor;
  /** The anchor's current offset, or `null` once its story is gone. */
  resolveCaretAnchor(anchor: PptxCaretAnchor): number | null;
  /**
   * The session-scoped version token. It changes with every committed change, local or remote,
   * undo and redo included; compare tokens only within this session.
   */
  version(): string;
  /** Slides and their stories' text, with the version they were read at. */
  readContent(request?: PptxReadRequest): PptxReadResult;
  readCommandContent(request?: PptxReadRequest): PresentationCommandReadResult;
  historyStep(direction: 'undo' | 'redo'): PresentationHistoryReceipt;
  /** Exact, case-sensitive, paragraph-local search; overlapping matches count separately. */
  findText(request: PptxFindRequest): PptxFindResult;
  /**
   * Structured slide content with the version it was read at, read from committed state: pending
   * editor input is not flushed and nothing changes. Option refusals are returned; malformed
   * options throw.
   */
  exportStructured(options?: PptxExportOptions): PptxExportResult<PptxStructuredContent>;
  /** Exports the committed deck as Markdown with versioned anchors. */
  exportMarkdown(
    options?: PptxExportOptions,
    markdownOptions?: PptxMarkdownOptions
  ): PptxExportResult<PptxMarkdownContent>;
  /** Runs every check of `applyEdits`, staging included, without changing anything. */
  validateEdits(request: PptxEditRequest): PptxValidationResult;
  /**
   * Applies every step or none against `expectVersion`, as one transaction, one update and, for
   * `history: 'separate'`, one undo step. Policy failures are returned; malformed requests throw.
   */
  applyEdits(request: PptxEditRequest): PptxEditResult;
  /** Literal search in slide order. */
  searchText(query: string, options?: PptxTextSearchOptions): PptxTextMatch[];
  registerFont(face: PptxFontFace): number;
  /** Registers a face drawn only where a run's own face has no glyph. */
  registerFallbackFont(face: PptxFontFace): number;
  /** Gives PNG export the complete bytes of a family layout measured with only part of. */
  replaceExportFace(family: string, bytes: Uint8Array, keep?: (face: { id: number; bold?: boolean; italic?: boolean }) => boolean): void;
  layoutSlide(slideIndex: number): SlideDisplayList;
  /** `layoutSlide` with scope, layout and serialize time measured inside the renderer. */
  layoutSlideProfiled(slideIndex: number): ProfiledLayout;
  hitTest(x: number, y: number): HitTestResult | null;
  mediaBytes(partPath: string): Uint8Array;
  metafileSvg(partPath: string): Uint8Array | undefined;
  /**
   * serialize the presentation back to .pptx bytes, edits included. Normal
   * autofit text the edits changed is fitted with the registered faces, or
   * with `options.fonts` alone when given.
   */
  save(options?: SavePresentationOptions): Uint8Array;
  insertText(storyId: string, index: number, text: string, style?: TextStyle): TextReceipt;
  /** `insertText` with the boundary's stage timings attached. */
  insertTextProfiled(
    storyId: string,
    index: number,
    text: string,
    style?: TextStyle
  ): Profiled<TextReceipt>;
  deleteText(storyId: string, start: number, end: number): TextReceipt;
  deleteTextProfiled(storyId: string, start: number, end: number): Profiled<TextReceipt>;
  formatText(storyId: string, start: number, end: number, patch: TextStylePatch): TextReceipt;
  setStoryParagraphs(storyId: string, paragraphs: readonly TextParagraphDraft[]): StorySnapshot;
  insertParagraphBreak(storyId: string, index: number): TextReceipt;
  /** Sets the alignment of every paragraph the range touches; `null` restores
   *  the inherited value. */
  setParagraphAlignment(
    storyId: string,
    start: number,
    end: number,
    alignment: ParagraphAlignment | null
  ): TextReceipt;
  /** Numbers or bullets every paragraph the range touches and keeps its text, where `setStoryParagraphs` replaces it; `null` restores the inherited bullet. */
  setParagraphBullet(
    storyId: string,
    start: number,
    end: number,
    bullet: ParagraphBullet | null
  ): TextReceipt;
  insertTableRow(slideId: string, shapeId: string, index: number, position: 'before' | 'after', cells?: readonly string[]): TableReceipt;
  deleteTableRow(slideId: string, shapeId: string, index: number): TableReceipt;
  insertTableColumn(slideId: string, shapeId: string, index: number, position: 'before' | 'after', cells?: readonly string[], width?: 'split' | 'copy'): TableReceipt;
  deleteTableColumn(slideId: string, shapeId: string, index: number): TableReceipt;
  /** Throws the refusal the matching table edit would throw, without changing the deck. */
  checkTableEdit(method: 'insertTableRow' | 'deleteTableRow' | 'insertTableColumn' | 'deleteTableColumn', slideId: string, shapeId: string, index: number, position?: 'before' | 'after', cells?: readonly string[], width?: 'split' | 'copy'): void;
  insertSlide(
    index: number,
    layoutPartPath?: string,
    options?: { instantiatePlaceholders?: boolean }
  ): SlideReceipt;
  insertSlideProfiled(
    index: number,
    layoutPartPath?: string,
    options?: { instantiatePlaceholders?: boolean }
  ): Profiled<SlideReceipt>;
  duplicateSlide(slideId: string, toIndex: number): SlideReceipt;
  deleteSlide(slideId: string): SlideReceipt;
  moveSlide(slideId: string, toIndex: number): SlideReceipt;
  /**
   * Changes the size of every slide, in EMU; shapes keep their position and size.
   * Each side must be 914400 to 51206400.
   */
  setSlideSize(width: number, height: number): SlideSizeReceipt;
  /** Sets a slide's speaker notes; empty text clears them. */
  setSlideNotes(slideId: string, text: string): void;
  /** Leaves a slide out of the slide show, or puts it back in. */
  setSlideHidden(slideId: string, hidden: boolean): SlideHiddenReceipt;
  /** Gives every listed slide the same transition, as one undo step; `null` removes it. */
  setSlideTransition(slideIds: readonly string[], transition: SlideTransition | null): SlideTransitionReceipt;
  setSlideLayout(slideId: string, layoutId: string, mapping?: Array<[string, string]>): void;
  addTextBox(slideId: string, draft: ShapeDraft): ShapeReceipt;
  addTextBoxProfiled(slideId: string, draft: ShapeDraft): Profiled<ShapeReceipt>;
  addShape(slideId: string, draft: PresetShapeDraft): ShapeReceipt;
  addLine(slideId: string, draft: LineDraft): ShapeReceipt;
  addPicture(slideId: string, draft: PictureDraft): ShapeReceipt;
  addTable(slideId: string, draft: TableDraft): ShapeReceipt;
  setShapeFill(slideId: string, shapeId: string, color: string | null): ShapeFillReceipt;
  setShapeStroke(
    slideId: string,
    shapeId: string,
    stroke: ShapeStroke
  ): ShapeStrokeReceipt;
  setShapeAdjust(
    slideId: string,
    shapeId: string,
    adjustments: Record<string, number>
  ): ShapeAdjustReceipt;
  /** Groups two or more shapes of the slide, on the layer of the topmost one. */
  groupShapes(slideId: string, shapeIds: string[]): ShapeReceipt;
  /** Puts the shapes of a group back on the slide, where the group drew them. */
  ungroupShapes(slideId: string, shapeId: string): UngroupReceipt;
  /** Turns a shape around its center to `degrees` clockwise. Tables and charts cannot be rotated. */
  setShapeRotation(slideId: string, shapeId: string, degrees: number): ShapeRotationReceipt;
  removeShape(slideId: string, shapeId: string): ShapeReceipt;
  /** Moves a shape to the top of its slide's paint order (drawn last). */
  bringShapeToFront(slideId: string, shapeId: string): ShapeZOrderReceipt;
  /** Moves a shape to the bottom of its slide's paint order (drawn first). */
  sendShapeToBack(slideId: string, shapeId: string): ShapeZOrderReceipt;
  /** Swaps a shape one step later in its slide's paint order. */
  bringShapeForward(slideId: string, shapeId: string): ShapeZOrderReceipt;
  /** Swaps a shape one step earlier in its slide's paint order. */
  sendShapeBackward(slideId: string, shapeId: string): ShapeZOrderReceipt;
  /** Adds a slide comment; coordinates are EMU. */
  addComment(
    slideId: string,
    comment: {
      author: string;
      initials?: string;
      text: string;
      created: string;
      xEmu?: number;
      yEmu?: number;
    }
  ): CommentReceipt;
  /** Replies to a root comment in either flavor. */
  replyToComment(
    commentId: string,
    reply: { author: string; initials?: string; text: string; created: string }
  ): CommentReceipt;
  /** Resolves or reopens a modern comment. */
  setCommentStatus(commentId: string, resolved: boolean): CommentReceipt;
  /** Moves a root comment on its slide; coordinates are safe integer EMU. */
  setCommentPosition(commentId: string, position: { xEmu: number; yEmu: number }): CommentReceipt;
  removeComment(commentId: string): CommentReceipt;
  /** Only legal while the deck has no comments. */
  setCommentFlavor(flavor: CommentFlavor): CommentFlavor;
  comments(): CommentSnapshot[];
  moveShape(slideId: string, shapeId: string, x: number, y: number): TransformReceipt;
  moveShapeProfiled(
    slideId: string,
    shapeId: string,
    x: number,
    y: number
  ): Profiled<TransformReceipt>;
  resizeShape(slideId: string, shapeId: string, width: number, height: number): TransformReceipt;
  setShapeRect(slideId: string, shapeId: string, rect: ShapeRect): TransformReceipt;
  canUndo(): boolean;
  canRedo(): boolean;
  undoCaptureMode(): UndoCaptureMode;
  setUndoCaptureMode(mode: UndoCaptureMode): void;
  addUndoBoundary(): void;
  undo(): HistoryResult;
  /** `undo` with undo, snapshot and serialize time measured at the boundary. */
  undoProfiled(): Profiled<HistoryResult, HistoryProfile>;
  redo(): HistoryResult;
  encodeStateVector(): Uint8Array;
  encodeStateAsUpdate(remoteStateVector?: Uint8Array): Uint8Array;
  encodeDiff(remoteStateVector: Uint8Array): Uint8Array;
  applyUpdate(update: Uint8Array): DeckSnapshot;
  onUpdate(
    listener: (update: Uint8Array, origin: CollaborationUpdateOrigin) => void
  ): () => void;
  dispose(): void;
}

let initialized = false;

/** @internal */
export class PresentationPeerError extends Error {
  constructor(readonly code: string, message: string) {
    super(message);
    this.name = 'PresentationPeerError';
  }
}

const replayMethods = [
  'insertText', 'deleteText', 'formatText', 'setStoryParagraphs', 'insertParagraphBreak', 'setParagraphAlignment', 'setParagraphBullet',
  'insertTableRow', 'deleteTableRow', 'insertTableColumn', 'deleteTableColumn',
  'insertSlide', 'duplicateSlide', 'deleteSlide', 'moveSlide', 'setSlideNotes', 'setSlideSize', 'setSlideHidden', 'setSlideTransition', 'setSlideLayout', 'addTextBox', 'addShape', 'addLine', 'addPicture', 'addTable', 'groupShapes', 'ungroupShapes',
  'removeShape', 'moveShape', 'resizeShape', 'setShapeRect', 'setShapeFill', 'setShapeStroke',
  'setShapeAdjust', 'setShapeRotation', 'bringShapeToFront', 'sendShapeToBack', 'bringShapeForward', 'sendShapeBackward',
  'addComment', 'replyToComment', 'setCommentStatus', 'setCommentPosition', 'removeComment',
  'setCommentFlavor', 'propose', 'acceptProposal', 'rejectProposal', 'applyEdits',
  'addUndoBoundary', 'undo', 'redo',
] as const satisfies readonly (keyof PresentationHandle)[];

/** @internal */
export type PresentationReplayOp = {
  [K in typeof replayMethods[number]]: { method: K; args: Parameters<PresentationHandle[K]> }
}[typeof replayMethods[number]];

/** @internal */
export interface PresentationReplayOutcome {
  result: unknown;
  applied: boolean;
  changedTargets: string[];
  canUndo: boolean;
  canRedo: boolean;
}

/** @internal */
export interface PresentationReplayEnvelope {
  sequence: number;
  baseVersion: string;
  op: PresentationReplayOp;
  expectedOutcome?: PresentationReplayOutcome | null;
}

/** @internal */
export interface PresentationReplayReply {
  sequence: number;
  revision: number;
  version: string;
  engineVersion: string;
  consumed: boolean;
  outcome: PresentationReplayOutcome;
}

/** @internal */
export type PresentationPeerHandle = Pick<PresentationHandle,
  'clientId' | 'snapshot' | 'story' | 'anchorCaret' | 'resolveCaretAnchor' | 'version' |
  'readContent' | 'findText' | 'exportStructured' | 'exportMarkdown' | 'validateEdits' |
  'searchText' | 'isProposalsAvailable' | 'listProposals' | 'previewProposal' |
  'layoutProposalSlide' | 'layoutProposalDiffSlide' | 'layoutProposalDiffSlideById' | 'proposalSlideStrip' | 'layoutSlide' | 'renderPng' | 'hitTest' |
  'mediaBytes' | 'metafileSvg' | 'save' | 'canUndo' | 'canRedo' | 'undoCaptureMode' | 'onUpdate' | 'dispose'
>;

type PeerMode = { kind: 'baseline' } | { kind: 'peer'; identity: string };
type PeerInternals = {
  registerFonts(): Promise<void>;
  adopt(): void;
  hydration(): string;
  metadata(): PresentationMetadata;
  displayListJson(slideIndex: number): string;
  replay(envelope: PresentationReplayEnvelope, captured?: (reply: PresentationReplayReply) => void): PresentationReplayReply;
};
const peerInternals = new WeakMap<PresentationPeerHandle, PeerInternals>();

function peerInternal(handle: PresentationPeerHandle): PeerInternals {
  const internal = peerInternals.get(handle);
  if (!internal) throw new PresentationPeerError('stage', 'Presentation is not a retained replay handle');
  return internal;
}

/** @internal */
export function openPresentationReplayBaseline(
  bytes: Uint8Array, options: OpenPresentationOptions = {}
): PresentationPeerHandle {
  try {
    return openPresentationInternal(bytes, options, { kind: 'baseline' });
  } catch (error) {
    throw peerError(error);
  }
}

/** @internal */
export function openPresentationPeerDeck(
  bytes: Uint8Array, identity: string, options: Omit<OpenPresentationOptions, 'clientId'> = {}
): PresentationPeerHandle {
  try {
    return openPresentationInternal(bytes, options, { kind: 'peer', identity });
  } catch (error) {
    throw peerError(error);
  }
}

/** @internal */
export function registerPresentationPeerFonts(handle: PresentationPeerHandle): Promise<void> {
  return peerInternal(handle).registerFonts();
}

/** @internal */
export function adoptPresentationPeerIdentity(handle: PresentationPeerHandle): void {
  peerInternal(handle).adopt();
}

/** @internal */
export function presentationPeerHydration(handle: PresentationPeerHandle): string {
  return peerInternal(handle).hydration();
}

/** @internal */
export function presentationPeerMetadata(handle: PresentationPeerHandle): PresentationMetadata {
  return peerInternal(handle).metadata();
}

/** @internal */
export function presentationPeerDisplayListJson(handle: PresentationPeerHandle, slideIndex: number): string {
  return peerInternal(handle).displayListJson(slideIndex);
}

/** @internal */
export function replayPresentation(
  handle: PresentationPeerHandle, envelope: PresentationReplayEnvelope,
  captured?: (reply: PresentationReplayReply) => void
): PresentationReplayReply {
  return peerInternal(handle).replay(envelope, captured);
}

type SessionMetadataDocument = PptxDocument & { sessionMetadataJson(): string };
type PresentationMetadata = {
  slides: { id: string; index: number; name: string | null; layoutPartPath: string | null; hidden?: boolean }[];
  layouts?: {
    partPath: string;
    name: string | null;
    layoutType: string | null;
    masterPartPath?: string | null;
  }[];
  size: { width: number; height: number };
};
type PptxStoryFormattingTarget = { slideId: string; shapeId: string; storyId: string };
type StoryFormattingDocument = PptxDocument & { storyFormattingJson(args: string): string };

export function presentationStoryFormatting(handle: PresentationHandle, target: PptxStoryFormattingTarget): StorySnapshot {
  const context = presentationContexts.get(handle);
  if (!context) throw new Error('Presentation story formatting is unavailable');
  return context.jsonWasmCall(() => (context.doc as StoryFormattingDocument).storyFormattingJson(JSON.stringify({
    slideId: target.slideId, shapeId: target.shapeId, storyId: target.storyId,
  })));
}

export function presentationDeleteTextJoiningParagraphs(
  handle: PresentationHandle, storyId: string, start: number, end: number
): TextReceipt {
  const context = presentationContexts.get(handle);
  if (!context || context.peer) throw new Error('Presentation paragraph joining is unavailable');
  return context.jsonWasmCall(() => context.doc.deleteTextJson(JSON.stringify({
    storyId, start, end, allowParagraphJoin: true,
  })), true);
}

/** @internal */
export function presentationReplaceText(
  handle: PresentationHandle, storyId: string, start: number, end: number, text: string,
  style?: TextStyle, colorChosen = false
): TextReceipt {
  const context = presentationContexts.get(handle);
  if (!context || context.peer) throw new Error('Presentation text replacement is unavailable');
  return context.jsonWasmCall(() => context.doc.insertTextJson(JSON.stringify({
    storyId, index: start, replaceEnd: end, text, colorChosen, style,
  })), true);
}

const metadataSymbol = Symbol.for('@betteroffice/pptx/presentation-metadata');

export function presentationMetadata(handle: PresentationHandle): PresentationMetadata {
  const context = presentationContexts.get(handle);
  if (context) {
    return context.jsonWasmCall(() => (context.doc as SessionMetadataDocument).sessionMetadataJson());
  }
  const read = (handle as unknown as Record<symbol, (() => PresentationMetadata) | undefined>)[metadataSymbol];
  if (read) return read();
  throw new Error('Presentation metadata is unavailable');
}

/** @experimental */
export function presentationDisplayListJson(handle: PresentationHandle, slideIndex: number): string {
  const context = presentationContexts.get(handle);
  if (!context) throw new Error('Presentation display list is unavailable');
  return context.wasmCall(() => context.renderer.layoutSlideJson(context.doc, slideIndex));
}

/** @internal Renders one tentative shape rectangle without changing the presentation. */
export function presentationShapeRectPreview(
  handle: PresentationHandle, slideId: string, shapeId: string, rect: ShapeRect,
): SlideDisplayList {
  const context = presentationContexts.get(handle);
  if (!context) throw new Error('Presentation shape preview is unavailable');
  return context.jsonWasmCall(() => context.renderer.previewShapeRectJson(
    context.doc, { slideId, shapeId, ...rect },
  ));
}

export function isProposalsAvailable(): boolean {
  return typeof PptxDocument.prototype.proposeJson === 'function'
    && typeof PptxRenderer.prototype.layoutProposalSlideJson === 'function';
}
let initialization: Promise<void> | undefined;

export function initWasm(
  input?: WasmInitInput
): Promise<void> {
  if (initialized) return Promise.resolve();
  if (initialization) return initialization;
  let asset: URL | undefined;
  initialization = initWasmModule({ module_or_path: input ?? packagedWasmInput(asset = wasmAssetUrl()) }).then(
    () => {
      initialized = true;
    },
    (error: unknown) => {
      initialization = undefined;
      const failure = engineStartError(error);
      if (failure !== error) throw failure;
      throw asset && engineKind !== 'native' ? packagedWasmError(asset, error) : toError(error);
    }
  );
  return initialization;
}

export function isWasmAvailable(): boolean {
  return typeof WebAssembly === 'object';
}

export function wasmVersion(): string {
  requireInitialized();
  return rendererVersion();
}

export function inspectPresentation(
  bytes: Uint8Array,
  options: InspectPresentationOptions = {}
): unknown {
  requireInitialized();
  return call(() => options.includeMedia === false
    ? parsePptxJsonWithoutMedia(bytes)
    : parsePptxJson(bytes));
}

/** @internal */
export function inspectPresentationLayouts(bytes: Uint8Array): ReturnType<PresentationHandle['layouts']> {
  type LayoutShape = { id: number; name: string; placeholder?: { placeholderType: string | null; index: number | null } | null; children?: LayoutShape[] };
  const placeholders = (shapes: LayoutShape[]): ReturnType<PresentationHandle['layouts']>[number]['placeholders'] => shapes.flatMap(shape => [
    ...(shape.placeholder ? [{ id: String(shape.id), name: shape.name, type: shape.placeholder.placeholderType, idx: shape.placeholder.index }] : []),
    ...placeholders(shape.children ?? []),
  ]);
  const parsed = inspectPresentation(bytes, { includeMedia: false }) as {
    layouts: Array<{ partPath: string; name: string | null; layoutType: string | null; masterPartPath: string | null; shapes: LayoutShape[] }>;
    masters: Array<{ partPath: string; layoutPartPaths: string[] }>;
  };
  return parsed.layouts.map(layout => ({
    id: layout.partPath, name: layout.name, type: layout.layoutType,
    masterId: layout.masterPartPath ?? parsed.masters.find(master => master.layoutPartPaths.includes(layout.partPath))?.partPath ?? null,
    placeholders: placeholders(layout.shapes),
  }));
}

type ExportOutcome<T> = { ok: true; content: T } | { ok: false; failure: PptxExportFailure };

function exported<T>(operation: () => string): T {
  const outcome = jsonCall<ExportOutcome<T>>(operation);
  if (!outcome.ok) throw new PptxExportError(outcome.failure);
  return outcome.content;
}

/**
 * Exports PPTX bytes as structured content whose anchors address the returned snapshot. No
 * session, DOM or font is involved. Throws `PptxExportError` for refused options and an `Error`
 * for bytes that are not a readable PPTX.
 */
export async function exportPptxStructured(
  bytes: Uint8Array,
  options: PptxExportOptions = {}
): Promise<PptxStructuredContent> {
  await initWasm();
  const json = requestJson(options);
  return exported(() => exportPptxStructuredJson(bytes, json));
}

/** Exports PPTX bytes as Markdown with snapshot anchors. */
export async function exportPptxMarkdown(
  bytes: Uint8Array,
  options: PptxExportOptions = {},
  markdownOptions: PptxMarkdownOptions = {}
): Promise<PptxMarkdownContent> {
  await initWasm();
  const json = requestJson(options);
  const markdownJson = requestJson(markdownOptions);
  return exported(() => exportPptxMarkdownJson(bytes, json, markdownJson));
}

/**
 * Renders structured content (schema version 1) as Markdown. Content the renderer cannot trust
 * refuses with `invalid-content`.
 */
export async function renderPptxMarkdown(
  content: PptxStructuredContent,
  options: PptxMarkdownOptions = {}
): Promise<PptxMarkdownContent> {
  await initWasm();
  const json = requestJson(options);
  return exported(() => renderPptxMarkdownJson(JSON.stringify(content), json));
}

export function decodeTiffImage(bytes: Uint8Array): Uint8Array {
  requireInitialized();
  return construct(() => decodeTiffPng(bytes));
}

export function openPresentation(
  bytes: Uint8Array,
  options: OpenPresentationOptions = {}
): PresentationHandle {
  return openPresentationInternal(bytes, options);
}

function openPresentationInternal(
  bytes: Uint8Array, options: OpenPresentationOptions, peer?: PeerMode
): PresentationHandle {
  requireInitialized();
  if (options.clientId !== undefined && options.clientId >= OPEN_SYNC_CLIENT) {
    const message = 'client id must be a positive safe integer below Number.MAX_SAFE_INTEGER - 1';
    throw peer ? new PresentationPeerError('clientId', message) : new Error(message);
  }
  const copyPeerFace = (font: PngFontFace, fallback: boolean) => {
    const bytes = new Uint8Array(fontFaceBytes(font));
    const { family, bold, italic, face } = font;
    return { family, bold, italic, bytes, face, fallback };
  };
  const faces = peer ? [
    ...(options.fonts ?? []).map((face) => copyPeerFace(face, false)),
    ...(options.fallbackFonts ?? []).map((face) => copyPeerFace(face, true)),
  ] : [];
  const peerUpdate = peer && options.initialUpdate !== undefined
    ? options.initialUpdate : undefined;
  const collaborationClientId = peer ? options.clientId : options.clientId ?? clientId();
  const doc = construct(() => peer
    ? peer.kind === 'baseline'
      ? PptxDocument.openReplayBaseline(bytes, collaborationClientId, peerUpdate)
      : PptxDocument.openPeerDeckJson(bytes, peer.identity, peerUpdate)
    : options.initialUpdate === undefined
      ? PptxDocument.openCollaborative(bytes, collaborationClientId!)
      : PptxDocument.openCollaborativeFromUpdate(
          options.initialUpdate,
          collaborationClientId!,
          bytes
        )
  );
  let renderer: PptxRenderer;
  try {
    renderer = construct(() => new PptxRenderer());
  } catch (error) {
    try { doc.free(); } catch {}
    throw peer ? peerError(error) : error;
  }
  const exportFaces = new Map<number, PngFontFace & { id: number; fallback?: boolean }>();
  const keepFace = (id: number, font: PngFontFace, bytes: Uint8Array, fallback: boolean) => {
    const { family, bold = false, italic = false, face } = font;
    exportFaces.set(id, { id, family, bold, italic, bytes: bytes.slice(), fallback, ...(face && { face }) });
    return id;
  };
  const registerAndKeepFace = (font: PngFontFace, bytes: Uint8Array, fallback = false) =>
    keepFace(registerFont(renderer, font, bytes, fallback), font, bytes, fallback);

  if (!peer) {
    try {
      for (const face of options.fonts ?? []) registerAndKeepFace(face, fontFaceBytes(face));
      for (const face of options.fallbackFonts ?? []) registerAndKeepFace(face, fontFaceBytes(face), true);
    } catch (error) {
      try { renderer.free(); } catch {}
      try { doc.free(); } catch {}
      throw error;
    }
  }
  const listeners = new Map<
    number,
    (update: Uint8Array, origin: CollaborationUpdateOrigin) => void
  >();
  const pendingUpdates: Array<{
    update: Uint8Array;
    origin: CollaborationUpdateOrigin;
  }> = [];
  let nextListenerId = 0;
  let disposed = false;
  let observerInstalled = false;
  let wasmCallDepth = 0;
  let flushingUpdates = false;

  const assertAlive = (): void => {
    if (disposed) throw new Error('presentation handle is disposed');
  };

  const flushUpdates = (): void => {
    if (disposed || flushingUpdates || wasmCallDepth !== 0) return;
    flushingUpdates = true;
    try {
      while (!disposed && pendingUpdates.length > 0) {
        const event = pendingUpdates.shift();
        if (!event) break;
        for (const [id, listener] of [...listeners]) {
          if (disposed) return;
          if (listeners.get(id) !== listener) continue;
          try {
            listener(event.update.slice(), event.origin);
          } catch {}
        }
      }
    } finally {
      flushingUpdates = false;
      if (disposed) pendingUpdates.length = 0;
    }
  };

  const drainWasmUpdates = (): void => {
    if (!observerInstalled || disposed) return;
    while (true) {
      const encoded = doc.drainUpdateEvent();
      if (encoded.byteLength === 0) return;
      const origin = encoded[0];
      if (origin !== 0 && origin !== 1) {
        throw new Error(`pptx wasm returned unknown update origin ${origin}`);
      }
      pendingUpdates.push({
        update: encoded.subarray(1),
        origin: origin === 0 ? 'local' : 'remote',
      });
    }
  };

  const wasmCall = <T,>(operation: () => T, drainUpdates = false): T => {
    assertAlive();
    wasmCallDepth += 1;
    try {
      let result: T | undefined;
      let failure: unknown;
      let failed = false;
      try {
        result = operation();
      } catch (error) {
        failure = error;
        failed = true;
      }
      if (drainUpdates) {
        try {
          drainWasmUpdates();
        } catch (error) {
          if (!failed) {
            failure = error;
            failed = true;
          }
        }
      }
      if (failed) throw toError(failure);
      return result as T;
    } finally {
      wasmCallDepth -= 1;
      if (wasmCallDepth === 0) flushUpdates();
    }
  };

  const jsonWasmCall = <T,>(operation: () => string, drainUpdates = false): T =>
    wasmCall(() => JSON.parse(operation()) as T, drainUpdates);

  const proposalMedia = (diff: ProposalDiffSlide): ProposalDiffSlide => {
    const media: NonNullable<ProposalDiffSlide['media']> = [];
    for (const assetId of frameAssetIds(diff.frame)) {
      if (assetId.startsWith('pending-media:')) continue;
      try {
        let source = wasmCall(() => doc.mediaBytes(assetId));
        if (isTiff(source) && source.byteLength <= MAX_TIFF_BYTES) source = decodeTiffImage(source);
        const bytes = metafileImageBytes(source, () => wasmCall(() => doc.metafileSvg(assetId)));
        if (!bytes.byteLength) continue;
        media.push({ assetId, bytes: new Uint8Array(bytes).buffer });
      } catch {}
    }
    return { ...diff, media };
  };

  const ensureUpdateObserver = (): void => {
    if (observerInstalled) return;
    wasmCall(() => doc.startUpdateObservation());
    observerInstalled = true;
  };

  const clearUnusedUpdateObserver = (): void => {
    if (!observerInstalled || listeners.size > 0 || disposed) return;
    pendingUpdates.length = 0;
    wasmCall(() => doc.clearUpdateObservation());
    observerInstalled = false;
  };

  const sourceBytes = peer || options.retainSource === false ? undefined : new Uint8Array(bytes);
  let collaborative = false;
  const handle: PresentationHandle = {
    fork() {
      assertAlive();
      if (!sourceBytes) throw new Error('Presentation source is unavailable for fork');
      const forked = openPresentation(sourceBytes, { initialUpdate: handle.encodeStateAsUpdate() });
      if (collaborative) forked.setCollaborative();
      return forked;
    },
    setCollaborative() {
      collaborative = true;
      wasmCall(() => doc.setCollaborative());
    },
    isCollaborative() {
      return collaborative;
    },
    layouts() {
      assertAlive();
      if (!sourceBytes) throw new Error('Presentation source is unavailable for layouts');
      return inspectPresentationLayouts(sourceBytes);
    },
    isProposalsAvailable,
    propose(agentId, note, edits) {
      return jsonWasmCall(() => doc.proposeJson(JSON.stringify({ agentId, note, edits })));
    },
    listProposals() {
      return isProposalsAvailable() ? jsonWasmCall(() => doc.listProposalsJson()) : [];
    },
    previewProposal(id) {
      return jsonWasmCall(() => doc.previewProposalJson(JSON.stringify({ id })));
    },
    proposalSlideStrip(id) {
      if (!isProposalsAvailable() || typeof doc.proposalSlideStripJson !== 'function') return [];
      return jsonWasmCall(() => doc.proposalSlideStripJson(id));
    },
    layoutProposalDiffSlideById(id, slideId) {
      if (!isProposalsAvailable() || typeof renderer.layoutProposalDiffSlideByIdJson !== 'function') {
        throw new Error('Proposal slide previews are unavailable');
      }
      return proposalMedia(jsonWasmCall<ProposalDiffSlide>(() => renderer.layoutProposalDiffSlideByIdJson(doc, id, slideId)));
    },
    layoutProposalDiffSlide(id, slideIndex) {
      return proposalMedia(jsonWasmCall<ProposalDiffSlide>(() => renderer.layoutProposalDiffSlideJson(doc, id, slideIndex)));
    },
    layoutProposalSlide(id, slideIndex) {
      return jsonWasmCall(() => renderer.layoutProposalSlideJson(doc, id, slideIndex));
    },
    acceptProposal(id, options) {
      return jsonWasmCall(() => doc.acceptProposalJson(JSON.stringify({ id, force: options?.force ?? false })), true);
    },
    rejectProposal(id) {
      return jsonWasmCall(() => doc.rejectProposalJson(JSON.stringify({ id })));
    },
    get clientId(): number {
      return wasmCall(() => doc.clientId);
    },
    snapshot(): DeckSnapshot {
      return jsonWasmCall(() => doc.snapshotJson());
    },
    story(storyId: string): StorySnapshot {
      return jsonWasmCall(() => doc.storyJson(JSON.stringify({ storyId })));
    },
    anchorCaret(storyId, index): PptxCaretAnchor {
      return jsonWasmCall(() => doc.anchorCaretJson(JSON.stringify({ storyId, index })));
    },
    resolveCaretAnchor(anchor): number | null {
      return jsonWasmCall(() =>
        doc.resolveCaretAnchorJson(
          JSON.stringify({ storyId: anchor.storyId, position: anchor.position })
        )
      );
    },
    version(): string {
      return wasmCall(() => doc.documentVersion());
    },
    readContent(request = {}) {
      const json = requestJson(request);
      return jsonWasmCall(() => doc.readContentJson(json));
    },
    readCommandContent(request = {}) {
      const json = requestJson(request);
      return jsonWasmCall(() => doc.readCommandContentJson(json));
    },
    historyStep(direction) {
      return jsonWasmCall(() => direction === 'undo' ? doc.undoReceiptJson() : doc.redoReceiptJson(), true);
    },
    findText(request) {
      const json = requestJson(request);
      return jsonWasmCall(() => doc.findTextJson(json));
    },
    exportStructured(options = {}) {
      const json = requestJson(options);
      return jsonWasmCall(() => doc.exportStructuredJson(json));
    },
    exportMarkdown(options = {}, markdownOptions = {}) {
      const json = requestJson(options);
      const markdownJson = requestJson(markdownOptions);
      return jsonWasmCall(() => doc.exportMarkdownJson(json, markdownJson));
    },
    validateEdits(request) {
      const json = requestJson(request);
      return jsonWasmCall(() => doc.validateEditsJson(json));
    },
    applyEdits(request) {
      const json = requestJson(request);
      return jsonWasmCall(() => doc.applyEditsJson(json), true);
    },
    searchText(query, options = {}) {
      if (!query) return [];
      const limit = options.limit ?? Number.POSITIVE_INFINITY;
      if ((!Number.isSafeInteger(limit) && limit !== Number.POSITIVE_INFINITY) || limit < 0) {
        throw new RangeError('search limit must be a non-negative safe integer');
      }
      return jsonWasmCall(() =>
        doc.searchTextJson(JSON.stringify({
          query,
          caseSensitive: options.caseSensitive ?? false,
          limit: Number.isFinite(limit) ? Math.min(limit, 0xffffffff) : undefined,
        }))
      );
    },
    registerFont(face: PptxFontFace): number {
      return wasmCall(() => registerAndKeepFace(face, fontFaceBytes(face)));
    },
    registerFallbackFont(face: PptxFontFace): number {
      return wasmCall(() => registerAndKeepFace(face, fontFaceBytes(face), true));
    },
    replaceExportFace(family: string, bytes: Uint8Array, keep?: (face: { id: number; bold?: boolean; italic?: boolean }) => boolean): void {
      upgradeExportFaces(exportFaces.values(), family, bytes, keep);
      releasePng(doc);
    },
    renderPng(target: PptxPngTarget, options: PptxPngOptions = {}): Promise<Uint8Array> {
      let slide: number;
      let slideId: string;
      try {
        assertAlive();
        if (typeof target !== 'object' || target === null || Object.keys(target).length !== 1 || !('slide' in target)) {
          throw new TypeError('target must be { slide } with a slide index or ID');
        }
        const slides = jsonWasmCall<DeckSnapshot>(() => doc.snapshotJson()).slides;
        const key = target.slide;
        if (typeof key === 'string') {
          slide = slides.findIndex((candidate) => candidate.id === key);
          if (slide < 0) throw new RangeError(`no slide with ID ${JSON.stringify(key)}`);
        } else if (typeof key === 'number' && Number.isInteger(key)) {
          if (key < 0 || key >= slides.length) throw new RangeError(`slide index ${key} out of range for ${slides.length} slide(s)`);
          slide = key;
        } else throw new TypeError('slide must be an ID (string) or an index (number)');
        slideId = slides[slide]!.id;
      } catch (error) {
        return Promise.reject(error);
      }
      const context = presentationContexts.get(handle);
      const pictures = context?.pngPictures;
      return renderEnginePng({
        doc, renderer,
        ...(context?.fontPolicy ? { fontPolicy: context.fontPolicy } : {}),
        ...(context?.appFontFaces ? { appFontFaces: true } : {}),
        ...(context?.loadHostFontFace ? { loadHostFontFace: context.loadHostFontFace } : {}),
        displayList: (index) => jsonWasmCall<SlideDisplayList>(() => renderer.exportSlideJson(doc, index)),
        media: (assetId, deadline) => {
          assertAlive();
          let source: Uint8Array;
          try {
            source = wasmCall(() => doc.mediaBytes(assetId));
            if (isTiff(source) && source.byteLength <= MAX_TIFF_BYTES) source = decodeTiffImage(source);
          } catch { return undefined; }
          if (pictures) return isVectorMetafile(source)
            ? pictures.convertMetafile(assetId, source, deadline).catch(() => undefined) : source;
          return exportPictureBytes(source, () => {
            try { return wasmCall(() => doc.metafileSvg(assetId)); } catch { return undefined; }
          });
        },
        decodeSvg: pictures?.decodeSvg,
        pictureProgress: pictures?.progress,
        fonts: () => [...exportFaces.values()],
      }, { slide, id: slideId }, pictures?.signal ? { ...options, signal: pictures.signal } : options)
        .then((bytes) => { assertAlive(); return bytes; }, (error) => { assertAlive(); throw error; });
    },
    layoutSlide(slideIndex: number): SlideDisplayList {
      return jsonWasmCall(() => renderer.layoutSlideJson(doc, slideIndex));
    },
    layoutSlideProfiled(slideIndex: number): ProfiledLayout {
      return jsonWasmCall(() => renderer.layoutSlideProfiledJson(doc, slideIndex));
    },
    hitTest(x: number, y: number): HitTestResult | null {
      return wasmCall(() => hitTest(renderer, x, y));
    },
    mediaBytes(partPath: string): Uint8Array {
      return wasmCall(() => doc.mediaBytes(partPath));
    },
    metafileSvg(partPath: string): Uint8Array | undefined {
      return wasmCall(() => doc.metafileSvg(partPath));
    },
    save(options?: SavePresentationOptions): Uint8Array {
      if (!options) return wasmCall(() => renderer.saveBytes(doc));
      const saver = construct(() => new PptxRenderer());
      try {
        for (const face of options.fonts) wasmCall(() => registerFont(saver, face, fontFaceBytes(face)));
        for (const face of options.fallbackFonts ?? []) wasmCall(() => registerFont(saver, face, fontFaceBytes(face), true));
        return wasmCall(() => saver.saveBytes(doc));
      } finally {
        saver.free();
      }
    },
    insertText(storyId, index, text, style = {}): TextReceipt {
      return jsonWasmCall(
        () => doc.insertTextJson(JSON.stringify({ storyId, index, text, style })),
        true
      );
    },
    insertTextProfiled(storyId, index, text, style = {}): Profiled<TextReceipt> {
      return jsonWasmCall(
        () => doc.insertTextProfiledJson(JSON.stringify({ storyId, index, text, style })),
        true
      );
    },
    deleteText(storyId, start, end): TextReceipt {
      return jsonWasmCall(
        () => doc.deleteTextJson(JSON.stringify({ storyId, start, end })),
        true
      );
    },
    deleteTextProfiled(storyId, start, end): Profiled<TextReceipt> {
      return jsonWasmCall(
        () => doc.deleteTextProfiledJson(JSON.stringify({ storyId, start, end })),
        true
      );
    },
    formatText(storyId, start, end, patch): TextReceipt {
      return jsonWasmCall(
        () => doc.formatTextJson(JSON.stringify({ storyId, start, end, patch })),
        true
      );
    },
    insertParagraphBreak(storyId, index): TextReceipt {
      return jsonWasmCall(
        () => doc.insertParagraphBreakJson(JSON.stringify({ storyId, index })),
        true
      );
    },
    setParagraphAlignment(storyId, start, end, alignment): TextReceipt {
      return jsonWasmCall(
        () =>
          doc.setParagraphAlignmentJson(JSON.stringify({ storyId, start, end, alignment })),
        true
      );
    },
    setParagraphBullet(storyId, start, end, bullet): TextReceipt {
      return jsonWasmCall(
        () => doc.setParagraphBulletJson(JSON.stringify({ storyId, start, end, bullet })),
        true
      );
    },
    insertTableRow(slideId, shapeId, index, position, cells): TableReceipt {
      return jsonWasmCall(() => doc.insertTableRowJson(JSON.stringify({ slideId, shapeId, index, position, cells })), true);
    },
    checkTableEdit(method, slideId, shapeId, index, position, cells, width): void {
      const edit = { insertTableRow: 'insertRow', deleteTableRow: 'deleteRow', insertTableColumn: 'insertColumn', deleteTableColumn: 'deleteColumn' }[method];
      wasmCall(() => doc.checkTableEditJson(JSON.stringify({ edit, slideId, shapeId, index, position, cells, width })));
    },
    deleteTableRow(slideId, shapeId, index): TableReceipt {
      return jsonWasmCall(() => doc.deleteTableRowJson(JSON.stringify({ slideId, shapeId, index })), true);
    },
    insertTableColumn(slideId, shapeId, index, position, cells, width): TableReceipt {
      return jsonWasmCall(() => doc.insertTableColumnJson(JSON.stringify({ slideId, shapeId, index, position, cells, width })), true);
    },
    deleteTableColumn(slideId, shapeId, index): TableReceipt {
      return jsonWasmCall(() => doc.deleteTableColumnJson(JSON.stringify({ slideId, shapeId, index })), true);
    },
    insertSlide(index, layoutPartPath, options): SlideReceipt {
      return jsonWasmCall(
        () =>
          doc.insertSlideJson(
            JSON.stringify({
              index,
              layoutPartPath: layoutPartPath ?? null,
              ...(options?.instantiatePlaceholders ? { instantiatePlaceholders: true } : {}),
            })
          ),
        true
      );
    },
    setStoryParagraphs(storyId, paragraphs): StorySnapshot {
      return jsonWasmCall(() => doc.setStoryParagraphsJson(JSON.stringify({ storyId, paragraphs })), true);
    },
    duplicateSlide(slideId, toIndex): SlideReceipt {
      return jsonWasmCall(() => doc.duplicateSlideJson(JSON.stringify({ slideId, toIndex })), true);
    },
    insertSlideProfiled(index, layoutPartPath, options): Profiled<SlideReceipt> {
      return jsonWasmCall(
        () =>
          doc.insertSlideProfiledJson(
            JSON.stringify({
              index,
              layoutPartPath: layoutPartPath ?? null,
              ...(options?.instantiatePlaceholders ? { instantiatePlaceholders: true } : {}),
            })
          ),
        true
      );
    },
    deleteSlide(slideId): SlideReceipt {
      return jsonWasmCall(() => doc.deleteSlideJson(JSON.stringify({ slideId })), true);
    },
    moveSlide(slideId, toIndex): SlideReceipt {
      return jsonWasmCall(
        () => doc.moveSlideJson(JSON.stringify({ slideId, toIndex })),
        true
      );
    },
    setSlideLayout(slideId, layoutId, mapping = []): void {
      const targets = mapping.map(([shape, target]) => {
        if (!/^\d+$/u.test(target) || !Number.isSafeInteger(Number(target)) || Number(target) > 0xffffffff) throw new Error('Invalid layout placeholder ID');
        return [shape, Number(target)];
      });
      jsonWasmCall(() => doc.setSlideLayoutJson(JSON.stringify({ slideId, layoutPartPath: layoutId, mapping: targets })), true);
    },
    setSlideSize(width, height): SlideSizeReceipt {
      return jsonWasmCall(() => doc.setSlideSizeJson(JSON.stringify({ width, height })), true);
    },
    setSlideNotes(slideId, text): void {
      jsonWasmCall(() => doc.setSlideNotesJson(JSON.stringify({ slideId, text })), true);
    },
    setSlideHidden(slideId, hidden): SlideHiddenReceipt {
      return jsonWasmCall(() => doc.setSlideHiddenJson(JSON.stringify({ slideId, hidden })), true);
    },
    setSlideTransition(slideIds, transition): SlideTransitionReceipt {
      return jsonWasmCall(() => doc.setSlideTransitionJson(JSON.stringify({ slideIds, transition })), true);
    },
    addComment(slideId, comment): CommentReceipt {
      return jsonWasmCall(
        () =>
          doc.addCommentJson(
            JSON.stringify({
              slideId,
              author: comment.author,
              initials: comment.initials ?? '',
              text: comment.text,
              created: comment.created,
              xEmu: comment.xEmu ?? 0,
              yEmu: comment.yEmu ?? 0,
            })
          ),
        true
      );
    },
    replyToComment(commentId, reply): CommentReceipt {
      return jsonWasmCall(
        () =>
          doc.replyToCommentJson(
            JSON.stringify({
              commentId,
              author: reply.author,
              initials: reply.initials ?? '',
              text: reply.text,
              created: reply.created,
            })
          ),
        true
      );
    },
    setCommentPosition(commentId, position): CommentReceipt {
      if (!Number.isSafeInteger(position.xEmu) || !Number.isSafeInteger(position.yEmu)) {
        throw new Error('Comment coordinates must be safe integer EMU');
      }
      return jsonWasmCall(
        () => doc.setCommentPositionJson(JSON.stringify({ commentId, ...position })), true
      );
    },
    setCommentStatus(commentId, resolved): CommentReceipt {
      return jsonWasmCall(
        () => doc.setCommentStatusJson(JSON.stringify({ commentId, resolved })),
        true
      );
    },
    removeComment(commentId): CommentReceipt {
      return jsonWasmCall(() => doc.removeCommentJson(JSON.stringify({ commentId })), true);
    },
    setCommentFlavor(flavor): CommentFlavor {
      return jsonWasmCall(() => doc.setCommentFlavorJson(JSON.stringify({ flavor })), true);
    },
    comments(): CommentSnapshot[] {
      return jsonWasmCall(() => doc.commentsJson());
    },
    addTextBox(slideId, draft): ShapeReceipt {
      return jsonWasmCall(() => doc.addTextBoxJson(JSON.stringify({ slideId, draft })), true);
    },
    addTextBoxProfiled(slideId, draft): Profiled<ShapeReceipt> {
      return jsonWasmCall(
        () => doc.addTextBoxProfiledJson(JSON.stringify({ slideId, draft })),
        true
      );
    },
    addShape(slideId, draft): ShapeReceipt {
      return jsonWasmCall(() => doc.addShapeJson(JSON.stringify({ slideId, draft })), true);
    },
    addLine(slideId, draft): ShapeReceipt {
      if (draft.detour != null && !Number.isFinite(draft.detour)) {
        throw new Error('connector detour must be a finite number');
      }
      return jsonWasmCall(() => doc.addLineJson(JSON.stringify({ slideId, draft })), true);
    },
    addPicture(slideId, draft): ShapeReceipt {
      return jsonWasmCall(() => doc.addPictureJson(JSON.stringify({ slideId, ...draft })), true);
    },
    addTable(slideId, draft): ShapeReceipt {
      return jsonWasmCall(() => doc.addTableJson(JSON.stringify({ slideId, draft })), true);
    },
    setShapeFill(slideId, shapeId, color): ShapeFillReceipt {
      return jsonWasmCall(
        () => doc.setShapeFillJson(JSON.stringify({ slideId, shapeId, color })),
        true
      );
    },
    setShapeStroke(slideId, shapeId, stroke): ShapeStrokeReceipt {
      return jsonWasmCall(
        () => doc.setShapeStrokeJson(JSON.stringify({ slideId, shapeId, stroke })),
        true
      );
    },
    setShapeAdjust(slideId, shapeId, adjustments): ShapeAdjustReceipt {
      return jsonWasmCall(
        () => doc.setShapeAdjustJson(JSON.stringify({ slideId, shapeId, adjustments })),
        true
      );
    },
    groupShapes(slideId, shapeIds): ShapeReceipt {
      return jsonWasmCall(() => doc.groupShapesJson(JSON.stringify({ slideId, shapeIds })), true);
    },
    ungroupShapes(slideId, shapeId): UngroupReceipt {
      return jsonWasmCall(() => doc.ungroupShapesJson(JSON.stringify({ slideId, shapeId })), true);
    },
    setShapeRotation(slideId, shapeId, degrees): ShapeRotationReceipt {
      return jsonWasmCall(
        () => doc.setShapeRotationJson(JSON.stringify({ slideId, shapeId, degrees })),
        true
      );
    },
    removeShape(slideId, shapeId): ShapeReceipt {
      return jsonWasmCall(
        () => doc.removeShapeJson(JSON.stringify({ slideId, shapeId })),
        true
      );
    },
    bringShapeToFront(slideId, shapeId): ShapeZOrderReceipt {
      return jsonWasmCall(
        () => doc.bringShapeToFrontJson(JSON.stringify({ slideId, shapeId })),
        true
      );
    },
    sendShapeToBack(slideId, shapeId): ShapeZOrderReceipt {
      return jsonWasmCall(
        () => doc.sendShapeToBackJson(JSON.stringify({ slideId, shapeId })),
        true
      );
    },
    bringShapeForward(slideId, shapeId): ShapeZOrderReceipt {
      return jsonWasmCall(
        () => doc.bringShapeForwardJson(JSON.stringify({ slideId, shapeId })),
        true
      );
    },
    sendShapeBackward(slideId, shapeId): ShapeZOrderReceipt {
      return jsonWasmCall(
        () => doc.sendShapeBackwardJson(JSON.stringify({ slideId, shapeId })),
        true
      );
    },
    moveShape(slideId, shapeId, x, y): TransformReceipt {
      return jsonWasmCall(
        () => doc.moveShapeJson(JSON.stringify({ slideId, shapeId, x, y })),
        true
      );
    },
    moveShapeProfiled(slideId, shapeId, x, y): Profiled<TransformReceipt> {
      return jsonWasmCall(
        () => doc.moveShapeProfiledJson(JSON.stringify({ slideId, shapeId, x, y })),
        true
      );
    },
    resizeShape(slideId, shapeId, width, height): TransformReceipt {
      return jsonWasmCall(
        () => doc.resizeShapeJson(JSON.stringify({ slideId, shapeId, width, height })),
        true
      );
    },
    setShapeRect(slideId, shapeId, rect): TransformReceipt {
      return jsonWasmCall(
        () => doc.setShapeRectJson(JSON.stringify({ slideId, shapeId, rect })),
        true
      );
    },
    canUndo(): boolean {
      return wasmCall(() => doc.canUndo());
    },
    canRedo(): boolean {
      return wasmCall(() => doc.canRedo());
    },
    undoCaptureMode(): UndoCaptureMode {
      return wasmCall(() => doc.undoCaptureMode()) as UndoCaptureMode;
    },
    setUndoCaptureMode(mode): void {
      wasmCall(() => doc.setUndoCaptureMode(mode));
    },
    addUndoBoundary(): void {
      wasmCall(() => doc.addUndoBoundary());
    },
    undo(): HistoryResult {
      return jsonWasmCall(() => doc.undoJson(), true);
    },
    undoProfiled(): Profiled<HistoryResult, HistoryProfile> {
      return jsonWasmCall(() => doc.undoProfiledJson(), true);
    },
    redo(): HistoryResult {
      return jsonWasmCall(() => doc.redoJson(), true);
    },
    encodeStateVector(): Uint8Array {
      return wasmCall(() => doc.encodeStateVector());
    },
    encodeStateAsUpdate(remoteStateVector?: Uint8Array): Uint8Array {
      return wasmCall(() =>
        remoteStateVector === undefined
          ? doc.encodeStateAsUpdate()
          : doc.encodeDiff(remoteStateVector)
      );
    },
    encodeDiff(remoteStateVector): Uint8Array {
      return wasmCall(() => doc.encodeDiff(remoteStateVector));
    },
    applyUpdate(update): DeckSnapshot {
      return jsonWasmCall(() => doc.applyUpdateJson(update), true);
    },
    onUpdate(listener): () => void {
      assertAlive();
      if (typeof listener !== 'function') throw new TypeError('update listener must be a function');
      const id = nextListenerId++;
      listeners.set(id, listener);
      try {
        ensureUpdateObserver();
      } catch (error) {
        listeners.delete(id);
        throw error;
      }
      let subscribed = true;
      return () => {
        if (!subscribed) return;
        subscribed = false;
        listeners.delete(id);
        clearUnusedUpdateObserver();
      };
    },
    dispose(): void {
      if (disposed) return;
      disposed = true;
      faces.length = 0;
      listeners.clear();
      pendingUpdates.length = 0;
      let disposalError: unknown;
      if (observerInstalled) {
        try {
          doc.clearUpdateObservation();
        } catch (error) {
          disposalError = error;
        }
        observerInstalled = false;
      }
      try {
        releasePng(doc);
      } catch (error) {
        disposalError ??= error;
      }
      try {
        renderer.free();
      } catch (error) {
        disposalError ??= error;
      }
      try {
        doc.free();
      } catch (error) {
        disposalError ??= error;
      }
      if (disposalError !== undefined) throw toError(disposalError);
    },
  };
  if (engineKind === 'native') {
    type PdfResult = Awaited<ReturnType<NonNullable<PresentationHandle['exportPdf']>>>;
    handle.exportPdf = async (optionsJson) => wasmCall(() => {
      const exporter = new PptxRenderer() as PptxRenderer & {
        exportPdf(document: PptxDocument, optionsJson: string): PdfResult;
      };
      try {
        for (const face of exportFaces.values()) {
          registerFont(exporter, face, fontFaceBytes(face), face.fallback);
        }
        return exporter.exportPdf(doc, optionsJson);
      } finally {
        exporter.free();
      }
    });
  }
  presentationContexts.set(handle, { doc, renderer, wasmCall, jsonWasmCall, peer: Boolean(peer) });
  Object.defineProperty(handle, Symbol.for('@betteroffice/pptx/slide-layout-cache'), {
    value: {
      snapshot: (): { snapshot: DeckSnapshot; keys: Record<string, string> } =>
        jsonWasmCall(() => renderer.snapshotWithLayoutKeysJson(doc)),
      key: (index: number): string =>
        wasmCall(() => renderer.slideLayoutKey(doc, index)),
      activate: (slideId: string, key: string): boolean =>
        wasmCall(() => renderer.setActiveSlide(doc, slideId, key)),
      hitTest: (slideId: string, x: number, y: number): HitTestResult | null =>
        wasmCall(() => hitTestSlide(renderer, doc, slideId, x, y)),
    },
  });
  if (peer) {
    let stage: 'deck' | 'registering' | 'fonts' | 'ready' | 'failed' = 'deck';
    let manifest = '';
    let hydration: string | undefined;
    let replaying = false;

    const failStage = (error: unknown): never => {
      stage = 'failed';
      faces.length = 0;
      try { handle.dispose(); } catch {}
      throw peerError(error);
    };
    const requireStage = (expected: 'deck' | 'registering' | 'fonts' | 'ready' | 'failed'): void => {
      if (disposed || stage !== expected) {
        throw new PresentationPeerError('stage', `Presentation peer requires ${expected} stage`);
      }
    };

    peerInternals.set(handle, {
      metadata() {
        requireStage('ready');
        return jsonWasmCall(() => (doc as SessionMetadataDocument).sessionMetadataJson());
      },
      displayListJson(slideIndex) {
        requireStage('ready');
        return wasmCall(() => renderer.layoutSlideJson(doc, slideIndex));
      },
      async registerFonts() {
        try {
          requireStage('deck');
          stage = 'registering';
          const entries = [];
          for (const face of faces) {
            const digest = await globalThis.crypto.subtle.digest('SHA-256', face.bytes);
            requireStage('registering');
            entries.push({
              family: face.family, bold: face.bold ?? false, italic: face.italic ?? false,
              fallback: face.fallback,
              fingerprint: Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, '0')).join(''),
            });
          }
          manifest = JSON.stringify(entries);
          wasmCall(() => {
            for (const face of faces) registerAndKeepFace(face, face.bytes, face.fallback);
            if (peer.kind === 'peer') doc.registerPeerFontsJson(manifest);
          });
          faces.length = 0;
          stage = 'fonts';
        } catch (error) {
          return failStage(error);
        }
      },
      adopt() {
        try {
          requireStage('fonts');
          if (peer.kind !== 'peer') {
            throw new PresentationPeerError('stage', 'Only a peer can adopt identity');
          }
          wasmCall(() => doc.adoptPeerIdentity());
          stage = 'ready';
        } catch (error) {
          return failStage(error);
        }
      },
      hydration() {
        if (peer.kind !== 'baseline') {
          throw new PresentationPeerError('stage', 'Only the worker baseline can capture hydration');
        }
        if (hydration !== undefined) {
          requireStage('ready');
          return hydration;
        }
        try {
          requireStage('fonts');
          hydration = wasmCall(() => doc.peerHydrationJson(manifest));
          stage = 'ready';
          return hydration;
        } catch (error) {
          return failStage(error);
        }
      },
      replay(envelope, captured) {
        requireStage('ready');
        if (replaying || flushingUpdates) {
          throw new PresentationPeerError('stage', 'Presentation replay cannot reenter');
        }
        replaying = true;
        try {
          const ownedJson = requestJson(envelope);
          return wasmCall(() => {
            const reply = JSON.parse(doc.replayJson(ownedJson)) as PresentationReplayReply;
            freezeReplayValue(reply);
            captured?.(reply);
            return reply;
          }, true);
        } finally {
          replaying = false;
        }
      },
    });
    for (const method of [
      ...replayMethods, 'insertTextProfiled', 'deleteTextProfiled', 'insertSlideProfiled',
      'addTextBoxProfiled', 'moveShapeProfiled', 'undoProfiled', 'applyUpdate',
      'setUndoCaptureMode', 'registerFont', 'registerFallbackFont', 'historyStep', 'readCommandContent',
    ] as const) {
      Object.defineProperty(handle, method, {
        value: () => { throw new PresentationPeerError('stage', 'Retained presentations require ordered replay'); },
      });
    }
  }
  return handle;
}

function freezeReplayValue(value: unknown): void {
  if (value === null || typeof value !== 'object') return;
  for (const child of Object.values(value)) freezeReplayValue(child);
  Object.freeze(value);
}

function peerError(error: unknown): PresentationPeerError {
  const mapped = toError(error);
  return mapped instanceof PresentationPeerError
    ? mapped : new PresentationPeerError('engine', mapped.message);
}

/** JSON for a host request; `JSON.stringify` would turn NaN and infinities into `null`. */
function requestJson(request: unknown): string {
  return JSON.stringify(request, (_key, value: unknown) => {
    if (typeof value === 'number' && !Number.isFinite(value)) {
      throw new RangeError('host requests must not contain NaN or infinite numbers');
    }
    return value;
  });
}

function registerFont(renderer: PptxRenderer, face: PptxFontFace, bytes: Uint8Array, fallback = false): number {
  try {
    const register = fallback ? renderer.registerFallbackFont : renderer.registerFont;
    return register.call(renderer, face.family, face.bold ?? false, face.italic ?? false, bytes);
  } catch (error) {
    throw toError(error);
  }
}

function requireInitialized(): void {
  if (!initialized) throw new Error('pptx wasm is not initialized; call initWasm() first');
}

function clientId(): number {
  const random = globalThis.crypto;
  if (!random || typeof random.getRandomValues !== 'function') {
    throw new Error('crypto.getRandomValues is required to generate a collaboration client ID');
  }
  const values = new Uint32Array(2);
  let value: number;
  do {
    random.getRandomValues(values);
    value = (values[0] & 0x1fffff) * 0x1_0000_0000 + values[1];
  } while (value === 0 || value >= OPEN_SYNC_CLIENT);
  return value;
}

function construct<T>(operation: () => T): T {
  try {
    return operation();
  } catch (error) {
    throw toError(error);
  }
}

function jsonCall<T>(operation: () => string): T {
  try {
    return JSON.parse(operation()) as T;
  } catch (error) {
    throw toError(error);
  }
}

function call<T>(operation: () => string): T {
  return jsonCall(operation);
}

function toError(error: unknown): Error {
  if (error instanceof PresentationPeerError) return error;
  if (error !== null && typeof error === 'object' && 'name' in error &&
      error.name === 'PresentationPeerError' && 'code' in error && typeof error.code === 'string' &&
      'message' in error && typeof error.message === 'string') {
    return new PresentationPeerError(error.code, error.message);
  }
  if (error instanceof Error) return error;
  if (typeof error === 'string') {
    try {
      const parsed = JSON.parse(error);
      if (parsed.code === 'proposalPictureMediaTooLarge' && typeof parsed.totalBytes === 'number') {
        return new ProposalPictureMediaTooLargeError(parsed.totalBytes, parsed.limitBytes);
      }
      if (parsed.code === 'staleProposal' && Array.isArray(parsed.targets)
          && parsed.targets.every((target: unknown) => typeof target === 'string')) {
        return new StaleProposalError(parsed.targets);
      }
    } catch {}
  }
  return Object.assign(new Error(typeof error === 'string' ? error : String(error)), { cause: error });
}
