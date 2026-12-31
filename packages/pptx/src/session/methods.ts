import type { MethodPolicies, SessionState } from '@betteroffice/shared/office-session';
import type { FontCdnConfiguration } from '@betteroffice/shared/office-session/fontCdn';
import type {
  PptxEditRequest,
  PptxEditResult,
  PptxFindRequest,
  PptxFindResult,
  PptxReadRequest,
  PptxReadResult,
  PptxValidationResult,
} from '../edits';
import type { SlideDisplayList } from '../types';
import type { OpenPresentationOptions } from '../wasm/loader';
import type { PptxPngOptions, PptxPngTarget } from '../wasm/pngOptions';

/** PNG options a session call carries; an abort signal stays on the caller's side. */
export type PresentationPngOptions = Omit<PptxPngOptions, 'signal'>;

/** @experimental */
export interface PresentationFrame {
  displayList: SlideDisplayList;
  version: string;
  epoch: number;
  slideIndex: number;
  media: ReadonlyMap<string, Uint8Array>;
}

/** @experimental */
export type PresentationWireFrame = Omit<PresentationFrame, 'displayList' | 'media'> & {
  displayList: ArrayBuffer;
  media: { assetId: string; bytes: ArrayBuffer }[];
};

/**
 * A transferable font face.
 * @experimental
 */
export interface PresentationSessionFont {
  family: string;
  bytes: ArrayBuffer;
  bold?: boolean;
  italic?: boolean;
}

/**
 * Structured-cloneable presentation open options.
 * @experimental
 */
export interface PresentationSessionOpenOptions
  extends Omit<OpenPresentationOptions, 'fonts' | 'fallbackFonts'> {
  fonts?: readonly PresentationSessionFont[];
  fallbackFonts?: readonly PresentationSessionFont[];
  wasm?: ArrayBuffer | WebAssembly.Module;
  /** @internal */
  fontCdn?: FontCdnConfiguration;
}

/**
 * Slide metadata without layout; indices are zero-based.
 * @experimental
 */
export interface PresentationSlideSummary {
  id: string;
  index: number;
  name: string | null;
  layoutPartPath: string | null;
  /** Left out of the slide show; omitted when it is shown. */
  hidden?: boolean;
}

export interface PresentationSlideLayoutSummary {
  partPath: string;
  name: string | null;
  layoutType: string | null;
  masterPartPath?: string | null;
}

/**
 * Presentation projection; version counts applied batches and size is in EMU.
 * @experimental
 */
export type PresentationSessionState = Omit<SessionState, 'stage'> & {
  format: 'pptx';
  stage: 'preview' | 'ready' | 'failed';
  slides: PresentationSlideSummary[];
  size: { width: number; height: number };
};

/**
 * Presentation change notifications after applied batches.
 * @experimental
 */
export interface PresentationSessionEvents {
  /** `size` comes with a change of the slide size. */
  changed: { version: number; dirty: boolean; size?: { width: number; height: number } };
}

/**
 * Presentation RPC methods; engine version tokens remain strings.
 * @experimental
 */
export type PresentationSessionMethods = {
  open(bytes: ArrayBuffer, options?: PresentationSessionOpenOptions): PresentationSessionState;
  version(): string;
  readContent(request?: PptxReadRequest): PptxReadResult;
  findText(request: PptxFindRequest): PptxFindResult;
  validateEdits(request: PptxEditRequest): PptxValidationResult;
  applyEdits(request: PptxEditRequest): PptxEditResult;
  frame(slideIndex: number): PresentationWireFrame;
  slides(): PresentationSlideSummary[];
  slideSize(): { width: number; height: number };
  save(): ArrayBuffer;
  /** Draws a slide as PNG bytes in the session's engine, with the faces it measured with. */
  renderPng(target: PptxPngTarget, options?: PresentationPngOptions): ArrayBuffer;
  dispose(): void;
};

/** Exhaustive RPC names used by the session client. */
export const PRESENTATION_SESSION_METHODS = {
  open: true,
  version: true,
  readContent: true,
  findText: true,
  validateEdits: true,
  applyEdits: true,
  frame: true,
  slides: true,
  slideSize: true,
  save: true,
  renderPng: true,
  dispose: true,
} satisfies { readonly [K in keyof PresentationSessionMethods]-?: true };

/** Non-reorderable policies preserve call order across all lanes. */
export const PRESENTATION_SESSION_POLICIES: MethodPolicies<PresentationSessionMethods> = {
  open: { lane: 'interactive' },
  version: { lane: 'interactive' },
  readContent: { lane: 'interactive' },
  findText: { lane: 'interactive' },
  validateEdits: { lane: 'interactive' },
  applyEdits: { lane: 'input', mutates: true, userInput: true },
  frame: { lane: 'interactive', reframes: true, key: 'frame', replaceableBy: 'frame' },
  slides: { lane: 'interactive' },
  slideSize: { lane: 'interactive' },
  save: { lane: 'interactive' },
  renderPng: { lane: 'interactive', reorderable: false },
  dispose: { lane: 'interactive' },
};
