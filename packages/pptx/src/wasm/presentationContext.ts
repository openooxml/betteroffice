import type { PptxDocument, PptxRenderer } from './generated/pptx_wasm.js';
import type { PresentationHandle } from './loader';
import type { PptxPngEngine } from './enginePng';
import type { FontPolicy, HostFontFaceLoader } from '../../../../shared/pptxDefaultFonts';

export const presentationContexts = new WeakMap<PresentationHandle, {
  doc: PptxDocument;
  renderer: PptxRenderer;
  wasmCall<T>(operation: () => T, drainUpdates?: boolean): T;
  jsonWasmCall<T>(operation: () => string, drainUpdates?: boolean): T;
  peer: boolean;
  fontPolicy?: FontPolicy;
  loadHostFontFace?: HostFontFaceLoader;
  pngPictures?: {
    convertMetafile(assetId: string, source: Uint8Array, deadline: number): Promise<Uint8Array | undefined>;
    decodeSvg?: PptxPngEngine['decodeSvg'];
    progress?(): void;
    signal?: AbortSignal;
  };
}>();
