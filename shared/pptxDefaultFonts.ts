import type { FontPack } from '@betteroffice/fonts/options';
import type { FontFaceRequest } from './fontFaceRequest';

export type BundledFontPolicy = { kind: 'bundled'; packs: FontPack[]; baseUrl?: string };
export type FontPolicy = BundledFontPolicy | { kind: 'host' };
export type FontPolicyOption = { fontPolicy?: FontPolicy; appFontFaces?: true };

export interface RequestedFontFace {
  family: string;
  bold: boolean;
  italic: boolean;
  scripts?: string[];
}

export interface DefaultFontFace {
  family: string;
  bold: boolean;
  italic: boolean;
  bytes: ArrayBuffer;
  kind?: 'primary' | 'coverage';
  paintFamily?: string;
  /** A lighter family's regular face drawn at its own weight whatever weight the run claims. */
  ownWeight?: boolean;
}

/** A default face the worker registered; its bytes reach the main thread only in the install request. */
export type DefaultFontLanding = Omit<DefaultFontFace, 'bytes' | 'paintFamily'>;

export interface DefaultFontPayload {
  defaultFonts?: DefaultFontLanding[];
}

export const defaultFontInstaller = 'pptxDefaultFontInstaller';

export type DefaultFontInstallation = {
  [defaultFontInstaller]?: (
    faces: readonly DefaultFontFace[], allowed?: (family: string) => boolean,
  ) => Promise<readonly DefaultFontFace[] | void>;
};

export interface DefaultFontInstallRequest {
  id: number;
  faces: DefaultFontFace[];
}

export const fontFaceLoader = 'pptxFontFaceLoader';
export const HOST_FONT_MAX_BYTES = 64 * 1024 * 1024;

export type HostFontLookup = FontFaceRequest & (
  | { kind: 'primary' }
  | { kind: 'coverage'; script: string }
  | { kind: 'glyph' | 'last-resort'; office: 'powerpoint' }
);

export type HostFontFaceLoader = (request: HostFontLookup) => Promise<DefaultFontFace | null>;
export type FontFaceLookup = FontFaceRequest | HostFontLookup;
export type FontFaceLoadRequest = FontFaceLookup & { id: number };
export type FontFaceLoading = {
  [fontFaceLoader]?: (request: FontFaceLookup, retry?: () => void) => Promise<ArrayBuffer | DefaultFontFace | null>;
};

export const missingFontPackReporter = 'pptxMissingFontPack';
export type MissingFontPackReporting = { [missingFontPackReporter]?: (error: Error) => void };

/** Marks a bundled face descriptor whose `baseUrl` is the font source's root, read in the versioned pack layout. */
export const versionedBundledRoot = Symbol.for('betteroffice.pptx.versionedBundledRoot');

export function isMissingFontPack(error: unknown): error is Error {
  return error instanceof Error && 'code' in error && error.code === 'MissingFontPack';
}

export function hostFallbackFamily(request: Exclude<HostFontLookup, { kind: 'primary' }>): string {
  const kind = request.kind === 'coverage' ? `coverage-${request.script}` : request.kind;
  const family = request.family.trim().toLowerCase();
  return family ? `bo-pptx-${kind} ${family}` : `bo-pptx-${kind}`;
}
