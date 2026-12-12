export const missingFontPackReporter = 'pptxMissingFontPack';
export type MissingFontPackReporting = { [missingFontPackReporter]?: (error: Error) => void };

/** Marks a bundled face descriptor whose `baseUrl` is the font source's root, read in the versioned pack layout. */
export const versionedBundledRoot = Symbol.for('betteroffice.pptx.versionedBundledRoot');

export function isMissingFontPack(error: unknown): error is Error {
  return error instanceof Error && 'code' in error && error.code === 'MissingFontPack';
}
