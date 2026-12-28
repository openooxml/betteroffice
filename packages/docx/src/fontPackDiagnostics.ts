import type { FontPackDiagnostic } from '@betteroffice/shared/fontPackDiagnostics';
import { importFonts } from '@betteroffice/shared/office-session/fontModules';

export type { FontPackDiagnostic };

/** The installed font add-on packages that cannot be used, and why; their faces are substituted. */
export async function fontPackDiagnostics(): Promise<FontPackDiagnostic[]> {
  return (await importFonts()).checkFontPacks();
}
