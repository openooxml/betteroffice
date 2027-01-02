import type { FontPackDiagnostic } from '@betteroffice/shared/fontPackDiagnostics';
import { importFonts } from '@betteroffice/shared/office-session/fontModules';
export {
  default,
  XlsxDocument,
  XlsxSnapshotBuilder,
  allocationFailure,
  decodeFontFace,
  delocalizeFormula,
  displayListCellLimit,
  exportXlsxMarkdownJson,
  exportXlsxStructuredJson,
  install_panic_hook,
  localizeFormula,
  renderXlsxMarkdownJson,
} from './generated/xlsx_wasm.js';
export type { InitInput } from './generated/xlsx_wasm.js';

/** Which engine this build links; the native package builds these sources with its own engine module. */
export const engineKind: 'wasm' | 'native' = 'wasm';

/** The installed font add-on packages that cannot be used, and why; their faces are substituted. */
export async function fontPackDiagnostics(): Promise<FontPackDiagnostic[]> {
  return (await importFonts()).checkFontPacks();
}
