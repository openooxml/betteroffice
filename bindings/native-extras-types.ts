import type { CommandKind, ProfiledKind } from '../packages/pptx/src/wasm/editMessages';
import type { XlsxFontFace } from '../packages/xlsx/src/wasm/pngTarget';
import type { PngUnavailablePicture } from '@betteroffice/shared/office-session/pngExportError';

/** What a native binding has beyond the wasm engine it replaces: top-level functions and instance members per class. */
export interface NativeExtras {
  functions: object;
  members: Record<string, object>;
}

/** @internal */
export interface XlsxPdfWarning {
  page: number | null;
  kind: 'image_undecodable' | 'font_substituted' | 'font_collection_index_ignored' | 'font_variation_ignored' | 'font_embedded_whole' | 'link_scheme_rejected' | 'destination_missing' | 'vertical_text_unsupported' | 'op_unsupported' | 'cell_comments_unsupported' | 'print_errors_unsupported' | 'other';
  name: string | null;
}

/** @internal */
export interface XlsxPdfResult {
  bytes: Buffer;
  warnings: XlsxPdfWarning[];
  pageSources: Array<{ sheet: number; page: number }>;
}

/** @internal */
export interface XlsxPdfOptions {
  sheets?: readonly number[];
  includeHidden?: boolean;
  title?: string;
  author?: string;
  fileName?: string;
  date?: string;
  time?: string;
  maxBytes?: number;
  maxPages?: number;
}

export interface XlsxNativeExtras {
  functions: {
    configureFontPacks(latin?: string, intl?: string, cjk?: string): boolean;
    fontPackDiagnosticsJson(): string;
    engineVersion(): string;
    engineHeapLiveBytes(): number;
    setHeapLimit(bytes: number): void;
  };
  members: {
    XlsxDocument: {
      exportPdf(optionsJson: string): XlsxPdfResult;
      renderPngTarget(targetJson: string, optionsJson: string, fonts?: ReadonlyArray<XlsxFontFace>): Uint8Array;
      renderPngTargetReport(targetJson: string, optionsJson: string, fonts?: ReadonlyArray<XlsxFontFace>): { png: Uint8Array; pictures: PngUnavailablePicture[] };
    };
  };
}

/** @internal */
export interface PptxPdfWarning {
  page: number | null;
  kind: 'text_shadow_dropped' | 'effect_dropped' | 'picture_rasterized' | 'image_undecodable' | 'font_substituted' | 'font_collection_index_ignored' | 'font_variation_ignored' | 'font_embedded_whole' | 'link_scheme_rejected' | 'destination_missing' | 'vertical_text_unsupported' | 'op_unsupported' | 'text_unmapped' | 'visibility_unknown' | 'other';
  name: string | null;
}

/** @internal */
export interface PptxPdfResult {
  bytes: Buffer;
  warnings: PptxPdfWarning[];
}

/** @internal */
export interface PptxPdfOptions {
  slides?: readonly number[];
  includeHidden?: boolean;
  title?: string;
  author?: string;
  maxBytes?: number;
}

export interface PptxNativeExtras {
  functions: {
    compileSlideJson(slideJson: string): string;
    configureFontPacks(latin?: string, intl?: string, cjk?: string): boolean;
    fontPackDiagnosticsJson(): string;
    engineVersion(): string;
  };
  members: {
    PptxDocument: Record<`${Exclude<CommandKind, 'checkTableEdit'> | `${ProfiledKind}Profiled`}Json`, (args: string) => string> & {
      checkTableEditJson(args: string): void;
      anchorCaretJson(args: string): string;
      resolveCaretAnchorJson(args: string): string;
      applyUpdateJson(update: Uint8Array): string;
      snapshotJson(): string;
      changeSnapshotJson(slideId?: string): string;
      sessionMetadataJson(): string;
    };
    PptxRenderer: {
      hitTestJson(x: number, y: number): string;
      hitTestSlideJson(document: unknown, id: string, x: number, y: number): string;
      requestedFontFacesJson(document: unknown, slideId?: string | null): string;
      layoutSlideJson(document: unknown, slideIndex: number): string;
      exportSlideJson(document: unknown, slideIndex: number): string;
      layoutSlideProfiledJson(document: unknown, slideIndex: number): string;
      layoutProposalSlideJson(document: unknown, id: string, slideIndex: number): string;
      previewShapeRectJson(document: unknown, request: object): string;
      snapshotWithLayoutKeysJson(document: unknown): string;
      registerDefaultFonts(document: unknown, slide: number): void;
      exportPdf(document: unknown, optionsJson: string): PptxPdfResult;
      renderPngTarget(document: unknown, targetJson: string, optionsJson: string): Uint8Array;
    };
  };
}

/** @internal */
export interface DocxPdfWarning {
  page: number | null;
  kind: 'text_shadow_dropped' | 'effect_dropped' | 'picture_rasterized' | 'image_undecodable' | 'font_substituted' | 'font_collection_index_ignored' | 'font_variation_ignored' | 'font_embedded_whole' | 'link_scheme_rejected' | 'destination_missing' | 'vertical_text_unsupported' | 'op_unsupported' | 'text_unmapped' | 'alt_text_missing' | 'other';
  name: string | null;
}

/** @internal */
export interface DocxPdfResult {
  bytes: Buffer;
  warnings: DocxPdfWarning[];
}

/** @internal */
export interface DocxPdfOptions {
  pages?: readonly number[];
  title?: string;
  author?: string;
  maxBytes?: number;
  tagged?: boolean;
}

export interface DocxNativeExtras {
  functions: {
    layout_document_json(input: string): string;
    parse_docx_relationships(data: Uint8Array): string;
    parse_docx_s2(data: Uint8Array): string;
    parse_docx_s3(data: Uint8Array): string;
    parse_docx_s4(data: Uint8Array): string;
    parse_docx_s5(data: Uint8Array): string;
    parse_docx_s6(data: Uint8Array): string;
    parse_docx_s7(data: Uint8Array): string;
    parse_docx_s8(data: Uint8Array): string;
  };
  members: {
    EditSession: {
      renderPngTarget(displayListJson: string, targetJson: string, optionsJson: string): Uint8Array;
      renderPngTargetReport(displayListJson: string, targetJson: string, optionsJson: string): { png: Uint8Array; pictures: PngUnavailablePicture[]; skippedEffects: string[] };
      exportPdf(displayListJson: string, optionsJson: string): DocxPdfResult;
    };
  };
}
