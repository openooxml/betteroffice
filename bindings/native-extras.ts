import type { Allowances, Extra, Internal } from '../scripts/raw-engine-surface';
import type { DocxNativeExtras, NativeExtras, PptxNativeExtras, XlsxNativeExtras } from './native-extras-types';

/** Exactly one reason per declared extra: a missing or excess key is a type error. */
export type ExtraReasons<E extends NativeExtras> = {
  functions: { [K in keyof E['functions']]-?: Extra };
  members: { [C in keyof E['members']]-?: { [M in keyof E['members'][C]]-?: Extra } };
};

const fontPacks = {
  configureFontPacks: { reason: 'points the native engine at the installed font add-on packages', backs: 'the font pack loading of the engine module' },
  fontPackDiagnosticsJson: { reason: 'reports the font packs configureFontPacks left out', backs: 'fontPackDiagnostics()' },
} as const satisfies Record<string, Extra>;

export const xlsxExtras = {
  functions: {
    ...fontPacks,
    engineVersion: { reason: 'native-only engine version; no wasm equivalent mapped yet', pending: 'item 8' },
    engineHeapLiveBytes: { reason: 'native-only heap reporting; no wasm equivalent mapped yet', pending: 'item 8' },
    setHeapLimit: { reason: 'native-only heap budget; no wasm equivalent mapped yet', pending: 'item 8' },
  },
  members: {
    XlsxDocument: {
      exportPdf: { reason: 'prints worksheets with the native PDF painter', backs: 'exportPdf' },
      renderPngTarget: { reason: 'renders in the native rasterizer instead of the wasm canvas path', backs: 'renderPng' },
      renderPngTargetReport: { reason: 'renderPngTarget plus the pictures it leaves out, for the native PNG diagnostics', backs: 'renderPng' },
    },
  },
} satisfies ExtraReasons<XlsxNativeExtras>;

const ANSWER_AS_TEXT: Extra = { reason: 'answers with JSON text; the browser engine answers the same question with a Hyperfly message', backs: 'the renderer functions of the engine module' };

const DECK_AS_TEXT: Extra = { reason: 'answers with JSON text; the browser engine answers the same question with a Hyperfly message', backs: 'the deck functions of the engine module' };

const COMMAND_AS_TEXT: Extra = { reason: 'takes a command as JSON text; the browser engine takes the same command as a Hyperfly message', backs: 'runCommand() and runProfiledCommand() of the engine module' };
const PLACE_AS_TEXT: Extra = { reason: 'takes and gives places in a text as JSON text; the browser engine takes and gives them as plain values', backs: 'the anchor functions of the engine module' };

export const pptxExtras = {
  functions: {
    ...fontPacks,
    compileSlideJson: { reason: 'lays out one slide given as JSON; the editor lays out the slides of a deck', backs: 'the native package API' },
    engineVersion: { reason: 'native-only engine version; no wasm equivalent mapped yet', pending: 'item 8' },
  },
  members: {
    PptxDocument: {
      insertTextJson: COMMAND_AS_TEXT,
      insertTextProfiledJson: COMMAND_AS_TEXT,
      deleteTextJson: COMMAND_AS_TEXT,
      deleteTextProfiledJson: COMMAND_AS_TEXT,
      formatTextJson: COMMAND_AS_TEXT,
      bringShapeToFrontJson: COMMAND_AS_TEXT,
      sendShapeToBackJson: COMMAND_AS_TEXT,
      bringShapeForwardJson: COMMAND_AS_TEXT,
      sendShapeBackwardJson: COMMAND_AS_TEXT,
      moveShapeJson: COMMAND_AS_TEXT,
      moveShapeProfiledJson: COMMAND_AS_TEXT,
      resizeShapeJson: COMMAND_AS_TEXT,
      setShapeRectJson: COMMAND_AS_TEXT,
      setShapeFillJson: COMMAND_AS_TEXT,
      setShapeStrokeJson: COMMAND_AS_TEXT,
      setShapeAdjustJson: COMMAND_AS_TEXT,
      setShapeRotationJson: COMMAND_AS_TEXT,
      removeShapeJson: COMMAND_AS_TEXT,
      groupShapesJson: COMMAND_AS_TEXT,
      ungroupShapesJson: COMMAND_AS_TEXT,
      setParagraphBulletJson: COMMAND_AS_TEXT,
      setParagraphAlignmentJson: COMMAND_AS_TEXT,
      insertParagraphBreakJson: COMMAND_AS_TEXT,
      setStoryParagraphsJson: COMMAND_AS_TEXT,
      insertSlideJson: COMMAND_AS_TEXT,
      insertSlideProfiledJson: COMMAND_AS_TEXT,
      duplicateSlideJson: COMMAND_AS_TEXT,
      deleteSlideJson: COMMAND_AS_TEXT,
      moveSlideJson: COMMAND_AS_TEXT,
      setSlideLayoutJson: COMMAND_AS_TEXT,
      setSlideNotesJson: COMMAND_AS_TEXT,
      setSlideSizeJson: COMMAND_AS_TEXT,
      setSlideHiddenJson: COMMAND_AS_TEXT,
      setSlideTransitionJson: COMMAND_AS_TEXT,
      addCommentJson: COMMAND_AS_TEXT,
      replyToCommentJson: COMMAND_AS_TEXT,
      setCommentPositionJson: COMMAND_AS_TEXT,
      setCommentStatusJson: COMMAND_AS_TEXT,
      removeCommentJson: COMMAND_AS_TEXT,
      setCommentFlavorJson: COMMAND_AS_TEXT,
      addTextBoxJson: COMMAND_AS_TEXT,
      addTextBoxProfiledJson: COMMAND_AS_TEXT,
      addShapeJson: COMMAND_AS_TEXT,
      addLineJson: COMMAND_AS_TEXT,
      addPictureJson: COMMAND_AS_TEXT,
      addTableJson: COMMAND_AS_TEXT,
      insertTableRowJson: COMMAND_AS_TEXT,
      deleteTableRowJson: COMMAND_AS_TEXT,
      insertTableColumnJson: COMMAND_AS_TEXT,
      deleteTableColumnJson: COMMAND_AS_TEXT,
      undoJson: COMMAND_AS_TEXT,
      undoProfiledJson: COMMAND_AS_TEXT,
      redoJson: COMMAND_AS_TEXT,
      undoReceiptJson: COMMAND_AS_TEXT,
      redoReceiptJson: COMMAND_AS_TEXT,
      checkTableEditJson: COMMAND_AS_TEXT,
      commentsJson: COMMAND_AS_TEXT,
      storyJson: COMMAND_AS_TEXT,
      storyFormattingJson: COMMAND_AS_TEXT,
      anchorCaretJson: PLACE_AS_TEXT,
      resolveCaretAnchorJson: PLACE_AS_TEXT,
      applyUpdateJson: DECK_AS_TEXT,
      snapshotJson: DECK_AS_TEXT,
      changeSnapshotJson: DECK_AS_TEXT,
      sessionMetadataJson: DECK_AS_TEXT,
    },
    PptxRenderer: {
      hitTestJson: ANSWER_AS_TEXT,
      hitTestSlideJson: ANSWER_AS_TEXT,
      requestedFontFacesJson: ANSWER_AS_TEXT,
      layoutSlideJson: ANSWER_AS_TEXT,
      exportSlideJson: ANSWER_AS_TEXT,
      layoutSlideProfiledJson: ANSWER_AS_TEXT,
      layoutProposalSlideJson: ANSWER_AS_TEXT,
      previewShapeRectJson: ANSWER_AS_TEXT,
      snapshotWithLayoutKeysJson: ANSWER_AS_TEXT,
      registerDefaultFonts: { reason: 'registers the bundled faces the native rasterizer needs for a slide', backs: 'renderPng' },
      exportPdf: { reason: 'writes slide layouts with the native PDF painter', backs: 'exportPdf' },
      renderPngTarget: { reason: 'renders in the native rasterizer instead of the wasm canvas path', backs: 'renderPng' },
    },
  },
} satisfies ExtraReasons<PptxNativeExtras>;

export const docxExtras = {
  functions: {
    layout_document_json: { reason: 'lays out a measured document without a session; the editor lays out in its session', backs: 'the native package API' },
    parse_docx_relationships: { reason: 'reads one stage of a document as JSON; the editor reads the whole document', backs: 'the native package API' },
    parse_docx_s2: { reason: 'reads one stage of a document as JSON; the editor reads the whole document', backs: 'the native package API' },
    parse_docx_s3: { reason: 'reads one stage of a document as JSON; the editor reads the whole document', backs: 'the native package API' },
    parse_docx_s4: { reason: 'reads one stage of a document as JSON; the editor reads the whole document', backs: 'the native package API' },
    parse_docx_s5: { reason: 'reads one stage of a document as JSON; the editor reads the whole document', backs: 'the native package API' },
    parse_docx_s6: { reason: 'reads one stage of a document as JSON; the editor reads the whole document', backs: 'the native package API' },
    parse_docx_s7: { reason: 'reads one stage of a document as JSON; the editor reads the whole document', backs: 'the native package API' },
    parse_docx_s8: { reason: 'reads one stage of a document as JSON; the editor reads the whole document', backs: 'the native package API' },
  },
  members: {
    EditSession: {
      renderPngTarget: { reason: 'renders in the native rasterizer instead of the wasm canvas path', backs: 'renderPng' },
      renderPngTargetReport: { reason: 'renderPngTarget plus the pictures it drew as placeholders, for the native PNG diagnostics', backs: 'renderPng' },
      exportPdf: { reason: 'paints pages to PDF in the native PdfPainter instead of the wasm canvas path', backs: 'exportPdf' },
    },
  },
} satisfies ExtraReasons<DocxNativeExtras>;

export const docxWasmOnly = {
  'EditSession.prototype.save_docx_native': { reason: 'exposes the Rust session save for diagnostics', backs: 'the native session save parity test' },
  compare_docx_native: { reason: 'exposes the Rust compare and its native session save for diagnostics', backs: 'the native compare parity test' },
} satisfies Record<string, Extra>;

const ANSWER_MESSAGE: Extra = { reason: 'answers with a Hyperfly message; the native engine answers the same question with JSON text', backs: 'the renderer functions of the engine module' };

const DECK_MESSAGE: Extra = { reason: 'answers with a Hyperfly message; the native engine answers the same question with JSON text', backs: 'the deck functions of the engine module' };
const PLACE_AS_VALUES: Extra = { reason: 'takes and gives places in a text as plain values; the native engine as JSON text', backs: 'the anchor functions of the engine module' };

const COMMAND_MESSAGE: Extra = { reason: 'takes and gives a Hyperfly message; the native engine takes the same command as JSON text', backs: 'runCommand() and runProfiledCommand() of the engine module' };

export const pptxWasmOnly = {
  'PptxDocument.prototype.commandMessage': COMMAND_MESSAGE,
  'PptxDocument.prototype.applyUpdateMessage': DECK_MESSAGE,
  'PptxDocument.prototype.snapshotMessage': DECK_MESSAGE,
  'PptxDocument.prototype.slideSnapshotMessage': DECK_MESSAGE,
  'PptxDocument.prototype.changeMessage': DECK_MESSAGE,
  'PptxDocument.prototype.sessionMetadataMessage': DECK_MESSAGE,
  'PptxDocument.prototype.anchorCaret': PLACE_AS_VALUES,
  'PptxDocument.prototype.resolveCaret': PLACE_AS_VALUES,
  'PptxDocument.prototype.anchorRange': PLACE_AS_VALUES,
  'PptxDocument.prototype.resolveRange': PLACE_AS_VALUES,
  'PptxDocument.prototype.anchorUnits': PLACE_AS_VALUES,
  'PptxDocument.prototype.resolveUnits': PLACE_AS_VALUES,
  'PptxRenderer.prototype.hitTestMessage': ANSWER_MESSAGE,
  'PptxRenderer.prototype.hitTestSlideMessage': ANSWER_MESSAGE,
  'PptxRenderer.prototype.requestedFontFacesMessage': ANSWER_MESSAGE,
  'PptxRenderer.prototype.layoutSlideMessage': ANSWER_MESSAGE,
  'PptxRenderer.prototype.exportSlideMessage': ANSWER_MESSAGE,
  'PptxRenderer.prototype.shownPictures': ANSWER_MESSAGE,
  'PptxRenderer.prototype.layoutSlideProfiledMessage': ANSWER_MESSAGE,
  'PptxRenderer.prototype.layoutProposalSlideMessage': ANSWER_MESSAGE,
  'PptxRenderer.prototype.previewShapeRectMessage': ANSWER_MESSAGE,
  'PptxRenderer.prototype.snapshotWithLayoutKeysMessage': ANSWER_MESSAGE,
} satisfies Record<string, Extra>;

const QUERY_MESSAGE: Extra = { reason: 'takes or gives a Hyperfly message; the native engine answers the same question with JSON text', backs: 'the display-list queries of the browser packages' };

/** Functions of the docx_query module alone. */
export const docxQueryWasmOnly = Object.fromEntries([
  'open_display_list_message', 'update_display_list_message', 'hit_test_regions_message', 'vertical_move_message',
  'range_rects_message', 'range_rects_on_pages_message', 'range_rects_region_message',
].map((name) => [name, QUERY_MESSAGE])) satisfies Record<string, Extra>;

const WASM_CLASSES = {
  xlsx: { wrapped: ['XlsxDocument'], all: ['XlsxDocument', 'XlsxSnapshotBuilder'] },
  pptx: { wrapped: ['PptxDocument'], all: ['PptxDocument', 'PptxRenderer', 'MetafileConverter'] },
  docx: { wrapped: ['RetainedLayoutMeta', 'RunInheritance'], all: ['EditSession', 'RetainedLayoutMeta', 'RunInheritance'] },
} as const;

type Format = keyof typeof WASM_CLASSES;

function wasmInternals(format: Format, level: 'raw' | 'engine'): Record<string, Internal> {
  const internals: Record<string, Internal> = {};
  for (const name of WASM_CLASSES[format].all) {
    if (name === 'MetafileConverter' && level === 'engine') continue;
    internals[`${name}.prototype.__destroy_into_raw`] = { reason: 'wasm-bindgen glue: releases the Rust pointer for free()' };
  }
  for (const name of WASM_CLASSES[format].wrapped) {
    internals[`${name}.__wrap`] = { reason: 'wasm-bindgen glue: wraps a Rust pointer returned by the engine' };
  }
  if (level === 'raw') {
    internals.initSync = { reason: 'wasm-bindgen instantiation; the native binding needs none' };
    internals.default = { reason: 'wasm-bindgen instantiation; the native binding needs none' };
  }
  return internals;
}

/** The binding classes get [Symbol.dispose] from their engine module (shared/nativeDispose.ts), so only the raw binding lacks it. */
const disposeFromEngineModule = (format: Format): Record<string, Extra> => Object.fromEntries(
  WASM_CLASSES[format].all
    .filter((name) => name !== 'MetafileConverter')
    .map((name) => [`${name}.prototype.[Symbol.dispose]`, { reason: 'installed on the binding class by its engine module', backs: 'Symbol.dispose' }]),
);

function flatten(extras: { functions: object; members: object }): Record<string, Extra> {
  const flat: Record<string, Extra> = {};
  for (const [name, extra] of Object.entries(extras.functions)) flat[name] = extra as Extra;
  for (const [className, members] of Object.entries(extras.members)) {
    for (const [name, extra] of Object.entries(members as object)) flat[`${className}.prototype.${name}`] = extra as Extra;
  }
  return flat;
}

const NAPI_INTERNALS: Record<string, Internal> = { __napiBindingTarget: { reason: 'napi-rs loader: which prebuilt binary was loaded' } };

const PANIC_HOOK: Internal = { reason: 'panic-hook installer; runs once when the engine loads' };

const DOCX_WASM_ONLY = {
  read_fields_in_changes: { reason: 'the editor worker, which runs on the wasm engine, sets it for documents opened alone', runtimeOnly: true },
} as const satisfies Record<string, Extra>;

/** Formats whose wasm glue and native binding export install_panic_hook. */
const PANIC_HOOK_FORMATS: Record<Format, { wasm: boolean; native: boolean }> = {
  xlsx: { wasm: true, native: true },
  // pptx has no panic hook on either side.
  pptx: { wasm: false, native: false },
  docx: { wasm: true, native: true },
};

/** Engine module functions whose parameter count differs, per wasm engine module: native init takes no input. */
export function arityAllowances(format: Format): Record<string, Record<string, Extra>> {
  const ignored: Extra = { reason: 'native init ignores the wasm module input', pending: 'item 3' };
  if (format !== 'docx') {
    return {
      [`packages/${format}/src/wasm/engine.ts`]: { default: ignored },
      [`packages/${format}/src/wasm/enginePreflight.ts`]: { default: ignored, initSync: ignored },
    };
  }
  return Object.fromEntries(['Edit', 'Parse', 'Query', 'Opc', 'Preflight']
    .map((name) => [`packages/docx/src/wasm/engine${name}.ts`, { default: ignored, initSync: ignored }]));
}

/** Allowances for the raw compare: wasm-bindgen glue against the napi binding. */
export function rawAllowances(format: Format): Allowances {
  const extras = { xlsx: xlsxExtras, pptx: pptxExtras, docx: docxExtras }[format];
  const wasmOnly: Record<string, Extra> = {
    ...disposeFromEngineModule(format),
    ...(format === 'docx' ? { ...docxWasmOnly, ...docxQueryWasmOnly, ...DOCX_WASM_ONLY } : {}),
    ...(format === 'pptx' ? pptxWasmOnly : {}),
  };
  if (format === 'pptx') wasmOnly.MetafileConverter = { reason: 'metafile conversion runs inside the native engine; no standalone converter', pending: 'item 11' };
  const sharedInternals: Record<string, Internal> = {};
  if (format === 'pptx') sharedInternals['PptxDocument.prototype.applyUpdates'] = { reason: 'applies the updates of a recovered presentation in one step' };
  return {
    nativeOnly: flatten(extras),
    wasmOnly,
    internals: {
      wasm: { ...wasmInternals(format, 'raw'), ...sharedInternals, ...(PANIC_HOOK_FORMATS[format].wasm ? { install_panic_hook: PANIC_HOOK } : {}) },
      native: { ...NAPI_INTERNALS, ...sharedInternals, ...(PANIC_HOOK_FORMATS[format].native ? { install_panic_hook: PANIC_HOOK } : {}) },
    },
  };
}

/** Allowances for the engine modules the packages link: the shims re-export only the shared API. */
export function engineAllowances(format: Format): Allowances {
  const extras = { xlsx: xlsxExtras, pptx: pptxExtras, docx: docxExtras }[format];
  return {
    nativeOnly: flatten({ functions: {}, members: extras.members }),
    wasmOnly: format === 'docx' ? { ...docxWasmOnly, ...DOCX_WASM_ONLY } : format === 'pptx' ? pptxWasmOnly : {},
    internals: { wasm: wasmInternals(format, 'engine'), native: {} },
  };
}

/** Engine module exports whose declared type differs on purpose, per wasm engine module; checked by engine-surface.typecheck.ts. */
export const typeAllowances: Record<string, Record<string, Extra>> = {
  'packages/pptx/src/wasm/engine.ts': {
    metafileSvgBindings: { reason: 'rejects on native: the native engine converts metafiles itself, so there are no converter bindings', pending: 'item 11' },
  },
};
