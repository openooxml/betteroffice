import { commentLiveness } from '../../../../shared/office-session/docxReview';
import type { PngUnavailablePicture } from '../../../../shared/office-session/pngExportError';
import { DocxSectionError, type SectionInfo } from './sections';
import { formattingFailure } from './formattingError';
import { PARAGRAPH_PATCH_WRITER_VERSION, paragraphPatchWriterVersionWire } from '../docx/parseWasm';
import { normalizeSeedError } from './documentToYrs';
import { isBlankCell } from './tableRowSpans';
import { readRetainedLayoutMeta } from './layoutMeta';
import type {
  YrsChangeTarget,
  YrsCommentInfo,
  YrsCommentReceipt,
  YrsDocxHost,
  YrsEngineApplyProfile,
  YrsFormatReceipt,
  YrsLoc,
  YrsOpeningOptions,
  YrsParagraph,
  YrsParagraphAttrs,
  YrsParagraphLength,
  YrsParagraphSpan,
  YrsRawMark,
  YrsRegionLayoutProgress,
  YrsRenderEnv,
  YrsReplaceReceipt,
  YrsResidentCaretSnapshot,
  YrsResidentFontRegistration,
  YrsResolveReceipt,
  YrsResolvedCommentAnchor,
  YrsRevisionInfo,
  YrsRevisionReceipt,
  YrsSelection,
  YrsSelectionContext,
  YrsSelectionText,
  YrsSession,
  YrsSplitReceipt,
  YrsStoryRange,
  YrsStorySegment,
  YrsTableLoc,
  YrsTableRange,
  YrsTableReceipt,
  YrsTableFragmentReceipt,
  YrsTargetEditResult,
  YrsTextMatch,
  YrsUndoCaptureMode,
} from './index';
import type { EditSession } from './wasm/index';
import { resolveCommentMedia } from './hostMedia';
import { registerSessionInternals } from './sessionInternals';
import { sectionSavePlanTestSeam } from './sectionSavePlanTestSeam';
import { editorSaveKeys, noteSeparatorKeys } from './editorSaveKeys';
import { finalSectionStartMetadata, pageBreakTarget, sectionClosingParaIds, splitSection } from './sectionBreak';
import type { ResidentPartMetadata } from './residentParts';
import type { Document, DocumentBody, SectionProperties } from '../types/document';
import { resolvedFinalSectionProperties } from '../editor/finalSection';
import { checkPeerMetadataHeader, PeerMetadataError } from './peerMetadata';
import { noteYrsStoriesDirty } from './yrsToDocument';
import { forgetSavedListDefinitions } from './listDefinitionSave';
import type {
  DocxParagraphAnchorResult,
  DocxParagraphIdentityReceipt,
  DocxParagraphIdentitySnapshot,
  DocxParagraphSavePlan,
} from './paragraphIdentity';
import { decodeS9Envelope, decodeS9EnvelopeValue } from '../docx/rustParseFacade';
import { decodeEncodedSelection, encodeStickySelection, resolveStickySelection } from './encodedSelection';
import type { CollaborationTextInsertion, CollaborationUpdateOrigin } from '../collaboration/types';
import { shapeJson, type DocxShapeProperties } from './shapeDraft';
import type { DocxListStoriesResult } from './stories';
import type {
  DocxEditRefusal,
  DocxEditResult,
  DocxFindTextResult,
  DocxReadParagraphsResult,
  DocxReadStoriesResult,
  DocxTextTarget,
  DocxValidationResult,
} from './edits';
import type { DocxParagraphHeading } from './readTypes';
import { editSessionUpdateEvents } from './updateEvents';
import { recordYrsSelectionCause, withYrsSelectionCause } from './selectionChanges';
import { createProposalRegistry, type DocxProposalSession } from './proposals';
import type { DocxContentControlsResult } from './contentControls';
import type {
  DocxExportFailure,
  DocxExportResult,
  DocxMarkdownContent,
  DocxStructuredContent,
} from './structuredExport';
import type {
  DocxLayoutMap,
  DocxPagedStructuredContent,
  DocxSnapshotLayoutMap,
} from './pagedExport';

/** SHA-256 digests of the byte copies {@link prepareDocxBytes} made, by copy. */
/** @internal */
export const preparedDigests = new WeakMap<Uint8Array, string>();

/** @internal */
export function randomClientId(): number {
  if (typeof crypto !== 'undefined' && typeof crypto.getRandomValues === 'function') {
    const buffer = new Uint32Array(1);
    crypto.getRandomValues(buffer);
    return buffer[0];
  }
  return Math.floor(Math.random() * 0xffffffff);
}

function wireChangeTarget(target: YrsChangeTarget): string {
  return JSON.stringify(
    'revisionId' in target
      ? { revisionId: target.revisionId }
      : {
          story: target.story,
          startPara: target.start.paraId,
          startOffset: target.start.offset,
          endPara: target.end.paraId,
          endOffset: target.end.offset,
        }
  );
}

function wireRanges(ranges: readonly YrsStoryRange[]): string {
  return JSON.stringify(
    ranges.map((range) => ({
      story: range.story,
      startPara: range.start.paraId,
      startOffset: range.start.offset,
      endPara: range.end.paraId,
      endOffset: range.end.offset,
    }))
  );
}

function targetStory(target: DocxTextTarget): string {
  return target.kind === 'search' ? target.within.story : target.story;
}

function docxSourceBuffer(bytes: Uint8Array): ArrayBuffer {
  if (
    bytes.buffer instanceof ArrayBuffer &&
    bytes.byteOffset === 0 &&
    bytes.byteLength === bytes.buffer.byteLength
  ) {
    return bytes.buffer;
  }
  return new Uint8Array(bytes).buffer as ArrayBuffer;
}

function peerMetadataFailure(error: unknown): unknown {
  if (error instanceof Error && error.name === 'PeerMetadataError') {
    const code = (error as Error & { code?: unknown }).code;
    if (typeof code === 'string') return new PeerMetadataError(code, error.message);
  }
  return error;
}

/**
 * Decodes the host metadata a resident worker's `open` replied with, for the
 * package `source` it opened. @internal
 */
export function decodeDocxHostJson(json: string, source: Uint8Array): YrsDocxHost {
  return decodeDocxHost(json, source);
}

function decodeDocxHost(json: string, source: Uint8Array): YrsDocxHost {
  const value: unknown = JSON.parse(json);
  if (typeof value !== 'object' || value === null || Array.isArray(value)) {
    throw new TypeError('DOCX host metadata must be an object');
  }
  const wire = value as Record<string, unknown>;
  if (
    !Array.isArray(wire.referencedFonts) ||
    !wire.referencedFonts.every((name) => typeof name === 'string')
  ) {
    throw new TypeError('DOCX host referencedFonts must be a string array');
  }
  const unusedScriptFonts = wire.unusedScriptFonts ?? [];
  if (
    !Array.isArray(unusedScriptFonts) ||
    !unusedScriptFonts.every((name) => typeof name === 'string')
  ) {
    throw new TypeError('DOCX host unusedScriptFonts must be a string array');
  }
  const result = decodeS9EnvelopeValue(wire.envelope, docxSourceBuffer(source));
  return {
    document: result.document,
    referencedFonts: wire.referencedFonts,
    unusedScriptFonts,
    ...(wire.wholeBody === true ? { wholeBody: true as const } : {}),
    embeddedFonts: result.embeddedFonts,
    ...(result.fontTableRelationshipsXml === undefined
      ? {}
      : { fontTableRelationshipsXml: result.fontTableRelationshipsXml }),
  };
}

export function seedDocxCommentMetadata(session: EditSession, comments: DocumentBody['comments']): void {
  const seeded = new Set(
    (JSON.parse(session.list_comments()) as YrsCommentInfo[]).map((comment) => comment.id)
  );
  for (const comment of comments ?? []) {
    if (!seeded.has(String(comment.id)) && comment.parentId === undefined) continue;
    session.seed_comment_metadata_json(String(comment.id), JSON.stringify({
      author: comment.author ?? '', date: comment.date ?? '', done: comment.done ?? false,
      parentId: comment.parentId === undefined ? null : String(comment.parentId),
      body: comment.blockContent ?? comment.content,
    }));
  }
}

/** A lone UTF-16 surrogate, which crossing into Wasm would turn into U+FFFD. */
/** Note separator keys per opened source package, shared by every facade over the same bytes. */
const sourceNoteSeparatorKeys = new WeakMap<ArrayBufferLike, ReturnType<typeof noteSeparatorKeys>>();
const materializedSources = new WeakMap<EditSession, { source: Uint8Array; document: Document }>();
const openedSources = new WeakMap<ArrayBuffer, Uint8Array>();

export function forgetMaterializedSource(session: EditSession): void {
  materializedSources.delete(editSessionUpdateEvents(session).session);
}

function wholeBuffer(bytes: Uint8Array): ArrayBufferLike | null {
  return bytes.byteOffset === 0 && bytes.byteLength === bytes.buffer.byteLength ? bytes.buffer : null;
}

function parseParagraphSavePlan(json: string): DocxParagraphSavePlan {
  const { provenanceNet, ...plan } = JSON.parse(json) as DocxParagraphSavePlan & { provenanceNet?: number };
  for (const part of plan.splicedParts ?? []) {
    if (!part.changed.length) continue;
    if (!part.paragraphPatches || !part.legacyParagraphs) {
      throw new Error(
        `DOCX_MINIMAL_PATCH [INVALID_PLAN] ${part.part} p#?: missing producer capability`
      );
    }
    const writerVersion = paragraphPatchWriterVersionWire();
    if (writerVersion !== null && writerVersion !== PARAGRAPH_PATCH_WRITER_VERSION) {
      throw new Error(
        `DOCX_MINIMAL_PATCH [INVALID_PLAN] ${part.part} p#?: ` +
        'paragraphPatchWriterVersion must report PARAGRAPH_PATCH_WRITER_VERSION=1'
      );
    }
  }
  if (provenanceNet) {
    console.debug(`DOCX_MINIMAL_PATCH replace counts ${JSON.stringify({ provenanceNet })}`);
  }
  return plan;
}

const LONE_SURROGATE = /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;

/** @internal */
export function wrapSession(
  session: EditSession,
  clientId: number,
  opened?: { source: Uint8Array; host: YrsDocxHost },
  loadPngExporter?: () => Promise<typeof import('./renderPng')>,
  localizedNormalName?: string
): YrsSession {
  if (localizedNormalName !== undefined) session.set_localized_normal_name(localizedNormalName);
  const hub = editSessionUpdateEvents(session);
  session = hub.session;
  const peerSession = session as EditSession & {
    encode_peer_metadata?: () => Uint8Array;
    bootstrap_peer?: (state: Uint8Array, metadata: Uint8Array, source?: Uint8Array) => void;
  };
  const listeners = new Map<
    number,
    (update: Uint8Array, origin: CollaborationUpdateOrigin) => void
  >();
  const pendingUpdates: Array<{
    update: Uint8Array;
    origin: CollaborationUpdateOrigin;
  }> = [];
  let observing = false;
  let destroyed = false;
  let pngExporter: ReturnType<typeof import('./renderPng').createPngExporter> | undefined;
  let nextListenerId = 0;
  let wasmCallDepth = 0;
  let flushingUpdates = false;
  let undoTracked = false;
  let cachedSelection: YrsSelection | null | undefined;
  let cachedSelectionContext: { key: string; json: string } | null = null;
  const residentFonts: YrsResidentFontRegistration[] = [];
  const residentRenderInputs = new Map<string, YrsRenderEnv>();
  const residentMeasureInputs = new Map<string, string>();
  let residentLayoutInput: string | null = null;
  let residentLayoutWithRegions = false;
  let residentLayoutRevision = 0;
  // The current resident layout ran only in a resident worker replica.
  let layoutRanInWorker = false;
  // The request of a region layout begun a step at a time.
  let steppedLayoutInput: string | null = null;
  const completedRegionLayout = (progress: YrsRegionLayoutProgress): YrsRegionLayoutProgress => {
    if (progress.layoutJson !== undefined && steppedLayoutInput !== null) {
      residentLayoutInput = steppedLayoutInput;
      residentLayoutWithRegions = true;
      residentLayoutRevision += 1;
      layoutRanInWorker = false;
      steppedLayoutInput = null;
    }
    return progress;
  };
  let residentFontsRevision = 0;
  let residentFontsClearRevision = 0;
  let docxSource: Uint8Array | null = opened?.source ?? null;
  let docxSourceKeys: ReturnType<typeof editorSaveKeys> | null = opened
    ? editorSaveKeys(opened.host.document)
    : null;
  let sourceClosing: string[] | null = null;
  let viewSeparators: { source: Uint8Array; keys: ReturnType<typeof noteSeparatorKeys> } | null = null;

  const materializedSource = (): Document | null => {
    const source = docxSource;
    if (!source) return null;
    let cached = materializedSources.get(session);
    if (cached?.source !== source) {
      const json = session.materialize_docx();
      if (json === undefined) return null;
      const document = decodeS9Envelope(json, docxSourceBuffer(source)).document;
      cached = { source, document };
      materializedSources.set(session, cached);
    }
    const buffer = wholeBuffer(source);
    if (buffer) sourceNoteSeparatorKeys.set(buffer, noteSeparatorKeys(cached.document));
    return cached.document;
  };

  let readCacheRevision = 0;
  let cachedHeaderFooterAliases: {
    revision: number;
    aliases: ReadonlyMap<string, string>;
  } | null = null;
  const headerFooterAliases = (): ReadonlyMap<string, string> => {
    if (!cachedHeaderFooterAliases || cachedHeaderFooterAliases.revision !== readCacheRevision) {
      let aliases = new Map<string, string>();
      if (!destroyed) {
        try {
          const value: unknown = JSON.parse(session.header_footer_aliases_json());
          if (
            value !== null &&
            typeof value === 'object' &&
            Object.getPrototypeOf(value) === Object.prototype &&
            Object.values(value).every((entry) => typeof entry === 'string')
          ) {
            aliases = new Map(Object.entries(value) as Array<[string, string]>);
          }
        } catch {}
      }
      cachedHeaderFooterAliases = { revision: readCacheRevision, aliases };
    }
    return cachedHeaderFooterAliases.aliases;
  };

  const invalidateReadCaches = (): void => {
    readCacheRevision += 1;
    cachedSelection = undefined;
    cachedSelectionContext = null;
  };

  const flushUpdates = (): void => {
    if (destroyed || flushingUpdates || wasmCallDepth !== 0) return;
    flushingUpdates = true;
    try {
      while (!destroyed && pendingUpdates.length > 0) {
        const event = pendingUpdates.shift();
        if (!event) break;
        recordYrsSelectionCause(facade, event.origin === 'remote' ? 'remote' : undefined);
        for (const [id, listener] of [...listeners]) {
          if (destroyed) return;
          if (listeners.get(id) !== listener) continue;
          try {
            listener(event.update.slice(), event.origin);
          } catch {}
        }
      }
    } finally {
      flushingUpdates = false;
      if (destroyed) pendingUpdates.length = 0;
    }
  };

  // A preview session refuses every change to its document.
  let displayOnly = false;
  // A preview's cut of a package, whose layouts count only its own pages.
  let partialDocument = false;
  const mutate = <T>(operation: () => T): T => {
    if (displayOnly) throw new Error('A document preview is display-only');
    try {
      return mutateAlways(operation);
    } catch (error) {
      throw formattingFailure(error);
    }
  };
  const mutateAlways = <T>(operation: () => T): T => {
    invalidateReadCaches();
    wasmCallDepth += 1;
    try {
      return operation();
    } finally {
      wasmCallDepth -= 1;
      if (wasmCallDepth === 0) {
        hub.drain();
        flushUpdates();
        if (!destroyed) recordYrsSelectionCause(facade);
      }
    }
  };

  const cloneSelection = (value: YrsSelection | null): YrsSelection | null =>
    value
      ? {
          anchor: { ...value.anchor },
          head: { ...value.head },
          ...(value.emptied ? { emptied: value.emptied } : {}),
        }
      : null;

  const finalSectionProperties = (): SectionProperties => {
    type Body = { body?: DocumentBody };
    const parts = JSON.parse(session.part_metadata_json()) as Body;
    const properties = JSON.parse(session.document_properties_json()) as { metadata?: Body };
    const source = docxSourceKeys
      ? (JSON.parse(docxSourceKeys.metadata) as DocumentBody)
      : undefined;
    const margins = JSON.parse(session.section_margins_json()) as { final?: SectionProperties };
    return {
      ...(resolvedFinalSectionProperties(parts.body) ??
        resolvedFinalSectionProperties(properties.metadata?.body) ??
        resolvedFinalSectionProperties(source)),
      ...margins.final,
    };
  };

  const ensureUndo = (targetStory?: string): void => {
    if (!undoTracked) {
      session.track_undo();
      undoTracked = true;
    }
    if (targetStory !== undefined) {
      session.select_story(targetStory);
      markDirty(targetStory);
    }
  };

  const markDirty = (stories: 'all' | string | Iterable<string>): void => {
    noteYrsStoriesDirty(facade, stories);
  };

  /** Called after a change, marks the cells and controls that it reached. A place holds none, so that nothing is looked up. */
  const storiesReached = ({ start, end }: YrsStoryRange): (() => void) => {
    if (start.paraId === end.paraId && start.offset === end.offset) return () => {};
    const since = facade.storiesChangedSince(Number.MAX_SAFE_INTEGER).revision;
    return () => markDirty(facade.storiesChangedSince(since).stories);
  };

  const markReceiptStories = <T extends YrsTableReceipt>(receipt: T): T => {
    markDirty(receipt.createdStoryIds);
    markDirty(receipt.deletedStoryIds);
    markDirty(receipt.changedStoryIds);
    return receipt;
  };

  const selectionStory = (): 'all' | string =>
    (
      (cachedSelection !== undefined
        ? cachedSelection
        : (JSON.parse(session.selection()) as YrsSelection | null))?.head.story ?? 'all'
    );

  let unsubscribeUpdates: (() => void) | null = null;

  const ensureObserver = () => {
    if (observing) return;
    unsubscribeUpdates = hub.subscribe((update, origin) => {
      readCacheRevision += 1;
      pendingUpdates.push({
        update: update.slice(),
        origin,
      });
      flushUpdates();
    });
    observing = true;
  };

  const clearUnusedObserver = (): void => {
    if (!observing || listeners.size > 0 || destroyed) return;
    pendingUpdates.length = 0;
    const unsubscribe = unsubscribeUpdates;
    unsubscribeUpdates = null;
    unsubscribe?.();
    observing = false;
  };

  // `data:` URLs of the opened package's `media:{n}` sources.
  const mediaDataUrls = new Map<string, string | null>();
  let mediaScope = 0;
  const resetMedia = (): void => {
    mediaDataUrls.clear();
    mediaScope += 1;
  };

  const openDocx = (
    bytes: Uint8Array,
    seedStories: boolean,
    options: YrsOpeningOptions = {}
  ): YrsDocxHost => {
    const source = bytes.slice();
    markDirty('all');
    resetMedia();
    const json = mutate(() => {
      session.set_media_tokens(options.mediaTokens === true);
      let opened: string;
      try {
        forgetMaterializedSource(session);
        opened = session.open_docx(
          source,
          seedStories,
          options.generation,
          preparedDigests.get(bytes)
        );
      } catch (error) {
        throw normalizeSeedError(error);
      }
      forgetSavedListDefinitions(facade);
      proposals.reset();
      return opened;
    });
    const host = decodeDocxHost(json, source);
    if (seedStories) {
      mutate(() => seedDocxCommentMetadata(session, host.document.package.document.comments));
    }
    withHostMedia(host);
    docxSource = source;
    docxSourceKeys = editorSaveKeys(host.document);
    sourceClosing = seedStories ? sectionClosingParaIds(facade) : null;
    partialDocument = false;
    return host;
  };

  const mediaDataUrl = (token: string): string | null => {
    if (destroyed || !token.startsWith('media:')) return null;
    let url = mediaDataUrls.get(token);
    if (url === undefined) {
      url = session.media_data_url(token) ?? null;
      mediaDataUrls.set(token, url);
    }
    return url;
  };

  const withHostMedia = (host: YrsDocxHost): YrsDocxHost => {
    resolveCommentMedia(host.document.package.document.comments, mediaDataUrl);
    return host;
  };

  let workerDocumentVersion: string | null = null;
  const proposalHooks: DocxProposalSession = {
    version: () => session.version(),
    resolveParagraphAnchor: (anchor) => facade.resolveParagraphAnchor(anchor),
    findText: (request) => facade.findText(request),
    readParagraphs: (request) => facade.readParagraphs(request),
    applyEdits: (request) => facade.applyEdits(request),
    listRevisions: () => facade.listRevisions(),
    revisionStamps: (ids) => JSON.parse(session.revision_stamps_json(JSON.stringify(ids))),
    settleRevisions: (accept, reject) => {
      const since = facade.storiesChangedSince(Number.MAX_SAFE_INTEGER).revision;
      const settled = JSON.parse(
        session.settle_revisions_json(JSON.stringify({ accept, reject }))
      ) as { ok: true } | DocxEditRefusal;
      markDirty(facade.storiesChangedSince(since).stories);
      return settled.ok ? undefined : settled.failure;
    },
    ...(typeof session.begin_shared_reads === 'function' &&
    typeof session.end_shared_reads === 'function'
      ? {
          sharedReads: <R>(read: () => R): R => {
            session.begin_shared_reads();
            try {
              return read();
            } finally {
              session.end_shared_reads();
            }
          },
        }
      : {}),
  };
  const proposals = createProposalRegistry(proposalHooks);
  const detachedProposals = new Set<ReturnType<typeof createProposalRegistry>>();

  const bootstrapPeer = (
    state: Uint8Array,
    metadata: Uint8Array,
    bytes: Uint8Array | undefined,
    workerHost: YrsDocxHost,
    options: YrsOpeningOptions = {},
    sidecar?: Uint8Array
  ): YrsDocxHost => {
    checkPeerMetadataHeader(metadata);
    if (typeof peerSession.bootstrap_peer !== 'function') {
      throw new PeerMetadataError('missing-capability', 'Editing wasm cannot bootstrap peers');
    }
    const source = bytes?.slice() ?? docxSource;
    if (!source) {
      throw new PeerMetadataError('source-required', 'Peer bootstrap requires retained source bytes');
    }
    const { wholeBody: _wholeBody, ...sourceHost } = workerHost;
    const host: YrsDocxHost = {
      ...sourceHost,
      document: { ...workerHost.document, originalBuffer: docxSourceBuffer(source) },
      unusedScriptFonts: [],
    };
    const keys = editorSaveKeys(host.document);
    const transferredSource = bytes === undefined ? undefined : source;
    mutate(() => {
      try {
        forgetMaterializedSource(session);
        if (sidecar !== undefined && typeof session.bootstrap_peer_with_provenance === 'function') {
          session.bootstrap_peer_with_provenance(state, metadata, transferredSource, sidecar);
        } else {
          peerSession.bootstrap_peer(state, metadata, transferredSource);
        }
      } catch (error) {
        throw peerMetadataFailure(error);
      }
      forgetSavedListDefinitions(facade);
      session.set_media_tokens(options.mediaTokens === true);
      markDirty('all');
      resetMedia();
      docxSource = source;
      docxSourceKeys = keys;
      sourceClosing = sectionClosingParaIds(facade);
      partialDocument = false;
      proposals.reset();
    });
    return withHostMedia(host);
  };

  const applyLocalUpdate = (update: Uint8Array, sidecar?: Uint8Array): void => {
    ensureUndo();
    markDirty('all');
    mutate(() => {
      if (sidecar !== undefined && typeof session.apply_local_update_with_provenance === 'function') {
        session.apply_local_update_with_provenance(update, sidecar);
      } else {
        session.apply_local_update(update);
      }
    });
  };

  const facade: YrsSession = {
    clientId,
    localizedNormalName,
    openDocxPreview: (bytes, blocks, paragraphBudget) => {
      markDirty('all');
      resetMedia();
      forgetMaterializedSource(session);
      const json = mutateAlways(() =>
        paragraphBudget === undefined
          ? session.open_docx_preview(bytes, blocks)
          : session.open_docx_preview_with_budget(bytes, blocks, paragraphBudget)
      );
      if (json === undefined) return null;
      displayOnly = true;
      partialDocument = true;
      return withHostMedia(decodeDocxHost(json, bytes));
    },
    isDisplayOnly: () => displayOnly,
    markDisplayOnly: () => {
      displayOnly = true;
      partialDocument = true;
    },
    setPartialDocument: (partial) => {
      partialDocument = partial;
      session.set_partial_document(partial);
    },
    layoutDocumentWithRegionsPrefixRetainedJson: (input, pages) => {
      const output = session.layout_document_with_regions_prefix_retained_json(input, pages);
      residentLayoutInput = input;
      residentLayoutWithRegions = true;
      residentLayoutRevision += 1;
      layoutRanInWorker = false;
      return output;
    },

    registerFont: (bytes) => {
      const id = session.register_measure_font(bytes);
      residentFonts.push(bytes.slice());
      residentFontsRevision += 1;
      return id;
    },
    updateFontOutlines: (fontId, bytes) => session.update_measure_font_outlines(fontId, bytes),
    registerSubstituteFont: (base, family) => {
      const id = session.register_substitute_measure_font(base, family);
      residentFonts.push({ substituteOf: base, family });
      residentFontsRevision += 1;
      return id;
    },
    clearFonts: () => {
      session.clear_measure_fonts();
      residentFonts.length = 0;
      residentMeasureInputs.clear();
      residentFontsRevision += 1;
      residentFontsClearRevision = residentFontsRevision;
    },
    measureParagraphJson: (input) => {
      const output = session.measure_paragraph_json(input);
      residentMeasureInputs.set(input, input);
      return output;
    },
    layoutDocumentJson: (input) => {
      const output = session.layout_document_json(input);
      residentLayoutInput = input;
      residentLayoutWithRegions = false;
      residentLayoutRevision += 1;
      layoutRanInWorker = false;
      return output;
    },
    layoutFontRequirementsJson: (input) => session.layout_font_requirements_json(input),
    layoutDocumentWithRegionsJson: (input) => {
      const output = session.layout_document_with_regions_json(input);
      residentLayoutInput = input;
      residentLayoutWithRegions = true;
      residentLayoutRevision += 1;
      layoutRanInWorker = false;
      return output;
    },
    layoutDocumentWithRegionsRetainedJson: (input) => {
      const output = session.layout_document_with_regions_retained_json(input);
      residentLayoutInput = input;
      residentLayoutWithRegions = true;
      residentLayoutRevision += 1;
      layoutRanInWorker = false;
      return output;
    },
    layoutDocumentWithRegionsRetainedMeta: (input) => {
      const output = readRetainedLayoutMeta(session.layout_document_with_regions_retained_meta(input));
      residentLayoutInput = input;
      residentLayoutWithRegions = true;
      residentLayoutRevision += 1;
      layoutRanInWorker = false;
      return output;
    },
    retainedLayoutJson: () => session.retained_layout_json(),
    beginRegionLayout: (input) => {
      steppedLayoutInput = input;
      return completedRegionLayout(
        JSON.parse(session.begin_region_layout(input)) as YrsRegionLayoutProgress
      );
    },
    resumeRegionLayout: (blocks) =>
      completedRegionLayout(
        JSON.parse(session.resume_region_layout(blocks)) as YrsRegionLayoutProgress
      ),
    adoptResidentWorkerLayout: (input) => {
      residentLayoutInput = input;
      residentLayoutWithRegions = true;
      residentLayoutRevision += 1;
      layoutRanInWorker = true;
      return residentLayoutRevision;
    },
    residentLayoutInWorker: () => layoutRanInWorker,
    retainedKernelInputsJson: (expectedLayoutRevision) => {
      if (layoutRanInWorker) {
        throw new Error('the retained layout was computed in the document worker');
      }
      if (expectedLayoutRevision !== residentLayoutRevision) {
        throw new Error(
          `retained layout revision mismatch: expected ${expectedLayoutRevision}, current ${residentLayoutRevision}`
        );
      }
      return session.retained_kernel_inputs_json();
    },
    buildDisplayListJson: (input) => session.build_display_list_json(input),
    resetFrameBase: () => {
      if (!destroyed) session.reset_frame_base();
    },
    buildDisplayListFrame: (input, expectedFrameEpoch) =>
      session.build_display_list_frame(input, expectedFrameEpoch),
    retainedHeadersFootersJson: () => session.retained_headers_footers_json(),
    setDisplayWindow: (start, end) => session.set_display_window(start, end),
    setDisplayRetainBuiltPages: (retain) => session.set_display_retain_built_pages(retain),
    setWindowedIncrementalBuilds: (enabled) => session.set_windowed_incremental_builds(enabled),
    buildDisplayPagesFrame: (pages, expectedFrameEpoch) =>
      session.build_display_pages_frame(Uint32Array.from(pages), expectedFrameEpoch),
    releaseDisplayPagesFrame: (pages, expectedFrameEpoch) => {
      const frame = session.release_display_pages_frame(Uint32Array.from(pages), expectedFrameEpoch);
      return frame.length === 0 ? null : frame;
    },
    residentCaretSnapshot: () =>
      JSON.parse(session.resident_caret_snapshot_json()) as YrsResidentCaretSnapshot,
    applyInput: (text, expectedFrameEpoch) => {
      ensureUndo();
      markDirty(selectionStory());
      return mutate(() => session.apply_input(text, expectedFrameEpoch));
    },
    applyDelete: (direction, expectedFrameEpoch, count = 1) => {
      ensureUndo();
      markDirty(selectionStory());
      return mutate(() => session.apply_delete(direction, expectedFrameEpoch, count));
    },
    residentDeletedUnits: () => session.resident_deleted_units(),
    applyInputProfiled: (text, expectedFrameEpoch) => {
      ensureUndo();
      markDirty(selectionStory());
      const frame = mutate(() => session.apply_input_profiled(text, expectedFrameEpoch));
      const profile = JSON.parse(session.apply_input_profile_json()) as YrsEngineApplyProfile;
      return { frame, profile };
    },
    applyDeleteProfiled: (direction, expectedFrameEpoch, count = 1) => {
      ensureUndo();
      markDirty(selectionStory());
      const frame = mutate(() =>
        session.apply_delete_profiled(direction, expectedFrameEpoch, count)
      );
      const profile = JSON.parse(session.apply_input_profile_json()) as YrsEngineApplyProfile;
      return { frame, profile };
    },
    residentWorkerSnapshot: (options) => {
      if (!residentLayoutInput) return null;
      if (!residentLayoutWithRegions && residentRenderInputs.size === 0) return null;
      const mirrored = workerDocumentVersion !== null;
      const selectionJson = mirrored ? 'null' : session.selection();
      const mediaSources = mirrored ? undefined : session.media_sources_json();
      const noteSeparators = mirrored ? undefined : session.note_separators_state();
      const knownFontsRevision = options?.knownFontsRevision;
      const fontsBaseRevision =
        knownFontsRevision != null &&
        Number.isInteger(knownFontsRevision) &&
        knownFontsRevision >= residentFontsClearRevision &&
        knownFontsRevision <= residentFontsRevision
          ? knownFontsRevision
          : undefined;
      const fonts =
        fontsBaseRevision === undefined
          ? residentFonts
          : residentFonts.slice(residentFonts.length - (residentFontsRevision - fontsBaseRevision));
      let state: Uint8Array | null = null;
      if (!mirrored && options?.knownStateVector) {
        try {
          state = session.encode_diff(options.knownStateVector.slice());
        } catch {
          state = null;
        }
      }
      return {
        clientId,
        ...(mirrored ? { workerAuthoritative: true as const } : {}),
        state: mirrored ? new Uint8Array(0) : (state ?? session.encode_state()),
        selection: JSON.parse(selectionJson) as YrsSelection | null,
        fonts: fonts.map((font) => (font instanceof Uint8Array ? font.slice() : { ...font })),
        fontsRevision: residentFontsRevision,
        ...(fontsBaseRevision === undefined ? {} : { fontsBaseRevision }),
        renderInputs: [...residentRenderInputs].map(([story, env]) => ({
          story,
          env: structuredClone(env),
        })),
        measureInputs: [...residentMeasureInputs.values()],
        layoutInput: residentLayoutInput,
        layoutWithRegions: residentLayoutWithRegions,
        layoutRevision: residentLayoutRevision,
        ...(partialDocument ? { partialDocument: true } : {}),
        ...(mediaSources ? { mediaSources } : {}),
        ...(noteSeparators?.length ? { noteSeparators } : {}),
      };
    },
    residentWorkerProbe: () => {
      if (!residentLayoutInput) return null;
      if (!residentLayoutWithRegions && residentRenderInputs.size === 0) return null;
      return { layoutRevision: residentLayoutRevision };
    },
    displayHitTestRegionsJson: (pageIndex, x, y) =>
      session.display_hit_test_regions_json(pageIndex, x, y),
    displayVerticalMoveJson: (position, direction, goalX) =>
      session.display_vertical_move_json(position, direction, goalX),
    displayRangeRectsJson: (from, to) => session.display_range_rects_json(from, to),
    displayRangeRectsOnPagesJson: (from, to, firstPage, lastPage) => {
      const query = (session as EditSession & {
        display_range_rects_on_pages_json?: (
          from: number,
          to: number,
          firstPage: number,
          lastPage: number
        ) => string;
      }).display_range_rects_on_pages_json;
      if (query) return query.call(session, from, to, firstPage, lastPage);
      return JSON.stringify(
        (JSON.parse(session.display_range_rects_json(from, to)) as { pageIndex: number }[]).filter(
          (rect) => rect.pageIndex >= firstPage && rect.pageIndex <= lastPage
        )
      );
    },
    displayRangeRectsRegionJson: (region, rId, from, to) =>
      session.display_range_rects_region_json(region, rId, from, to),
    outlineGlyphJson: (fontId, glyphId, syntheticBold) =>
      session.outline_glyph_json(fontId, glyphId, syntheticBold),

    loadState: (update) => {
      markDirty('all');
      mutate(() => {
        session.load(update);
        proposals.reset();
      });
      if (docxSourceKeys && !sourceClosing) sourceClosing = sectionClosingParaIds(facade);
    },
    encodePeerMetadata: () => {
      if (typeof peerSession.encode_peer_metadata !== 'function') {
        throw new PeerMetadataError('missing-capability', 'Editing wasm cannot encode peer metadata');
      }
      try {
        return peerSession.encode_peer_metadata();
      } catch (error) {
        throw peerMetadataFailure(error);
      }
    },
    bootstrapPeer: (state, metadata, bytes, host, options) =>
      bootstrapPeer(state, metadata, bytes, host, options),
    bootstrapPeerWithProvenance: (state, metadata, bytes, host, sidecar, options) =>
      bootstrapPeer(state, metadata, bytes, host, options, sidecar),
    seedFromDocx: (bytes, options) => openDocx(bytes, true, options),
    openDocx,
    beginOpening: (generation) => {
      mutate(() => {
        session.begin_opening(generation);
        proposals.reset();
      });
    },
    seedOpaqueSequences: (names) => {
      markDirty('all');
      mutate(() => session.seed_opaque_sequences(JSON.stringify(names)));
    },
    mediaSource: (token) => {
      if (destroyed || !token.startsWith('media:')) return null;
      const bytes = session.media_bytes(token);
      const mimeType = bytes && session.media_type(token);
      return bytes && mimeType ? { bytes, mimeType } : null;
    },
    loadMediaSources: (json) => session.load_media_sources(json),
    rebuildMediaSources: () => session.rebuild_media_sources(),
    loadNoteSeparators: (state) => session.load_note_separators(state),
    mediaDataUrl,
    mediaScope: () => mediaScope,
    materializeDocx: () => {
      const source = docxSource;
      if (!source) return null;
      const document = materializedSource();
      if (!document) return null;
      return {
        ...structuredClone({ ...document, originalBuffer: undefined }),
        originalBuffer: docxSourceBuffer(source),
      };
    },
    loadStories: (stories) => {
      markDirty(stories.map((seed) => seed.storyId));
      return mutate(
        () => JSON.parse(session.load_json(JSON.stringify(stories))) as Record<string, string[]>
      );
    },
    encodeState: () => session.encode_state(),
    encodeStateVector: () => session.encode_state_vector(),
    encodeStateAsUpdate: (remoteStateVector) =>
      remoteStateVector === undefined
        ? session.encode_state()
        : session.encode_diff(remoteStateVector.slice()),
    encodeEditProvenanceForTransfer: (bytes, base) =>
      session.encode_edit_provenance_for_transfer?.(bytes, base) ?? new Uint8Array(0),
    encodeStateAsUpdateChunks: (remoteStateVector, maxChunkBytes) => {
      if (!Number.isSafeInteger(maxChunkBytes) || maxChunkBytes < 1 || maxChunkBytes > 0xffffffff) {
        throw new RangeError('maxChunkBytes must be a positive 32-bit integer');
      }
      return session.encode_diff_chunks(remoteStateVector.slice(), maxChunkBytes) as Uint8Array[];
    },
    applyUpdate: (update) => {
      markDirty('all');
      return withYrsSelectionCause(facade, 'remote', () => mutate(
        () =>
          JSON.parse(
            session.apply_update_with_inference(update)
          ) as CollaborationTextInsertion | null
      ));
    },
    applyUpdateChunks: (updates) => {
      markDirty('all');
      withYrsSelectionCause(facade, 'remote', () => mutate(() => session.apply_update_chunks([...updates])));
    },
    applyLocalUpdate: (update) => applyLocalUpdate(update),
    applyLocalUpdateWithProvenance: (update, sidecar) => applyLocalUpdate(update, sidecar),
    applyHostUpdate: (update, stories) => {
      markDirty(stories ?? 'all');
      mutate(() => session.apply_host_update(update));
    },
    onUpdate: (listener) => {
      if (destroyed) throw new Error('yrs session is destroyed');
      if (typeof listener !== 'function') throw new TypeError('update listener must be a function');
      const id = nextListenerId++;
      listeners.set(id, listener);
      ensureObserver();
      let subscribed = true;
      return () => {
        if (!subscribed) return;
        subscribed = false;
        listeners.delete(id);
        clearUnusedObserver();
      };
    },

    encodeStickyPosition: (loc) => ({
      story: loc.story,
      encoded: session.encode_sticky_position(loc.story, loc.paraId, loc.offset),
    }),
    encodeStickySelection: (anchor, head) => encodeStickySelection(session, anchor, head),
    resolveStickySelection: (kept) => resolveStickySelection(session, kept),
    resolveStickyPosition: (position) => {
      try {
        return JSON.parse(
          session.resolve_sticky_position(position.story, position.encoded)
        ) as YrsLoc;
      } catch {
        return null;
      }
    },
    setSelection: (anchor, head = anchor) => {
      if (anchor.story !== head.story) throw new Error('yrs selection must stay inside one story');
      session.set_selection(anchor.story, anchor.paraId, anchor.offset, head.paraId, head.offset);
      cachedSelection = {
        anchor: { ...anchor },
        head: { ...head },
      };
      recordYrsSelectionCause(facade, undefined, cachedSelection);
    },
    markSelectionEmptied: () => {
      session.mark_selection_emptied();
      cachedSelection = undefined;
    },
    selection: () => {
      if (cachedSelection !== undefined) return cloneSelection(cachedSelection);
      try {
        cachedSelection = JSON.parse(session.selection()) as YrsSelection | null;
      } catch (error) {
        const encoded = decodeEncodedSelection(session.encoded_selection());
        if (!encoded || session.has_story(encoded.story)) throw error;
        cachedSelection = null;
      }
      return cloneSelection(cachedSelection);
    },
    encodeSelection: () => decodeEncodedSelection(session.encoded_selection()),
    resolveSelection: (cursor) => {
      try {
        return JSON.parse(
          session.resolve_encoded_selection(cursor.story, cursor.anchor, cursor.head)
        ) as YrsSelection;
      } catch {
        return null;
      }
    },
    setCellSelection: (range) => {
      session.set_cell_selection(JSON.stringify(range));
      cachedSelection = undefined;
      recordYrsSelectionCause(facade);
    },
    cellSelection: () => JSON.parse(session.cell_selection()) as YrsTableRange | null,
    clearCellSelection: () => {
      const at = session.clear_cell_selection();
      cachedSelection = undefined;
      recordYrsSelectionCause(facade);
      return at ? JSON.parse(at) as YrsLoc : null;
    },
    beginUndoCapture: ensureUndo,
    addUndoBoundary: () => session.add_undo_boundary(),
    setUndoCaptureMode: (mode) => session.set_undo_capture_mode(mode),
    undoCaptureMode: () => session.undo_capture_mode() as YrsUndoCaptureMode,
    historyStories: () => session.history_stories(),
    undo: () =>
      mutate(() => {
        const applied = session.undo();
        if (applied) markDirty(session.history_stories());
        return applied;
      }),
    redo: () =>
      mutate(() => {
        const applied = session.redo();
        if (applied) markDirty(session.history_stories());
        return applied;
      }),
    canUndo: () => session.can_undo(),
    canRedo: () => session.can_redo(),

    createStory: (storyId, initialText, pStyle = 'Normal', alignment = 'left') => {
      markDirty(storyId);
      return mutate(
        () =>
          JSON.parse(session.create_story(storyId, initialText, pStyle, alignment)) as {
            paraId: string;
          }
      );
    },
    deleteStory: (storyId) => {
      markDirty(storyId);
      return mutate(() => session.delete_story(storyId));
    },
    insertTable: (at, rows, columns, suggesting) => {
      ensureUndo(at.story);
      return mutate(
        () =>
          markReceiptStories(
            JSON.parse(
              session.insert_table(
                at.story,
                at.paraId,
                at.offset,
                rows,
                columns,
                suggesting?.name,
                suggesting?.date
              )
            ) as YrsTableReceipt
          )
      );
    },
    insertTableFragment: (at, table, suggesting) => {
      ensureUndo(at.story);
      return mutate(
        () =>
          markReceiptStories(
            JSON.parse(
              session.insert_table_fragment(
                at.story,
                at.paraId,
                at.offset,
                JSON.stringify(table),
                suggesting?.name,
                suggesting?.date
              )
            ) as YrsTableFragmentReceipt
          )
      );
    },
    validateTableFragment: (table) => {
      session.validate_table_fragment(JSON.stringify(table));
    },
    insertRow: (at, side, suggesting) => {
      ensureUndo(at.story);
      return mutate(
        () =>
          markReceiptStories(
            JSON.parse(
              session.insert_row(
                JSON.stringify(at),
                side === 'below',
                suggesting?.name,
                suggesting?.date
              )
            ) as YrsTableReceipt
          )
      );
    },
    insertColumn: (at, side) => {
      ensureUndo(at.story);
      return mutate(
        () =>
          markReceiptStories(
            JSON.parse(session.insert_column(JSON.stringify(at), side === 'right')) as YrsTableReceipt
          )
      );
    },
    deleteRow: (range, suggesting) => {
      ensureUndo(range.anchor.story);
      return mutate(
        () =>
          markReceiptStories(
            JSON.parse(
              session.delete_row(JSON.stringify(range), suggesting?.name, suggesting?.date)
            ) as YrsTableReceipt
          )
      );
    },
    deleteColumn: (range) => {
      ensureUndo(range.anchor.story);
      return mutate(
        () => markReceiptStories(JSON.parse(session.delete_column(JSON.stringify(range))) as YrsTableReceipt)
      );
    },
    deleteTable: (table, suggesting) => {
      ensureUndo(table.story);
      return mutate(
        () =>
          markReceiptStories(
            JSON.parse(
              session.delete_table(JSON.stringify(table), suggesting?.name, suggesting?.date)
            ) as YrsTableReceipt
          )
      );
    },
    mergeCells: (range) => {
      ensureUndo(range.anchor.story);
      return mutate(
        () => markReceiptStories(JSON.parse(session.merge_cells(JSON.stringify(range))) as YrsTableReceipt)
      );
    },
    splitCell: (at, rows, columns) => {
      ensureUndo(at.story);
      return mutate(
        () => markReceiptStories(JSON.parse(session.split_cell(JSON.stringify(at), rows, columns)) as YrsTableReceipt)
      );
    },
    setCellShading: (range, color) => {
      ensureUndo(range.anchor.story);
      return mutate(
        () =>
          markReceiptStories(
            JSON.parse(
              session.set_cell_shading(JSON.stringify(range), color ?? undefined)
            ) as YrsTableReceipt
          )
      );
    },
    setCellTextFormat: (range, patch) => {
      ensureUndo(range.anchor.story);
      return mutate(
        () =>
          markReceiptStories(
            JSON.parse(
              session.set_cell_text_format(JSON.stringify(range), JSON.stringify(patch))
            ) as YrsTableReceipt
          )
      );
    },
    setCellBorders: (range, borders) => {
      ensureUndo(range.anchor.story);
      return mutate(
        () =>
          markReceiptStories(
            JSON.parse(
              session.set_cell_borders(JSON.stringify(range), JSON.stringify(borders))
            ) as YrsTableReceipt
          )
      );
    },
    setColumnWidth: (at, widthTwips) => {
      ensureUndo(at.story);
      return mutate(
        () =>
          markReceiptStories(
            JSON.parse(session.set_column_width(JSON.stringify(at), widthTwips)) as YrsTableReceipt
          )
      );
    },
    setRowHeight: (at, heightTwips, rule) => {
      ensureUndo(at.story);
      return mutate(
        () =>
          markReceiptStories(
            JSON.parse(session.set_row_height(JSON.stringify(at), heightTwips, rule)) as YrsTableReceipt
          )
      );
    },
    setTableHeaderRows: (table, count) => {
      ensureUndo(table.story);
      return mutate(
        () =>
          markReceiptStories(
            JSON.parse(session.set_table_header_rows(JSON.stringify(table), count)) as YrsTableReceipt
          )
      );
    },
    setTableWidth: (table, widthTwips) => {
      ensureUndo(table.story);
      return mutate(
        () =>
          markReceiptStories(
            JSON.parse(session.set_table_width(JSON.stringify(table), widthTwips)) as YrsTableReceipt
          )
      );
    },
    setTableProperties: (table, patch) => {
      for (const [key, value] of Object.entries(patch)) {
        // JSON has no such number and would write null, which removes the property.
        if (typeof value === 'number' && !Number.isFinite(value)) throw new RangeError(`invalid table property ${key}`);
      }
      ensureUndo(table.story);
      return mutate(
        () =>
          markReceiptStories(
            JSON.parse(session.set_table_properties(JSON.stringify(table), JSON.stringify(patch))) as YrsTableReceipt
          )
      );
    },
    insertText: (at, text, suggesting) => {
      ensureUndo(at.story);
      return mutate(
        () =>
          JSON.parse(
            session.insert_text(
              at.story,
              at.paraId,
              at.offset,
              text,
              suggesting?.name,
              suggesting?.date
            )
          ) as YrsReplaceReceipt
      );
    },
    insertLineBreak: (at, suggesting) => {
      ensureUndo(at.story);
      return mutate(() => JSON.parse(session.insert_line_break(
        at.story, at.paraId, at.offset, suggesting?.name, suggesting?.date
      )) as YrsReplaceReceipt);
    },
    insertShape: (range, shape, suggesting) => {
      const json = shapeJson(shape);
      ensureUndo(range.story);
      return mutate(() => JSON.parse(session.insert_shape(
        range.story, range.start.paraId, range.start.offset, range.end.paraId, range.end.offset,
        json, suggesting?.name, suggesting?.date
      )) as YrsReplaceReceipt);
    },
    insertEquation: (range, omml, suggesting) => {
      ensureUndo(range.story);
      return mutate(() => JSON.parse(session.insert_equation(
        range.story, range.start.paraId, range.start.offset, range.end.paraId, range.end.offset,
        omml, suggesting?.name, suggesting?.date
      )) as YrsReplaceReceipt);
    },
    deleteRange: (range, suggesting) => {
      ensureUndo(range.story);
      return mutate(
        () =>
          JSON.parse(
            session.delete_range(
              range.story,
              range.start.paraId,
              range.start.offset,
              range.end.paraId,
              range.end.offset,
              suggesting?.name,
              suggesting?.date
            )
          ) as YrsReplaceReceipt
      );
    },
    replaceRange: (range, text, suggesting) => {
      ensureUndo(range.story);
      return mutate(
        () =>
          JSON.parse(
            session.replace_range(
              range.story,
              range.start.paraId,
              range.start.offset,
              range.end.paraId,
              range.end.offset,
              text,
              suggesting?.name,
              suggesting?.date
            )
          ) as YrsReplaceReceipt
      );
    },
    splitParagraph: (at, suggesting) => {
      ensureUndo(at.story);
      return mutate(
        () =>
          JSON.parse(
            session.split_paragraph(
              at.story,
              at.paraId,
              at.offset,
              suggesting?.name,
              suggesting?.date
            )
          ) as YrsSplitReceipt
      );
    },
    mergeParagraphs: (story, paraId, suggesting) => {
      ensureUndo(story);
      return mutate(
        () =>
          JSON.parse(
            session.merge_paragraphs(story, paraId, suggesting?.name, suggesting?.date)
          ) as YrsRevisionReceipt
      );
    },
    toggleMark: (range, mark, suggesting) => {
      ensureUndo(range.story);
      const since = facade.storiesChangedSince(Number.MAX_SAFE_INTEGER).revision;
      const receipt = mutate(() =>
        session.toggle_mark(
          range.story,
          range.start.paraId,
          range.start.offset,
          range.end.paraId,
          range.end.offset,
          JSON.stringify(mark),
          suggesting?.name,
          suggesting?.date
        )
      );
      markDirty(facade.storiesChangedSince(since).stories);
      return JSON.parse(receipt) as YrsFormatReceipt;
    },
    formatRange: (range, delta, suggesting) => {
      ensureUndo(range.story);
      const since = facade.storiesChangedSince(Number.MAX_SAFE_INTEGER).revision;
      const receipt = mutate(() =>
        session.format_range(
          range.story,
          range.start.paraId,
          range.start.offset,
          range.end.paraId,
          range.end.offset,
          JSON.stringify(delta),
          suggesting?.name,
          suggesting?.date
        )
      );
      markDirty(facade.storiesChangedSince(since).stories);
      return JSON.parse(receipt) as YrsFormatReceipt;
    },
    setHyperlink: (range, hyperlink, suggesting) => {
      ensureUndo(range.story);
      mutate(() =>
        session.set_hyperlink(
          range.story,
          range.start.paraId,
          range.start.offset,
          range.end.paraId,
          range.end.offset,
          JSON.stringify(hyperlink),
          suggesting?.name,
          suggesting?.date
        )
      );
    },
    clearFormatting: (range, suggesting) => {
      ensureUndo(range.story);
      const since = facade.storiesChangedSince(Number.MAX_SAFE_INTEGER).revision;
      const receipt = mutate(() =>
        session.clear_formatting(
          range.story,
          range.start.paraId,
          range.start.offset,
          range.end.paraId,
          range.end.offset,
          suggesting?.name,
          suggesting?.date
        )
      );
      markDirty(facade.storiesChangedSince(since).stories);
      return JSON.parse(receipt) as YrsFormatReceipt;
    },
    applyParagraphStyle: (range, styleId, suggesting) => {
      ensureUndo(range.story);
      const reached = storiesReached(range);
      mutate(() =>
        session.apply_paragraph_style(
          range.story,
          range.start.paraId,
          range.start.offset,
          range.end.paraId,
          range.end.offset,
          styleId,
          suggesting?.name,
          suggesting?.date
        )
      );
      reached();
    },
    setParagraphAttrs: (range, attrs, suggesting) => {
      ensureUndo(range.story);
      const reached = storiesReached(range);
      mutate(() =>
        session.set_paragraph_attrs(
          range.story,
          range.start.paraId,
          range.start.offset,
          range.end.paraId,
          range.end.offset,
          JSON.stringify(attrs),
          suggesting?.name,
          suggesting?.date
        )
      );
      reached();
    },
    insertImage: (at, image, suggesting) => {
      ensureUndo(at.story);
      return mutate(
        () =>
          JSON.parse(
            session.insert_image(
              at.story,
              at.paraId,
              at.offset,
              JSON.stringify(image),
              suggesting?.name,
              suggesting?.date
            )
          ) as YrsReplaceReceipt
      );
    },
    setContentControlValue: (embedId, value) => {
      ensureUndo();
      markDirty('all');
      mutate(() => session.set_content_control_value(embedId, JSON.stringify(value)));
    },
    setContentControlValueAt: (at, value) => {
      ensureUndo(at.story);
      if (typeof value === 'string') markDirty('all');
      mutate(() =>
        session.set_content_control_value_at(at.story, at.paraId, at.offset, JSON.stringify(value))
      );
    },
    clearContentControlValue: (embedId) => {
      ensureUndo();
      markDirty('all');
      mutate(() => session.clear_content_control_value(embedId));
    },
    setImageGeometry: (embedId, geometry) => {
      ensureUndo();
      markDirty('all');
      mutate(() => session.set_image_geometry(embedId, JSON.stringify(geometry)));
    },
    setImageGeometryAt: (at, geometry) => {
      ensureUndo(at.story);
      mutate(() =>
        session.set_image_geometry_at(at.story, at.paraId, at.offset, JSON.stringify(geometry))
      );
    },
    setShape: (target, change) => {
      const json = shapeJson(change);
      if ('id' in target) {
        ensureUndo();
        markDirty('all');
        mutate(() => session.set_shape(target.id, json));
        return;
      }
      ensureUndo(target.story);
      mutate(() => session.set_shape_at(target.story, target.paraId, target.offset, json));
    },
    shapeProperties: (target) =>
      JSON.parse(
        'id' in target
          ? session.shape_properties(target.id)
          : session.shape_properties_at(target.story, target.paraId, target.offset)
      ) as DocxShapeProperties,
    insertPageBreak: (at) => {
      ensureUndo(at.story);
      return mutate(() => {
        const target = pageBreakTarget(facade, session, at);
        session.insert_page_break(target.story, target.paraId, target.offset);
        return target;
      });
    },
    insertSectionBreak: (at, type) => {
      ensureUndo(at.story);
      mutate(() => {
        const final: { metadata?: ResidentPartMetadata } = {};
        splitSection(facade, session, at, (closing) => {
          if (closing) return closing;
          const properties = finalSectionProperties();
          final.metadata = finalSectionStartMetadata(
            JSON.parse(session.part_metadata_json()) as Partial<ResidentPartMetadata>,
            docxSourceKeys?.metadata,
            sourceClosing ?? sectionClosingParaIds(facade),
            type
          );
          if (!final.metadata) throw new Error('Section break needs the section properties');
          return properties;
        }, type);
        if (final.metadata) session.set_part_metadata(JSON.stringify(final.metadata), '[]');
      });
    },
    listSections: () => !facade.hasStory('body') ? [] : JSON.parse(session.list_sections_json()) as SectionInfo[],
    insertSectionBreakAfter: (paraId, kind) => {
      const result = facade.applyEdits({ expectVersion: facade.version(), steps: [{ op: 'insertSectionBreakAfter', target: { story: 'body', paraId }, kind }] });
      if (!result.ok) throw new DocxSectionError(result.failure.code, result.failure.message);
    },
    setSectionProperties: (section, properties) => {
      const id = typeof section === 'number' ? facade.listSections()[section - 1]?.closingParagraphId : section;
      if (!id || (typeof section === 'number' && (!Number.isSafeInteger(section) || section < 1))) throw new DocxSectionError('missing-target', 'Unknown section');
      const result = facade.applyEdits({ expectVersion: facade.version(), steps: [{ op: 'setSectionProperties', section: id, properties }] });
      if (!result.ok) throw new DocxSectionError(result.failure.code, result.failure.message);
    },
    insertWatermark: (at, watermark) => {
      ensureUndo(at.story);
      mutate(() =>
        session.insert_watermark(at.story, at.paraId, at.offset, JSON.stringify(watermark))
      );
    },
    applyRawOps: (story, ops) => {
      const rekeys = ops.some(
        (op) =>
          (op.op === 'insertEmbed' && op.kind === 'pilcrow') ||
          (op.op === 'setEmbedAttr' && op.key === 'paraId')
      );
      markDirty(rekeys ? 'all' : story);
      mutate(() => session.apply_raw_ops(story, JSON.stringify(ops)));
    },
    applySeedRawOps: (story, ops) => {
      markDirty(story);
      mutate(() => session.apply_seed_raw_ops(story, JSON.stringify(ops)));
    },
    setParagraphAttr: (paraId, key, value) => {
      markDirty('all');
      mutate(() => session.set_paragraph_attr(paraId, key, JSON.stringify(value ?? null)));
    },
    addComment: (ranges, commentAuthor, date, body) => {
      markDirty(ranges.map((range) => range.story));
      return mutate(
        () =>
          JSON.parse(
            session.add_comment(
              wireRanges(ranges),
              commentAuthor,
              date,
              JSON.stringify(body ?? null)
            )
          ) as YrsCommentReceipt
      );
    },
    updateComment: (id, patch) => {
      ensureUndo();
      mutate(() => {
        session.update_comment_metadata_json(id, JSON.stringify(patch));
        markDirty('all');
      });
    },
    setCommentRanges: (commentId, ranges) => {
      ensureUndo();
      mutate(() => {
        session.set_comment_ranges(commentId, wireRanges(ranges));
        markDirty('all');
      });
    },
    acceptChange: (target) => {
      markDirty('all');
      return mutate(() => {
        const receipt = JSON.parse(session.accept_change(wireChangeTarget(target))) as YrsResolveReceipt;
        proposals.reconcile();
        for (const registry of detachedProposals) registry.reconcile();
        return receipt;
      });
    },
    rejectChange: (target) => {
      markDirty('all');
      return mutate(() => {
        const receipt = JSON.parse(session.reject_change(wireChangeTarget(target))) as YrsResolveReceipt;
        proposals.reconcile();
        for (const registry of detachedProposals) registry.reconcile();
        return receipt;
      });
    },

    selectionContext: (range) => {
      const key = JSON.stringify(range);
      if (cachedSelectionContext?.key === key) {
        return JSON.parse(cachedSelectionContext.json) as YrsSelectionContext;
      }
      const json = session.selection_context(
        range.story,
        range.start.paraId,
        range.start.offset,
        range.end.paraId,
        range.end.offset
      );
      const context = JSON.parse(json) as YrsSelectionContext;
      cachedSelectionContext = { key, json };
      return context;
    },
    listRevisions: () => JSON.parse(session.list_revisions()) as YrsRevisionInfo[],
    ...commentLiveness(session),
    resolveComment: (commentId) =>
      JSON.parse(session.resolve_comment(commentId)) as YrsResolvedCommentAnchor[],
    listComments: () => JSON.parse(session.list_comments()) as YrsCommentInfo[],
    resolveRawMarks: () => JSON.parse(session.resolve_raw_marks()) as YrsRawMark[],
    storyIds: () => session.story_ids(),
    hasStory: (story) => !LONE_SURROGATE.test(story) && session.has_story(story),
    contentLocked: (story) => !LONE_SURROGATE.test(story) && session.content_locked(story),
    paragraphParts: ({ story, start, end }) => JSON.parse(session.paragraph_parts(story, start.paraId, start.offset, end.paraId, end.offset)),
    openParts: ({ story, start, end }) =>
      JSON.parse(session.open_parts(story, start.paraId, start.offset, end.paraId, end.offset)) as YrsStoryRange[],
    storyLength: (story) => session.story_len(story),
    storyChecksum: (story) => BigInt(session.story_checksum(story)),
    yrsBlocksForStory: (story, env = {}) => {
      const json = session.yrs_blocks_for_story(story, JSON.stringify(env));
      const blocks = JSON.parse(json) as unknown[];
      residentRenderInputs.set(story, structuredClone(env));
      return blocks;
    },
    paragraphs: (story) => JSON.parse(session.paragraphs(story)) as YrsParagraph[],
    searchText: (query, options = {}) => {
      if (!query) return [];
      const limit = options.limit ?? Number.POSITIVE_INFINITY;
      if ((!Number.isSafeInteger(limit) && limit !== Number.POSITIVE_INFINITY) || limit < 0) {
        throw new RangeError('search limit must be a non-negative safe integer');
      }
      return JSON.parse(
        session.search_text(
          query,
          options.caseSensitive ?? false,
          Number.isFinite(limit) ? Math.min(limit, 0xffffffff) : undefined
        )
      ) as YrsTextMatch[];
    },
    paragraphSpans: (story) => JSON.parse(session.paragraph_spans(story)) as YrsParagraphLength[],
    storySegments: (story) => JSON.parse(session.story_segments(story)) as YrsStorySegment[],
    paragraphSegments: (story, paraId) => JSON.parse(session.paragraph_segments(story, paraId)) as YrsStorySegment[] | null,
    workCounts: () => JSON.parse(session.work_counts()) as ReturnType<YrsSession['workCounts']>,
    storiesChangedSince: (since) =>
      JSON.parse(session.stories_changed_since(since)) as { revision: number; stories: string[] },
    storySegmentUnitDigests: (story) =>
      JSON.parse(session.story_segment_unit_digests(story)) as string[],
    storySegmentUnits: (story, units) =>
      JSON.parse(session.story_segment_units(story, Uint32Array.from(units))) as YrsStorySegment[][],
    tablePayload: (story, tableIndex) => {
      // No table has an index the u32 boundary would wrap; the story must still exist.
      if (!Number.isInteger(tableIndex) || tableIndex < 0 || tableIndex > 0xffffffff) {
        session.story_len(story);
        return null;
      }
      const payload = session.table_payload(story, tableIndex);
      return payload === undefined ? null : (JSON.parse(payload) as Record<string, unknown>);
    },
    locateParagraph: (story, paraId) =>
      JSON.parse(session.locate_paragraph(story, paraId)) as YrsParagraphSpan,
    paragraphIdCount: (story, paraId) => session.paragraph_id_count(story, paraId),

    paragraphIdentities: () =>
      JSON.parse(session.paragraph_identities()) as DocxParagraphIdentitySnapshot,
    persistParagraphIds: () => {
      markDirty('all');
      return mutate(
        () => JSON.parse(session.persist_paragraph_ids()) as DocxParagraphIdentityReceipt
      );
    },
    resolveParagraphAnchor: (anchor) =>
      JSON.parse(
        session.resolve_paragraph_anchor(JSON.stringify(anchor))
      ) as DocxParagraphAnchorResult,
    storyParagraphIds: (story) =>
      JSON.parse(session.story_paragraph_ids(story)) as Array<string | null>,
    paragraphSavePlan: () => parseParagraphSavePlan(session.paragraph_save_plan()),
    paragraphSavePlanWithLocalProvenance: () =>
      parseParagraphSavePlan(session.paragraph_save_plan_with_local_provenance()),
    recordSavedParagraphIds: (saved) =>
      mutate(
        () =>
          JSON.parse(session.record_saved_paragraph_ids(JSON.stringify(saved))) as Array<
            [string, string]
          >
      ),
    writtenParagraphIds: (bytes) =>
      JSON.parse(session.written_paragraph_ids(bytes)) as Record<string, string[]>,
    runInheritance: (styles) => {
      const inheritance = session.run_inheritance(JSON.stringify(styles ?? null));
      return {
        attributes: (paragraphStyle, runStyle, tableRun) =>
          JSON.parse(inheritance.attributes(paragraphStyle, runStyle, tableRun ? JSON.stringify(tableRun) : undefined)) as Record<string, unknown>,
        paragraphFormatting: (paragraphStyle, tableFormatting) =>
          JSON.parse(inheritance.paragraph_formatting(
            paragraphStyle, JSON.stringify(tableFormatting ?? null)
          )) ?? undefined,
        tableAttributes: (table) => JSON.parse(inheritance.table_attributes(JSON.stringify({
          formatting: table.formatting,
          columnWidths: table.columnWidths,
          rows: table.rows.map((row) => ({
            formatting: row.formatting,
            structuralChange: row.structuralChange,
            structuralDeletion: row.structuralDeletion,
            // Only whether a covered cell holds something matters: that keeps its row from joining the merge.
            cells: row.cells.map((cell) => ({
              formatting: cell.formatting,
              ...(cell.formatting?.vMerge === 'continue' && !isBlankCell(cell) ? { content: [{ type: 'table' }] } : {}),
            })),
          })),
        }))),
        dispose: () => inheritance.free(),
      };
    },
    exportStructured: (options) =>
      JSON.parse(
        session.export_structured_json(JSON.stringify(options))
      ) as DocxExportResult<DocxStructuredContent>,
    exportMarkdown: (options, markdownOptions = {}) =>
      JSON.parse(
        session.export_markdown_json(JSON.stringify(options), JSON.stringify(markdownOptions))
      ) as DocxExportResult<DocxMarkdownContent>,
    exportStructuredWithPages: (options) =>
      JSON.parse(
        session.export_structured_with_pages_json(JSON.stringify(options), undefined)
      ) as DocxExportResult<DocxPagedStructuredContent<DocxLayoutMap>>,
    exportStructuredWithPagesFor: (options, currentRequest) =>
      JSON.parse(
        session.export_structured_with_pages_json(JSON.stringify(options), currentRequest)
      ) as DocxExportResult<DocxPagedStructuredContent<DocxLayoutMap>>,
    exportSnapshotWithPrivateFonts: (fonts, fontLengths, request, options) =>
      JSON.parse(
        session.export_snapshot_with_private_fonts_json(
          fonts,
          fontLengths,
          request,
          JSON.stringify(options)
        )
      ) as
        | { ok: true; content: DocxPagedStructuredContent<DocxSnapshotLayoutMap> }
        | { ok: false; failure: DocxExportFailure },
    headings: (story) => JSON.parse(session.headings_json(story)) as DocxParagraphHeading[],
    listContentControls: (options = {}) =>
      JSON.parse(
        session.list_content_controls_json(JSON.stringify(options))
      ) as DocxContentControlsResult,
    findContentControls: (query, options = {}) =>
      JSON.parse(
        session.find_content_controls_json(JSON.stringify(query), JSON.stringify(options))
      ) as DocxContentControlsResult,

    version: () => workerDocumentVersion ?? session.version(),
    readParagraphs: (request) =>
      JSON.parse(session.read_paragraphs_json(JSON.stringify(request))) as DocxReadParagraphsResult,
    readStories: (request) =>
      JSON.parse(session.read_stories_json(JSON.stringify(request))) as DocxReadStoriesResult,
    listStories: () => JSON.parse(session.list_stories_json()) as DocxListStoriesResult,
    findText: (request) =>
      JSON.parse(session.find_text_json(JSON.stringify(request))) as DocxFindTextResult,
    validateEdits: (request) =>
      JSON.parse(session.validate_edits_json(JSON.stringify(request))) as DocxValidationResult,
    applyEdits: (request) =>
      mutate(() => {
        const result = JSON.parse(
          session.apply_edits_json(JSON.stringify(request))
        ) as DocxEditResult;
        if (result.ok && result.applied) markDirty(result.changedStories);
        return result;
      }),
    proposeChanges: (request) => mutate(() => proposals.propose(request)),
    setProposalStates: (request) => proposals.setStates(request),
    withdrawProposals: (request) => mutate(() => proposals.withdraw(request)),
    getProposals: () => proposals.snapshot(),
    createWorkerProposalRegistry: (state) => {
      if (destroyed) throw new Error('yrs session is destroyed');
      const registry = createProposalRegistry(proposalHooks);
      registry.mirror({ version: session.version(), proposals: state });
      registry.mirror(null);
      detachedProposals.add(registry);
      return {
        ...registry,
        propose: (request) => mutate(() => registry.propose(request)),
        withdraw: (request) => mutate(() => registry.withdraw(request)),
        destroy: () => { registry.destroy(); detachedProposals.delete(registry); },
      };
    },
    mirrorWorkerDocument: (mirror) => withYrsSelectionCause(facade, 'remote', () => {
      workerDocumentVersion = mirror?.version ?? null;
      proposals.mirror(mirror);
    }),
    workerDocumentMirrored: () => workerDocumentVersion !== null,
    onProposalChange: (listener) => {
      if (destroyed) throw new Error('yrs session is destroyed');
      return proposals.subscribe(listener);
    },
    setStyleLanguage: (styleId, slots) => {
      ensureUndo();
      markDirty('all');
      return mutate(() => session.set_style_language(styleId ?? undefined, JSON.stringify(slots)));
    },
    styleLanguages: () => JSON.parse(session.style_languages_json()),
    patchStyleLanguagesXml: source => session.patch_style_languages_xml(source),
    ensureListDefinition: (story, paraId, kind, lead) => {
      ensureUndo(story);
      const { listDef, listLevelIndents, ...attrs } = mutate(
        () => JSON.parse(
          lead === undefined
            ? session.ensure_list_definition(story, paraId, kind)
            : session.ensure_list_definition_after(story, paraId, kind, lead)
        ) as YrsParagraphAttrs & { listDef?: unknown; listLevelIndents?: unknown }
      );
      if (listDef === undefined && listLevelIndents === undefined) return attrs;
      const other: Record<string, unknown> = { ...attrs.other };
      if (listDef !== undefined) other.listDef = listDef;
      if (listLevelIndents !== undefined) other.listLevelIndents = listLevelIndents;
      return { ...attrs, other };
    },
    paragraphStyleNumbers: (story, paraId) => session.paragraph_style_numbers?.(story, paraId),
    createdListDefinitions: () => JSON.parse(session.created_list_definitions_json()),
    listDefinitionKeysInUse: () => JSON.parse(session.list_definition_keys_in_use_json()),
    formatTextTarget: (target, delta) => {
      ensureUndo(targetStory(target));
      return mutate(
        () =>
          JSON.parse(
            session.format_text_target_json(JSON.stringify(target), JSON.stringify(delta))
          ) as YrsTargetEditResult
      );
    },
    commentTextTarget: (target, comment) => {
      markDirty(targetStory(target));
      return mutate(
        () =>
          JSON.parse(
            session.comment_text_target_json(
              JSON.stringify(target),
              JSON.stringify({ ...comment, body: comment.body ?? null })
            )
          ) as YrsTargetEditResult
      );
    },
    selectionText: (range) =>
      JSON.parse(
        session.selection_text_json(
          range.story,
          range.start.paraId,
          range.start.offset,
          range.end.paraId,
          range.end.offset
        )
      ) as YrsSelectionText,

    exportPdf: async (displayListJson, optionsJson) =>
      (session as unknown as { exportPdf(list: string, options: string): { bytes: Uint8Array; warnings: Array<{ page: number | null; kind: 'text_shadow_dropped' | 'effect_dropped' | 'picture_rasterized' | 'image_undecodable' | 'font_substituted' | 'font_collection_index_ignored' | 'font_variation_ignored' | 'font_embedded_whole' | 'link_scheme_rejected' | 'destination_missing' | 'vertical_text_unsupported' | 'op_unsupported' | 'text_unmapped' | 'alt_text_missing' | 'other'; name: string | null }> } })
        .exportPdf(displayListJson, optionsJson),
    renderPngTarget: (displayListJson, targetJson, optionsJson) =>
      (session as unknown as { renderPngTarget(list: string, target: string, options: string): Uint8Array })
        .renderPngTarget(displayListJson, targetJson, optionsJson),
    renderPngTargetReport: (displayListJson, targetJson, optionsJson) =>
      (session as unknown as { renderPngTargetReport(list: string, target: string, options: string): { png: Uint8Array; pictures: PngUnavailablePicture[]; skippedEffects: string[] } })
        .renderPngTargetReport(displayListJson, targetJson, optionsJson),
    canvasSkippedEffects: (pageIndex, unavailable) =>
      (session as unknown as { canvasSkippedEffects(page: number, unavailable: Uint32Array): number })
        .canvasSkippedEffects(pageIndex, unavailable),
    renderPng: async (target, options) => {
      if (destroyed) throw new Error('YrsSession is destroyed');
      if (!pngExporter) {
        if (!loadPngExporter) throw new Error('renderPng needs a session from createYrsSession');
        const { createPngExporter } = await loadPngExporter();
        if (destroyed) throw new Error('YrsSession is destroyed');
        pngExporter ??= createPngExporter(facade);
      }
      return pngExporter.render(target, options);
    },

    destroy: () => {
      if (destroyed) return;
      destroyed = true;
      pngExporter?.dispose();
      invalidateReadCaches();
      residentFonts.length = 0;
      forgetMaterializedSource(session);
      docxSource = null;
      docxSourceKeys = null;
      sourceClosing = null;
      resetMedia();
      listeners.clear();
      proposals.destroy();
      for (const registry of detachedProposals) registry.destroy();
      detachedProposals.clear();
      pendingUpdates.length = 0;
      if (observing) {
        const unsubscribe = unsubscribeUpdates;
        unsubscribeUpdates = null;
        observing = false;
        unsubscribe?.();
      }
      session.free();
    },
  };

  registerSessionInternals(facade, {
    partMetadata: () => {
      const listed = JSON.parse(session.part_metadata_json()) as Partial<ResidentPartMetadata>;
      return listed.body ? (listed as ResidentPartMetadata) : null;
    },
    headerFooterAliases,
    unavailableTablesFrom: (roots) => JSON.parse(session.unavailable_tables_from(JSON.stringify(roots))) as YrsTableLoc[] | null,
    mediaSources: () => session.media_sources_json(),
    materializedSource,
    setHeaderFooterAliases: (json) => mutate(() => session.set_header_footer_aliases(json)),
    sourcePackage: () =>
      docxSource && docxSourceKeys
        ? { buffer: docxSourceBuffer(docxSource), keys: docxSourceKeys }
        : null,
    sourceNoteSeparators: () => {
      const source = docxSource;
      if (!source) return null;
      const buffer = wholeBuffer(source);
      const cached = buffer ? sourceNoteSeparatorKeys.get(buffer) : viewSeparators?.source === source ? viewSeparators.keys : undefined;
      if (cached) return cached;
      const full = materializedSource();
      if (!full) return null;
      const keys = noteSeparatorKeys(full);
      if (!buffer) viewSeparators = { source, keys };
      return keys;
    },
    compareDocx: (original, revised, options) => {
      markDirty('all');
      const json = mutate(() => {
        forgetMaterializedSource(session);
        const compared = session.compare_docx_json(original, revised, options);
        forgetSavedListDefinitions(facade);
        proposals.reset();
        return compared;
      });
      docxSource = original.slice();
      docxSourceKeys = null;
      sourceClosing = null;
      return json;
    },
    finishComparedDocx: (bytes) => session.finish_compared_docx_json(bytes),
    failComparedDocx: (message) => session.fail_compared_docx_json(message),
  });

  sectionSavePlanTestSeam.hook?.attach(facade, session);
  return facade;
}

/** Borrows an opened edit session for saving; never destroy the facade. @internal */
export function wrapOpenedEditSession(
  session: EditSession,
  clientId: number,
  source: Uint8Array,
  hostJson: string
): { session: YrsSession; host: YrsDocxHost } {
  const buffer = docxSourceBuffer(source);
  let exact = openedSources.get(buffer);
  if (!exact) {
    exact = new Uint8Array(buffer);
    openedSources.set(buffer, exact);
  }
  const host = decodeDocxHost(hostJson, exact);
  return { session: wrapSession(session, clientId, { source: exact, host }), host };
}
