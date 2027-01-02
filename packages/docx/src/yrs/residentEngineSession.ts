import { commentLiveness } from '../../../../shared/office-session/docxReview';
import { readRetainedLayoutMeta } from './layoutMeta';
import { PeerMetadataError } from './peerMetadata';
import { decodeEncodedSelection, encodeStickySelection, resolveStickySelection } from './encodedSelection';
import type {
  YrsEngineApplyProfile,
  YrsParagraph,
  YrsParagraphLength,
  YrsParagraphSpan,
  YrsRegionLayoutProgress,
  YrsReplaceReceipt,
  YrsResidentCaretSnapshot,
  YrsResolvedCommentAnchor,
  YrsRevisionInfo,
  YrsSelection,
  YrsSelectionContext,
  YrsSelectionText,
  YrsSession,
  YrsStorySegment,
  YrsStoryRange,
  YrsTextMatch,
  YrsLoc,
  YrsCellLoc,
  YrsInlineFormatDelta,
  YrsTableLoc,
  YrsTableReceipt,
} from './index';
import type {
  CollaborationTextInsertion,
  CollaborationUpdateOrigin,
} from '../collaboration/types';
import { requireUnreservedClientId } from '../collaboration/protocol';
import type {
  DocxEditRefusal,
  DocxTextRange,
  DocxEditResult,
  DocxFindTextResult,
  DocxReadParagraphsResult,
  DocxReadStoriesResult,
} from './edits';
import type {
  DocxParagraphAnchorResult,
  DocxParagraphIdentitySnapshot,
} from './paragraphIdentity';
import type { DocxSidebarReader } from './sidebarReads';
import type { ProposalGeometryReader, ProposalGeometryRevision } from './proposalGeometry';
import type { DocxProposalSession } from './proposals';
import type { DocxPageExportOptions } from './pagedExport';
import type { DocxContentControlsResult } from './contentControls';
import type { YrsPositionOutline } from './yrsPositionProjection';
import type { ResidentSaveRecord } from './residentSave';
import type { Comment } from '../types/content';
import type { Document, DocumentBody, SectionProperties } from '../types/document';
import type { DocxListStoriesResult } from './stories';
import type { DocxCommentPatch } from './residentReview';
import { mergeBesideReviewLists } from './residentReviewLists';
import type { DocxRowFormat, DocxRowHeight, DocxSvgMedia } from './residentCommandProtocol';
import { endsInSectionBreak, lackingReferences, listedSections, mainDocument, missingHeadersFooters, removedHeadersFooters, withLivingHeadersFooters, withoutMissingHeadersFooters, writtenHeadersFooters, type HeadersFooters } from './headerFooterSave';
import type { SectionInfo } from './sections';
import { projectResidentComments, type ResidentCommentRecoveryState, type ResidentCommentProjection } from './residentCommentProjection';
import { DirtyProjectionStories } from './dirtyProjectionStories';
import { resolveHostJsonCommentMedia } from './hostMedia';
import { editSessionUpdateEvents } from './updateEvents';
import { engineReadsFieldsInChanges, fieldsInChangesSessions, readingFieldsInChanges } from './fieldsInChanges';
import { createEditSession, preloadEditWasm, setEditWasmHeapLimit } from './wasm/index';
import { decodeDocxHostJson, forgetMaterializedSource, seedDocxCommentMetadata, wrapOpenedEditSession, wrapSession } from './yrsSessionFacade';
import { documentToYrs } from './documentToYrs';
import { residentSvgSources, tokenizeResidentDocument } from './residentSource';
import { isAddedFootnote, withAddedFootnotes } from './addedFootnotes';
import { partMetadata, withPartMetadata, readPartGeometry, type ResidentPartMetadata, type ResidentPartGeometry } from './residentParts';
import { residentBodyPositions } from './residentSearch';
import { frameDeltaEpoch, type RetainedFrame } from '../layout/render/frameDelta';
import type { DrawnPages } from './residentDisplayListQueries';
import type { DisplayListHitRegion, DisplayListRect } from '../layout/render/displayListQueries';
import type { ResidentControlTarget, ResidentControlPosition } from './residentControls';
import { withPackageMetadata, type ResidentPackageMetadata } from './residentProperties';
import { getDocumentWatermark } from '../docx/watermarkApi';
import { layoutWatermarks } from '../docx/layoutWatermarks';
import { resolvedFinalSectionProperties, updateFinalSectionProperties } from '../editor/finalSection';
import { nativeTabStops, readSectionSnapshot, residentSectionPropertiesAt, sectionMarkKey, withSectionIds, withSectionNames, withSectionSnapshot, withSectionMarks, withTextSections, type DocxSectionMargins, type ResidentSectionParagraphs, type ResidentSectionSnapshot, type SectionMark } from './residentSections';
import { pageBreakTarget, splitSection } from './sectionBreak';
import { shapeJson } from './shapeDraft';

/** @internal */
export interface ResidentExactPrefixLayout {
  provisional: boolean;
  pages: number;
  /** The widest page of the whole document, while only a prefix is laid out. */
  documentWidth?: number;
}

export type ResidentEngineSession = Pick<
  YrsSession,
  | 'clientId'
  | 'applyDelete'
  | 'applyDeleteProfiled'
  | 'applyInput'
  | 'applyInputProfiled'
  | 'applyRawOps'
  | 'applyUpdate'
  | 'applyUpdateChunks'
  | 'paragraphs'
  | 'selectionContext'
  | 'storySegments'
  | 'contentLocked'
  | 'openParts'
  | 'paragraphParts'
  | 'cellSelection'
  | 'setCellSelection'
  | 'insertRow'
  | 'insertColumn'
  | 'deleteRow'
  | 'deleteColumn'
  | 'deleteTable'
  | 'mergeCells'
  | 'splitCell'
  | 'setCellShading'
  | 'setCellBorders'
  | 'setTableProperties'
  | 'setCellTextFormat'
  | 'setTableHeaderRows'
  | 'insertTable'
  | 'insertTableFragment'
  | 'validateTableFragment'
  | 'insertImage'
  | 'insertPageBreak'
  | 'insertSectionBreak'
  | 'tablePayload'
  | 'setHyperlink'
  | 'setImageGeometryAt'
  | 'setColumnWidth'
  | 'setRowHeight'
  | 'insertText'
  | 'insertLineBreak'
  | 'insertShape'
  | 'setShape'
  | 'shapeProperties'
  | 'insertEquation'
  | 'replaceRange'
  | 'deleteRange'
  | 'splitParagraph'
  | 'toggleMark'
  | 'formatRange'
  | 'clearFormatting'
  | 'setParagraphAttrs'
  | 'applyParagraphStyle'
  | 'beginUndoCapture'
  | 'addUndoBoundary'
  | 'canUndo'
  | 'canRedo'
  | 'undo'
  | 'redo'
  | 'addComment'
  | 'setCommentRanges'
  | 'listComments'
  | 'acceptChange'
  | 'rejectChange'
  | 'beginRegionLayout'
  | 'buildDisplayListFrame'
  | 'buildDisplayPagesFrame'
  | 'releaseDisplayPagesFrame'
  | 'clearFonts'
  | 'destroy'
  | 'encodeSelection'
  | 'encodeStateAsUpdate'
  | 'encodeStateAsUpdateChunks'
  | 'encodeStateVector'
  | 'findContentControls'
  | 'listContentControls'
  | 'layoutDocumentJson'
  | 'layoutFontRequirementsJson'
  | 'layoutDocumentWithRegionsRetainedJson'
  | 'layoutDocumentWithRegionsRetainedMeta'
  | 'retainedLayoutJson'
  | 'loadMediaSources'
  | 'loadNoteSeparators'
  | 'loadState'
  | 'setPartialDocument'
  | 'measureParagraphJson'
  | 'onUpdate'
  | 'outlineGlyphJson'
  | 'registerFont'
  | 'updateFontOutlines'
  | 'registerSubstituteFont'
  | 'residentCaretSnapshot'
  | 'residentDeletedUnits'
  | 'resumeRegionLayout'
  | 'selection'
  | 'selectionText'
  | 'resolveComment'
  | 'searchText'
  | 'encodeStickyPosition'
  | 'encodeStickySelection'
  | 'resolveStickySelection'
  | 'resolveStickyPosition'
  | 'setDisplayRetainBuiltPages'
  | 'setDisplayWindow'
  | 'setSelection'
  | 'readStories'
  | 'listStories'
  | 'storiesChangedSince'
  | 'yrsBlocksForStory'
> & {
  /** Whether the table style keeps the text of a cell from wrapping. The cell's own setting comes first. */
  styleNoWrap(at: YrsCellLoc): boolean;
  /** Whether a table formats its first row as a header, by its own look or else that of its style. */
  tableHasHeaderRow(table: YrsTableLoc): boolean;
  /** The rows of a table that a bookmark, comment, field or permission with an end in one of them covers beyond that row. */
  tableRowsSharingRanges(table: YrsTableLoc): number[];
  /** Puts the rows of a table in `order`, their current indexes in the new order. */
  reorderTableRows(table: YrsTableLoc, order: readonly number[]): YrsTableReceipt;
  /**
   * The heights that paint rows `first` to `last` of a table as high as the tallest of them, each
   * with the exact height in twips that does the same.
   * `undefined` while the layout is not of the current document, `null` for a table it does not hold.
   */
  equalRowHeights(table: YrsTableLoc, first: number, last: number): [row: number, height: DocxRowHeight, exact: number][] | null | undefined;
  /** Whether the style of a table keeps a row on one page. The row's own setting comes first. */
  styleCantSplit(table: YrsTableLoc, first: number, last: number): boolean[];
  /** The width in twips each column of a table is laid out at. `undefined` and `null` as for `equalRowHeights`. */
  shownColumnWidths(table: YrsTableLoc): number[] | null | undefined;
  /** Sets the widths of the first grid columns of a table in one change. */
  setColumnWidths(table: YrsTableLoc, widths: readonly number[]): YrsTableReceipt;
  /** Formats rows of a table in one change; an omitted property keeps its value. */
  setRowFormats(table: YrsTableLoc, formats: readonly DocxRowFormat[]): YrsTableReceipt;
  /** Internal: the pages the engine drew last, which the worker's queries read. */
  drawnPages?: DrawnPages;
  /** Moves an inline embed in one transaction. Internal: concurrent moves would duplicate it, so collaboration never reaches it. */
  moveEmbed(at: YrsLoc, to: YrsLoc): YrsReplaceReceipt;
  /**
   * Internal: the worker's input-method typing path, not for hosts.
   * Types `text` over `range` (inserts it at a collapsed one) with the cursor formatting `delta`
   * as one edit, leaving what `replaceRange` or `insertText` and then `formatRange` of the typed
   * text with `delta` would. `null`, changing nothing, where it cannot (an edit spanning
   * paragraphs, one whose paragraph resident input is not ready, a delta that sets nothing or is
   * refused): the caller then types and formats as two edits.
   */
  typeWithCaretMarks?(range: YrsStoryRange, text: string, delta: YrsInlineFormatDelta): YrsReplaceReceipt | null;
  setUndoInputTime(span: readonly [first: number, last: number] | null): void;
  /** Grid widths that fit a table to its content: empty when it already is, `null` until the current document is laid out. */
  fittedColumnWidths(table: YrsTableLoc): number[] | null;
  fitTableColumns(table: YrsTableLoc, widths: readonly number[]): YrsTableReceipt;
  splitSection(at: YrsLoc, properties: SectionProperties, start: NonNullable<SectionProperties['sectionStart']>): YrsLoc;
  /**
   * Display ranges of the paragraphs, tables and block controls of `root` that `ranges` touch.
   * A paragraph's `length` counts story units; its inline `controls` give each node's story
   * offset and display range. `selection` maps both ends to display positions.
   */
  storyGeometry(root: string, ranges: Array<[number, number]>, selection?: [YrsLoc, YrsLoc]): {
    paragraphs: Array<{ story: string; paraId: string; index: number; from: number; to: number; leading: number; length: number;
      controls?: Array<{ offset: number; from: number; to: number }> }>;
    tables: Array<{ story: string; tableIndex: number; from: number; to: number; at: YrsLoc;
      cells: Array<{ story: string; paraId: string; row: number; column: number; rowspan: number; colspan: number; from: number; to: number }> }>;
    controls: Array<{ story: string; contentStory: string; from: number; to: number }>;
    selection: [number, number] | null;
  };
  /** Rects of the resident display list for each `[from, to)` range of one region, in order. */
  storyRangeRects(region: DisplayListHitRegion, partId: string, ranges: readonly (readonly [number, number])[]): DisplayListRect[][];
  clearCellSelection(): YrsLoc | null;
  /**
   * @internal A key that changes whenever an embed, a table's rows, cells or cell stories, or
   * the set of stories changes, and with every document instance, seed or loaded state. Text
   * deleted inside one paragraph leaves it as it was.
   */
  cellStructureKey?(): string;
  controlTargets(): ResidentControlTarget[];
  repeatControlAt(at: ResidentControlPosition, remove: boolean): boolean;
  setControlValue(at: ResidentControlPosition, value: import('./index').YrsContentControlValue): void;
  partDocument(): Document;
  /** The header and footer references a section of the opened file takes over from earlier ones, which its mark does not list; empty until margins change. */
  inheritedReferences(section: string): Pick<SectionProperties, 'headerReferences' | 'footerReferences'>;
  /**
   * Whether `section` surely names one entry of the list of sections, as found when the document was opened. None does in a text that ended in a
   * section break, whose last entry is the end of the text too; there headers and footers go by their page. Where a content control holds a
   * section, which the list does not, only `final` does.
   */
  namesSection(section: string): boolean;
  /** False once margins changed and this section's mark did too: in a shared document it takes no first header or footer then. */
  storesAddedReferences(section: string): boolean;
  setPartDocument(document: Document, removeStories?: string[]): boolean;
  /** The ids of every footnote in the opened package, the separators included, and of those with a mark of their own; empty until `loadFootnotes` has run. */
  readonly openedFootnotes: { ids: readonly number[]; ownMarks: readonly number[] };
  loadFootnotes(): Promise<void>;
  partStory(relationshipId: string): string;
  partGeometry(frame: RetainedFrame): ResidentPartGeometry[];
  propertyDocument(): Document;
  /** The `w:next` style a paragraph break at `at` gives the new paragraph, or null to keep the split's own. */
  nextParagraphStyle(at: YrsLoc): string | null;
  setPropertyDocument(document: Document): boolean;
  /** Every section, with the tab stops of `paragraphs`, or of every paragraph when omitted. */
  sectionProperties(paragraphs?: ResidentSectionParagraphs): ResidentSectionSnapshot;
  setSectionMargins(section: string, margins: DocxSectionMargins): boolean;
  updateComment(id: string, patch: DocxCommentPatch): void;
  commentProjection(fresh?: boolean): ResidentCommentProjection | null;
  /** Seeds the opened package's comment metadata, unless the session joined from a peer's state. */
  initializeComments(recovery?: ResidentCommentRecoveryState): void;
  commentRecoveryState?(): ResidentCommentRecoveryState;
  /** The list a paragraph goes on for Bullets or Numbering; an engine without it refuses the list toggle. */
  ensureListDefinition?: YrsSession['ensureListDefinition'];
  /** Whether the style a paragraph has now numbers it; without it the flag stored at load decides. */
  paragraphStyleNumbers?: YrsSession['paragraphStyleNumbers'];
  mediaDataUrl(token: string): string | null;
  /** The pictures whose display copy is SVG, which a worker cannot decode. */
  svgMedia?(): DocxSvgMedia[];
  /**
   * @internal Typing echo model of one font at one shaping size, shaped with `language`; see
   * `echo_glyph_set_json`. With `known`, its pairs are only those with a character of
   * `alphabet` from `known` on, for a caller holding the pairs of the first `known`.
   */
  echoGlyphSetJson(fontId: number, size: number, kern: boolean, alphabet: string, language?: string, known?: number): string;
  /**
   * @internal The faces the typing echo needs for the line `[lineStart, lineEnd)` of the paragraph
   * whose text run holds display position `position`; see `echo_faces_json`. Undefined before a
   * region pass or where no text run holds `position`.
   */
  echoFacesJson?(position: number, alphabet: string, lineStart: number, lineEnd: number): string | undefined;
  refreshPageNumbers(): { ok: true; changed: number; skipped?: string[] } | { ok: false; reason: 'no-source' | 'no-layout' | 'unsettled' | 'read-only' };
  isInContents(story: string, paragraphId: string): boolean;
  /** @internal */
  proposalEngine: DocxProposalSession & Pick<YrsSession, 'validateEdits'> & {
    /** Replaces many places as one step, all or none; `kept` counts those that cannot be changed. */
    replacePlaces(request: { expectVersion: string; targets: DocxTextRange[]; text: string; suggest?: { author: string; date: string } }):
      | { ok: true; version: string; applied: boolean; replaced: number; kept: number; changedStories: string[] } | DocxEditRefusal;
  };
  /** @internal */
  pageTextsJson(pages: Uint32Array): string;
  /** @internal */
  geometryReader: ProposalGeometryReader & DocxSidebarReader;
  /** @internal The segments of the story's paragraphs at `indices`, each ending with its pilcrow. */
  paragraphSegments(story: string, indices: readonly number[]): YrsStorySegment[][];
  /** @internal Index of the first paragraph of `story` with `paraId`, in `paragraphSpans` order, or -1. */
  paragraphUnit(story: string, paraId: string): number;
  /** @internal Ids of the tracked changes of `at.story` whose range holds `at`, in `listRevisions` order. */
  revisionIdsAt(at: YrsLoc): string[];
  /** @internal */
  paragraphIdentities(): DocxParagraphIdentitySnapshot;
  /** @internal Marks Word paragraph ids as saved, as a save does. */
  recordSavedParagraphIds(saved: readonly (readonly [owner: string, paraId: string])[]): void;
  /** @internal How many steps can be undone, one after the other. */
  undoSteps(): number;
  /** @internal */
  exportStructuredWithPagesJson(options: DocxPageExportOptions, currentRequest: string): string;
  /** The region layout of only as much of the body as fills `pages` pages. */
  layoutDocumentWithRegionsPrefixRetainedJson(input: string, pages: number): string;
  /**
   * @internal The retained region layout of exactly the first `pages` pages when nothing later
   * can change them (`provisional`), or of the whole document.
   */
  layoutDocumentWithRegionsExactPrefixRetained(input: string, pages: number): ResidentExactPrefixLayout;
  /** Limit incremental rebuilds to the display window and caret pages. Off by default. */
  setWindowedIncrementalBuilds(enabled: boolean): void;
  /** @internal */
  setDirectBatches(enabled: boolean): void;
  /** @internal */
  directBatchesApplied(): number;
  /** @internal */
  markProjectionStories(stories: readonly string[]): void;
  /** Whether a remote update is held until the one it depends on arrives. */
  hasPendingUpdate(): boolean;
  /** Parses and seeds a DOCX; returns the host metadata JSON the main thread decodes. */
  openDocx(bytes: Uint8Array, digest?: string, generation?: string, seedStories?: boolean): string;
  /** With `initialUpdate`, the shared state replaces the package's stories. */
  openSourceDocx(bytes: Uint8Array, options: { digest?: string; generation?: string; mediaTokens?: boolean; initialUpdate?: Uint8Array; state?: Uint8Array }): string;
  decodeFont(bytes: Uint8Array): Uint8Array;
  takeBaseLatinMiss?(): boolean;
  openDocument(document: Document, options: { generation?: string; mediaTokens?: boolean; initialUpdate?: Uint8Array }): void;
  readDocument(record: ResidentSaveRecord, source: { bytes: ArrayBuffer; hostJson: string } | null, projection: {
    host?: Document;
    comments?: Comment[];
    commentIds?: ReadonlyMap<number, string>;
  }): Promise<Document>;
  saveDocument(host: Document | undefined, comments: Comment[], record: ResidentSaveRecord): Promise<ArrayBuffer>;
  /** Caches save seed states while unchanged, within a paragraph and inflated package budget. */
  primeSaveSeedStates(maxParagraphs: number, maxInflatedBytes: number): boolean;
  /** One slice of {@link primeSaveSeedStates} digesting about `maxBytes` bytes: 0 known, 1 more to do, 2 declined. */
  primeSaveSeedStatesSlice(maxParagraphs: number, maxInflatedBytes: number, maxBytes: number): number;
  /** What the last {@link primeSaveSeedStatesSlice} call charged against its `maxBytes`. */
  primeLastSliceCost(): number;
  /** Opens a display-only preview with a block limit and optional paragraph budget; null when refused. */
  openDocxPreview(bytes: Uint8Array, blocks: number, paragraphBudget?: number): string | null;
  /** The whole document state as one yrs v1 update. */
  encodeState(): Uint8Array;
  encodePeerMetadata?(): Uint8Array;
  /** Tracked changes in the document, leaving out the revisions in `excluding`. */
  revisionCount(excluding?: ReadonlySet<string>): number;
  /** The retained region layout pass without serializing its reply. */
  layoutDocumentWithRegionsRetained(input: string): void;
  /** The region pass after one edit, resident when that edit was a plain text edit. */
  layoutDocumentWithRegionsAfterEdit(input: string): void;
  /** The retained region layout's `headersFooters` JSON, when it has any. */
  retainedHeadersFootersJson(): string | undefined;
  /** @internal */
  save(
    source: Uint8Array,
    hostJson: string,
    host: Document | undefined,
    comments: Comment[],
    record: ResidentSaveRecord,
    stories?: readonly string[],
    yieldSave?: () => Promise<void>
  ): Promise<ArrayBuffer>;
};

export async function createResidentEngineSession(
  heapLimitBytes?: number,
  clientId = randomClientId()
): Promise<ResidentEngineSession> {
  requireUnreservedClientId(clientId);
  await preloadEditWasm();
  setEditWasmHeapLimit(heapLimitBytes);
  return residentEngineSession(clientId);
}

export function createResidentSaveWarmupSession(): ResidentEngineSession {
  return residentEngineSession(randomClientId());
}

/** Body paragraphs by place, one without a place left out; other stories last. */
function inDocumentOrder(reader: ResidentEngineSession['geometryReader'], paragraphs: ResidentSectionParagraphs): ResidentSectionParagraphs {
  const placeOf = residentBodyPositions(reader);
  return paragraphs.map(paragraph => ({ paragraph, place: paragraph.story === 'body' || paragraph.story.startsWith('body:')
    ? placeOf({ ...paragraph, offset: 0 }) : Number.MAX_SAFE_INTEGER }))
    .filter((entry): entry is typeof entry & { place: number } => entry.place !== null)
    .sort((left, right) => left.place - right.place).map(({ paragraph }) => paragraph);
}

/**
 * `stored` with the headers, footers, notes and relationships of `opened` that it leaves out: page setup or a section
 * break by a program stores the last section alone. A part is there while its text is, `hasText`; removing one removes its text.
 */
function withOpenedParts(stored: ResidentPartMetadata, opened: Document, hasText: (part: string, kind: 'hf' | 'fn' | 'en') => boolean): ResidentPartMetadata {
  if (stored.body.sections) return stored;
  const source = partMetadata(opened), final = stored.body.finalSectionProperties;
  const gone = new Set([...source.headers ?? [], ...source.footers ?? []].flatMap(([id]) => hasText(id, 'hf') ? [] : [id]));
  const parts = <T>(own: [string, T][] = [], listed: [string, T][] = []) => [...new Map([...own.filter(([id]) => !gone.has(id)), ...listed])];
  const notes = <T extends { id: number }>(kind: 'fn' | 'en', own: T[] = [], listed: T[] = []) =>
    [...new Map([...own.filter(({ id }) => hasText(String(id), kind)), ...listed].map(note => [note.id, note])).values()];
  return {
    body: { sections: undefined, finalSectionProperties: final && { ...final,
      headerReferences: final.headerReferences?.filter(({ rId }) => !gone.has(rId)), footerReferences: final.footerReferences?.filter(({ rId }) => !gone.has(rId)) } },
    headers: parts(source.headers, stored.headers), footers: parts(source.footers, stored.footers),
    footnotes: notes('fn', source.footnotes, stored.footnotes), endnotes: notes('en', source.endnotes, stored.endnotes),
    relationships: parts(source.relationships, stored.relationships),
  };
}

function residentEngineSession(clientId: number): ResidentEngineSession {
  const hub = editSessionUpdateEvents(createEditSession(requireUnreservedClientId(clientId)));
  const session = hub.session;
  let partBase: Document | undefined;
  const commentAliases = new Map<string, number>();
  let commentsInitialized = false;
  let commentsImported = false;
  let partsTouched = false;
  /** Whether anybody added a footnote; `noteRevision` is the story revision at which other people's edits were last looked at. */
  let footnotesAdded = false;
  let noteRevision = 0;
  let noteStories: { version: string; ids: string[] } | null = null;
  let marginsTouched = false;
  let sectionsTouched = false;
  let endsInBreak = false;
  /** What the engine said of the section marks when the document was opened. */
  let openedSectionRevision: string | undefined;
  /** Another one after any change of the settings a paragraph of the text closes a section with. */
  const sectionRevision = () => session.resident_section_revision().split(':')[1];
  let otherSections = false;
  /** The text as its file has it. */
  let fileBody: DocumentBody | undefined;
  const seededSectionMarks = new Map<string, string>();
  /** The headers and footers added since opening that `save` wrote, by relationship id. */
  const savedParts = new Set<string>();
  let sectionNames = { host: new Map<string, string>(), resident: new Map<string, string>() };
  let sectionLayout: { revision: string; sections: ResidentSectionSnapshot['sections'] } | null = null;
  let sectionSnapshot: { revision: string; sections: ResidentSectionSnapshot['sections'] } | null = null;
  const parsedMedia = new Map<string, string>();
  /** SVG pictures of a parsed document opened without media tokens, named by data URL. */
  let parsedSvg: string[] = [];
  let parsedFacade: YrsSession | undefined;
  /** The story revision the parsed document's projection memo last saw. */
  let parsedStoryRevision = 0;
  const initializeComments = (recovery?: ResidentCommentRecoveryState) => {
    if (recovery) {
      commentAliases.clear();
      for (const [id, alias] of recovery.aliases) commentAliases.set(id, alias);
      commentsInitialized = recovery.initialized;
    }
    if (commentsInitialized) return;
    const source = commentsImported ? partBase?.package.document.comments ?? [] : [];
    const existing = new Set<string>(JSON.parse(session.list_comments()).map((comment: { id: string }) => comment.id));
    for (const comment of source) session.seed_comment_metadata_json(String(comment.id), JSON.stringify({
      author: comment.author ?? '', date: comment.date ?? '', done: comment.done ?? false,
      parentId: comment.parentId === undefined ? null : String(comment.parentId),
      ...(existing.has(String(comment.id)) ? {} : { body: comment.blockContent ?? comment.content }),
    }));
    commentsInitialized = true;
  };
  const footnoteStories = (): string[] => {
    const version = session.version();
    if (noteStories?.version !== version) noteStories = { version, ids: session.story_ids().filter((story) => story.startsWith('fn:')) };
    return noteStories.ids;
  };
  const noticeFootnotes = (): void => {
    const opened = partBase;
    if (!opened || footnotesAdded) return;
    const changes = JSON.parse(session.stories_changed_since(noteRevision)) as { revision: number; stories: string[] };
    noteRevision = changes.revision;
    footnotesAdded = changes.stories.some((story) => isAddedFootnote(story, opened));
  };
  let closingMarks: { revision: string; marks: SectionMark[]; asOpened: boolean } | undefined;
  const marksRevision = () => session.resident_section_revision().split(':').slice(1).join(':');
  /** The paragraphs of the body that close a section, with their marks. Reading them all is dear in a long document, so only after one can have changed or gone. */
  const readClosingMarks = (): SectionMark[] => {
    const revision = marksRevision();
    if (closingMarks?.revision !== revision) {
      const marks = resident.paragraphs('body').flatMap(({ paraId, properties }) => {
        const mark = (properties.sectPr ?? properties._sectionProperties) as SectionProperties | undefined;
        return mark ? [{ paraId, mark }] : [];
      });
      const opened = [...seededSectionMarks], there = new Set(marks.map(({ paraId }) => paraId));
      // One the file lists and nothing closes any more leaves the page as it was opened.
      closingMarks = { revision, marks, asOpened: opened.some(([id]) => !there.has(id)) ||
        marks.length === opened.length && marks.every(({ paraId, mark }, at) => opened[at]![0] === paraId && opened[at]![1] === sectionMarkKey(mark)) };
    }
    return closingMarks.marks;
  };
  /** What changes text inside one paragraph leaves the marks as they were read, unless a listener sets one meanwhile. */
  const keepingMarks = <T>({ start, end }: YrsStoryRange, apply: () => T): T => {
    const known = start.paraId === end.paraId && closingMarks?.revision === marksRevision() ? sectionRevision() : undefined;
    try {
      return apply();
    } finally {
      if (known !== undefined && sectionRevision() === known) closingMarks!.revision = marksRevision();
    }
  };
  /** `document` with its sections as the text has them now: a program can change them, and stores no list of them. */
  const withLiveSections = (document: Document, listed: boolean): Document => {
    if (endsInBreak || otherSections) return document;
    if (!listed) return withTextSections(document, readClosingMarks());
    return sectionsTouched || sectionRevision() === openedSectionRevision ? document : withSectionMarks(document, readClosingMarks());
  };
  const partDocument = (): Document => {
    if (!partBase) throw new Error('Part metadata requires an opened package');
    const stored = JSON.parse(session.part_metadata_json()) as ResidentPartMetadata;
    const properties = JSON.parse(session.document_properties_json()) as { metadata?: ResidentPackageMetadata };
    const opened = properties.metadata ? withPackageMetadata(partBase, properties.metadata) : partBase;
    const whole = stored.body && withOpenedParts(stored, opened, (id, kind) => session.has_story(kind === 'hf' ? resident.partStory(id) : `${kind}:${id}`));
    const listed = withLiveSections(whole ? withPackageMetadata(withPartMetadata(whole === stored ? partBase : opened, whole), whole) : opened, !whole?.body.finalSectionProperties || !!whole.body.sections);
    const document = footnotesAdded ? withAddedFootnotes(listed, partBase, footnoteStories()) : listed;
    const margins = JSON.parse(session.section_margins_json()) as Record<string, DocxSectionMargins>;
    if (sectionsTouched) {
      const revision = JSON.stringify([session.resident_section_revision(),
        document.package.document.sections?.map(section => [section.id, section.properties]),
        document.package.document.finalSectionProperties, margins]);
      if (sectionLayout?.revision !== revision) sectionLayout = { revision,
        sections: readSectionSnapshot(resident, document, partBase!, margins, seededSectionMarks, true).sections };
      const sections = sectionLayout.sections;
      return { ...document, package: { ...document.package, document: { ...document.package.document,
        sections: sections.map(section => ({ id: section.section, properties: section.properties, content: [] })),
        finalSectionProperties: sections.at(-1)!.properties,
      } } };
    }
    return Object.keys(margins).length ? withSectionSnapshot(document, readSectionSnapshot(resident, document, partBase!, margins, seededSectionMarks)) : document;
  };
  const mergeRemote = <T>(apply: () => T): T => {
    sectionLayout = sectionSnapshot = null;
    const before = sectionRevision();
    const result = mergeBesideReviewLists(resident, apply);
    if (sectionRevision() !== before) sectionsTouched = true;
    noticeFootnotes();
    return result;
  };
  const hostDocument = (): Document => withSectionNames(partDocument(), sectionNames.host);
  const partsOf = (properties?: SectionProperties | null) => [...properties?.headerReferences ?? [], ...properties?.footerReferences ?? []].map(({ rId }) => rId);
  /** The headers and footers the sections of a document name. Page setup of the last section alone leaves `sections: null` in the metadata. */
  const listedParts = ({ sections, finalSectionProperties }: DocumentBody) => [...(sections ?? []).map(({ properties }) => properties), finalSectionProperties].flatMap(partsOf);
  const savedNotes = new Set<string>();
  let footnotes: { opened: ArrayBuffer | undefined; ids: number[]; ownMarks: number[] } | null = null;
  /**
   * What `save` writes, with every section naming the new headers and footers the page shows in it, without references to those whose part is
   * gone, without removed ones, and without notes whose reference is gone. When the sections change while it writes, they name no new ones.
   * Later saves start from what `save` wrote.
   */
  const withHeadersFootersAndNotes = async (record: ResidentSaveRecord, save: () => Promise<ArrayBuffer>): Promise<ArrayBuffer> => {
    const partIds = ({ headers, footers }: HeadersFooters) => [...headers?.keys() ?? [], ...footers?.keys() ?? []];
    const opened = partBase && new Set([...listedParts(fileBody!), ...partIds(partBase.package)]);
    const metadata = session.part_metadata_json(), stored = JSON.parse(metadata) as ResidentPartMetadata;
    const current = partBase && (stored.body ? withPartMetadata(partBase, stored).package : partBase.package);
    const added = new Set(current ? partIds(current).filter(id => !opened!.has(id)) : []);
    // Reading all paragraphs is dear in a long document, and only a new header of a section that a paragraph closes needs their order.
    const shownBody = added.size ? partDocument().package.document : undefined, shown = shownBody?.sections ?? [];
    const early = !endsInBreak && shown.some(({ id: section, properties }) => section !== undefined && section !== 'final' && partsOf(properties).some(id => added.has(id)));
    const readSections = () => JSON.parse(session.list_sections_json()) as SectionInfo[];
    const orderOf = (sections: SectionInfo[]) => JSON.stringify(sections.slice(0, -1).map(({ closingParagraphId, authored }) => [closingParagraphId, partsOf(authored)]));
    const sections = early ? readSections() : [], revision = session.resident_section_revision();
    const written = await save();
    let read: ReturnType<typeof mainDocument> | undefined;
    const main = () => read ??= mainDocument(written);
    const whole = (await import('./moveMarks')).withMoveEnds(written, main(), () => partBase?.originalBuffer ? mainDocument(partBase.originalBuffer).xml : '');
    const saved = record.base ? (await import('./noteSave')).withoutUnreferencedNotes(whole, record.base, partBase ?? null, savedNotes, main) : whole;
    if (!partBase || !opened || !current) return saved;
    // The file may hold a part that came or went while it was written.
    const after = session.part_metadata_json(), late = after === metadata ? undefined : JSON.parse(after) as ResidentPartMetadata;
    for (const id of [...added, ...[...late?.headers ?? [], ...late?.footers ?? []].map(([id]) => id)]) if (!opened.has(id)) savedParts.add(id);
    const same = !endsInBreak && (!early || session.resident_section_revision() === revision || orderOf(readSections()) === orderOf(sections));
    const aliases = JSON.parse(session.header_footer_aliases_json()) as Record<string, string>;
    const hasText = (id: string) => geometryReader.hasStory(`hf:${Object.hasOwn(aliases, id) ? aliases[id] : id}`);
    const removed = !endsInBreak ? removedHeadersFooters(partBase.package, withLivingHeadersFooters(current, partBase.package, hasText), hasText) : new Set<string>();
    const gone = [...savedParts].filter(id => !hasText(id));
    // One that went when its text was in the file already stays in that file whole, with the settings that belong to it, if a section names it.
    const kept = endsInBreak ? new Set<string>() : writtenHeadersFooters(saved, gone.filter(id => added.has(id)), main);
    if (!endsInBreak) for (const id of gone) if (!kept.has(id)) removed.add(id);
    const lacking = same && early ? lackingReferences(sections.slice(0, -1), listedSections(shownBody!),
      added, id => kept.has(id) || hasText(id)) : null;
    const missing = missingHeadersFooters(saved, opened, main());
    // One that the opened file names without its part stays unless a section names it now. Reading all paragraphs for that is dear in a long document.
    const source = missing.size ? partBase.originalBuffer : undefined, broken = source ? missingHeadersFooters(source, opened) : new Set<string>();
    const now = broken.size ? new Set([...readSections().flatMap(({ authored }) => partsOf(authored)), ...listedParts(partDocument().package.document)]) : broken;
    for (const id of broken) if (!now.has(id)) missing.delete(id);
    return missing.size || removed.size || kept.size || lacking ? withoutMissingHeadersFooters(saved, missing, removed, lacking, kept) : saved;
  };
  const partLayoutInput = (input: string): string => {
    const partsAsOpened = !partsTouched && !footnotesAdded && !marginsTouched && !sectionsTouched && session.part_metadata_json() === '{}' &&
      session.document_properties_json() === '{}' && session.section_margins_json() === '{}';
    const fromText = partsAsOpened && openedSectionRevision !== undefined && sectionRevision() !== openedSectionRevision && !endsInBreak && !otherSections ? readClosingMarks() : undefined;
    // While nobody stored a list, the sections are those the text closes.
    if (partsAsOpened && (!fromText || closingMarks!.asOpened)) return input;
    const document = fromText ? withSectionNames(withTextSections(partBase!, fromText), sectionNames.host) : hostDocument();
    const request = JSON.parse(input);
    const sections = document.package.document.sections?.map(section => ({ sectionId: section.id ?? section.properties.sectionId, properties: section.properties })) ?? [];
    if (!sectionsTouched) sections.push({ sectionId: sections.at(-1)?.sectionId, properties: (endsInBreak ? document.package.document.finalSectionProperties : resolvedFinalSectionProperties(document.package.document)) ?? {} });
    const variants = sections.flatMap((section, sectionIndex) => (['header', 'footer'] as const).flatMap(kind =>
      (section.properties[kind === 'header' ? 'headerReferences' : 'footerReferences'] ?? []).map(ref => ({ kind, type: ref.type, rId: ref.rId, sectionIndex }))));
    const contents = [...(document.package.footnotes ?? []).map(note => ({ id: note.id, noteKind: 'footnote', height: 0 })),
      ...(document.package.endnotes ?? []).map(note => ({ id: note.id, noteKind: 'endnote', height: 0 }))];
    const mark = getDocumentWatermark(document), marks = layoutWatermarks(document, sections, partsAsOpened || mark?.kind === 'text' ? resolvedFinalSectionProperties(document.package.document)?.watermark : mark);
    return JSON.stringify({ ...request, regions: { ...request.regions, ...marks,
      headersFooters: request.regions?.headersFooters ? { ...request.regions.headersFooters, watermark: marks.watermark } : undefined }, notes: { ...request.notes, contents },
      ...(request.workerOwned ? { workerHeadersFooters: { ...request.workerHeadersFooters, variants } } : {}) });
  };
  /** A file that cannot be asked counts as one that ends so: a save goes on, and new headers and footers go by their page. */
  const fileEndsInBreak = (document: Document): boolean => {
    try { return endsInSectionBreak(document); } catch { return true; }
  };
  const keySections = (document: Document, joined = false): Document => {
    sectionNames = { host: new Map(), resident: new Map() };
    seededSectionMarks.clear();
    savedParts.clear();
    endsInBreak = otherSections = false;
    closingMarks = undefined;
    openedSectionRevision = sectionRevision();
    fileBody = document.package.document;
    if (!geometryReader.hasStory('body')) return document;
    const body = resident.paragraphs('body');
    const closing = body.filter(paragraph => paragraph.properties.sectPr ?? paragraph.properties._sectionProperties);
    const listed = fileBody.sections?.length ?? 1, atBreak = closing.length >= listed && closing.at(-1) === body.at(-1);
    endsInBreak = joined ? fileEndsInBreak(document) : atBreak;
    otherSections = !joined && closing.length !== listed - 1;
    for (const paragraph of closing) {
      seededSectionMarks.set(paragraph.paraId,
        sectionMarkKey(paragraph.properties.sectPr ?? paragraph.properties._sectionProperties));
    }
    // Who joins a text that still ends so lists its sections as who opened it.
    const fromText = joined && !(endsInBreak && atBreak);
    if (listed > 1 && (!fromText || closing.length === listed - 1)) fileBody.sections!.forEach(({ id }, index) => {
      const key = closing[index]?.paraId;
      if (id === undefined || key === undefined || id === key) return;
      sectionNames.host.set(key, id);
      sectionNames.resident.set(id, key);
    });
    if (fromText) return withTextSections(document, closing.map(({ paraId, properties }) => ({ paraId, mark: (properties.sectPr ?? properties._sectionProperties) as SectionProperties })));
    return listed > 1 ? withSectionIds(document, closing.map(paragraph => paragraph.paraId)) : document;
  };
  const setSectionMark = (paraId: string, sectPr: SectionProperties): boolean => {
    const version = session.version();
    const at = { paraId, offset: 0 };
    resident.setParagraphAttrs({ story: 'body', start: at, end: at }, { other: { sectPr, sectionBreakType: sectPr.sectionStart ?? null } });
    return session.version() !== version;
  };
  const sectionProperties = (paragraphs?: ResidentSectionParagraphs): ResidentSectionSnapshot => {
    const document = partDocument();
    const margins = JSON.parse(session.section_margins_json()) as Record<string, DocxSectionMargins>;
    if (!paragraphs) return readSectionSnapshot(resident, document, partBase!, margins, seededSectionMarks, sectionsTouched);
    const revision = JSON.stringify([session.resident_section_revision(), sectionsTouched, [...seededSectionMarks],
      document.package.document.sections?.map(section => [section.id, section.properties]),
      document.package.document.finalSectionProperties, margins]);
    if (sectionSnapshot?.revision !== revision) sectionSnapshot = { revision,
      sections: readSectionSnapshot(resident, document, partBase!, margins, seededSectionMarks, sectionsTouched, []).sections };
    const live = new Set(paragraphs.length > 0 ? geometryReader.storyIds() : []);
    return { version: resident.proposalEngine.version(), sections: sectionSnapshot.sections,
      paragraphs: (paragraphs.length > 1 ? inDocumentOrder(geometryReader, paragraphs) : paragraphs).flatMap(({ story, paraId }) => {
        if (!live.has(story)) return [];
        let context: YrsSelectionContext;
        try { context = JSON.parse(session.selection_context(story, paraId, 0, paraId, 0)); } catch { return []; }
        return context.paraId === paraId ? [{ story, paraId, tabs: nativeTabStops(context.paragraphProperties.tabs) }] : [];
      }) };
  };
  session.set_local_lowering(true);
  const listeners = new Set<
    (update: Uint8Array, origin: CollaborationUpdateOrigin) => void
  >();
  let observing = false;
  let dispatchingUpdates = false;
  let destroyed = false;
  let undoTracked = false;
  const geometryStories = new Map<string, {
    revision: number;
    segments: YrsStorySegment[];
  }>();

  const geometrySpans = new Map<string, { revision: number; spans: YrsParagraphLength[] }>();
  const geometryOutlines = new Map<string, { version: string; outline: YrsPositionOutline | null }>();
  let cellSelectionCache: { version: string; json: string } | null = null;
  const storyRevisions = new Map<string, number>();
  const projectionStories = new DirtyProjectionStories();
  const sharesPartList = () => partsTouched || footnotesAdded || session.part_metadata_json() !== '{}';
  /** Whether every header, footer and note whose text is there is listed: of two changes at the same time one list stays. */
  const listsEveryStory = (): boolean => {
    const { headers, footers, footnotes, endnotes } = partDocument().package;
    const listed = new Set([...[...headers?.keys() ?? [], ...footers?.keys() ?? []].map(id => resident.partStory(id)), ...(footnotes ?? []).map(({ id }) => `fn:${id}`), ...(endnotes ?? []).map(({ id }) => `en:${id}`)]);
    return session.story_ids().every(story => !/^(?:hf|fn|en):/.test(story) || listed.has(story.split(':', 2).join(':')));
  };
  /**
   * Whether the document of an app leaves out a header, footer or note there is, or a header or footer of
   * the `last` save that it still names. One that it names no more was taken away.
   */
  const leavesPartsOut = (host: Document | undefined, last: Document | undefined): boolean => {
    if (!host) return false;
    const there = partDocument().package, named = host.package;
    if (sharesPartList()) return false;
    const names = new Set([...named.relationships?.keys() ?? [], ...listedParts(named.document)]);
    return (['headers', 'footers'] as const).some(kind => {
      const lacks = (id: string) => !named[kind]?.has(id) || !named.relationships?.has(id);
      return [...there[kind]?.keys() ?? []].some(lacks) || [...last?.package[kind]?.keys() ?? []].some(id => names.has(id) && lacks(id));
    }) || (['footnotes', 'endnotes'] as const).some(kind => (there[kind] ?? []).some(({ id }) => !named[kind]?.some(note => note.id === id)));
  };
  const sourceProjectionHost = (host: Document | undefined) => {
    let projectedHost = sharesPartList()
      ? withPartMetadata(host ?? partDocument(), partMetadata(partDocument())) : host;
    if (marginsTouched || sectionsTouched || session.section_margins_json() !== '{}') projectedHost = withSectionSnapshot(projectedHost ?? partDocument(), sectionProperties([]));
    return projectedHost;
  };
  const projectParsedDocument = async (facade: YrsSession, base: Document, host: Document | undefined, commentIds?: ReadonlyMap<number, string>) => {
    const { mergeDocxHostMetadata } = await import('./editorSave');
    const { noteYrsStoriesDirty, yrsToDocument } = await import('./yrsToDocument');
    const pending = projectionStories.capture();
    const changed = storiesChangedSince(parsedStoryRevision);
    noteYrsStoriesDirty(facade, [...pending.stories, ...changed.stories]);
    const document = yrsToDocument(facade, mergeDocxHostMetadata(base, host ?? partDocument()), { commentIds });
    return { document, pending, revision: changed.revision };
  };
  let nativeStoryRevision = 0;
  let storyRevision = 0;
  let savedStoryRevision = 0;

  const syncStoryRevisions = (): number => {
    const changes = JSON.parse(session.stories_changed_since(nativeStoryRevision)) as {
      revision: number;
      stories: string[];
    };
    if (changes.revision !== nativeStoryRevision) {
      nativeStoryRevision = changes.revision;
      storyRevision += 1;
      for (const story of changes.stories) storyRevisions.set(story, storyRevision);
    }
    return storyRevision;
  };

  const storiesChangedSince = (since: number) => {
    const revision = syncStoryRevisions();
    if (since >= revision) return { revision, stories: [] };
    return {
      revision,
      stories: [...storyRevisions].filter(([, changed]) => changed > since)
        .map(([story]) => story).sort(),
    };
  };

  const storyChangedSince = (story: string, since: number): boolean =>
    (storyRevisions.get(story) ?? 0) > since;

  const geometryStory = (story: string) => {
    const revision = syncStoryRevisions();
    let cached = geometryStories.get(story);
    if (!cached || storyChangedSince(story, cached.revision)) {
      cached = {
        revision,
        segments: JSON.parse(session.story_segments(story)) as YrsStorySegment[],
      };
      geometryStories.set(story, cached);
    } else {
      cached.revision = revision;
    }
    return cached;
  };

  const ensureUndo = (): void => {
    if (undoTracked) return;
    session.track_undo();
    undoTracked = true;
  };

  let unsubscribeUpdates: (() => void) | null = null;

  const detachObserver = (): void => {
    if (destroyed || !observing || listeners.size > 0) return;
    const unsubscribe = unsubscribeUpdates;
    unsubscribeUpdates = null;
    observing = false;
    unsubscribe?.();
  };

  const destroyNative = (): void => {
    if (observing) {
      const unsubscribe = unsubscribeUpdates;
      unsubscribeUpdates = null;
      observing = false;
      unsubscribe?.();
    }
    session.free();
  };

  const ensureObserver = (): void => {
    if (observing) return;
    unsubscribeUpdates = hub.subscribe((update, origin) => {
      dispatchingUpdates = true;
      try {
        for (const listener of [...listeners]) {
          if (!listeners.has(listener)) continue;
          try {
            listener(update.slice(), origin);
          } catch {}
        }
      } finally {
        dispatchingUpdates = false;
      }
    });
    observing = true;
  };

  const markProjectionStories = (stories: readonly string[]): void => {
    for (const story of stories) projectionStories.add(story);
  };

  let drawnEpoch = 0;
  /** Runs a call that changes the pages the engine holds and keeps the epoch of the frame that shows them. */
  const drawing = (draw: () => Uint8Array): Uint8Array => {
    const shown = drawnEpoch;
    drawnEpoch = 0;
    const frame = draw();
    drawnEpoch = frame.length === 0 ? shown : frameDeltaEpoch(frame);
    return frame;
  };

  const applyResidentInput = (apply: () => Uint8Array): Uint8Array => {
    ensureUndo();
    const result = drawing(apply);
    const selection = JSON.parse(session.selection()) as YrsSelection | null;
    projectionStories.add(selection?.head.story ?? 'body');
    return result;
  };

  const rangeArgs = (range: YrsStoryRange): [string, string, number, string, number] =>
    [range.story, range.start.paraId, range.start.offset, range.end.paraId, range.end.offset];

  const applyCommandMutation = <T>(story: string, apply: () => T): T => {
    ensureUndo();
    const version = session.version();
    try {
      return apply();
    } finally {
      if (session.version() !== version) projectionStories.add(story);
    }
  };

  const applyFormatting = <T>(story: string, apply: () => T): T => {
    const since = storiesChangedSince(Number.MAX_SAFE_INTEGER).revision;
    try {
      return applyCommandMutation(story, apply);
    } finally {
      markProjectionStories(storiesChangedSince(since).stories);
    }
  };

  /** A place, unlike a range, holds no table and no control, so that only its own story changes. */
  const applyToParagraphs = <T>({ story, start, end }: YrsStoryRange, apply: () => T): T =>
    (start.paraId === end.paraId && start.offset === end.offset ? applyCommandMutation : applyFormatting)(story, apply);

  const proposalEngine: ResidentEngineSession['proposalEngine'] = {
    validateEdits: request => JSON.parse(session.validate_edits_json(JSON.stringify(request))),
    version: () => session.version(),
    resolveParagraphAnchor: (anchor) =>
      JSON.parse(
        session.resolve_paragraph_anchor(JSON.stringify(anchor))
      ) as DocxParagraphAnchorResult,
    findText: (request) =>
      JSON.parse(session.find_text_json(JSON.stringify(request))) as DocxFindTextResult,
    readParagraphs: (request) =>
      JSON.parse(session.read_paragraphs_json(JSON.stringify(request))) as DocxReadParagraphsResult,
    applyEdits: (request) => {
      const result = JSON.parse(session.apply_edits_json(JSON.stringify(request))) as DocxEditResult;
      if (result.ok && result.applied) markProjectionStories(result.changedStories);
      return result;
    },
    replacePlaces: (request) => {
      const result = JSON.parse(session.replace_places_json(JSON.stringify(request))) as ReturnType<
        ResidentEngineSession['proposalEngine']['replacePlaces']
      >;
      if (result.ok && result.applied) markProjectionStories(result.changedStories);
      return result;
    },
    listRevisions: () =>
      JSON.parse(session.list_revisions()) as ReturnType<DocxProposalSession['listRevisions']>,
    revisionStamps: (ids) =>
      JSON.parse(session.revision_stamps_json(JSON.stringify(ids))) as ReturnType<
        NonNullable<DocxProposalSession['revisionStamps']>
      >,
    settleRevisions: (accept, reject) => {
      const since = storiesChangedSince(Number.MAX_SAFE_INTEGER).revision;
      const settled = JSON.parse(
        session.settle_revisions_json(JSON.stringify({ accept, reject }))
      ) as { ok: true } | DocxEditRefusal;
      markProjectionStories(storiesChangedSince(since).stories);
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

  const geometryReader: ProposalGeometryReader & DocxSidebarReader = {
    headerFooterAliases: () => {
      const value: unknown = JSON.parse(session.header_footer_aliases_json());
      return value !== null && typeof value === 'object' && !Array.isArray(value)
        ? new Map(Object.entries(value).filter((entry): entry is [string, string] => typeof entry[1] === 'string'))
        : new Map();
    },
    resolveComment: (id) => JSON.parse(session.resolve_comment(id)),
    headings: (story) => JSON.parse(session.headings_json(story)),
    version: () => session.version(),
    hasStory: (story) => !LONE_SURROGATE.test(story) && session.has_story(story),
    storyIds: () => session.story_ids(),
    paragraphs: (story) => JSON.parse(session.paragraphs(story)) as YrsParagraph[],
    paragraphIdCount: (story, paraId) => session.paragraph_id_count(story, paraId),
    paragraphSpans: (story) => {
      const revision = syncStoryRevisions();
      const cached = geometrySpans.get(story);
      if (cached && !storyChangedSince(story, cached.revision)) {
        cached.revision = revision;
        return cached.spans;
      }
      const spans = JSON.parse(session.paragraph_spans(story)) as YrsParagraphLength[];
      geometrySpans.set(story, { revision, spans });
      return spans;
    },
    storySegments: (story) => geometryStory(story).segments,
    positionOutline: (root) => {
      if (LONE_SURROGATE.test(root)) return null;
      const version = session.version();
      const cached = geometryOutlines.get(root);
      if (cached?.version === version) return cached.outline;
      const parsed = JSON.parse(session.geometry_position_outline_json(root)) as
        YrsPositionOutline | 'legacy';
      const outline = parsed === 'legacy' ? null : parsed;
      geometryOutlines.set(root, { version, outline });
      return outline;
    },
    locateParagraph: (story, paraId) =>
      JSON.parse(session.locate_paragraph(story, paraId)) as YrsParagraphSpan,
    listRevisions: () => JSON.parse(session.list_revisions()) as YrsRevisionInfo[],
    resolveParagraphAnchor: proposalEngine.resolveParagraphAnchor,
    findText: proposalEngine.findText,
    proposalRevisions: (ids) => {
      const result = JSON.parse(session.proposal_revision_ranges_json(JSON.stringify(ids))) as
        ProposalGeometryRevision[] | 'fallback' | 'legacy';
      if (Array.isArray(result)) return result;
      if (result === 'fallback') {
        const owned = new Set(ids);
        return geometryReader.listRevisions().filter(({ revisionId }) => owned.has(revisionId));
      }
      return readLegacyProposalRevisions(geometryReader, ids);
    },
  };

  const resident: ResidentEngineSession & { positionSegments: ResidentEngineSession['paragraphSegments'] } = {
    clientId,
    drawnPages: {
      frameEpoch: () => drawnEpoch,
      displayHitTestRegionsJson: (pageIndex, x, y) => session.display_hit_test_regions_json(pageIndex, x, y),
      displayVerticalMoveJson: (position, direction, goalX) => session.display_vertical_move_json(position, direction, goalX),
      displayRangeRectsOnPagesJson: (from, to, firstPage, lastPage) =>
        session.display_range_rects_on_pages_json(from, to, firstPage, lastPage),
      displayRangeRectsRegionJson: (region, partId, from, to) =>
        session.display_range_rects_region_json(region, partId, from, to),
    },
    splitSection: (at, properties, start) => {
      ensureUndo();
      const split = splitSection(resident, session, at, () => properties, start);
      sectionsTouched = true;
      sectionLayout = sectionSnapshot = null;
      if (!split.closed) {
        const document = partDocument();
        const body = updateFinalSectionProperties(document.package.document, final => ({ ...final, sectionStart: start }));
        session.set_part_metadata(JSON.stringify(partMetadata({ ...document, package: { ...document.package, document: body } })), '[]');
        partsTouched = true;
        sectionLayout = sectionSnapshot = null;
      }
      return split.at;
    },
    storyGeometry: (root, ranges, selection) => JSON.parse(session.resident_geometry_json(root, JSON.stringify({ ranges, selection }))),
    storyRangeRects: (region, partId, ranges) => {
      const flat = session.display_range_rects_batch(region, partId, Float64Array.from(ranges.flat()));
      const batches: DisplayListRect[][] = [];
      for (let at = 0; at < flat.length;) {
        const rects: DisplayListRect[] = [];
        for (let count = flat[at++]!; count > 0; count -= 1, at += 5) {
          rects.push({ pageIndex: flat[at]!, x: flat[at + 1]!, y: flat[at + 2]!, width: flat[at + 3]!, height: flat[at + 4]! });
        }
        batches.push(rects);
      }
      return batches;
    },
    clearCellSelection: () => {
      cellSelectionCache = null;
      const at = session.clear_cell_selection();
      return at === undefined ? null : JSON.parse(at) as YrsLoc;
    },
    commentProjection: fresh => partBase ? projectResidentComments(resident, commentAliases, commentsInitialized, fresh) : null,
    initializeComments,
    commentRecoveryState: () => ({ aliases: [...commentAliases], initialized: commentsInitialized }),
    sectionProperties,
    setSectionMargins: (section, margins) => {
      ensureUndo();
      const changed = session.set_section_margins(section, JSON.stringify(margins));
      if (changed) { marginsTouched = true; sectionLayout = sectionSnapshot = null; projectionStories.add('body'); }
      return changed;
    },
    get openedFootnotes() { return footnotes && footnotes.opened === partBase?.originalBuffer ? footnotes : { ids: [], ownMarks: [] }; },
    loadFootnotes: async () => {
      const opened = partBase?.originalBuffer;
      if (footnotes?.opened !== opened || !footnotes) footnotes = { opened, ...(await import('./noteSave')).openedFootnotes(opened) };
    },
    propertyDocument: hostDocument,
    setPropertyDocument: input => {
      sectionLayout = sectionSnapshot = null;
      const document = withSectionNames(input, sectionNames.resident);
      const margins = JSON.parse(session.section_margins_json()) as Record<string, DocxSectionMargins>;
      let changed = false;
      const current = partDocument(), listed = new Map(current.package.document.sections?.map(({ id, properties }) => [id, JSON.stringify(properties)]));
      const marks = readSectionSnapshot(resident, current, undefined, margins, seededSectionMarks, sectionsTouched, []).sections;
      for (const section of marks.slice(0, -1)) {
        const desired = document.package.document.sections?.find(entry => entry.id === section.section)?.properties;
        // One that is as it was listed keeps its mark, which does not name the headers and footers it takes over.
        if (desired && JSON.stringify(desired) !== listed.get(section.section) && JSON.stringify(section.properties) !== JSON.stringify(desired)) changed = setSectionMark(section.section, desired) || changed;
      }
      for (const [section, current] of Object.entries(margins)) {
        const desired = section === 'final' ? resolvedFinalSectionProperties(document.package.document)
          : document.package.document.sections?.find(entry => entry.id === section)?.properties;
        const patch = Object.fromEntries(Object.entries(current).filter(([key, value]) => {
          const next = desired?.[key as keyof DocxSectionMargins];
          return next !== undefined && next !== value;
        }).map(([key]) => [key, desired![key as keyof DocxSectionMargins]])) as DocxSectionMargins;
        if (Object.keys(patch).length) changed = resident.setSectionMargins(section, patch) || changed;
      }
      const metadataChanged = resident.setPartDocument(document);
      return changed || metadataChanged;
    },
    controlTargets: () => JSON.parse(session.content_control_targets_json()),
    repeatControlAt: (at, remove) => applyCommandMutation(at.story, () =>
      session.repeat_content_control_at(at.story, at.index, remove)),
    setControlValue: (at, value) => applyCommandMutation(at.story, () =>
      session.set_content_control_value_index(at.story, at.index, JSON.stringify(value))),
    partDocument: hostDocument,
    inheritedReferences: section => {
      const key = sectionNames.resident.get(section) ?? section;
      const mark = seededSectionMarks.get(key);
      if (!mark || sectionsTouched || session.section_margins_json() === '{}') return {};
      const own = JSON.parse(mark) as SectionProperties;
      const opened = partBase?.package.document.sections?.find(({ id }) => id === key)?.properties;
      const inherited = (kind: 'headerReferences' | 'footerReferences') =>
        opened?.[kind]?.filter(({ type }) => !own[kind]?.some(ref => ref.type === type));
      return { headerReferences: inherited('headerReferences'), footerReferences: inherited('footerReferences') };
    },
    namesSection: section => !endsInBreak && (section === 'final' || sectionsTouched || !otherSections),
    storesAddedReferences: section => {
      const key = sectionNames.resident.get(section) ?? section;
      const seeded = seededSectionMarks.get(key);
      if (!seeded || sectionsTouched || session.section_margins_json() === '{}') return true;
      const mark = resident.paragraphs('body').find(({ paraId }) => paraId === key)?.properties;
      return sectionMarkKey(mark?.sectPr ?? mark?._sectionProperties) === seeded;
    },
    partGeometry: frame => readPartGeometry(resident, frame),
    partStory: (id) => {
      const aliases = JSON.parse(session.header_footer_aliases_json()) as Record<string, string>;
      return `hf:${Object.hasOwn(aliases, id) ? aliases[id] : id}`;
    },
    setPartDocument: (input, removeStories = []) => {
      sectionLayout = sectionSnapshot = null;
      ensureUndo();
      const document = withSectionNames(input, sectionNames.resident);
      const known = new Map(partDocument().package.document.sections?.map(({ id, properties }) => [id, properties]));
      // Where a content control holds a section, the last one listed has the id of a paragraph and is the end of the text.
      const firstPages = new Set(endsInBreak ? [] : document.package.document.sections?.filter(({ id, properties }, index, all) =>
        properties.titlePg === true && known.has(id) && known.get(id)!.titlePg !== true && !(otherSections && index === all.length - 1)).map(({ id }) => id));
      let changed = false;
      const withoutRemoved = (mark: SectionProperties): SectionProperties => {
        const keep = <T extends { rId: string }>(refs?: T[]) => refs?.filter(({ rId }) =>
          partBase?.package.headers?.has(rId) || partBase?.package.footers?.has(rId) || !removeStories.includes(resident.partStory(rId)));
        return { ...mark, headerReferences: keep(mark.headerReferences), footerReferences: keep(mark.footerReferences) };
      };
      if (sectionsTouched || removeStories.length || firstPages.size) {
        const boundaries = resident.paragraphs('body').filter(paragraph => paragraph.properties.sectPr || paragraph.properties._sectionProperties);
        for (const paragraph of boundaries) {
          const mark = (paragraph.properties.sectPr ?? paragraph.properties._sectionProperties) as SectionProperties;
          const desired = sectionsTouched ? document.package.document.sections?.find(section => section.id === paragraph.paraId)?.properties
            : { ...removeStories.length ? withoutRemoved(mark) : mark, ...firstPages.has(paragraph.paraId) ? { titlePg: true } : {} };
          if (!desired || JSON.stringify(desired) === JSON.stringify(mark)) continue;
          changed = setSectionMark(paragraph.paraId, desired) || changed;
        }
      }
      changed = session.set_part_metadata(JSON.stringify(partMetadata(document)), JSON.stringify(removeStories)) || changed;
      if (changed) { partsTouched = true; markProjectionStories(['body', ...session.story_ids()]); }
      footnotesAdded ||= !!partBase && !!document.package.footnotes?.some(({ id }) => isAddedFootnote(`fn:${id}`, partBase!));
      return changed;
    },
    proposalEngine,
    pageTextsJson: (pages) => session.page_texts_json(pages),
    geometryReader,
    paragraphs: geometryReader.paragraphs,
    storySegments: (story) => geometryStory(story).segments,
    selectionContext: (range) => JSON.parse(session.selection_context(...rangeArgs(range))),
    contentLocked: (story) => !LONE_SURROGATE.test(story) && session.content_locked(story),
    openParts: (range) => JSON.parse(session.open_parts(...rangeArgs(range))),
    paragraphParts: (range) => JSON.parse(session.paragraph_parts(...rangeArgs(range))),
    cellSelection: () => {
      const version = session.version();
      if (cellSelectionCache?.version !== version) {
        cellSelectionCache = null;
        cellSelectionCache = { version, json: session.cell_selection() };
      }
      return JSON.parse(cellSelectionCache.json);
    },
    setCellSelection: (range) => {
      cellSelectionCache = null;
      session.set_cell_selection(JSON.stringify(range));
    },
    insertRow: (at, side, author) => applyCommandMutation(at.story, () => {
      const receipt = JSON.parse(session.insert_row(JSON.stringify(at), side === 'below', author?.name, author?.date));
      markProjectionStories([...receipt.changedStoryIds, ...receipt.createdStoryIds, ...receipt.deletedStoryIds]);
      return receipt;
    }),
    insertTable: (at, rows, columns, author) => applyCommandMutation(at.story, () => {
      const receipt = JSON.parse(session.insert_table(at.story, at.paraId, at.offset, rows, columns, author?.name, author?.date));
      markProjectionStories([...receipt.changedStoryIds, ...receipt.createdStoryIds, ...receipt.deletedStoryIds]);
      return receipt;
    }),
    insertColumn: (at, side) => applyCommandMutation(at.story, () => {
      const receipt = JSON.parse(session.insert_column(JSON.stringify(at), side === 'right'));
      markProjectionStories([...receipt.changedStoryIds, ...receipt.createdStoryIds, ...receipt.deletedStoryIds]);
      return receipt;
    }),
    deleteRow: (range, author) => applyCommandMutation(range.anchor.story, () => {
      const receipt = JSON.parse(session.delete_row(JSON.stringify(range), author?.name, author?.date));
      markProjectionStories([...receipt.changedStoryIds, ...receipt.createdStoryIds, ...receipt.deletedStoryIds]);
      return receipt;
    }),
    deleteColumn: (range) => applyCommandMutation(range.anchor.story, () => {
      const receipt = JSON.parse(session.delete_column(JSON.stringify(range)));
      markProjectionStories([...receipt.changedStoryIds, ...receipt.createdStoryIds, ...receipt.deletedStoryIds]);
      return receipt;
    }),
    deleteTable: (table, author) => applyCommandMutation(table.story, () => {
      const receipt = JSON.parse(session.delete_table(JSON.stringify(table), author?.name, author?.date));
      markProjectionStories([...receipt.changedStoryIds, ...receipt.createdStoryIds, ...receipt.deletedStoryIds]);
      return receipt;
    }),
    mergeCells: (range) => applyCommandMutation(range.anchor.story, () => {
      const receipt = JSON.parse(session.merge_cells(JSON.stringify(range)));
      markProjectionStories([...receipt.changedStoryIds, ...receipt.createdStoryIds, ...receipt.deletedStoryIds]);
      return receipt;
    }),
    splitCell: (at, rows, columns) => applyCommandMutation(at.story, () => {
      const receipt = JSON.parse(session.split_cell(JSON.stringify(at), rows, columns));
      markProjectionStories([...receipt.changedStoryIds, ...receipt.createdStoryIds, ...receipt.deletedStoryIds]);
      return receipt;
    }),
    setCellShading: (range, color) => applyCommandMutation(range.anchor.story, () => {
      const receipt = JSON.parse(session.set_cell_shading(JSON.stringify(range), color ?? undefined));
      markProjectionStories([...receipt.changedStoryIds, ...receipt.createdStoryIds, ...receipt.deletedStoryIds]);
      return receipt;
    }),
    styleNoWrap: (at) => session.style_no_wrap(JSON.stringify(at)),
    setCellBorders: (range, borders) => applyCommandMutation(range.anchor.story, () => {
      const receipt = JSON.parse(session.set_cell_borders(JSON.stringify(range), JSON.stringify(borders)));
      markProjectionStories([...receipt.changedStoryIds, ...receipt.createdStoryIds, ...receipt.deletedStoryIds]);
      return receipt;
    }),
    setTableProperties: (table, patch) => applyCommandMutation(table.story, () => {
      const receipt = JSON.parse(session.set_table_properties(JSON.stringify(table), JSON.stringify(patch)));
      markProjectionStories([...receipt.changedStoryIds, ...receipt.createdStoryIds, ...receipt.deletedStoryIds]);
      return receipt;
    }),
    tableHasHeaderRow: table => session.table_has_header_row(JSON.stringify(table)),
    tableRowsSharingRanges: table => Array.from(session.table_rows_sharing_ranges(JSON.stringify(table))),
    reorderTableRows: (table, order) => applyCommandMutation(table.story, () => {
      const receipt = JSON.parse(session.reorder_rows(JSON.stringify(table), Uint32Array.from(order)));
      markProjectionStories(receipt.changedStoryIds);
      return receipt;
    }),
    setCellTextFormat: (range, patch) => applyCommandMutation(range.anchor.story, () => {
      const receipt = JSON.parse(session.set_cell_text_format(JSON.stringify(range), JSON.stringify(patch)));
      markProjectionStories([...receipt.changedStoryIds, ...receipt.createdStoryIds, ...receipt.deletedStoryIds]);
      return receipt;
    }),
    fittedColumnWidths: (table) => {
      const widths = session.fitted_column_widths(JSON.stringify(table));
      return widths ? Array.from(widths) : null;
    },
    fitTableColumns: (table, widths) => applyCommandMutation(table.story, () => {
      const receipt = JSON.parse(session.fit_table_columns(JSON.stringify(table), Float64Array.from(widths)));
      markProjectionStories([...receipt.changedStoryIds, ...receipt.createdStoryIds, ...receipt.deletedStoryIds]);
      return receipt;
    }),
    setTableHeaderRows: (table, count) => applyCommandMutation(table.story, () => {
      const receipt = JSON.parse(session.set_table_header_rows(JSON.stringify(table), count));
      markProjectionStories([...receipt.changedStoryIds, ...receipt.createdStoryIds, ...receipt.deletedStoryIds]);
      return receipt;
    }),
    insertTableFragment: (at, table, author) => applyCommandMutation(at.story, () => {
      const receipt = JSON.parse(session.insert_table_fragment(at.story, at.paraId, at.offset, JSON.stringify(table), author?.name, author?.date));
      markProjectionStories([...receipt.changedStoryIds, ...receipt.createdStoryIds, ...receipt.deletedStoryIds]);
      return receipt;
    }),
    validateTableFragment: (table) => { session.validate_table_fragment(JSON.stringify(table)); },
    insertImage: (at, image, author) => applyCommandMutation(at.story, () => JSON.parse(session.insert_image(at.story, at.paraId, at.offset, JSON.stringify(image), author?.name, author?.date))),
    moveEmbed: (at, to) => applyCommandMutation(at.story, () => applyCommandMutation(to.story, () =>
      JSON.parse(session.move_embed(at.story, at.paraId, at.offset, to.story, to.paraId, to.offset)))),
    insertPageBreak: at => applyCommandMutation(at.story, () => {
      const target = pageBreakTarget(resident, session, at);
      session.insert_page_break(target.story, target.paraId, target.offset);
      return target;
    }),
    insertSectionBreak: (at, type) => {
      const properties = residentSectionPropertiesAt(resident, at);
      if (!properties) throw new Error('Section break paragraph is unavailable');
      resident.splitSection(at, properties, type);
    },
    tablePayload: (story, index) => {
      const payload = session.table_payload(story, index);
      return payload === undefined ? null : JSON.parse(payload);
    },
    cellStructureKey: () => {
      // `structure:sections:tables`; an engine without the table revision keys by structure.
      const [structure, , tables] = session.resident_section_revision().split(':');
      return `${session.version().split('-')[0]}:${tables === undefined ? `s${structure}` : `t${tables}`}`;
    },
    setHyperlink: (range, hyperlink, suggesting) => applyCommandMutation(range.story, () =>
      session.set_hyperlink(...rangeArgs(range), JSON.stringify(hyperlink), suggesting?.name, suggesting?.date)),
    setImageGeometryAt: (at, geometry) => applyCommandMutation(at.story, () =>
      session.set_image_geometry_at(at.story, at.paraId, at.offset, JSON.stringify(geometry))),
    setShape: (target, change) => {
      const json = shapeJson(change);
      if ('id' in target) applyFormatting('body', () => session.set_shape(target.id, json));
      else applyCommandMutation(target.story, () => session.set_shape_at(target.story, target.paraId, target.offset, json));
    },
    shapeProperties: (target) => JSON.parse('id' in target ? session.shape_properties(target.id)
      : session.shape_properties_at(target.story, target.paraId, target.offset)),
    setColumnWidth: (at, width) => applyCommandMutation(at.story, () =>
      JSON.parse(session.set_column_width(JSON.stringify(at), width))),
    setRowHeight: (at, height, rule) => applyCommandMutation(at.story, () =>
      JSON.parse(session.set_row_height(JSON.stringify(at), height, rule))),
    equalRowHeights: (table, first, last) => {
      const heights = session.equal_row_heights(JSON.stringify(table), first, last);
      return heights === undefined ? undefined : JSON.parse(heights);
    },
    styleCantSplit: (table, first, last) => JSON.parse(session.style_cant_split(JSON.stringify(table), first, last)),
    shownColumnWidths: (table) => {
      const widths = session.shown_column_widths(JSON.stringify(table));
      return widths === undefined ? undefined : JSON.parse(widths);
    },
    setColumnWidths: (table, widths) => applyCommandMutation(table.story, () =>
      JSON.parse(session.set_column_widths(JSON.stringify(table), JSON.stringify(widths)))),
    setRowFormats: (table, formats) => applyCommandMutation(table.story, () =>
      JSON.parse(session.set_row_formats(JSON.stringify(table), JSON.stringify(formats)))),
    beginUndoCapture: ensureUndo,
    setUndoInputTime: (span) => {
      if (span) session.set_undo_input_time(span[0], span[1]);
      else session.clear_undo_input_time();
    },
    addUndoBoundary: () => session.add_undo_boundary(),
    undo: () => {
      const changed = session.undo();
      if (changed) markProjectionStories(session.history_stories());
      return changed;
    },
    redo: () => {
      const changed = session.redo();
      if (changed) markProjectionStories(session.history_stories());
      return changed;
    },
    canUndo: () => session.can_undo(),
    undoSteps: () => session.undo_steps(),
    canRedo: () => session.can_redo(),
    insertText: (at, text, author) => applyCommandMutation(at.story, () => JSON.parse(author
      ? session.insert_text(at.story, at.paraId, at.offset, text, author.name, author.date)
      : session.edit_text_resident(at.story, at.paraId, at.offset, at.paraId, at.offset, text))),
    typeWithCaretMarks: (range, text, delta) => keepingMarks(range, () => applyFormatting(range.story, () => {
      const receipt = session.edit_text_resident_marked(...rangeArgs(range), text, JSON.stringify(delta));
      return receipt === undefined ? null : JSON.parse(receipt) as YrsReplaceReceipt;
    })),
    insertLineBreak: (at, author) => applyCommandMutation(at.story, () =>
      JSON.parse(session.insert_line_break(at.story, at.paraId, at.offset, author?.name, author?.date))),
    insertShape: (range, shape, author) => {
      const json = shapeJson(shape);
      return applyCommandMutation(range.story, () =>
        JSON.parse(session.insert_shape(...rangeArgs(range), json, author?.name, author?.date)));
    },
    insertEquation: (range, omml, author) => applyCommandMutation(range.story, () =>
      JSON.parse(session.insert_equation(...rangeArgs(range), omml, author?.name, author?.date))),
    replaceRange: (range, text, author) => keepingMarks(range, () => applyCommandMutation(range.story, () => JSON.parse(author || !text
      ? session.replace_range(...rangeArgs(range), text, author?.name, author?.date)
      : session.edit_text_resident(...rangeArgs(range), text)))),
    deleteRange: (range, author) => keepingMarks(range, () => applyCommandMutation(range.story, () => JSON.parse(author
      ? session.delete_range(...rangeArgs(range), author.name, author.date)
      : session.edit_text_resident(...rangeArgs(range), undefined)))),
    splitParagraph: (at, author) => applyCommandMutation(at.story, () =>
      JSON.parse(session.split_paragraph(at.story, at.paraId, at.offset, author?.name, author?.date))),
    nextParagraphStyle: at => session.next_paragraph_style(at.story, at.paraId, at.offset) ?? null,
    toggleMark: (range, mark, suggesting) => applyFormatting(range.story, () =>
      JSON.parse(session.toggle_mark(...rangeArgs(range), JSON.stringify(mark), suggesting?.name, suggesting?.date))),
    formatRange: (range, delta, suggesting) => applyFormatting(range.story, () =>
      JSON.parse(session.format_range(...rangeArgs(range), JSON.stringify(delta), suggesting?.name, suggesting?.date))),
    clearFormatting: (range, suggesting) => applyFormatting(range.story, () =>
      JSON.parse(session.clear_formatting(...rangeArgs(range), suggesting?.name, suggesting?.date))),
    setParagraphAttrs: (range, attrs, author) => applyToParagraphs(range, () =>
      session.set_paragraph_attrs(...rangeArgs(range), JSON.stringify(attrs), author?.name, author?.date)),
    ensureListDefinition: (story, paraId, kind, lead) => applyCommandMutation(story, () =>
      JSON.parse(lead === undefined ? session.ensure_list_definition(story, paraId, kind)
        : session.ensure_list_definition_after(story, paraId, kind, lead))),
    paragraphStyleNumbers: (story, paraId) => session.paragraph_style_numbers?.(story, paraId),
    applyParagraphStyle: (range, styleId, author) => applyToParagraphs(range, () =>
      session.apply_paragraph_style(...rangeArgs(range), styleId, author?.name, author?.date)),
    addComment: (ranges, author, date, body) => {
      ensureUndo();
      const receipt = JSON.parse(session.add_comment(JSON.stringify(ranges.map(range => ({
        story: range.story, startPara: range.start.paraId, startOffset: range.start.offset,
        endPara: range.end.paraId, endOffset: range.end.offset,
      }))), author, date, JSON.stringify(body)));
      markProjectionStories(ranges.map(range => range.story));
      return receipt;
    },
    setCommentRanges: (id, ranges) => {
      ensureUndo();
      session.set_comment_ranges(id, JSON.stringify(ranges.map(range => ({
        story: range.story, startPara: range.start.paraId, startOffset: range.start.offset,
        endPara: range.end.paraId, endOffset: range.end.offset,
      }))));
      markProjectionStories(ranges.map(range => range.story));
    },
    listComments: () => JSON.parse(session.list_comments()),
    refreshPageNumbers: () => {
      ensureUndo();
      const since = storiesChangedSince(Number.MAX_SAFE_INTEGER).revision;
      const result = JSON.parse(session.refreshPageNumbers()) as ReturnType<ResidentEngineSession['refreshPageNumbers']>;
      if (result.ok && result.changed) markProjectionStories(storiesChangedSince(since).stories);
      return result;
    },
    isInContents: (story, paragraphId) => session.isInContents(story, paragraphId),
    updateComment: (id, patch) => {
      ensureUndo();
      session.update_comment_metadata_json(id, JSON.stringify(patch));
    },
    acceptChange: target => { ensureUndo(); return JSON.parse(session.accept_change(JSON.stringify(target))); },
    rejectChange: target => { ensureUndo(); return JSON.parse(session.reject_change(JSON.stringify(target))); },
    ...commentLiveness(session),
    resolveComment: (commentId) =>
      JSON.parse(session.resolve_comment(commentId)) as YrsResolvedCommentAnchor[],
    paragraphSegments: (story, indices) =>
      JSON.parse(session.story_segment_units(story, Uint32Array.from(indices))) as YrsStorySegment[][],
    positionSegments: (story, indices) =>
      JSON.parse(session.resident_geometry_json(story, JSON.stringify({ ranges: [], positionUnits: indices }))),
    paragraphUnit: (story, paraId) => session.paragraph_unit(story, paraId),
    revisionIdsAt: (at) => JSON.parse(session.revision_ids_at(at.story, at.paraId, at.offset)) as string[],
    searchText: (query, options = {}) => {
      if (!query) return [];
      const limit = options.limit ?? Number.POSITIVE_INFINITY;
      if ((!Number.isSafeInteger(limit) && limit !== Number.POSITIVE_INFINITY) || limit < 0) {
        throw new RangeError('search limit must be a non-negative safe integer');
      }
      return JSON.parse(session.search_text(
        query,
        options.caseSensitive ?? false,
        Number.isFinite(limit) ? Math.min(limit, 0xffffffff) : undefined
      )) as YrsTextMatch[];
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
    paragraphIdentities: () =>
      JSON.parse(session.paragraph_identities()) as DocxParagraphIdentitySnapshot,
    recordSavedParagraphIds: (saved) => { session.record_saved_paragraph_ids(JSON.stringify(saved)); },
    readStories: (request) =>
      JSON.parse(session.read_stories_json(JSON.stringify(request))) as DocxReadStoriesResult,
    listStories: () => JSON.parse(session.list_stories_json()) as DocxListStoriesResult,
    exportStructuredWithPagesJson: (options, currentRequest) =>
      session.export_structured_with_pages_json(JSON.stringify(options), partLayoutInput(currentRequest)),
    listContentControls: (options = {}) =>
      JSON.parse(
        session.list_content_controls_json(JSON.stringify(options))
      ) as DocxContentControlsResult,
    findContentControls: (query, options = {}) =>
      JSON.parse(
        session.find_content_controls_json(JSON.stringify(query), JSON.stringify(options))
      ) as DocxContentControlsResult,
    storiesChangedSince,
    decodeFont: bytes => session.decode_font(bytes),
    takeBaseLatinMiss: () => session.take_base_latin_miss(),
    openSourceDocx: (bytes, options) => {
      session.set_media_tokens(options.mediaTokens === true);
      const state = options.state ?? options.initialUpdate;
      const { collaboration, fieldsInChanges } = options as typeof options & { collaboration?: unknown; fieldsInChanges?: boolean };
      // Only the editor that keeps the document to itself asks for them; a program may share the state it gets.
      const alone = collaboration === undefined && fieldsInChanges === true && engineReadsFieldsInChanges();
      const open = () => resident.openDocx(bytes, options.digest, options.generation, state === undefined);
      const json = alone ? readingFieldsInChanges(open) : open();
      if (alone) for (const opened of [session, resident]) fieldsInChangesSessions.add(opened);
      if (state) {
        resident.loadState(state);
        partBase = keySections(partBase!, true);
        markProjectionStories(session.story_ids());
      }
      return json;
    },
    openDocument: (document, options) => {
      commentAliases.clear();
      commentsInitialized = false;
      commentsImported = !options.initialUpdate;
      geometryStories.clear();
      projectionStories.clear();
      parsedMedia.clear();
      parsedSvg = options.mediaTokens && !options.initialUpdate ? [] : residentSvgSources(document);
      partBase = document;
      parsedFacade = wrapSession(session, clientId);
      const nativeMediaDataUrl = parsedFacade.mediaDataUrl;
      parsedFacade.mediaDataUrl = token => parsedMedia.get(token) ?? nativeMediaDataUrl(token);
      footnotesAdded = false;
      noteRevision = 0;
      noteStories = null;
      if (options.initialUpdate) {
        resident.loadState(options.initialUpdate);
        partBase = keySections(document, true);
      } else {
        documentToYrs(parsedFacade, options.mediaTokens ? tokenizeResidentDocument(document, parsedMedia) : document, options);
        partBase = keySections(document);
        session.set_part_metadata(JSON.stringify(partMetadata(partBase)), '[]');
      }
      partsTouched = false;
      marginsTouched = false;
      sectionsTouched = false;
      sectionLayout = sectionSnapshot = null;
      markProjectionStories(session.story_ids());
      parsedStoryRevision = syncStoryRevisions();
    },
    primeSaveSeedStates: (maxParagraphs, maxInflatedBytes) => session.prime_save_seed_states(maxParagraphs, maxInflatedBytes),
    primeSaveSeedStatesSlice: (maxParagraphs, maxInflatedBytes, maxBytes) =>
      session.prime_save_seed_states_slice(maxParagraphs, maxInflatedBytes, maxBytes),
    primeLastSliceCost: () => session.prime_last_slice_cost(),
    readDocument: async (record, source, { host, comments, commentIds }) => {
      const withComments = (metadata: Document): Document => {
        const pkg = metadata.package;
        if (!comments || (!comments.length && pkg.document.comments === undefined)) return metadata;
        return { ...metadata, package: { ...pkg, document: { ...pkg.document, comments } } };
      };
      if (!source) {
        if (!parsedFacade || !partBase) throw new Error('The document worker holds no parsed document');
        return (await projectParsedDocument(parsedFacade, record.base ?? partBase, withComments(host ?? partDocument()), commentIds)).document;
      }
      const { mergeDocxHostMetadata } = await import('./editorSave');
      const { yrsToDocument } = await import('./yrsToDocument');
      const opened = wrapOpenedEditSession(session, clientId, new Uint8Array(source.bytes), source.hostJson);
      if (fieldsInChangesSessions.has(session)) fieldsInChangesSessions.add(opened.session);
      const base = record.base ?? opened.session.materializeDocx();
      if (!base?.originalBuffer) throw new Error('The document worker holds no opened package');
      const metadata = sourceProjectionHost(host) ?? opened.host.document;
      return yrsToDocument(opened.session, mergeDocxHostMetadata(base, withComments(metadata)), { commentIds });
    },
    saveDocument: async (host, comments, record) => {
      if (!parsedFacade || !partBase) throw new Error('The document worker holds no parsed document');
      const { saveWorkerDocument } = await import('./residentSave');
      const facade = parsedFacade;
      const base = record.base ?? partBase;
      return withHeadersFootersAndNotes(record, async () => {
        const { document, pending, revision } = await projectParsedDocument(facade, base, host);
        const saved = await saveWorkerDocument(facade, document, comments, record);
        document.originalBuffer = saved;
        record.base = document;
        pending.clear();
        parsedStoryRevision = revision;
        return saved;
      });
    },
    openDocx: (bytes, digest, generation, seedStories = true) => {
      commentAliases.clear();
      commentsInitialized = false;
      commentsImported = seedStories;
      geometryStories.clear();
      projectionStories.clear();
      forgetMaterializedSource(session);
      for (const opened of [session, resident]) fieldsInChangesSessions.delete(opened);
      const opened = session.open_docx(bytes, seedStories, generation, digest);
      const host = decodeDocxHostJson(opened, bytes).document;
      if (seedStories) seedDocxCommentMetadata(session, host.package.document.comments);
      const json = resolveHostJsonCommentMedia(
        opened,
        (token) => (token.startsWith('media:') ? (session.media_data_url(token) ?? null) : null)
      );
      partBase = keySections(decodeDocxHostJson(json, bytes).document);
      partsTouched = false;
      footnotesAdded = false;
      noteRevision = 0;
      noteStories = null;
      marginsTouched = false;
      sectionsTouched = false;
      sectionLayout = sectionSnapshot = null;
      savedStoryRevision = syncStoryRevisions();
      return json;
    },
    openDocxPreview: (bytes, blocks, paragraphBudget) => {
      commentAliases.clear();
      commentsInitialized = false;
      commentsImported = true;
      geometryStories.clear();
      projectionStories.clear();
      forgetMaterializedSource(session);
      const json =
        paragraphBudget === undefined
          ? session.open_docx_preview(bytes, blocks)
          : session.open_docx_preview_with_budget(bytes, blocks, paragraphBudget);
      return json === undefined
        ? null
        : resolveHostJsonCommentMedia(
            json,
            (token) => (token.startsWith('media:') ? (session.media_data_url(token) ?? null) : null)
          );
    },
    mediaDataUrl: (token) => parsedMedia.get(token) ?? session.media_data_url(token) ?? null,
    svgMedia: () => {
      const svg = (url: string | undefined) => url?.startsWith('data:image/svg+xml') ? url : undefined;
      const found: DocxSvgMedia[] = [];
      for (const [source, url] of parsedMedia) if (svg(url)) found.push({ source, url });
      for (const url of parsedSvg) found.push({ source: url, url });
      for (let index = 0; ; index += 1) {
        const source = `media:${index}`;
        const type = session.media_type(source);
        if (type === undefined) break;
        if (type !== 'image/svg+xml' || parsedMedia.has(source)) continue;
        const url = svg(session.media_data_url(source));
        if (url) found.push({ source, url });
      }
      return found;
    },
    encodeState: () => session.encode_state(),
    encodePeerMetadata: () => {
      const peerSession = session as typeof session & { encode_peer_metadata?: () => Uint8Array };
      if (!peerSession.encode_peer_metadata) {
        throw new PeerMetadataError('missing-capability', 'Editing wasm cannot encode peer metadata');
      }
      return peerSession.encode_peer_metadata();
    },
    encodeStateAsUpdate: (remoteStateVector) =>
      remoteStateVector === undefined
        ? session.encode_state()
        : session.encode_diff(remoteStateVector.slice()),
    encodeStateAsUpdateChunks: (remoteStateVector, maxChunkBytes) => {
      if (!Number.isSafeInteger(maxChunkBytes) || maxChunkBytes < 1 || maxChunkBytes > 0xffffffff) {
        throw new RangeError('maxChunkBytes must be a positive 32-bit integer');
      }
      return session.encode_diff_chunks(remoteStateVector.slice(), maxChunkBytes) as Uint8Array[];
    },
    save: async (source, hostJson, host, comments, record, stories, yieldSave) => {
      const { saveResidentDocument } = await import('./residentSave');
      if (yieldSave) await yieldSave();
      const changed = storiesChangedSince(savedStoryRevision);
      // An empty list reads every story, and names none that changed.
      if (stories?.length === 0) markProjectionStories(changed.stories);
      record.partial ||= leavesPartsOut(host, record.base);
      record.complete = !record.partial && listsEveryStory();
      const saved = await withHeadersFootersAndNotes(record, () => saveResidentDocument(
        session, clientId, source, hostJson, sourceProjectionHost(host), comments, record, projectionStories, stories, yieldSave
      ));
      savedStoryRevision = changed.revision;
      return saved;
    },
    markProjectionStories,
    revisionCount: (excluding) =>
      (JSON.parse(session.list_revisions()) as { revisionId: string }[]).filter(
        (revision) => !excluding?.has(revision.revisionId)
      ).length,
    registerFont: (bytes) => session.register_measure_font(bytes),
    updateFontOutlines: (fontId, bytes) => session.update_measure_font_outlines(fontId, bytes),
    registerSubstituteFont: (base, family) =>
      session.register_substitute_measure_font(base, family),
    clearFonts: () => session.clear_measure_fonts(),
    encodeStateVector: () => session.encode_state_vector(),
    hasPendingUpdate: () => session.has_pending_update(),
    measureParagraphJson: (input) => session.measure_paragraph_json(input),
    layoutDocumentJson: (input) => session.layout_document_json(partLayoutInput(input)),
    layoutFontRequirementsJson: (input) => session.layout_font_requirements_json(input),
    layoutDocumentWithRegionsRetainedJson: (input) =>
      session.layout_document_with_regions_retained_json(partLayoutInput(input)),
    layoutDocumentWithRegionsRetainedMeta: (input) =>
      readRetainedLayoutMeta(session.layout_document_with_regions_retained_meta(partLayoutInput(input))),
    retainedLayoutJson: () => session.retained_layout_json(),
    beginRegionLayout: (input) =>
      JSON.parse(session.begin_region_layout(partLayoutInput(input))) as YrsRegionLayoutProgress,
    resumeRegionLayout: (blocks) =>
      JSON.parse(session.resume_region_layout(blocks)) as YrsRegionLayoutProgress,
    setPartialDocument: (partial) => session.set_partial_document(partial),
    layoutDocumentWithRegionsPrefixRetainedJson: (input, pages) =>
      session.layout_document_with_regions_prefix_retained_json(partLayoutInput(input), pages),
    layoutDocumentWithRegionsExactPrefixRetained: (input, pages) => JSON.parse(
      session.layout_document_with_regions_exact_prefix_retained(partLayoutInput(input), pages)
    ) as ResidentExactPrefixLayout,
    layoutDocumentWithRegionsRetained: (input) =>
      session.layout_document_with_regions_retained(partLayoutInput(input)),
    layoutDocumentWithRegionsAfterEdit: (input) =>
      session.layout_document_with_regions_after_edit(partLayoutInput(input)),
    retainedHeadersFootersJson: () => session.retained_headers_footers_json(),
    buildDisplayListFrame: (input, expectedFrameEpoch) =>
      drawing(() => session.build_display_list_frame(input, expectedFrameEpoch)),
    setDisplayWindow: (start, end) => session.set_display_window(start, end),
    setDisplayRetainBuiltPages: (retain) => session.set_display_retain_built_pages(retain),
    setWindowedIncrementalBuilds: (enabled) => session.set_windowed_incremental_builds(enabled),
    setDirectBatches: (enabled) => session.set_direct_batches(enabled),
    directBatchesApplied: () => session.direct_batches_applied(),
    buildDisplayPagesFrame: (pages, expectedFrameEpoch) =>
      drawing(() => session.build_display_pages_frame(Uint32Array.from(pages), expectedFrameEpoch)),
    releaseDisplayPagesFrame: (pages, expectedFrameEpoch) => {
      const frame = drawing(() => session.release_display_pages_frame(Uint32Array.from(pages), expectedFrameEpoch));
      return frame.length === 0 ? null : frame;
    },
    residentCaretSnapshot: () =>
      JSON.parse(session.resident_caret_snapshot_json()) as YrsResidentCaretSnapshot,
    selection: () => JSON.parse(session.selection()) as YrsSelection | null,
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
    encodeSelection: () => decodeEncodedSelection(session.encoded_selection()),
    applyInput: (text, expectedFrameEpoch) =>
      applyResidentInput(() => session.apply_input(text, expectedFrameEpoch)),
    applyDelete: (direction, expectedFrameEpoch, count = 1) =>
      applyResidentInput(() => session.apply_delete(direction, expectedFrameEpoch, count)),
    residentDeletedUnits: () => session.resident_deleted_units(),
    applyRawOps: (story, ops) => {
      geometryStories.clear();
      const version = session.version();
      try {
        session.apply_raw_ops(story, JSON.stringify(ops));
        projectionStories.add(story);
      } finally {
        if (session.version() !== version) {
          sectionSnapshot = null;
          projectionStories.add(story);
          syncStoryRevisions();
          storyRevision += 1;
          storyRevisions.set(story, storyRevision);
        }
      }
    },
    applyInputProfiled: (text, expectedFrameEpoch) => {
      const frame = applyResidentInput(() => session.apply_input_profiled(text, expectedFrameEpoch));
      const profile = JSON.parse(session.apply_input_profile_json()) as YrsEngineApplyProfile;
      return { frame, profile };
    },
    applyDeleteProfiled: (direction, expectedFrameEpoch, count = 1) => {
      const frame = applyResidentInput(() => session.apply_delete_profiled(direction, expectedFrameEpoch, count));
      const profile = JSON.parse(session.apply_input_profile_json()) as YrsEngineApplyProfile;
      return { frame, profile };
    },
    outlineGlyphJson: (fontId, glyphId, syntheticBold) =>
      session.outline_glyph_json(fontId, glyphId, syntheticBold),
    echoGlyphSetJson: (fontId, size, kern, alphabet, language, known) =>
      session.echo_glyph_set_json(fontId, size, kern, alphabet, language, known),
    echoFacesJson: (position, alphabet, lineStart, lineEnd) => session.echo_faces_json(position, alphabet, lineStart, lineEnd),
    loadMediaSources: (json) => session.load_media_sources(json),
    loadNoteSeparators: (state) => session.load_note_separators(state),
    loadState: (update) => {
      geometryStories.clear();
      sectionLayout = sectionSnapshot = null;
      mergeBesideReviewLists(resident, () => session.load(update));
      noticeFootnotes();
    },
    applyUpdate: (update) => mergeRemote(() => JSON.parse(session.apply_update_with_inference(update)) as CollaborationTextInsertion | null),
    applyUpdateChunks: (updates) => mergeRemote(() => session.apply_update_chunks([...updates])),
    onUpdate: (listener) => {
      listeners.add(listener);
      ensureObserver();
      return () => {
        listeners.delete(listener);
        if (!destroyed && observing && listeners.size === 0) {
          if (dispatchingUpdates) queueMicrotask(detachObserver);
          else detachObserver();
        }
      };
    },
    setSelection: (anchor, head = anchor) => {
      if (anchor.story !== head.story) throw new Error('yrs selection must stay inside one story');
      session.set_selection(anchor.story, anchor.paraId, anchor.offset, head.paraId, head.offset);
    },
    yrsBlocksForStory: (story, env = {}) =>
      JSON.parse(session.yrs_blocks_for_story(story, JSON.stringify(env))) as unknown[],
    destroy: () => {
      if (destroyed) return;
      destroyed = true;
      listeners.clear();
      geometryStories.clear();
      storyRevisions.clear();
      projectionStories.clear();
      parsedMedia.clear();
      parsedSvg = [];
      parsedFacade = undefined;
      partBase = undefined;
      drawnEpoch = 0;
      if (dispatchingUpdates) queueMicrotask(destroyNative);
      else destroyNative();
    },
  };
  return resident;
}

export function readLegacyProposalRevisions(
  reader: ProposalGeometryReader,
  ids: readonly string[]
): ProposalGeometryRevision[] {
  const owned = new Set(ids);
  const revisions: ProposalGeometryRevision[] = [];
  const fallback = () =>
    reader.listRevisions().filter(({ revisionId }) => owned.has(revisionId));
  for (const story of reader.storyIds().sort()) {
    let offset = 0;
    const paragraphs = new Set<string>();
    let changes: Array<{
      revisionId: string;
      kind: 'insertion' | 'deletion';
      start: number;
      end: number;
    }> = [];
    const previous = new Map<string, (typeof changes)[number]>();
    for (const segment of reader.storySegments(story)) {
      if (segment.kind === 'pilcrow') {
        if (hasRevisionProperties(segment.properties) || paragraphs.has(segment.paraId)) {
          return fallback();
        }
        paragraphs.add(segment.paraId);
        for (const change of changes.sort((a, b) => a.start - b.start)) {
          revisions.push({
            revisionId: change.revisionId,
            kind: change.kind,
            story,
            range: {
              story,
              start: { paraId: segment.paraId, offset: change.start },
              end: { paraId: segment.paraId, offset: change.end },
            },
          });
        }
        offset = 0;
        changes = [];
        previous.clear();
        continue;
      }
      if (segment.kind === 'embed' && hasRevisionProperties(segment.payload)) {
        return fallback();
      }
      const length = segment.kind === 'text' ? segment.text.length : 1;
      for (const [key, kind] of [['ins', 'insertion'], ['del', 'deletion']] as const) {
        const value = segment.attributes[key];
        if (!value || typeof value !== 'object' || Array.isArray(value)) continue;
        const attributes = value as Record<string, unknown>;
        const info = attributes.info;
        const stamp = info && typeof info === 'object' && !Array.isArray(info)
          ? info as Record<string, unknown>
          : attributes;
        const id = 'id' in stamp ? stamp.id : stamp.revisionId;
        if (typeof id !== 'string' && !(typeof id === 'number' && Number.isFinite(id))) {
          continue;
        }
        const revisionId = String(id);
        if (!owned.has(revisionId)) {
          previous.delete(kind);
          continue;
        }
        const last = previous.get(kind);
        if (last?.revisionId === revisionId && last.end === offset) {
          last.end += length;
        } else {
          const change = { revisionId, kind, start: offset, end: offset + length };
          changes.push(change);
          previous.set(kind, change);
        }
      }
      offset += length;
    }
    if (changes.length > 0) return fallback();
  }
  return revisions;
}

const LONE_SURROGATE = /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;

function hasRevisionProperties(value: unknown): boolean {
  if (!value || typeof value !== 'object') return false;
  return Object.entries(value).some(([key, child]) =>
    key === 'id' || key === 'revisionId' || key === 'pPrIns' || key === 'pPrDel' ||
    key === 'pPrChange' || key === 'trIns' || key === 'trDel' ||
    key === 'tableIns' || key === 'tableDel' || hasRevisionProperties(child)
  );
}

function randomClientId(): number {
  if (typeof crypto !== 'undefined' && typeof crypto.getRandomValues === 'function') {
    const buffer = new Uint32Array(1);
    crypto.getRandomValues(buffer);
    return buffer[0];
  }
  return Math.floor(Math.random() * 0xffffffff);
}
