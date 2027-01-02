import { docxInputText } from '../../../../shared/docxText';
import { isEngineTrap } from '../../../../shared/office-session/trap';
import { applyCommandBatch, commandBatchRequest } from './residentCommandBatches';
import { isTableUnavailableRefusal } from './tableUnavailable';
import { isCellHasNoStoryRefusal, tableConversionRefusal } from './cellRefusal';
import { selectedShape, shapeRefusal } from './shapeDraft';
import { equationRefusal } from './equationRefusal';
import { createProposalRegistry } from './proposals';
import { applyReviewCommand, grantedHostProposal, preflightReviewCommand, reviewCommandKeys, type ReviewCommand } from './residentReviewCommands';
import { applyListToggle } from './listCommands';
import { planResidentListChanges } from './residentCommandLists';
import { breakRefusedWhileSuggesting, leadingBlockCount } from './sectionBreak';
import { tableBoundaryDeleteTarget } from './tableBoundaryDelete';
import { stateVectorClock } from '../collaboration/protocol';
import type { YrsFormatReceipt, YrsInlineFormatDelta, YrsLoc, YrsParagraphAttrs, YrsRunMark, YrsSelectionContext, YrsStoryRange, YrsStorySegment, YrsTableReceipt } from './index';
import {
  commandSelectionRange, endEmptied, keptRange, mintCommandSelection, readCommandSelection, registerCommandAnchorState, resolveCommandSelection,
  stickyPositionKey,
} from './residentCommandAnchors';
import { projectDocxEditState, withStoredMarks } from './residentCommandEditState';
import { resolveDocxSelectionIntent, selectResidentPartPage } from './residentCommandSelection';
import { applyCellNavigation, resolveCellNavigation } from './residentCommandCells';
import { cellsForCaret, readCellSelection, resolveLiveCell, rootOf, selectedCellRanges, tableRangeFor } from './residentCommandTableSelection';
import { toggleAcross } from './cellSelectionFormatting';
import { tableAnchors, tableRowGrid } from './storyPlainText';
import {
  applyTableCommand, isTableCommandKind, liveTableAncestors, MAX_TABLE_TWIPS, MIN_COLUMN_TWIPS, nearTable,
  preflightTableCommand, syncCellSelectionWithCaret, type TableCommandIntent,
} from './residentCommandTables';
import { isLockedContentRefusal } from './lockedControls';
import { footnoteAt, hasOwnMark, hasUnreadFootnotes, insertFootnote } from './residentNotes';
import { validPartTarget, resolvePart, ensurePartDocument, partRefusal, removePartDocument, type DocxPartTarget } from './residentParts';
import { validControlValue, resolveControlHandle } from './residentControls';
import { propertyCommand, validPropertyCommand, propertyCommandTarget, applyPropertyCommand } from './residentPropertyCommands';
import { validSectionMargins, residentSectionPropertiesAt } from './residentSections';
import { paragraphTabStops, planTabStopRemoval, type TabStops } from './tabStops';
import { fieldsInChangesSessions } from './fieldsInChanges';
import { holdsUnlistedParagraphs, splitMovesSectionEnd, splitsInFront } from './sectionEndSplit';
import { validFontEnvironment } from './residentFontEnvironment';
import { resolveReservations, retainReservationOwners, validReservationsPayload } from './reservations';
import { isAnchoredImagePayload, resolveResidentObject } from './residentObjectGeometry';
import { createYrsPositionProjection, type YrsPositionProjection } from './yrsPositionProjection';
import { applyClipboardFragment, clipboardFragmentHasPictures, validClipboardFragment } from './clipboardFragment';
import { MAX_BUFFERED_BYTES, MAX_FRAME_BYTES } from '../collaboration/protocol';
import { PIPE_OPTION_KEYS, validPipeCursor, validPipePayload } from '../../../../shared/collaboration-pipe/protocol';
import type {
  DocxCommandApplyContext,
  DocxCommandApplyResult,
  DocxCommandEnvelope,
  DocxCommandIntent,
  DocxCommandKind,
  DocxCommandPosition,
  DocxCommandPreflightResult,
  DocxCommandSelection,
  DocxStoredMarks,
  PreparedDocxCommand,
  DocxCommandHooksFactory,
  DocxCommandHooksEnvironment,
  DocxWorkerCommandEngine,
  DocxWorkerCommandState,
  DocxTypedText,
} from './residentCommandProtocol';

const LONE_SURROGATE = /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/u;
const PROTECTED_MARKS = new Set(['ins', 'del', 'hyperlink', 'rPrChange']);
const IDENTITY_KEYS = new Set(['paraId', '_kind', 'ooxmlParaId', 'sourceParaId', 'paraOrigin']);
const INLINE_FORMATTING = new Set(['toggleMark', 'toggleStrike', 'formatRange', 'formatSelection', 'clearFormatting']);
/** The paragraph commands that go through the paragraphs one by one; the engine does it for the others. */
const PARAGRAPH_BY_PARAGRAPH = new Set(['toggleList', 'changeIndent', 'setTabStops', 'removeTabStop']);
const PARAGRAPH_FORMATTING = new Set(['setParagraphAttrs', 'applyParagraphStyle', 'toggleList', 'changeIndent', 'setTabStops', 'removeTabStop']);
const cancelledPreeditRedo = new WeakMap<DocxWorkerCommandState, number>();

/** Whether `engine` can put a paragraph on a list, which the list toggle needs. */
function ensuresLists(
  engine: DocxWorkerCommandEngine
): engine is DocxWorkerCommandEngine & Required<Pick<DocxWorkerCommandEngine, 'ensureListDefinition'>> {
  return typeof engine.ensureListDefinition === 'function';
}

/** Whether `test` holds for a segment that `range` covers. */
function someSegmentIn(engine: DocxWorkerCommandEngine, range: YrsStoryRange, test: (segment: YrsStorySegment) => boolean): boolean {
  const spans = engine.geometryReader.paragraphSpans(range.story);
  const first = spans.findIndex(span => span.paraId === range.start.paraId);
  const last = spans.findIndex(span => span.paraId === range.end.paraId);
  const indices = Array.from({ length: last - first + 1 }, (_, index) => first + index);
  return engine.paragraphSegments(range.story, indices).some((segments, index) => {
    const start = index === 0 ? range.start.offset : 0;
    const end = index === indices.length - 1 ? range.end.offset : Infinity;
    let offset = 0;
    return segments.some(segment => {
      const at = offset;
      offset += segment.kind === 'text' ? segment.text.length : 1;
      return Math.min(offset, end) > Math.max(at, start) && test(segment);
    });
  });
}

function formattingRangeContainsContainer(
  engine: DocxWorkerCommandEngine, range: YrsStoryRange, includeChildren: boolean
): boolean {
  if (collapsed(range)) return false;
  const visited = new Set([range.story]);
  function storyContainsContainer(story: string): boolean {
    if (visited.has(story) || !engine.geometryReader.hasStory(story)) return false;
    visited.add(story);
    return engine.storySegments(story).some(segmentContainsContainer);
  }
  function segmentContainsContainer(segment: YrsStorySegment): boolean {
    if (includeChildren && segment.kind === 'embed') {
      const { embedKind, payload } = segment;
      if (embedKind === 'table' && Array.isArray(payload.rows)) {
        return tableAnchors({ rows: payload.rows }).anchors.some(({ story }) => storyContainsContainer(story));
      }
      if (embedKind === 'blockSdt' && typeof payload.story === 'string') {
        return storyContainsContainer(payload.story);
      }
    }
    return Object.hasOwn(segment.attributes, 'fieldResult') || segment.kind === 'embed' &&
      (segment.embedKind === 'sdt' || segment.embedKind === 'field' && segment.payload.modelKind === 'field' &&
        segment.payload.linkRuns === undefined);
  }
  return someSegmentIn(engine, range, segmentContainsContainer);
}

/** Whether `segment` is a content control locked against deletion, or holds one in a cell or a control. */
function holdsUndeletableControl(engine: DocxWorkerCommandEngine, segment: YrsStorySegment, visited = new Set<string>()): boolean {
  if (segment.kind !== 'embed') return false;
  const locked = (value: unknown) => value === 'sdtLocked' || value === 'sdtContentLocked';
  const frozen = (content: unknown): boolean => Array.isArray(content) && content.some((item) => {
    if (!item || typeof item !== 'object' || (item as { kind?: unknown }).kind !== 'sdt') return false;
    const payload = (item as { payload?: unknown }).payload;
    return !!payload && typeof payload === 'object' &&
      (locked((payload as Record<string, unknown>).lock) || frozen((payload as Record<string, unknown>).content));
  });
  const holds = (story: unknown): boolean => {
    if (typeof story !== 'string' || visited.has(story) || !engine.geometryReader.hasStory(story)) return false;
    visited.add(story);
    return engine.storySegments(story).some((inner) => holdsUndeletableControl(engine, inner, visited));
  };
  const { embedKind, payload } = segment;
  if (embedKind === 'table' && Array.isArray(payload.rows)) return tableAnchors({ rows: payload.rows }).anchors.some(({ story }) => holds(story));
  if (embedKind === 'blockSdt') return locked(payload.lock) || holds(payload.story);
  return embedKind === 'sdt' && (locked(payload.lock) || frozen(payload.content));
}

/** The same for all of `story`. A suggestion of `author` leaves what is struck there already as it is, so that does not count. */
function storyHoldsUndeletableControl(engine: DocxWorkerCommandEngine, story: string, author?: string): boolean {
  return engine.geometryReader.hasStory(story) && engine.storySegments(story).some((segment) => {
    const { ins, del } = segment.attributes as { ins?: { author?: string } | null; del?: unknown };
    return (author === undefined || del == null || ins?.author === author) && holdsUndeletableControl(engine, segment);
  });
}

function selectedTableHasGridBefore(engine: DocxWorkerCommandEngine, story: string): boolean {
  const selected = readCellSelection(engine)?.anchor.story;
  if (!selected) return false;
  let cell = resolveLiveCell(engine, story);
  while (cell) {
    const payload = engine.tablePayload(cell.story, cell.tableIndex);
    if (payload && Array.isArray(payload.rows) &&
      payload.rows.some((row: unknown) => object(row) && tableRowGrid(object(row.trPr) ? row.trPr : undefined).before > 0)) {
      return true;
    }
    if (cell.story === selected) return false;
    cell = resolveLiveCell(engine, cell.story);
  }
  return false;
}

function object(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === 'object' && !Array.isArray(value) &&
    (Object.getPrototypeOf(value) === Object.prototype || Object.getPrototypeOf(value) === null);
}

function string(value: unknown): value is string {
  return typeof value === 'string' && !LONE_SURROGATE.test(value);
}

function json(value: unknown, seen = new Set<object>()): boolean {
  if (value === null || typeof value === 'boolean' || string(value)) return true;
  if (typeof value === 'number') return Number.isFinite(value);
  if (!Array.isArray(value) && !object(value)) return false;
  if (seen.has(value)) return false;
  seen.add(value);
  const valid = Object.entries(value).every(([key, entry]) => string(key) && json(entry, seen));
  seen.delete(value);
  return valid;
}

function fields(value: unknown, validators: Record<string, (value: unknown) => boolean>): boolean {
  return object(value) && Object.entries(value).every(([key, entry]) =>
    Object.hasOwn(validators, key) && validators[key]!(entry));
}

function validParagraphAnchor(value: unknown): boolean {
  if (!object(value)) return false;
  if (value.kind === 'session') return fields(value, { kind: string, sessionId: string, story: string, paraId: string }) &&
    ['sessionId', 'story', 'paraId'].every(key => string(value[key]));
  if (value.kind === 'source') return fields(value, {
    kind: string, packageSha256: string, partUri: string,
    paragraphOrdinal: entry => Number.isSafeInteger(entry) && Number(entry) >= 0 && Number(entry) <= 0xffffffff,
  }) && string(value.packageSha256) && string(value.partUri) && Number.isSafeInteger(value.paragraphOrdinal);
  if (value.kind !== 'persisted' || !fields(value, { kind: string, story: object, paraId: string }) || !string(value.paraId)) return false;
  const story = value.story;
  return fields(story, { kind: string, partUri: string, itemId: string }) && object(story) && string(story.partUri) &&
    (['body', 'header', 'footer'].includes(String(story.kind)) ||
      ['footnote', 'endnote', 'comment'].includes(String(story.kind)) && string(story.itemId));
}

const nullable = (validate: (value: unknown) => boolean) => (value: unknown) => value === null || validate(value);
const boolean = (value: unknown) => typeof value === 'boolean';
const place = (value: unknown) => object(value) && string(value.story) && string(value.paraId) && Number.isSafeInteger(value.offset) && Number(value.offset) >= 0 &&
  (value.sticky === undefined || value.sticky instanceof Uint8Array);
const number = (value: unknown) => typeof value === 'number' && Number.isFinite(value);
const positive = (value: unknown) => number(value) && (value as number) > 0 && Number.isFinite((value as number) * 2);
const MIN_ROW_TWIPS = 15;
/** What stands between two cells in text: a paragraph mark, a tab or one character. */
const cellSeparator = (value: unknown) => typeof value === 'string' && /^(?:paragraph|tab|[^\p{Cc}\p{Cs}\uFFFE\uFFFF])$/u.test(value);
const oneOf = (...values: string[]) => (value: unknown) => typeof value === 'string' && values.includes(value);

function validDelta(value: unknown): value is YrsInlineFormatDelta {
  return fields(value, {
    bold: nullable(boolean), italic: nullable(boolean),
    underline: nullable((entry) => boolean(entry) || fields(entry, { style: string, color: string })),
    strike: nullable((entry) => boolean(entry) || fields(entry, { double: boolean })),
    color: nullable((entry) => fields(entry, { rgb: string, themeColor: string }) &&
      object(entry) && ((typeof entry.rgb === 'string') !== (typeof entry.themeColor === 'string'))),
    highlight: nullable(string), fontSize: nullable(positive),
    fontFamily: nullable((entry) => fields(entry, { ascii: string, hAnsi: string }) && object(entry) && string(entry.ascii)),
    other: (entry) => object(entry) && json(entry) && Object.keys(entry).every((key) => !PROTECTED_MARKS.has(key)),
  });
}

function validBorders(value: unknown): boolean {
  if (!object(value)) return false;
  const sides = ['top', 'bottom', 'left', 'right', 'insideH', 'insideV', 'tl2br', 'tr2bl'];
  return Object.entries(value).every(([key, entry]) => {
    if (!sides.includes(key)) return false;
    if (entry === null) return true;
    if (!object(entry)) return false;
    return fields(entry, {
      style: string,
      size: (size) => number(size) && (size as number) >= 0,
      color: (color) => object(color) && fields(color, { rgb: string }) &&
        typeof (color as { rgb?: unknown }).rgb === 'string' && /^#?[0-9a-fA-F]{6}$/.test((color as { rgb: string }).rgb),
    }) && string((entry as { style?: unknown }).style) && (entry as { style: string }).style.trim().length > 0;
  });
}

const languageTag = (value: unknown) => {
  try {
    return typeof value === 'string' && Intl.getCanonicalLocales(value).length === 1;
  } catch {
    return false;
  }
};

function validTableSort(value: unknown): boolean {
  return object(value) && value.keys !== undefined && value.header !== undefined && value.rows !== undefined && fields(value, {
    keys: (keys) => Array.isArray(keys) && keys.length > 0 && keys.length <= 3 && keys.every((key) =>
      object(key) && key.column !== undefined && key.direction !== undefined && fields(key, {
        column: (column) => Number.isSafeInteger(column) && Number(column) >= 0,
        direction: oneOf('ascending', 'descending'), type: oneOf('text', 'number', 'date'),
      })),
    header: boolean, rows: oneOf('all', 'selected'), language: languageTag,
  });
}

/** Word's largest row height, column width and cell margin, 22 inches. */
const twipsFrom = (low: number) => (value: unknown) =>
  Number.isSafeInteger(value) && (value as number) >= low && (value as number) <= MAX_TABLE_TWIPS;

function validRowPatch(value: unknown): boolean {
  return object(value) && Object.keys(value).length > 0 && fields(value, {
    height: (height) => height === 'auto' || (object(height) && Object.keys(height).length === 1 &&
      twipsFrom(MIN_ROW_TWIPS)(height.atLeast ?? height.exact)),
    cantSplit: boolean,
  });
}

function validColumnPatch(value: unknown): boolean {
  return object(value) && value.width !== undefined && fields(value, {
    width: (width) => width === 'equal' || twipsFrom(MIN_COLUMN_TWIPS)(width),
  });
}

function validCellPatch(value: unknown): boolean {
  const margin = twipsFrom(0);
  return object(value) && Object.keys(value).length > 0 && fields(value, {
    textDirection: nullable(oneOf('btLr', 'tbRl')),
    margins: (entry) => object(entry) && Object.keys(entry).length > 0 &&
      fields(entry, { top: margin, right: margin, bottom: margin, left: margin }),
    noWrap: boolean,
    verticalAlign: oneOf('top', 'center', 'bottom'),
  });
}

const TABLE_PROPERTY_PATCHES: Record<string, (value: unknown) => boolean> = {
  patch: validTablePatch,
  equalRows: (value) => value === undefined,
  sort: validTableSort,
  format: (value) => object(value) && Object.keys(value).length > 0 &&
    fields(value, { table: validTablePatch, rows: validRowPatch, columns: validColumnPatch, cells: validCellPatch }),
};

function validTablePatch(value: unknown): boolean {
  if (!object(value)) return false;
  return fields(value, {
    width: nullable((entry) => number(entry) && (entry as number) >= 0 && Number.isInteger(entry as number)),
    widthType: nullable(oneOf('auto', 'dxa', 'pct', 'nil')),
    justification: nullable(oneOf('left', 'center', 'right')),
    indent: nullable((entry) => Number.isSafeInteger(entry) && Math.abs(entry as number) <= MAX_TABLE_TWIPS),
    caption: nullable(string),
    description: nullable(string),
  });
}

function validMark(value: unknown): value is YrsRunMark {
  if (!object(value)) return false;
  if (['bold', 'italic', 'underline', 'superscript', 'subscript'].includes(String(value.type))) {
    return fields(value, { type: string });
  }
  return fields(value, { type: string, value: value.type === 'fontSize' ? positive : string }) &&
    ['fontFamily', 'fontSize', 'color'].includes(String(value.type)) && value.value !== undefined;
}

const validListDef = nullable((entry) => fields(entry, { key: string, numId: number }) && object(entry) &&
  string(entry.key) && number(entry.numId));

function validParagraphAttrs(value: unknown): boolean {
  if (!object(value) || !json(value) || Object.keys(value).some((key) => IDENTITY_KEYS.has(key))) return false;
  const validators: Record<string, (value: unknown) => boolean> = {
    listDef: validListDef,
    alignment: nullable(oneOf('left', 'center', 'right', 'both', 'distribute', 'mediumKashida', 'highKashida', 'lowKashida', 'thaiDistribute')),
    lineSpacingRule: nullable(oneOf('auto', 'exact', 'atLeast')),
    hangingIndent: nullable(boolean),
    tabs: nullable((entry) => Array.isArray(entry) && entry.every((tab) => fields(tab, {
      position: number, alignment: oneOf('left', 'center', 'right', 'decimal', 'bar', 'clear', 'num'),
      leader: oneOf('none', 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot'),
    }) && object(tab) && number(tab.position) && string(tab.alignment))),
    defaultTextFormatting: nullable((entry) => object(entry) && json(entry)),
    numPr: nullable((entry) => fields(entry, { numId: number, ilvl: number })),
    numPrFromStyle: nullable((entry) => fields(entry, { numId: number, ilvl: number })),
    listMarkerColor: nullable((entry) => object(entry) && json(entry)),
    listMarkerSuffix: nullable(oneOf('tab', 'space', 'nothing')),
    listLevelNumFmts: nullable((entry) => Array.isArray(entry) && entry.every(string)),
    other: (entry) => object(entry) && json(entry) && Object.keys(entry).every((key) => !IDENTITY_KEYS.has(key)),
  };
  for (const key of ['lineSpacing', 'spaceBefore', 'spaceAfter', 'indentLeft', 'indentRight', 'indentFirstLine',
    'listMarkerFontSize', 'listAbstractNumId', 'listStartOverride']) validators[key] = nullable(number);
  for (const key of ['bidi', 'listIsBullet', 'listMarkerHidden', 'listMarkerBold', 'listMarkerItalic']) validators[key] = nullable(boolean);
  for (const key of ['listNumFmt', 'listMarker', 'listMarkerFontFamily']) validators[key] = nullable(string);
  return fields(value, validators);
}

/** Admission policy of one command kind. */
interface DocxCommandPolicy {
  /** Payload keys besides the shared `selection` and `suggesting` keys. */
  keys: readonly string[];
  /** Refuses `selection` and `suggesting` unless `keys` lists them. */
  exact?: true;
  /** Only a collaborating session admits the kind; others refuse it as unsupported. */
  session?: 'collaboration';
  /**
   * `remote` is a merge: admitted on any basis and while read-only, and kept out of local undo. `program` is no act of the
   * person who edits, and leaves the mark of a selection whose text a colleague took out.
   */
  origin?: 'remote' | 'program';
  /** Whole-payload check; failing it refuses the payload as invalid. */
  payload?(payload: Record<string, unknown>): boolean;
}

/** Mirrors docx-edit's `MAX_UPDATE_BYTES`: the engine refuses a larger peer update. */
export const MAX_UPDATE_BYTES = 64 * 1024 * 1024;
/** What one chunked sync hands over: updates held within the largest `maxSyncBytes`, then its SyncStep2. */
export const MAX_SYNC_CHUNKS_BYTES = MAX_BUFFERED_BYTES + MAX_UPDATE_BYTES;

const peerUpdate = (update: unknown): update is ArrayBuffer =>
  update instanceof ArrayBuffer && update.byteLength > 0 && update.byteLength <= MAX_UPDATE_BYTES;

const PIPE_SHAPE = { validCursor: validPipeCursor, optionKeys: PIPE_OPTION_KEYS };

const DOCX_COMMAND_POLICIES = {
  applyRemoteUpdate: { keys: ['update'], exact: true, session: 'collaboration', origin: 'remote',
    payload: ({ update }) => peerUpdate(update) },
  applyRemoteUpdateChunks: { keys: ['updates'], exact: true, session: 'collaboration', origin: 'remote',
    payload: ({ updates }) => {
      if (!Array.isArray(updates) || updates.length === 0) return false;
      let total = 0;
      for (const update of updates) {
        if (!peerUpdate(update)) return false;
        total += update.byteLength;
      }
      return total <= MAX_SYNC_CHUNKS_BYTES;
    } },
  collabPipe: { keys: ['provider', 'ops'], exact: true, session: 'collaboration', origin: 'remote',
    payload: (payload) => validPipePayload(payload, MAX_FRAME_BYTES, PIPE_SHAPE) },
  applyEdits: { keys: ['request', 'suggesting'], exact: true, origin: 'program' },
  refreshPageNumbers: { keys: [], exact: true, origin: 'program' },
  setFontEnvironment: { keys: ['faces', 'chains', 'families', 'progressive'], exact: true, origin: 'program' },
  setContentControlValue: { keys: [] }, addRepeatingItem: { keys: [] }, removeRepeatingItem: { keys: [] },
  openPart: { keys: [] }, ensurePart: { keys: [] }, removePart: { keys: [] },
  setHyperlink: { keys: [] }, setObjectProperties: { keys: [] }, setSectionProperties: { keys: [] },
  setNoteProperties: { keys: [] }, setWatermark: { keys: [] },
  setSectionMargins: { keys: ['section', 'margins', 'expectVersion'] },
  setTabStops: { keys: ['tabs', 'expectVersion'] }, removeTabStop: { keys: ['positionTwips', 'expectVersion'] },
  formatSelection: { keys: ['delta'] }, toggleStrike: { keys: [] }, toggleList: { keys: ['kind'] },
  changeIndent: { keys: ['direction', 'preserveNumbering'] },
  insertImage: { keys: ['image'] }, insertEquation: { keys: ['omml'] }, insertShape: { keys: ['shape'] }, setShape: { keys: ['id', 'change'] }, insertFootnote: { keys: [] }, deleteFootnote: { keys: [] }, insertTable: { keys: ['rows', 'columns'] }, pasteFragment: { keys: ['fragment', 'merge'] },
  replacePasteFragment: { keys: ['fragment', 'plain', 'merge'] },
  insertPageBreak: { keys: [] }, insertSectionBreak: { keys: ['type'] },
  insertTableRow: { keys: ['side'] }, insertTableColumn: { keys: ['side'] },
  deleteTableRow: { keys: [] }, deleteTableColumn: { keys: [] }, deleteTable: { keys: [] },
  autoFitTable: { keys: [] },
  convertTableToText: { keys: ['separator', 'nestedTables'] }, convertTextToTable: { keys: ['separator', 'columns'] },
  mergeTableCells: { keys: [] }, splitTableCell: { keys: ['rows', 'columns'] }, setTableCellShading: { keys: ['color'] },
  setTableBorders: { keys: ['borders'] }, setTableHeaderRows: { keys: ['count'] }, setTableProperties: { keys: ['op', 'patch', 'expectVersion'] },
  resizeObject: { keys: ['handle', 'widthEmu', 'heightEmu', 'widthTwips', 'columnEdge', 'deltaTwips', 'paintedRowTwips', 'rowDeltaTwips', 'hOffsetEmu', 'vOffsetEmu', 'expectVersion'], exact: true },
  moveObject: { keys: ['handle', 'hOffsetEmu', 'vOffsetEmu', 'expectVersion'], exact: true },
  moveEmbed: { keys: ['handle', 'expectVersion', 'drop', 'suggesting'], exact: true },
  undo: { keys: [], exact: true }, redo: { keys: [], exact: true },
  replaceMatches: { keys: ['targets', 'text', 'expectVersion', 'suggesting'], exact: true },
  addComment: { keys: reviewCommandKeys.addComment, exact: true },
  updateComment: { keys: reviewCommandKeys.updateComment, exact: true },
  setCommentRanges: { keys: reviewCommandKeys.setCommentRanges, exact: true },
  removeComment: { keys: reviewCommandKeys.removeComment, exact: true },
  acceptRevision: { keys: reviewCommandKeys.acceptRevision, exact: true },
  rejectRevision: { keys: reviewCommandKeys.rejectRevision, exact: true },
  propose: { keys: reviewCommandKeys.propose, exact: true, origin: 'program' },
  setProposalStates: { keys: reviewCommandKeys.setProposalStates, exact: true, origin: 'program' },
  withdrawProposals: { keys: reviewCommandKeys.withdrawProposals, exact: true, origin: 'program' },
  select: { keys: ['selection', 'object', 'found'] }, insertText: { keys: ['text', 'replaceBefore'] }, replaceSelection: { keys: ['text', 'cut'] },
  navigate: { keys: ['unit', 'direction', 'extend', 'goalX', 'distance'], exact: true },
  navigateCell: { keys: ['direction', 'extend', 'createLastRow'] },
  selectTableCells: { keys: ['target', 'cells'] },
  selectPoint: { keys: ['page', 'x', 'y', 'layoutRevision', 'frameEpoch', 'clickCount', 'modifiers', 'story', 'cellId'], exact: true },
  extendSelection: { keys: ['page', 'x', 'y', 'layoutRevision', 'frameEpoch', 'clickCount', 'modifiers', 'story', 'cellId'], exact: true },
  deleteBackward: { keys: ['count'] }, deleteForward: { keys: ['count'] }, paragraphBreak: { keys: [] }, lineBreak: { keys: [] },
  toggleMark: { keys: ['mark'] }, formatRange: { keys: ['delta'] }, clearFormatting: { keys: [] },
  setParagraphAttrs: { keys: ['attrs'] }, applyParagraphStyle: { keys: ['styleId'] },
  setReadOnly: { keys: ['readOnly'], exact: true, origin: 'program' },
  setRenderEnvironment: { keys: ['themeColors', 'showHiddenText', 'showTableGridlines', 'trackedChangeAppearance', 'reservations'], exact: true, origin: 'program' },
} satisfies Record<DocxCommandKind, DocxCommandPolicy>;

/**
 * Whether a header or footer can be added beside other people. The list it goes into also holds the page setup of the last section, and of two
 * writes at the same time one counts, so a section whose margins changed takes none.
 */
function partFitsBesideOthers(engine: DocxWorkerCommandEngine, { kind, section }: DocxPartTarget): boolean {
  if (kind !== 'header' && kind !== 'footer') return true;
  const named = engine.partDocument().package.document.sections?.find(({ id, properties }) => id === section || properties.sectionId === section)?.id;
  return section === 'final' || named === undefined || engine.storesAddedReferences(named);
}

function commandPolicy(kind: string): DocxCommandPolicy | undefined {
  return Object.hasOwn(DOCX_COMMAND_POLICIES, kind) ? DOCX_COMMAND_POLICIES[kind as DocxCommandKind] : undefined;
}

function validCommandIntent(
  command: DocxCommandEnvelope, error: { reason: string }, environment?: DocxCommandHooksEnvironment
): command is DocxCommandIntent {
  const refuse = (reason: string): false => { error.reason = reason; return false; };
  const payload: unknown = command.payload;
  if (!object(payload)) return refuse('invalid-payload');
  const policy = commandPolicy(command.kind);
  if (policy?.session === 'collaboration' && !environment?.collaboration) return refuse('unsupported-command');
  if (command.kind === 'moveEmbed' && environment?.collaboration) return refuse('unsupported-command');
  if ((command.kind === 'convertTableToText' || command.kind === 'convertTextToTable') && environment?.collaboration) return refuse('unsupported-collaboration');
  if (['setContentControlValue', 'addRepeatingItem', 'removeRepeatingItem'].includes(command.kind)) {
    const keys = command.kind === 'setContentControlValue' ? ['handle', 'value', 'expectVersion'] : ['handle', 'expectVersion'];
    return Object.keys(payload).every(key => keys.includes(key)) && string(payload.handle) && string(payload.expectVersion) &&
      (command.kind !== 'setContentControlValue' || validControlValue(payload.value)) || refuse('invalid-control-value');
  }
  if (['openPart', 'ensurePart', 'removePart'].includes(command.kind)) return validPartTarget(payload) || refuse('invalid-part-target');
  if (propertyCommand(command.kind)) return validPropertyCommand(command) || refuse('invalid-properties');
  if (!policy || Object.keys(payload).some((key) => !policy.keys.includes(key) &&
    (policy.exact || !['selection', 'suggesting'].includes(key)))) return refuse('invalid-payload');
  if (policy.payload && !policy.payload(payload)) return refuse('invalid-payload');
  if (payload.suggesting !== undefined && (!fields(payload.suggesting, { name: string, date: string }) ||
    !object(payload.suggesting) || !string(payload.suggesting.name) || !string(payload.suggesting.date))) return refuse('invalid-author');
  if (payload.hostProposal !== undefined && !boolean(payload.hostProposal)) return refuse('invalid-payload');
  switch (command.kind) {
    case 'applyEdits':
      if (!object(payload.request) || !string(payload.request.expectVersion) || !Array.isArray(payload.request.steps) || !json(payload.request)) return refuse('invalid-payload');
      break;
    case 'setFontEnvironment':
      if (!validFontEnvironment(payload)) return refuse('invalid-font-environment');
      break;
    case 'setSectionMargins':
      if (!string(payload.section) || !string(payload.expectVersion) || !validSectionMargins(payload.margins)) return refuse('invalid-margins');
      break;
    case 'setTabStops':
      if (!string(payload.expectVersion) || payload.tabs === undefined || !validParagraphAttrs({ tabs: payload.tabs })) return refuse('invalid-tab-stops');
      break;
    case 'removeTabStop':
      if (!string(payload.expectVersion) || !number(payload.positionTwips) || Number(payload.positionTwips) < 0) return refuse('invalid-tab-stops');
      break;
    case 'moveEmbed':
      if (!string(payload.handle) || !string(payload.expectVersion) ||
        !validCommandIntent({ ...command, kind: 'selectPoint', payload: payload.drop as DocxCommandEnvelope['payload'] }, error, environment)) return refuse('invalid-payload');
      break;
    case 'resizeObject': case 'moveObject':
      if (!string(payload.handle) || !string(payload.expectVersion) || (command.kind === 'resizeObject'
        ? payload.paintedRowTwips !== undefined || payload.rowDeltaTwips !== undefined
          ? !Number.isSafeInteger(payload.paintedRowTwips) || Number(payload.paintedRowTwips) < 0 || !Number.isSafeInteger(payload.rowDeltaTwips) ||
            payload.columnEdge !== undefined || payload.deltaTwips !== undefined || payload.widthTwips !== undefined || payload.widthEmu !== undefined || payload.heightEmu !== undefined || payload.hOffsetEmu !== undefined || payload.vOffsetEmu !== undefined
          : payload.columnEdge !== undefined || payload.deltaTwips !== undefined
          ? !Number.isSafeInteger(payload.columnEdge) || Number(payload.columnEdge) < 1 || !Number.isSafeInteger(payload.deltaTwips) ||
            payload.widthTwips !== undefined || payload.widthEmu !== undefined || payload.heightEmu !== undefined || payload.hOffsetEmu !== undefined || payload.vOffsetEmu !== undefined
          : payload.widthTwips !== undefined
          ? !positive(payload.widthTwips) || payload.widthEmu !== undefined || payload.heightEmu !== undefined || payload.hOffsetEmu !== undefined || payload.vOffsetEmu !== undefined
          : !positive(payload.widthEmu) || !positive(payload.heightEmu) ||
            ((payload.hOffsetEmu !== undefined || payload.vOffsetEmu !== undefined) && (!number(payload.hOffsetEmu) || !number(payload.vOffsetEmu)))
        : !number(payload.hOffsetEmu) || !number(payload.vOffsetEmu))) return refuse('invalid-payload');
      break;
    case 'replaceMatches':
      if (!string(payload.text) || !string(payload.expectVersion) || !Array.isArray(payload.targets) || !json(payload.targets) || !payload.targets.every(target => object(target) && string(target.story) && oneOf('accepted', 'original')(target.view) && ['start', 'end'].every(key => object(target[key]) && string(target[key].paraId) && Number.isSafeInteger(target[key].offset) && Number(target[key].offset) >= 0))) return refuse('invalid-payload');
      break;
    case 'addComment':
      if (!string(payload.author) || !string(payload.date) || !json(payload.body)) return refuse('invalid-payload');
      break;
    case 'updateComment':
      if (!string(payload.id) || !fields(payload.patch, { body: json, author: string, date: string, done: boolean, parentId: nullable(string) })) return refuse('invalid-payload');
      break;
    case 'propose':
      if (!Array.isArray(payload.proposals) || !json(payload.proposals) || payload.proposals.some(entry => !object(entry) || !string(entry.id) || !validParagraphAnchor(entry.paragraph) || !object(entry.suggest) || !string(entry.suggest.author) || !string(entry.suggest.date) || !['insertText', 'replaceText'].includes(String(entry.op)) || (entry.op === 'insertText' ? !string(entry.text) : !string(entry.search) || !string(entry.replaceWith)))) return refuse('invalid-payload');
      break;
    case 'setProposalStates':
      if (!Array.isArray(payload.changes) || !payload.changes.every(entry => fields(entry, { id: string, state: oneOf('proposed', 'accepted', 'rejected') }) && object(entry) && string(entry.id) && string(entry.state)) || !Number.isSafeInteger(payload.expectPreviewVersion)) return refuse('invalid-payload');
      break;
    case 'withdrawProposals':
      if (!Array.isArray(payload.ids) || !payload.ids.every(string)) return refuse('invalid-payload');
      break;
    case 'removeComment': case 'setCommentRanges':
      if (!string(payload.id)) return refuse('invalid-payload');
      break;
    case 'acceptRevision': case 'rejectRevision':
      if (!string(payload.revisionId)) return refuse('invalid-payload');
      break;
    case 'navigateCell':
      if (!oneOf('backward', 'forward')(payload.direction) || !boolean(payload.extend) ||
        !boolean(payload.createLastRow)) return refuse('invalid-payload');
      break;
    case 'selectTableCells':
      if (!oneOf('table', 'row', 'column')(payload.target) || (payload.cells !== undefined &&
        (!fields(payload.cells, { anchor: string, head: string }) || !object(payload.cells) ||
          !string(payload.cells.anchor) || !string(payload.cells.head)))) return refuse('invalid-payload');
      break;
    case 'navigate':
      if (!oneOf('character', 'word', 'line', 'page', 'paragraph', 'document-boundary', 'story-boundary')(payload.unit) ||
        !boolean(payload.extend) || !oneOf('backward', 'forward', 'up', 'down')(payload.direction) ||
        (['up', 'down'].includes(String(payload.direction)) && (!oneOf('line', 'page')(payload.unit) || !number(payload.goalX))) ||
        (payload.unit !== 'page' && payload.distance !== undefined) ||
        (payload.unit === 'page' && (!oneOf('up', 'down')(payload.direction) || !number(payload.distance) || Number(payload.distance) <= 0))) {
        return refuse('invalid-payload');
      }
      break;
    case 'selectPoint': case 'extendSelection': {
      const modifiers = payload.modifiers;
      if (!fields(payload.page, { pageId: string, pageIndex: number }) || !object(payload.page) ||
        !string(payload.page.pageId) || !number(payload.page.pageIndex) ||
        !number(payload.x) || !number(payload.y) || !number(payload.layoutRevision) || !number(payload.frameEpoch) ||
        !number(payload.clickCount) || !fields(modifiers, { shift: boolean, alt: boolean, ctrl: boolean, meta: boolean }) ||
        !object(modifiers) || !['shift', 'alt', 'ctrl', 'meta'].every((key) => boolean(modifiers[key])) ||
        (payload.story !== undefined && !string(payload.story)) || (payload.cellId !== undefined && !string(payload.cellId))) {
        return refuse('invalid-payload');
      }
      break;
    }
    case 'insertText': case 'replaceSelection':
      if (!string(payload.text) || /[\n\r\u000B\u2028\u2029]/u.test(payload.text)) return refuse('invalid-text');
      if (payload.cut !== undefined && (payload.cut !== true || payload.text !== '')) return refuse('invalid-payload');
      if (payload.replaceBefore !== undefined && (!string(payload.replaceBefore) || payload.replaceBefore === '' ||
        /[\n\r\u000B\u2028\u2029\uFFFC]/u.test(payload.replaceBefore))) return refuse('invalid-text');
      break;
    case 'deleteBackward': case 'deleteForward':
      if (payload.count !== undefined && (typeof payload.count !== 'number' ||
        !Number.isSafeInteger(payload.count) || payload.count <= 0 || payload.count > 0xffffffff)) return refuse('invalid-count');
      break;
    case 'toggleMark':
      if (!validMark(payload.mark)) return refuse('invalid-formatting');
      break;
    case 'formatSelection': case 'formatRange':
      if (!validDelta(payload.delta)) return refuse('invalid-formatting');
      break;
    case 'setParagraphAttrs':
      if (!validParagraphAttrs(payload.attrs)) return refuse('invalid-paragraph-attrs');
      break;
    case 'applyParagraphStyle':
      if (!string(payload.styleId) || !payload.styleId) return refuse('invalid-style');
      break;
    case 'toggleList':
      if (!oneOf('bullet', 'numbered')(payload.kind)) return refuse('invalid-payload');
      break;
    case 'changeIndent':
      if (!oneOf('increase', 'decrease')(payload.direction) ||
        (payload.preserveNumbering !== undefined && !boolean(payload.preserveNumbering))) return refuse('invalid-payload');
      break;
    case 'insertTable':
      if (![payload.rows, payload.columns].every(entry => typeof entry === 'number' && Number.isSafeInteger(entry) && entry > 0 && entry <= 1000) || Number(payload.rows) * Number(payload.columns) > 10_000) return refuse('invalid-table-size');
      break;
    case 'pasteFragment':
      if (!validClipboardFragment(payload.fragment) || (payload.merge !== undefined && payload.merge !== true)) return refuse('invalid-payload');
      break;
    case 'replacePasteFragment':
      if (!validClipboardFragment(payload.fragment) || (payload.plain !== undefined && payload.plain !== true) ||
        (payload.merge !== undefined && payload.merge !== true) || (payload.plain && payload.merge)) return refuse('invalid-payload');
      break;
    case 'insertTableRow':
      if (!oneOf('above', 'below')(payload.side)) return refuse('invalid-payload');
      break;
    case 'insertTableColumn':
      if (!oneOf('left', 'right')(payload.side)) return refuse('invalid-payload');
      break;
    case 'convertTableToText':
      if (!cellSeparator(payload.separator) ||
        (payload.nestedTables !== undefined && !boolean(payload.nestedTables))) return refuse('invalid-payload');
      break;
    case 'convertTextToTable':
      if (!cellSeparator(payload.separator)) return refuse('invalid-payload');
      if (payload.columns !== undefined && !(Number.isInteger(payload.columns) && Number(payload.columns) >= 1 && Number(payload.columns) <= 63)) return refuse('invalid-table-size');
      break;
    case 'splitTableCell':
      if (![payload.rows, payload.columns].every(entry => typeof entry === 'number' && Number.isSafeInteger(entry) && entry >= 1 && entry <= 1000) || Number(payload.rows) * Number(payload.columns) > 10_000) return refuse('invalid-table-size');
      break;
    case 'setTableCellShading':
      if (payload.color !== null && (typeof payload.color !== 'string' || !/^[0-9a-fA-F]{6}$/.test(payload.color))) return refuse('invalid-payload');
      break;
    case 'setTableBorders':
      if (!validBorders(payload.borders)) return refuse('invalid-payload');
      break;
    case 'setTableHeaderRows':
      if (!Number.isSafeInteger(payload.count) || Number(payload.count) < 0) return refuse('invalid-payload');
      break;
    case 'setTableProperties':
      if (!string(payload.op) || !Object.hasOwn(TABLE_PROPERTY_PATCHES, payload.op) || !TABLE_PROPERTY_PATCHES[payload.op]!(payload.patch) ||
        (payload.expectVersion !== undefined && !string(payload.expectVersion))) return refuse('invalid-payload');
      break;
    case 'insertImage':
      if (!object(payload.image) || !json(payload.image) || Object.hasOwn(payload.image, '_kind') || ['widthEmu', 'heightEmu'].some(key => payload.image && object(payload.image) && payload.image[key] !== undefined && !positive(payload.image[key]))) return refuse('invalid-image');
      break;
    case 'insertShape':
      if (!object(payload.shape) || !json(payload.shape)) return refuse('invalid-payload');
      break;
    case 'setShape':
      if (!object(payload.change) || !json(payload.change) || payload.suggesting !== undefined ||
        (payload.id !== undefined && !string(payload.id))) return refuse('invalid-payload');
      break;
    case 'insertEquation':
      if (!string(payload.omml)) return refuse('invalid-payload');
      break;
    case 'insertSectionBreak':
      if (!oneOf('nextPage', 'continuous', 'oddPage', 'evenPage')(payload.type)) return refuse('invalid-payload');
      break;
    case 'setReadOnly':
      if (typeof payload.readOnly !== 'boolean') return refuse('invalid-payload');
      break;
    case 'setRenderEnvironment':
      if (!object(payload.themeColors) || !Object.values(payload.themeColors).every(value =>
        typeof value === 'string' && /^[0-9a-f]{6}$/i.test(value)) || !boolean(payload.showHiddenText) ||
        (payload.showTableGridlines !== undefined && !boolean(payload.showTableGridlines)) ||
        (payload.trackedChangeAppearance !== undefined &&
          !oneOf('default', 'word')(payload.trackedChangeAppearance)) ||
        (payload.reservations !== undefined && !validReservationsPayload(payload.reservations))) return refuse('invalid-payload');
      break;
  }
  return true;
}

function collapsed(range: YrsStoryRange): boolean {
  return range.start.paraId === range.end.paraId && range.start.offset === range.end.offset;
}

/**
 * The range `expected` covers right before a collapsed caret in the caret's paragraph, or null when other text is
 * there. The caret stays the command's selection, so typing over it keeps the stored formatting.
 */
function textRangeBefore(engine: DocxWorkerCommandEngine, range: YrsStoryRange, expected: string): YrsStoryRange | null {
  const end = range.start;
  if (!collapsed(range) || end.offset < expected.length) return null;
  const text = paragraphTextTo(engine, range.story, end.paraId, end.offset);
  if (text === null || text.slice(end.offset - expected.length, end.offset) !== expected) return null;
  const start = { paraId: end.paraId, offset: end.offset - expected.length };
  return commandSelectionRange(engine, { anchor: { story: range.story, ...start }, focus: { story: range.story, ...end } })
    ? { story: range.story, start, end } : null;
}

/** @internal Whether `words` stand at a place, each unit of the line being the letter it shows: a page number in a link is one unit. */
export function holdsWords(engine: DocxWorkerCommandEngine, { story, paraId, offset }: YrsLoc, words: string): boolean {
  const end = offset + words.length;
  return engine.geometryReader.hasStory(story) && paragraphTextTo(engine, story, paraId, end)?.slice(offset, end) === words;
}

/** Where the words found stand now: at the selection's anchor, sticky or not; null when they are not whole there. */
function foundSelection(engine: DocxWorkerCommandEngine, state: DocxWorkerCommandState, { anchor }: DocxCommandSelection, words: string): DocxCommandSelection | null {
  // A restarted worker has issued no positions, so the anchor is read as it is: the words themselves are the check.
  const held = anchor.sticky && engine.resolveStickyPosition({ story: anchor.story, encoded: anchor.sticky });
  const { story, paraId, offset } = held || anchor, at = { story, paraId, offset };
  return holdsWords(engine, at, words) ? mintCommandSelection(engine, state, { anchor: at, focus: { ...at, offset: offset + words.length } }) : null;
}

/** A paragraph's text up to at least `offset`, objects as U+FFFC; null when the paragraph is not in the story. */
function paragraphTextTo(engine: DocxWorkerCommandEngine, story: string, paraId: string, offset: number): string | null {
  // The paragraph alone: a composition step must not read the whole story.
  const index = engine.paragraphUnit(story, paraId);
  if (index < 0) return null;
  let text = '';
  for (const segment of engine.paragraphSegments(story, [index])[0] ?? []) {
    if (text.length >= offset) break;
    text += segment.kind === 'text' ? segment.text : segment.kind === 'pilcrow' ? '\n' : '\uFFFC';
  }
  return text;
}

function sameBytes(left: Uint8Array, right: Uint8Array): boolean {
  return left.length === right.length && left.every((byte, index) => byte === right[index]);
}

interface TypedCharacter {
  position: Uint8Array;
  length: number;
}

const typedCharacters = new WeakMap<DocxTypedText, {
  text: string;
  characters: TypedCharacter[];
  replacedSelection: DocxCommandSelection | undefined;
}>();
const trailingTypedRanges = new WeakMap<PreparedDocxCommand, readonly YrsStoryRange[]>();
const pressedNotes = new WeakMap<PreparedDocxCommand, { story: string; pageIndex: number }>();
/** The last extension of the selection by a key: where the selection was, and `before` when the deletion of that key goes from there. */
const extensions = new WeakMap<DocxWorkerCommandState, { time: number; from: DocxCommandSelection | null; before: DocxCommandSelection | null }>();

function typedTextOf(
  engine: DocxWorkerCommandEngine, range: YrsStoryRange, text: string, caret: Uint8Array | undefined,
  replacedSelection: DocxCommandSelection | undefined
): DocxTypedText | undefined {
  const length = range.end.offset - range.start.offset;
  const inserted = length === text.length ? text : docxInputText(text);
  if (!inserted || !caret || range.start.paraId !== range.end.paraId || length !== inserted.length) return undefined;
  const at = { story: range.story, paraId: range.start.paraId };
  try {
    const characters: TypedCharacter[] = [];
    let offset = range.start.offset;
    for (const character of inserted) {
      const position = engine.encodeStickyPosition({ ...at, offset }).encoded.slice();
      characters.push({ position, length: character.length });
      offset += character.length;
    }
    const last = characters.at(-1)!;
    const typed = {
      story: range.story,
      first: characters[0]!.position.slice(),
      last: last.position.slice(),
      lastLength: last.length,
      caret: caret.slice(),
    };
    typedCharacters.set(typed, { text, characters, replacedSelection });
    return typed;
  } catch {
    return undefined;
  }
}

/** Whether `caret` is the one the typing command that wrote `typed` left. */
function leftBy(typed: DocxTypedText | undefined, caret: DocxCommandPosition): typed is DocxTypedText {
  return !!typed && !!caret.sticky && caret.story === typed.story && sameBytes(caret.sticky, typed.caret);
}

function typedTextRanges(
  engine: DocxWorkerCommandEngine, story: YrsStoryRange['story'], characters: readonly TypedCharacter[], emptyAt?: YrsStoryRange
): { range: YrsStoryRange; trailing: YrsStoryRange[] } | null {
  const ranges: YrsStoryRange[] = [];
  let start: YrsStoryRange['start'] | undefined;
  for (const { position, length } of characters) {
    const at = engine.resolveStickyPosition({ story, encoded: position });
    if (!at || at.story !== story) continue;
    const { paraId, offset } = at;
    start ??= { paraId, offset };
    // A deleted character can resolve at its former location, which now encodes another item's ID.
    if (!sameBytes(engine.encodeStickyPosition(at).encoded, position)) continue;
    const end = { paraId, offset: offset + length };
    const previous = ranges.at(-1);
    if (previous?.end.paraId === paraId && previous.end.offset === offset) previous.end = end;
    else ranges.push({ story, start: { paraId, offset }, end });
  }
  let range = ranges.shift();
  if (!range || !start) return emptyAt ? { range: emptyAt, trailing: [] } : null;
  if (range.start.paraId !== start.paraId || range.start.offset !== start.offset) {
    ranges.unshift(range);
    range = { story, start, end: start };
  }
  if (![range, ...ranges].every(({ start, end }) =>
    commandSelectionRange(engine, { anchor: { story, ...start }, focus: { story, ...end } }))) return null;
  return { range, trailing: ranges.reverse() };
}

function readDeleteCaretParagraph(
  paragraphSegments: DocxWorkerCommandEngine['paragraphSegments'], story: string, at: YrsLoc, index: number
): YrsStorySegment[] {
  if (at.story !== story) throw new Error('Delete caret belongs to a different story');
  if (!Number.isInteger(index) || index < 0 || index > 0xffffffff) throw new RangeError(`Invalid paragraph index ${index}`);
  const [paragraph] = paragraphSegments(story, [index]);
  if (!paragraph?.length) throw new RangeError(`No paragraph at index ${index} in ${story}`);
  return paragraph;
}

function deleteWithinCaretParagraph(
  engine: DocxWorkerCommandEngine, range: YrsStoryRange, at: YrsLoc, length: number, backward: boolean,
  paragraphSegments: DocxWorkerCommandEngine['paragraphSegments']
): YrsStoryRange | null | undefined {
  const index = engine.paragraphUnit?.(range.story, at.paraId);
  if (index === undefined || !Number.isInteger(index) || index < 0 || index > 0xffffffff) return;
  const paragraph = readDeleteCaretParagraph(paragraphSegments, range.story, at, index);
  const pilcrow = paragraph.at(-1);
  if (pilcrow?.kind !== 'pilcrow' || pilcrow.paraId !== at.paraId) return;
  const text = paragraph.map(segment =>
    segment.kind === 'text' ? segment.text : segment.kind === 'pilcrow' ? '\n' : '\uFFFC').join('');
  const offset = at.offset;
  if (text.length !== length + 1 || text[offset] === '\uFFFC' || (backward && text[offset - 1] === '\uFFFC')) return;
  let next = offset;
  if (backward) {
    next -= 1;
    if (next > 0 && /[\uDC00-\uDFFF]/u.test(text[next]!) && /[\uD800-\uDBFF]/u.test(text[next - 1]!)) next -= 1;
  } else {
    next += text.codePointAt(offset)! > 0xffff ? 2 : 1;
  }
  const target = { paraId: at.paraId, offset: next };
  const expanded = { story: range.story, start: backward ? target : range.start, end: backward ? range.end : target };
  return commandSelectionRange(engine, {
    anchor: { story: range.story, ...expanded.start }, focus: { story: range.story, ...expanded.end },
  }) ? expanded : null;
}

function deleteRange(
  engine: DocxWorkerCommandEngine, range: YrsStoryRange, backward: boolean, count: number, skipDeleted: boolean,
  paragraphSegments: DocxWorkerCommandEngine['paragraphSegments']
): YrsStoryRange | null {
  if (!collapsed(range)) return range;
  const spans = engine.geometryReader.paragraphSpans(range.story);
  let index = spans.findIndex(({ paraId }) => paraId === range.start.paraId);
  if (index < 0) return null;
  let offset = range.start.offset;
  const paragraphs = new Map<number, { text: string; deleted: Array<[number, number]> }>();
  const paragraphAt = (index: number) => {
    let paragraph = paragraphs.get(index);
    if (paragraph === undefined) {
      paragraph = { text: '', deleted: [] };
      for (const segment of paragraphSegments(range.story, [index])[0] ?? []) {
        const text = segment.kind === 'text' ? segment.text : segment.kind === 'pilcrow' ? '\n' : '\uFFFC';
        if (skipDeleted && !(segment.kind === 'embed' && segment.embedKind === 'table') && (segment.attributes.del != null ||
          (segment.kind === 'pilcrow' && segment.properties.pPrDel != null))) {
          paragraph.deleted.push([paragraph.text.length, paragraph.text.length + text.length]);
        }
        paragraph.text += text;
      }
      paragraphs.set(index, paragraph);
    }
    return paragraph;
  };
  const tableBoundary = () => tableBoundaryDeleteTarget({
    paragraphSpans: story => story === range.story ? spans : engine.geometryReader.paragraphSpans(story),
    paragraphSegments,
  }, { story: range.story, paraId: spans[index]!.paraId, offset }, backward ? 'backward' : 'forward');
  for (let left = count; left > 0; left -= 1) {
    const text = paragraphAt(index).text;
    const boundary = backward ? offset === 0 || text[offset - 1] === '\uFFFC' :
      offset === spans[index]!.length || text[offset] === '\uFFFC';
    if (boundary && tableBoundary()) break;
    if (backward) {
      if (offset === 0) {
        if (index === 0) break;
        offset = spans[--index]!.length;
      } else {
        const { text } = paragraphAt(index);
        offset -= 1;
        if (offset > 0 && /[\uDC00-\uDFFF]/u.test(text[offset]!) && /[\uD800-\uDBFF]/u.test(text[offset - 1]!)) offset -= 1;
      }
    } else {
      if (skipDeleted) {
        for (;;) {
          const deleted = paragraphAt(index).deleted.find(([start, end]) => start <= offset && offset < end);
          if (!deleted) break;
          offset = deleted[1];
          if (offset > spans[index]!.length) {
            if (index === spans.length - 1) {
              offset = spans[index]!.length;
              break;
            }
            index += 1;
            offset = 0;
          }
        }
        if (tableBoundary()) break;
      }
      if (offset === spans[index]!.length) {
        if (index === spans.length - 1) break;
        index += 1;
        offset = 0;
      } else {
        offset += paragraphAt(index).text.codePointAt(offset)! > 0xffff ? 2 : 1;
      }
    }
  }
  const target = { paraId: spans[index]!.paraId, offset };
  const expanded = {
    story: range.story, start: backward ? target : range.start, end: backward ? range.end : target,
  };
  return commandSelectionRange(engine, {
    anchor: { story: range.story, ...expanded.start }, focus: { story: range.story, ...expanded.end },
  }) ? expanded : null;
}

function projectCommandEditState(
  engine: DocxWorkerCommandEngine,
  state: DocxWorkerCommandState,
  resolved: ReturnType<typeof readCommandSelection> | null,
  toolbar?: YrsSelectionContext
): ReturnType<typeof projectDocxEditState> {
  const editState = projectDocxEditState(engine, state, resolved, toolbar);
  if (!editState.canRedo) cancelledPreeditRedo.delete(state);
  else if (cancelledPreeditRedo.get(state) === 0) editState.canRedo = false;
  return editState;
}

/**
 * `command` with the document versions it names said in this worker's own, which differ from those of a lost one. What that one
 * accepted stood at this very place; what it left unanswered still asks whether the document changed since. Places the lost one gave
 * out are good here too, until a command is left out.
 */
function atOwnVersion(
  engine: DocxWorkerCommandEngine, state: DocxWorkerCommandState, command: DocxCommandEnvelope, context: DocxCommandApplyContext
): DocxCommandEnvelope {
  if (command.replay && object(command.payload) && 'leftOut' in command.payload) state.lost = undefined;
  const { lost } = state;
  const accepted = context.replayPreviouslyApplied === true;
  if (!accepted && !lost) return command;
  const { selection } = (command.payload ?? {}) as { selection?: unknown };
  for (const at of object(selection) ? [selection.anchor, selection.focus] : []) {
    if (object(at) && at.sticky instanceof Uint8Array && typeof at.story === 'string') {
      state.stickyPositions.set(stickyPositionKey(at.story, at.sticky), { story: at.story, encoded: at.sticky.slice() });
    }
  }
  const version = engine.proposalEngine.version();
  if (!accepted) lost!.here ??= version;
  const said = (holder: unknown): unknown => {
    if (!object(holder) || !('expectVersion' in holder) || !(accepted || holder.expectVersion === lost!.version)) return holder;
    return { ...holder, expectVersion: accepted ? version : lost!.here,
      ...(accepted && 'expectPreviewVersion' in holder ? { expectPreviewVersion: state.proposals?.snapshot().previewVersion } : {}) };
  };
  const payload = said(command.payload);
  if (!object(payload)) return command;
  return { ...command, payload: { ...payload, ...('request' in payload ? { request: said(payload.request) } : {}),
    ...('object' in payload ? { object: said(payload.object) } : {}) } } as DocxCommandEnvelope;
}

export function preflightDocxCommand(
  engine: DocxWorkerCommandEngine,
  state: DocxWorkerCommandState,
  command: DocxCommandEnvelope,
  context: DocxCommandApplyContext,
  environment?: DocxCommandHooksEnvironment
): DocxCommandPreflightResult {
  const refuse = (reason: string): DocxCommandPreflightResult => {
    const corrected = state.selection ? readCommandSelection(engine, state) : null;
    return { status: 'refused', reason, selection: corrected?.ok ? corrected.selection : null,
      editState: projectCommandEditState(engine, state, corrected) };
  };
  const readOnly = state.readOnly && !context.replayPreviouslyApplied;
  const error = { reason: 'invalid-payload' };
  if (!validCommandIntent(command, error, environment)) return refuse(error.reason);
  if (commandPolicy(command.kind)?.origin === 'remote') {
    return { status: 'ready', prepared: { command, selection: state.selection, range: null } };
  }
  if (command.kind === 'setRenderEnvironment') {
    if (!environment?.setRenderEnvironment) return refuse('unsupported-command');
    return { status: 'ready', prepared: { command: structuredClone(command), selection: state.selection, range: null } };
  }
  if (command.kind === 'setFontEnvironment') {
    if (!environment?.supportsFontEnvironment) return refuse('unsupported-command');
    return { status: 'ready', prepared: { command: structuredClone(command), selection: state.selection, range: null } };
  }
  if (command.kind === 'setContentControlValue' || command.kind === 'addRepeatingItem' || command.kind === 'removeRepeatingItem') {
    if (readOnly) return refuse('read-only');
    if (command.payload.expectVersion !== engine.proposalEngine.version()) return refuse('stale-version');
    const target = resolveControlHandle(engine, command.payload.handle);
    if (!target) return refuse('stale-control');
    if (target.control.effectiveLock.content || !target.control.effectiveLock.known || target.control.dataBound) return refuse('locked-target');
    return { status: 'ready', prepared: { command: structuredClone(command), selection: state.selection, range: null } };
  }
  if (command.kind === 'openPart' || command.kind === 'ensurePart' || command.kind === 'removePart') {
    if (readOnly && command.kind !== 'openPart') return refuse('read-only');
    if (command.payload.expectVersion !== engine.proposalEngine.version()) return refuse('stale-version');
    const reason = partRefusal(engine, command.payload);
    if (reason) return refuse(reason);
    if (!resolvePart(engine, command.payload)) {
      const added = command.kind === 'ensurePart' ? ensurePartDocument(engine, command.payload, environment?.collaboration) : null;
      const listOnly = environment?.collaboration || !engine.namesSection('final');
      if (!added || listOnly && !partFitsBesideOthers(engine, command.payload)) return refuse('unknown-part');
    }
    return { status: 'ready', prepared: { command: structuredClone(command), selection: state.selection, range: null } };
  }
  if (propertyCommand(command.kind)) {
    if (readOnly) return refuse('read-only');
    if (command.basis.epoch !== context.basis.epoch) return refuse('stale-epoch');
    if (!('expectVersion' in command.payload) || command.payload.expectVersion !== engine.proposalEngine.version()) return refuse('stale-version');
    const reason = propertyCommandTarget(engine, command);
    if (reason) return refuse(reason);
    return { status: 'ready', prepared: { command: structuredClone(command), selection: state.selection, range: null } };
  }
  if (command.kind === 'setSectionMargins' || command.kind === 'setTabStops' || command.kind === 'removeTabStop') {
    if (readOnly) return refuse('read-only');
    if ('suggesting' in command.payload && command.payload.suggesting !== undefined) return refuse('unsupported-suggesting');
    if (command.payload.expectVersion !== engine.proposalEngine.version()) return refuse('stale-version');
    if (command.kind === 'setSectionMargins') {
      if (!engine.sectionProperties([]).sections.some(section => section.section === command.payload.section)) return refuse('unknown-section');
      return { status: 'ready', prepared: { command: structuredClone(command), selection: state.selection, range: null } };
    }
  }
  switch (command.kind) {
    case 'navigate': case 'selectPoint': case 'extendSelection': {
      if (!command.basis || !Number.isSafeInteger(command.basis.epoch) || command.basis.epoch < 0 ||
        !Number.isSafeInteger(command.basis.version) || command.basis.version < 0 ||
        command.basis.epoch !== context.basis.epoch || command.basis.version !== context.basis.version ||
        command.basis.version > context.currentVersion) return refuse('stale-anchor');
      if (command.kind === 'navigate') {
        const base = resolveCommandSelection(engine, state, command, context);
        if (!base.ok) return refuse(base.reason);
      }
      const resolved = resolveDocxSelectionIntent({
        engine, state, command, context, readLayout: environment?.readSelectionLayout,
      });
      const prepared: PreparedDocxCommand = {
        command: structuredClone(command), selection: resolved.selection, range: resolved.range,
        cells: resolved.cells ?? cellsForCaret(engine, resolved.selection.focus.story),
      };
      if (command.kind === 'selectPoint' && resolved.note) pressedNotes.set(prepared, resolved.note);
      return { status: 'ready', prepared };
    }
    case 'selectTableCells': {
      const named = command.payload.cells;
      let at: YrsLoc;
      let headStory: string;
      if (named) {
        if (command.basis.epoch !== context.basis.epoch) return refuse('stale-epoch');
        const first = resolveResidentObject(engine, named.anchor);
        const last = resolveResidentObject(engine, named.head);
        if (first?.kind !== 'cell' || last?.kind !== 'cell') return refuse('stale-object');
        at = { story: first.story, paraId: first.paraId, offset: first.offset };
        headStory = last.story;
      } else {
        const resolved = resolveCommandSelection(engine, state, command, context);
        if (!resolved.ok) return refuse(resolved.reason);
        at = resolved.selection.focus;
        headStory = at.story;
      }
      const focused = resolveLiveCell(engine, at.story);
      const reached = resolveLiveCell(engine, headStory);
      const cells = focused && reached ? tableRangeFor(engine, focused, command.payload.target, reached) : null;
      // A press on one cell whose lines cannot be selected still moves the caret there and drops the cells selected before.
      if (!cells && (!named || named.anchor !== named.head)) return refuse('invalid-cell-target');
      const selection = { anchor: at, focus: at };
      const range = commandSelectionRange(engine, selection);
      if (!range) return refuse('invalid-selection');
      return { status: 'ready', prepared: { command: structuredClone(command), selection, range, cells: cells ?? cellsForCaret(engine, at.story) } };
    }
  }
  if (command.kind === 'refreshPageNumbers') {
    if (readOnly) return refuse('read-only');
    return { status: 'ready', prepared: { command: structuredClone(command), selection: state.selection, range: null } };
  }
  if (command.kind === 'applyEdits') {
    if (readOnly) return refuse('read-only');
    const validation = engine.proposalEngine.validateEdits(commandBatchRequest(command.payload));
    if (!validation.ok) return refuse(validation.failure.code);
    return { status: 'ready', prepared: { command: structuredClone(command), selection: state.selection, range: null } };
  }
  if (command.kind === 'replaceMatches') {
    if (readOnly) return refuse('read-only');
    if (command.payload.expectVersion !== engine.proposalEngine.version()) return refuse('stale-version');
    return { status: 'ready', prepared: { command: structuredClone(command), selection: state.selection, range: null } };
  }
  if (command.kind === 'moveEmbed') {
    if (readOnly) return refuse('read-only');
    if (command.basis.epoch !== context.basis.epoch) return refuse('stale-epoch');
    if (command.payload.expectVersion !== engine.proposalEngine.version()) return refuse('stale-version');
    if (command.payload.suggesting !== undefined) return refuse('unsupported-suggesting');
    const target = resolveResidentObject(engine, command.payload.handle);
    if (!target) return refuse('stale-object');
    if (target.kind !== 'image') return refuse('unsupported-object');
    const paragraph = engine.geometryReader.paragraphSpans(target.story).findIndex(span => span.paraId === target.paraId);
    let offset = 0;
    const segment = engine.paragraphSegments(target.story, [paragraph])[0]?.find(part => {
      const start = offset;
      offset += part.kind === 'text' ? part.text.length : 1;
      return start === target.offset;
    });
    if (segment?.kind !== 'embed' || segment.embedKind !== 'image' || isAnchoredImagePayload(segment.payload)) return refuse('unsupported-object');
    if (segment.attributes.del != null) return refuse('locked-target');
    const layout = environment?.readSelectionLayout();
    const pointer = command.payload.drop;
    const page = layout?.frame.pages[pointer.page.pageIndex];
    if (!layout || !page || pointer.layoutRevision !== layout.layoutRevision ||
      String(page.pageId) !== pointer.page.pageId) return refuse('stale-anchor');
    const pointed = preflightDocxCommand(engine, state, {
      ...command, kind: 'selectPoint', payload: { ...command.payload.drop, clickCount: 1,
        modifiers: { shift: false, alt: false, ctrl: false, meta: false } },
    }, context, environment);
    if (pointed.status !== 'ready') return pointed;
    const drop = pointed.prepared.selection?.focus;
    if (!drop) return refuse('invalid-selection');
    const root = (story: string) => story !== 'body' && !story.startsWith('body:') ? story.split(':').slice(0, 2).join(':') : 'body';
    if (root(target.story) !== root(drop.story)) return refuse('unsupported-object');
    for (const at of [target, drop]) {
      const checked = engine.proposalEngine.validateEdits({ expectVersion: command.payload.expectVersion,
        steps: [{ op: 'deleteText', target: { kind: 'range', story: at.story, view: 'accepted',
          start: { paraId: at.paraId, offset: 0 }, end: { paraId: at.paraId, offset: 0 } } }], history: 'none' });
      if (!checked.ok && ['locked-target', 'tracked-revision-conflict'].includes(checked.failure.code)) return refuse(checked.failure.code);
    }
    return { status: 'ready', prepared: { command: structuredClone(command), selection: pointed.prepared.selection, range: pointed.prepared.range } };
  }
  if (command.kind === 'resizeObject' || command.kind === 'moveObject') {
    if (readOnly) return refuse('read-only');
    if (command.basis.epoch !== context.basis.epoch) return refuse('stale-epoch');
    if (command.payload.expectVersion !== engine.proposalEngine.version()) return refuse('stale-version');
    const target = resolveResidentObject(engine, command.payload.handle);
    if (!target) return refuse('stale-object');
    const cellResize = command.kind === 'resizeObject' && ('widthTwips' in command.payload || 'columnEdge' in command.payload || 'rowDeltaTwips' in command.payload);
    if (target.kind === 'cell' && cellResize) {
      if (!target.cell) return refuse('stale-object');
    } else if (target.kind !== 'image' || cellResize) return refuse('unsupported-object');
    return { status: 'ready', prepared: { command: structuredClone(command), selection: state.selection, range: null } };
  }
  if (command.kind === 'undo' || command.kind === 'redo') {
    if (readOnly) return refuse('read-only');
    if (command.basis.epoch !== context.basis.epoch) return refuse('stale-epoch');
    return { status: 'ready', prepared: { command: structuredClone(command), selection: state.selection, range: null } };
  }
  if (Object.hasOwn(reviewCommandKeys, command.kind)) {
    if (readOnly && !grantedHostProposal(command as ReviewCommand)) return refuse('read-only');
    const reason = preflightReviewCommand(engine, state, command as ReviewCommand);
    if (reason) return refuse(reason);
    return { status: 'ready', prepared: { command: structuredClone(command), selection: state.selection, range: null } };
  }
  if (command.kind === 'setReadOnly') {
    if (!command.basis || !Number.isSafeInteger(command.basis.epoch) || command.basis.epoch < 0 ||
      command.basis.epoch !== context.basis.epoch || command.basis.version !== context.basis.version ||
      !Number.isSafeInteger(command.basis.version) || command.basis.version < 0 ||
      command.basis.version > context.currentVersion) return refuse('stale-anchor');
    if (command.expectVersion && command.basis.version !== context.currentVersion) return refuse('stale-version');
    return { status: 'ready', prepared: { command: structuredClone(command), selection: state.selection, range: null } };
  }
  if (command.kind === 'setShape' && command.payload.id !== undefined) {
    if (readOnly) return refuse('read-only');
    if (command.basis.epoch !== context.basis.epoch) return refuse('stale-epoch');
    return { status: 'ready', prepared: { command: structuredClone(command), selection: state.selection, range: null } };
  }
  let objectSelection: DocxCommandSelection | undefined;
  if (command.kind === 'select' && command.payload.object !== undefined) {
    // Select a picture by its issued handle: the handle's sticky position finds the embed, and a stale version is refused.
    const picked = command.payload.object as unknown;
    if (command.payload.selection !== undefined || !fields(picked, { handle: string, expectVersion: string }) || !object(picked) ||
      !string(picked.handle) || !string(picked.expectVersion)) return refuse('invalid-payload');
    if (picked.expectVersion !== engine.proposalEngine.version()) return refuse('stale-version');
    const target = resolveResidentObject(engine, picked.handle);
    if (!target || target.kind !== 'image') return refuse('stale-object');
    const at = { story: target.story, paraId: target.paraId, offset: target.offset };
    objectSelection = { anchor: at, focus: { ...at, offset: at.offset + 1 } };
  }
  if (command.kind === 'select' && command.payload.found !== undefined) {
    const { selection, found } = command.payload;
    if (!object(found) || !string(found.text) || !found.text || !string(found.version) || !object(selection) || ![selection.anchor, selection.focus].every(place) ||
      selection.anchor.story !== selection.focus.story || selection.anchor.paraId !== selection.focus.paraId || !selection.anchor.sticky || selection.focus.sticky ||
      selection.focus.offset - selection.anchor.offset !== found.text.length) return refuse('invalid-payload');
    const now = found.version === engine.proposalEngine.version() ? { ...selection, anchor: { ...selection.anchor, sticky: undefined } }
      : foundSelection(engine, state, selection, found.text);
    const caret = state.selection?.focus;
    if (!now && (!caret || (command.replay && !context.replayPreviouslyApplied))) return refuse('stale-anchor');
    objectSelection = now ?? { anchor: caret!, focus: caret! };
  }
  if ((command.kind === 'select' || command.kind === 'formatRange') && command.payload.selection === undefined && !objectSelection) return refuse('invalid-selection');
  if (isTableCommandKind(command.kind)) {
    if (readOnly) return refuse('read-only');
    if (command.kind === 'setTableProperties' && command.payload.expectVersion !== undefined &&
      command.payload.expectVersion !== engine.proposalEngine.version()) return refuse('stale-version');
    const tableResolved = resolveCommandSelection(engine, state, command, context);
    if (!tableResolved.ok) return refuse(tableResolved.reason);
    const tabled = preflightTableCommand(engine, command as TableCommandIntent, tableResolved.selection);
    if ('reason' in tabled) return refuse(tabled.reason);
    if (engine.contentLocked(tabled.target.table.story)) return refuse('locked-target');
    if (tabled.target.fittedColumns === null) return refuse('layout-pending');
    return { status: 'ready', prepared: {
      command: structuredClone(command), selection: tableResolved.selection, range: tableResolved.range, table: tabled.target,
    } };
  }
  const singleCaretDelete = (command.kind === 'deleteBackward' ||
    (command.kind === 'deleteForward' && command.payload.suggesting === undefined)) && (command.payload.count ?? 1) === 1;
  let caretLength: number | undefined;
  let resolved = resolveCommandSelection(engine, state,
    objectSelection ? { ...command, payload: { selection: objectSelection } } as DocxCommandEnvelope : command, context,
    singleCaretDelete ? length => { caretLength = length; } : undefined);
  if (!resolved.ok) return refuse(resolved.reason);
  const extension = command.inputTime !== undefined && extensions.get(state)?.time === command.inputTime ? extensions.get(state) : undefined;
  if ((command.kind === 'deleteBackward' || command.kind === 'deleteForward') && extension?.before) {
    resolved = readCommandSelection(engine, state, extension.before);
    if (!resolved.ok) return refuse(resolved.reason);
  }
  if (command.kind === 'navigateCell') {
    const cellNavigation = resolveCellNavigation(engine, resolved.selection, command.payload, readOnly);
    if (cellNavigation === 'read-only') return refuse('read-only');
    if (!cellNavigation) return refuse('invalid-cell-target');
    return { status: 'ready', prepared: {
      command: structuredClone(command), selection: resolved.selection, range: resolved.range, cellNavigation,
    } };
  }
  if (command.kind === 'select') {
    return { status: 'ready', prepared: {
      command: structuredClone(objectSelection ? { ...command, payload: { selection: objectSelection } } : command), selection: resolved.selection, range: resolved.range,
      cells: cellsForCaret(engine, resolved.selection.focus.story),
    } };
  }
  if (readOnly) return refuse('read-only');
  const formatting = PARAGRAPH_FORMATTING.has(command.kind) || INLINE_FORMATTING.has(command.kind);
  if (!formatting && engine.contentLocked(resolved.range.story)) return refuse('locked-target');
  if (command.kind === 'replacePasteFragment' && state.lastPaste?.only !== undefined && state.lastPaste.only !== command.payload.suggesting?.name &&
    state.lastPaste.version === engine.proposalEngine.version()) return refuse('locked-target');
  if (breakRefusedWhileSuggesting(command.kind, 'suggesting' in command.payload && command.payload.suggesting !== undefined)) return refuse('unsupported-suggesting');
  if (!context.replayPreviouslyApplied && resolved.range.story === 'body' &&
    (command.kind === 'paragraphBreak' || command.kind === 'insertPageBreak' || (command.kind === 'pasteFragment' && command.payload.fragment.paragraphs.length > 1))) {
    const { story, start, end } = resolved.range;
    const spans = engine.geometryReader.paragraphSpans(story);
    const segmentsOf = (paraId: string) => {
      const index = spans.findIndex((span) => span.paraId === paraId);
      return index < 0 ? [] : engine.paragraphSegments(story, [index])[0] ?? [];
    };
    const segments = segmentsOf(end.paraId);
    // A selection from an earlier line joins what is left of both, and the section's end stays.
    const joined = start.paraId !== end.paraId;
    const from = joined ? 0 : start.offset;
    const suggested = command.payload.suggesting !== undefined;
    const splits = command.kind !== 'insertPageBreak' || start.offset > leadingBlockCount(joined ? segmentsOf(start.paraId) : segments);
    const kept = command.kind === 'paragraphBreak' && !joined && start.offset === end.offset && fieldsInChangesSessions.has(engine) && splitsInFront(segments, end.offset);
    if (splits && !kept && !(joined && suggested) && splitMovesSectionEnd(segments, from, end.offset, suggested,
      command.kind === 'pasteFragment' && clipboardFragmentHasPictures(command.payload.fragment)) && holdsUnlistedParagraphs(engine.paragraphIdentities())) return refuse('unsupported-section-end');
  }
  if (command.kind === 'convertTextToTable') {
    if (command.payload.suggesting !== undefined) return refuse('unsupported-suggesting');
    if (collapsed(resolved.range)) return refuse('text-selection-required');
    if (!holdsWholeParagraphs(engine, resolved.range)) return refuse('partial-paragraph');
  }
  const cellDelete = command.kind === 'deleteBackward' || command.kind === 'deleteForward';
  const paragraphs = PARAGRAPH_FORMATTING.has(command.kind);
  let cellRanges = (paragraphs || INLINE_FORMATTING.has(command.kind) ||
    (cellDelete && rootOf(resolved.selection.focus.story) === 'body' &&
      !extension)) && collapsed(resolved.range)
    ? selectedCellRanges(engine, resolved.selection.focus, paragraphs) : null;
  // Headers, footers and notes show no selected cells in such a table.
  if (cellRanges !== null && paragraphs && rootOf(resolved.selection.focus.story) !== 'body' &&
    selectedTableHasGridBefore(engine, resolved.selection.focus.story)) cellRanges = null;
  let keepsLocked: true | undefined;
  const chosen = cellRanges ?? [resolved.range];
  // A cell whose story is missing refuses every write, so it must not stop the command after the first one.
  const stories = new Set(paragraphs ? engine.geometryReader.storyIds() : []);
  const reached = chosen.filter(({ story }) => stories.has(story)).map(({ story, ...range }) => ({ story, ...engine.paragraphParts({ story, ...range }) }));
  if (reached.some(({ locked }) => locked)) keepsLocked = true;
  if (PARAGRAPH_BY_PARAGRAPH.has(command.kind) && reached.some(({ story, parts }) => parts.length !== 1 || parts[0]!.story !== story)) {
    cellRanges = reached.flatMap(({ parts }) => parts);
    if (cellRanges.length === 0) return refuse('locked-target');
  } else if (formatting && chosen.some(({ story }) => engine.contentLocked(story))) {
    // Letters take a format where there are any, a paragraph does without.
    cellRanges = chosen.flatMap((range) => engine.openParts(range)).filter((part) => paragraphs || !collapsed(part));
    if (cellRanges.length === 0) return refuse('locked-target');
    keepsLocked = true;
  }
  if (paragraphs && cellRanges !== null) {
    if (!cellRanges.some(({ story }) => story === resolved.range.story) && !engine.contentLocked(resolved.range.story)) cellRanges.push(resolved.range);
    const writable = cellRanges.filter(({ story }) => stories.has(story));
    cellRanges = writable.length > 0 ? writable : [resolved.range];
  }
  if (cellDelete && cellRanges !== null) {
    // Each cell is a deletion of its own, so all of them are asked before the first one.
    const author = command.payload.suggesting?.name;
    if (cellRanges.some(({ story }) => storyHoldsUndeletableControl(engine, story, author))) return refuse('locked-target');
    return { status: 'ready', prepared: {
      command: structuredClone(command), selection: resolved.selection, range: resolved.range, cellRanges,
    } };
  }
  if (INLINE_FORMATTING.has(command.kind) &&
    'suggesting' in command.payload && command.payload.suggesting !== undefined &&
    (cellRanges ?? [resolved.range]).some(range => formattingRangeContainsContainer(engine, range, cellRanges !== null))) return refuse('unsupported-suggesting');
  if (command.kind === 'insertPageBreak' || command.kind === 'insertSectionBreak') {
    if (resolved.range.story !== 'body') return refuse('invalid-selection');
    const index = engine.geometryReader.paragraphSpans('body').findIndex(span => span.paraId === resolved.range.start.paraId);
    const leading = leadingBlockCount(engine.paragraphSegments('body', [index])[0] ?? []);
    if (resolved.range.start.offset < leading) return refuse('invalid-selection');
    if (command.kind === 'insertSectionBreak') {
      const properties = residentSectionPropertiesAt(engine, { story: 'body', ...resolved.range.start });
      if (!properties) return refuse('invalid-selection');
      return { status: 'ready', prepared: { command: structuredClone(command), selection: resolved.selection, range: resolved.range,
        sectionBreakProperties: properties } };
    }
  }
  if (command.kind === 'insertFootnote' || command.kind === 'deleteFootnote') {
    if (command.payload.suggesting !== undefined) return refuse('unsupported-suggesting');
    const { story, end } = resolved.range;
    const footnote = command.kind === 'deleteFootnote' ? footnoteAt(engine, { story, ...end }) : null;
    if (command.kind === 'insertFootnote' ? rootOf(story) !== 'body' : !footnote) {
      return refuse(command.kind === 'insertFootnote' ? 'unsupported-story' : 'invalid-selection');
    }
    if (!footnote && hasUnreadFootnotes(engine.partDocument())) return refuse('unsupported-command');
    const { story: changed, paraId } = footnote?.reference ?? { story, ...end };
    // The start of the paragraph: an offset here also counts deleted text, which the accepted view does not have.
    const start = { paraId, offset: 0 };
    const checked = engine.proposalEngine.validateEdits({ expectVersion: engine.proposalEngine.version(),
      steps: [{ op: 'deleteText', target: { kind: 'range', story: changed, view: 'accepted', start, end: start } }], history: 'none' });
    if (!checked.ok && checked.failure.code === 'locked-target') return refuse('locked-target');
  }
  if (command.kind === 'toggleList' && !ensuresLists(engine)) return refuse('unsupported-command');
  if (command.kind === 'toggleList' || command.kind === 'changeIndent') return { status: 'ready', prepared: {
    command: structuredClone(command), selection: resolved.selection, range: resolved.range, ...(cellRanges ? { cellRanges } : {}),
    ...(keepsLocked ? { keepsLocked } : {}),
    ...(command.kind === 'changeIndent'
      ? { paragraphChanges: (cellRanges ?? [resolved.range]).flatMap(range => planResidentListChanges(engine, range, command.payload)) } : {}),
  } };
  let range = resolved.range;
  if ((command.kind === 'insertText' || command.kind === 'replaceSelection' || command.kind === 'lineBreak') && state.storedMarks &&
    (typeof state.storedMarks.clear !== 'boolean' || !validDelta(state.storedMarks.delta))) return refuse('invalid-stored-marks');
  let typedOver: DocxTypedText | undefined;
  let trailing: YrsStoryRange[] = [];
  if (command.kind === 'insertText' && command.payload.replaceBefore !== undefined) {
    const run = collapsed(range) && leftBy(state.typed, resolved.selection.focus) ? state.typed : undefined;
    if (run) {
      const saved = typedCharacters.get(run);
      if (!saved || saved.text !== command.payload.replaceBefore) return refuse('replaced-text-mismatch');
      const text = docxInputText(command.payload.text);
      if (text || run.undoes === undefined || run.undoes !== command.inputTime) {
        const owned = typedTextRanges(engine, run.story, saved.characters, text ? undefined : range);
        if (!owned) return refuse('replaced-text-mismatch');
        ({ range, trailing } = owned);
      }
      typedOver = run;
    } else {
      const replaced = textRangeBefore(engine, range, command.payload.replaceBefore);
      if (!replaced) return refuse('replaced-text-mismatch');
      range = replaced;
    }
  }
  if (command.kind === 'deleteBackward' || command.kind === 'deleteForward') {
    // A colleague took out everything that was chosen: what stands next to it was not.
    const count = (command.payload.count ?? 1) - (resolved.emptied && !cellRanges ? 1 : 0);
    if (!count) return { status: 'ready', prepared: { command: structuredClone(command), selection: resolved.selection, range, emptied: true } };
    const story = range.story;
    const segments = new Map<number, YrsStorySegment[]>();
    const paragraphSegments: DocxWorkerCommandEngine['paragraphSegments'] = (readStory, indices) => {
      if (readStory !== story) return engine.paragraphSegments(readStory, indices);
      return indices.map(index => {
        let paragraph = segments.get(index);
        if (paragraph === undefined) {
          paragraph = engine.paragraphSegments(story, [index])[0] ?? [];
          segments.set(index, paragraph);
        }
        return paragraph;
      });
    };
    if (caretLength !== undefined) {
      const fast = deleteWithinCaretParagraph(engine, range, { story, ...range.start }, caretLength,
        command.kind === 'deleteBackward', paragraphSegments);
      if (fast === null) return refuse('unsupported-delete-target');
      if (fast) return { status: 'ready', prepared: { command: structuredClone(command), selection: resolved.selection, range: fast } };
    }
    if (collapsed(range)) {
      const target = tableBoundaryDeleteTarget({
        paragraphSpans: story => engine.geometryReader.paragraphSpans(story),
        paragraphSegments,
      }, { story: range.story, ...range.start }, command.kind === 'deleteBackward' ? 'backward' : 'forward');
      if (target) return { status: 'ready', prepared: {
        command: structuredClone(command), selection: { anchor: target, focus: target },
        range: {
          story: target.story, start: { paraId: target.paraId, offset: target.offset },
          end: { paraId: target.paraId, offset: target.offset },
        },
      } };
    }
    const expanded = deleteRange(engine, range, command.kind === 'deleteBackward', count,
      command.kind === 'deleteForward' && command.payload.suggesting !== undefined, paragraphSegments);
    if (!expanded) return refuse('unsupported-delete-target');
    range = expanded;
  }
  const prepared: PreparedDocxCommand = {
    command: structuredClone(command), selection: resolved.selection, range,
    ...(typedOver ? { typedOver } : {}), ...(cellRanges ? { cellRanges } : {}), ...(keepsLocked ? { keepsLocked } : {}),
  };
  if (trailing.length) trailingTypedRanges.set(prepared, trailing);
  return { status: 'ready', prepared };
}

function sameSelection(left: DocxCommandSelection | null, right: DocxCommandSelection): boolean {
  return !!left && (['anchor', 'focus'] as const).every((key) => left[key].story === right[key].story &&
    left[key].paraId === right[key].paraId && left[key].offset === right[key].offset);
}

const CELL_RESET_KINDS = new Set(['insertText', 'replaceSelection', 'deleteBackward', 'deleteForward', 'paragraphBreak', 'lineBreak', 'insertImage', 'insertEquation', 'insertShape', 'pasteFragment']);
const STAYS_AT_THE_CARET = new Set([...INLINE_FORMATTING, ...PARAGRAPH_FORMATTING, ...CELL_RESET_KINDS, 'insertPageBreak', 'insertSectionBreak', 'insertTableRow',
  'insertTableColumn', 'autoFitTable', 'setTableCellShading', 'setTableBorders', 'setTableHeaderRows', 'setTableProperties']);

/** Commands that change a picture, a shape or a control that they name: the caret has no part in them. */
const CHANGES_A_THING = new Set(['moveEmbed', 'moveObject', 'resizeObject', 'setObjectProperties', 'setShape', 'setContentControlValue', 'addRepeatingItem', 'removeRepeatingItem']);

/** Whether a command of this `kind` is given at the caret, and leaves it there or right behind what it puts in. */
export function staysAtCaret(kind: string): boolean {
  return STAYS_AT_THE_CARET.has(kind);
}

function resetCellSelectionForEdit(engine: DocxWorkerCommandEngine, state: DocxWorkerCommandState, kind: string): void {
  if (state.selection && CELL_RESET_KINDS.has(kind)) writeCellSelection(engine, cellsForCaret(engine, state.selection.focus.story));
}

function writeCellSelection(engine: DocxWorkerCommandEngine, cells: PreparedDocxCommand['cells']): void {
  try {
    if (cells) engine.setCellSelection(cells);
    else engine.clearCellSelection();
  } catch (error) {
    if (isEngineTrap(error)) throw error;
  }
}

function pastLeadingBlocks(engine: DocxWorkerCommandEngine, at: YrsLoc): YrsLoc | null {
  if (!engine.geometryReader.hasStory(at.story)) return null;
  const spans = engine.geometryReader.paragraphSpans(at.story);
  const index = spans.findIndex(span => span.paraId === at.paraId);
  if (index < 0) return null;
  const leading = leadingBlockCount(engine.paragraphSegments(at.story, [index])[0] ?? []);
  return { ...at, offset: Math.min(spans[index]!.length, Math.max(leading, at.offset)) };
}

/** Whether `range` leaves out nothing its paragraphs show. One that ends where a paragraph starts holds nothing of that paragraph. */
function holdsWholeParagraphs(engine: DocxWorkerCommandEngine, { story, start, end }: YrsStoryRange): boolean {
  const spans = engine.geometryReader.paragraphSpans(story);
  const [first, last] = [start, end].map(({ paraId }) => spans.findIndex((span) => span.paraId === paraId)) as [number, number];
  if (first < 0 || last < 0) return false;
  if (start.offset > leadingBlockCount(engine.paragraphSegments(story, [first])[0] ?? [])) return false;
  if ((end.offset === 0 && last > first) || end.offset >= spans[last]!.length) return true;
  let at = 0;
  return (engine.paragraphSegments(story, [last])[0] ?? []).every((segment) => {
    at += segment.kind === 'text' ? segment.text.length : 1;
    // A field whose result is text of the paragraph shows nothing itself.
    return at <= end.offset || segment.kind === 'pilcrow' ||
      (segment.kind === 'embed' && segment.embedKind === 'field' && segment.payload.resultProjection !== undefined);
  });
}

/** `held` comes after an update of other peers: whether the selection covered something before it. */
export function repairCommandSelection(engine: DocxWorkerCommandEngine, state: DocxWorkerCommandState, held?: boolean): boolean {
  const cells = readCellSelection(engine);
  const preferred = engine.clearCellSelection();
  const projections = new Map<string, YrsPositionProjection | null>();
  const projection = (story: string) => {
    const root = story === 'body' || story.startsWith('body:') ? 'body' : story.split(':').slice(0, 2).join(':');
    if (!projections.has(root)) projections.set(root, createYrsPositionProjection(engine.geometryReader, root));
    return projections.get(root);
  };
  const safe = (at: YrsLoc): YrsLoc | null => {
    const clamped = pastLeadingBlocks(engine, at);
    return clamped && projection(at.story)?.positionForLoc(at) != null ? clamped : null;
  };
  const resolved = state.selection ? readCommandSelection(engine, state) : null;
  const collapsed = resolved?.ok && sameSelection({ anchor: resolved.selection.anchor, focus: resolved.selection.anchor }, resolved.selection);
  let selected = resolved?.ok && [resolved.selection.anchor, resolved.selection.focus].every(at => {
    const valid = safe(at);
    return valid && (!collapsed || valid.offset === at.offset);
  }) ? resolved.selection : null;
  if (!selected) {
    const focus = state.selection?.focus;
    const stories: string[] = [];
    for (let story = focus?.story; story; story = story.includes(':') ? story.slice(0, story.lastIndexOf(':')) : undefined) stories.push(story);
    if (!stories.includes('body')) stories.push('body');
    for (const story of stories) {
      if (!engine.geometryReader.hasStory(story)) continue;
      let at = preferred?.story === story ? safe(preferred) : focus?.story === story ? safe(focus) : null;
      for (const paragraph of at ? [] : engine.geometryReader.paragraphSpans(story)) {
        at = safe({ story, paraId: paragraph.paraId, offset: 0 });
        if (at) break;
      }
      if (at) { selected = { anchor: at, focus: at }; break; }
    }
  }
  if (!selected) return false;
  const changed = !sameSelection(state.selection, selected);
  // Nothing is left of it, or its table cell went.
  const emptied = held !== undefined && (resolved?.ok ? !!resolved.emptied : held);
  if (emptied) selected = { anchor: selected.focus, focus: selected.focus };
  engine.setSelection(selected.anchor, selected.focus);
  state.selection = mintCommandSelection(engine, state, selected, emptied ? { emptied, seq: state.seq ?? 0 }
    : resolved?.ok && selected === resolved.selection ? resolved.kept : undefined);
  const tables = projection(selected.focus.story)?.allTables() ?? [];
  for (const table of tables) {
    const cell = table.cells.find(cell => cell.story === selected!.focus.story);
    if (!cell) continue;
    const at = { story: table.story, tableIndex: table.tableIndex, row: cell.row, column: cell.gridColumn };
    const head = cells?.head;
    const keep = head?.story === at.story && head.tableIndex === at.tableIndex && head.row === at.row && head.column === at.column;
    engine.setCellSelection(keep ? cells! : { anchor: at, head: at });
    break;
  }
  if (changed) state.storedMarks = null;
  if (state.activePart && !engine.geometryReader.hasStory(state.activePart.story)) state.activePart = null;
  return true;
}

function paragraphAttrs(attrs: YrsParagraphAttrs): YrsParagraphAttrs {
  if (typeof attrs.hangingIndent !== 'boolean') return attrs;
  const { hangingIndent, ...rest } = attrs;
  return { ...rest, other: { hangingIndent, ...attrs.other } };
}

function markDelta(mark: YrsRunMark, context: NonNullable<ReturnType<typeof projectDocxEditState>['toolbar']>): YrsInlineFormatDelta {
  switch (mark.type) {
    case 'bold': case 'italic': case 'underline': return { [mark.type]: context[mark.type] !== true };
    case 'superscript': return { other: { superscript: context.superscript !== true, ...(context.superscript !== true ? { subscript: false } : {}) } };
    case 'subscript': return { other: { subscript: context.subscript !== true, ...(context.subscript !== true ? { superscript: false } : {}) } };
    case 'fontSize': return { fontSize: mark.value };
    case 'fontFamily': return { fontFamily: { ascii: mark.value, hAnsi: mark.value } };
    case 'color': return { color: { rgb: mark.value } };
  }
}

const DISCRETE_COMMANDS = new Set(['setTabStops', 'removeTabStop', 'toggleList', 'changeIndent', 'insertImage', 'insertEquation', 'insertShape', 'setShape', 'moveEmbed', 'insertTable', 'convertTextToTable',
  'pasteFragment', 'replacePasteFragment', 'insertPageBreak', 'insertSectionBreak', 'lineBreak', 'ensurePart', 'removePart']);

/** `own` with the change that turns `before` into `after`, so that the other stops of `own` stay. */
function withTabStopChange(own: TabStops, before: TabStops, after: TabStops): TabStops {
  const added = after.filter(tab => !before.some(old =>
    old.position === tab.position && old.alignment === tab.alignment && (old.leader ?? 'none') === (tab.leader ?? 'none')));
  const removed = before.filter(old => !after.some(tab => tab.position === old.position));
  const changed = new Set([...added, ...removed].map(({ position }) => position));
  return [...own.filter(({ position }) => !changed.has(position)), ...added].sort((a, b) => a.position - b.position);
}

function isDiscreteCommand(kind: string): boolean {
  return DISCRETE_COMMANDS.has(kind) || isTableCommandKind(kind);
}

const UNTIMED_DISCRETE_SPAN = [0, 0] as const;

export function applyDocxCommand(
  engine: DocxWorkerCommandEngine,
  state: DocxWorkerCommandState,
  prepared: PreparedDocxCommand,
  context: DocxCommandApplyContext,
  environment?: DocxCommandHooksEnvironment
): DocxCommandApplyResult {
  const { inputTime, lastInputTime } = prepared.command;
  const version = engine.proposalEngine.version();
  const typed = state.typed;
  const span = inputTime !== undefined ? [inputTime, lastInputTime ?? inputTime] as const
    : isDiscreteCommand(prepared.command.kind) ? UNTIMED_DISCRETE_SPAN : null;
  const { command: { kind }, selection: taken } = prepared, { selection, storedMarks } = state;
  const spans = taken && !collapsed({ story: taken.focus.story, start: taken.anchor, end: taken.focus });
  const places = kind === 'insertShape' || kind === 'insertEquation';
  const cells = spans || places || isTableCommandKind(kind) ? readCellSelection(engine) : undefined;
  try {
    if (!span) return applyPreparedDocxCommand(engine, state, prepared, context, environment);
    engine.setUndoInputTime(span);
    try {
      return applyPreparedDocxCommand(engine, state, prepared, context, environment, true);
    } finally {
      engine.setUndoInputTime(null);
    }
  } catch (error) {
    // The engine refuses an operation on an unavailable table or in a locked control, a write into a
    // table cell that has no story and a shape or equation it cannot take, before it writes anything; no command
    // writes before its first table operation (TABLE-COMMANDS.md).
    const reason = isTableUnavailableRefusal(error) ? 'table-unavailable' : engine.proposalEngine.version() !== version ? null
      : isLockedContentRefusal(error) ? 'locked-target' : shapeRefusal(error) ?? equationRefusal(error) ?? (isCellHasNoStoryRefusal(error) ? 'unsupported' : tableConversionRefusal(error));
    if (!reason) throw error;
    if (places || reason === 'locked-target') {
      // The engine refuses after the selection of the command was taken; the one before it comes back.
      Object.assign(state, { selection, storedMarks, typed });
      const kept = selection ? readCommandSelection(engine, state) : null;
      if (kept?.ok) engine.setSelection(kept.selection.anchor, kept.selection.focus);
      if (cells !== undefined) writeCellSelection(engine, cells);
    }
    const corrected = state.selection ? readCommandSelection(engine, state) : null;
    return { status: 'refused', reason, selection: corrected?.ok ? corrected.selection : null,
      editState: projectCommandEditState(engine, state, corrected) };
  } finally {
    // Any other local edit ends the typed text, so no later step types over it or undoes past that edit.
    if (state.typed === typed && engine.proposalEngine.version() !== version) state.typed = undefined;
  }
}

function applyPreparedDocxCommand(
  engine: DocxWorkerCommandEngine,
  state: DocxWorkerCommandState,
  prepared: PreparedDocxCommand,
  _context: DocxCommandApplyContext,
  environment?: DocxCommandHooksEnvironment,
  inputPinned = false
): DocxCommandApplyResult {
  const { command, range, selection } = prepared;
  const emptyText = (command.kind === 'insertText' || command.kind === 'replaceSelection') && !docxInputText(command.payload.text);
  // Emptying text that replaced a selection as its own undo step undoes that step, which gives the selection back and
  // leaves collaborators' edits.
  const undoesTyped = command.kind === 'insertText' && emptyText && prepared.typedOver?.undoes !== undefined &&
    prepared.typedOver.undoes === command.inputTime;
  const result = (status: 'applied' | 'noop', toolbar?: YrsSelectionContext): DocxCommandApplyResult => {
    if (state.activePart && state.selection && state.selection.focus.story !== state.activePart.story &&
      !state.selection.focus.story.startsWith(`${state.activePart.story}:`)) state.activePart = null;
    const read = () => state.selection ? readCommandSelection(engine, state) : null;
    let corrected = read();
    if (status === 'applied' && corrected?.ok && corrected.kept?.since !== undefined) {
      // What is gone of it by now was taken out here.
      corrected.kept.choice.own = collapsed(corrected.range);
      corrected = read();
      // Others are shown its two positions.
      if (corrected?.ok && corrected.cut) {
        state.selection = mintCommandSelection(engine, state, corrected.selection, corrected.kept);
        corrected = read();
      }
    }
    return { status, selection: corrected?.ok ? corrected.selection : null, editState: projectCommandEditState(engine, state, corrected, toolbar) };
  };
  if (command.kind === 'setRenderEnvironment') {
    const { reservations, ...rest } = command.payload;
    const current = reservations?.version === engine.proposalEngine.version();
    environment!.setRenderEnvironment!(reservations
      ? { ...rest, reservations: current
        ? resolveReservations(engine.geometryReader, reservations, engine.proposalEngine.version(),
          environment?.getLayoutReservations?.() ?? null)
        : retainReservationOwners(reservations, environment?.getLayoutReservations?.() ?? null) }
      : rest, reservations ? (current ? { version: reservations.version, key: reservations.key ?? null } : null) : undefined);
    return result('noop');
  }
  if (command.kind === 'refreshPageNumbers') {
    engine.beginUndoCapture();
    engine.addUndoBoundary();
    let refreshed: ReturnType<DocxWorkerCommandEngine['refreshPageNumbers']>;
    try {
      refreshed = engine.refreshPageNumbers();
    } finally {
      engine.addUndoBoundary();
    }
    const projected = result(refreshed.ok && refreshed.changed ? 'applied' : 'noop');
    // A refused status would cancel the text typed behind this command.
    projected.editState!.pageNumbers = { seq: command.seq, result: refreshed };
    return projected;
  }
  if (command.kind === 'applyEdits') {
    const applied = applyCommandBatch(engine, state, command.payload);
    const projected = result(applied.ok && applied.applied ? 'applied' : 'noop');
    projected.editState!.batch = { seq: command.seq, result: applied };
    return applied.ok ? projected : { ...projected, status: 'refused', reason: applied.failure.code };
  }
  if (command.kind === 'setFontEnvironment') return result('noop');
  if (command.kind === 'setContentControlValue' || command.kind === 'addRepeatingItem' || command.kind === 'removeRepeatingItem') {
    const target = resolveControlHandle(engine, command.payload.handle);
    if (!target) return { ...result('noop'), status: 'refused', reason: 'stale-control' };
    const before = engine.proposalEngine.version();
    engine.beginUndoCapture();
    engine.addUndoBoundary();
    try {
      if (command.kind === 'setContentControlValue') engine.setControlValue(target.at, command.payload.value);
      else {
        engine.repeatControlAt(target.at, command.kind === 'removeRepeatingItem');
        if (state.selection && !engine.geometryReader.hasStory(state.selection.focus.story)) {
          const story = target.at.story.startsWith('body') ? 'body' : target.at.story.split(':').slice(0, 2).join(':');
          const paragraph = engine.geometryReader.paragraphSpans(story)[0];
          if (!paragraph) throw new Error('Control removal has no caret target');
          const at = { story, paraId: paragraph.paraId, offset: 0 };
          engine.setSelection(at, at);
          state.selection = mintCommandSelection(engine, state, { anchor: at, focus: at });
          state.storedMarks = null;
        }
      }
    } catch (error) {
      if (isEngineTrap(error) || engine.proposalEngine.version() !== before) throw error;
      return { ...result('noop'), status: 'refused', reason: typeof error === 'string' ? error : error instanceof Error ? error.message : 'invalid-control-value' };
    } finally { engine.addUndoBoundary(); }
    return result(engine.proposalEngine.version() !== before ? 'applied' : 'noop');
  }
  if (command.kind === 'openPart' || command.kind === 'ensurePart' || command.kind === 'removePart') {
    let target = resolvePart(engine, command.payload);
    let changed = false;
    const choose = (story: string) => {
      const paragraph = engine.geometryReader.paragraphSpans(story)[0];
      if (!paragraph) throw new Error('Part has no caret target');
      const at = { story, paraId: paragraph.paraId, offset: 0 };
      engine.setSelection(at, at);
      state.selection = mintCommandSelection(engine, state, { anchor: at, focus: at });
      state.storedMarks = null;
    };
    if (command.kind !== 'openPart') { engine.beginUndoCapture(); engine.addUndoBoundary(); }
    if (command.kind === 'ensurePart' && !target) {
      changed = engine.setPartDocument(ensurePartDocument(engine, command.payload, environment?.collaboration)!);
      target = resolvePart(engine, command.payload);
    }
    if (command.kind === 'removePart') {
      const document = removePartDocument(engine, command.payload);
      if (!document || !target) return { ...result('noop'), status: 'refused', reason: 'unsupported-part' };
      choose('body');
      state.activePart = null;
      changed = engine.setPartDocument(document, [target.story]);
    } else {
      if (!target) {
        // Nothing of the new part stays, not even for redo.
        engine.addUndoBoundary();
        if (changed && engine.undo()) cancelledPreeditRedo.set(state, 0);
        return { ...result('noop'), status: 'refused', reason: 'unsupported-part' };
      }
      choose(target.story);
      state.activePart = target;
      selectResidentPartPage(engine, target.story, target.page);
    }
    if (command.kind !== 'openPart') engine.addUndoBoundary();
    return result(changed ? 'applied' : 'noop');
  }
  if (propertyCommand(command.kind)) return result(applyPropertyCommand(engine, command).status as 'applied' | 'noop');
  if (command.kind === 'setShape') {
    const { id, change } = command.payload;
    const target = id === undefined ? selectedShape(selection?.anchor, selection?.focus) : { id };
    if (environment?.collaboration && engine.shapeProperties(target).id !== null) {
      throw new Error('invalid shape: one that came with the file can be changed in a document you edit alone');
    }
    const before = engine.proposalEngine.version();
    engine.beginUndoCapture();
    engine.addUndoBoundary();
    engine.setShape(target, change);
    engine.addUndoBoundary();
    return result(engine.proposalEngine.version() === before ? 'noop' : 'applied');
  }
  if (command.kind === 'setSectionMargins') {
    engine.beginUndoCapture();
    engine.addUndoBoundary();
    const changed = engine.setSectionMargins(command.payload.section, command.payload.margins);
    engine.addUndoBoundary();
    return result(changed ? 'applied' : 'noop');
  }
  if (command.kind === 'moveEmbed') {
    const at = resolveResidentObject(engine, command.payload.handle);
    if (!at || !selection) return { ...result('noop'), status: 'refused', reason: 'stale-object' };
    const before = engine.proposalEngine.version();
    engine.beginUndoCapture();
    engine.addUndoBoundary();
    const receipt = engine.moveEmbed(at, selection.focus);
    engine.addUndoBoundary();
    if (!receipt.range) throw new Error('Move receipt lacks range');
    const anchor = { story: receipt.range.story, ...receipt.range.start };
    const focus = { story: receipt.range.story, ...receipt.range.end };
    engine.setSelection(anchor, focus);
    state.selection = mintCommandSelection(engine, state, { anchor, focus });
    state.storedMarks = null;
    writeCellSelection(engine, cellsForCaret(engine, anchor.story));
    return result(engine.proposalEngine.version() === before ? 'noop' : 'applied');
  }
  if (command.kind === 'resizeObject' || command.kind === 'moveObject') {
    const at = resolveResidentObject(engine, command.payload.handle);
    if (!at) return { ...result('noop'), status: 'refused', reason: 'stale-object' };
    const version = engine.proposalEngine.version();
    if (command.kind === 'resizeObject' && 'widthTwips' in command.payload) {
      if (!at.cell) return { ...result('noop'), status: 'refused', reason: 'stale-object' };
      engine.addUndoBoundary();
      engine.setColumnWidth(at.cell, command.payload.widthTwips);
      engine.addUndoBoundary();
      return result(engine.proposalEngine.version() === version ? 'noop' : 'applied');
    }
    if (command.kind === 'resizeObject' && 'rowDeltaTwips' in command.payload) {
      if (!at.cell) return { ...result('noop'), status: 'refused', reason: 'stale-object' };
      const payload = engine.tablePayload(at.cell.story, at.cell.tableIndex) as { rows?: Array<{ trPr?: { height?: unknown } }> } | null;
      const stored = payload?.rows?.[at.cell.row]?.trPr?.height;
      const base = Math.max(command.payload.paintedRowTwips, positive(stored) ? stored as number : 0);
      const height = Math.max(MIN_ROW_TWIPS, base + command.payload.rowDeltaTwips);
      if (command.payload.rowDeltaTwips === 0 || height === stored) return result('noop');
      engine.addUndoBoundary();
      engine.setRowHeight(at.cell, height, 'atLeast');
      engine.addUndoBoundary();
      return result(engine.proposalEngine.version() === version ? 'noop' : 'applied');
    }
    if (command.kind === 'resizeObject' && 'columnEdge' in command.payload) {
      if (!at.cell) return { ...result('noop'), status: 'refused', reason: 'stale-object' };
      const payload = engine.tablePayload(at.cell.story, at.cell.tableIndex) as { grid?: unknown } | null;
      const grid = Array.isArray(payload?.grid) ? payload.grid : [];
      const edge = command.payload.columnEdge;
      if (edge > grid.length || !grid.every(positive)) return { ...result('noop'), status: 'refused', reason: 'unsupported-object' };
      const left = grid[edge - 1] as number;
      const right = grid[edge] as number | undefined;
      const delta = Math.round(Math.min(Math.max(command.payload.deltaTwips, Math.min(0, MIN_COLUMN_TWIPS - left)),
        right === undefined ? Infinity : Math.max(0, right - MIN_COLUMN_TWIPS)));
      if (delta === 0) return result('noop');
      engine.addUndoBoundary();
      engine.setColumnWidth({ ...at.cell, column: edge - 1 }, left + delta);
      if (right !== undefined) engine.setColumnWidth({ ...at.cell, column: edge }, right - delta);
      const table = { story: at.cell.story, tableIndex: at.cell.tableIndex };
      const total = (grid as number[]).reduce((sum, width) => sum + width, 0) + delta;
      engine.setTableProperties(table, right === undefined
        ? { tableLayout: 'fixed', width: Math.round(total), widthType: 'dxa' } : { tableLayout: 'fixed' });
      engine.addUndoBoundary();
      return result(engine.proposalEngine.version() === version ? 'noop' : 'applied');
    }
    const paragraph = engine.geometryReader.paragraphSpans(at.story).findIndex(span => span.paraId === at.paraId);
    let offset = 0;
    const segment = engine.paragraphSegments(at.story, [paragraph])[0]!.find(part => {
      const start = offset;
      offset += part.kind === 'text' ? part.text.length : 1;
      return start === at.offset;
    });
    if (segment?.kind !== 'embed') return { ...result('noop'), status: 'refused', reason: 'stale-object' };
    const size = command.kind === 'resizeObject' && 'widthEmu' in command.payload ? command.payload : null;
    const widthEmu = size ? size.widthEmu : Number(segment.payload.width ?? 100) * 9525;
    const heightEmu = size ? size.heightEmu : Number(segment.payload.height ?? 100) * 9525;
    const position = segment.payload.position as Record<string, unknown> | null | undefined;
    const move = command.kind === 'moveObject' ? command.payload : size;
    const offsets = move?.hOffsetEmu !== undefined ? {
      horizontal: { relativeTo: 'page', posOffset: move.hOffsetEmu },
      vertical: { relativeTo: 'page', posOffset: move.vOffsetEmu },
    } : null;
    const placement = !offsets ? {}
      : isAnchoredImagePayload(segment.payload) ? { position: { ...position, ...offsets } }
      : { wrapType: 'square', displayMode: 'float', cssFloat: 'none', position: { ...position, behindDoc: false, ...offsets } };
    engine.addUndoBoundary();
    engine.setImageGeometryAt(at, { widthEmu, heightEmu, other: { width: widthEmu / 9525, height: heightEmu / 9525, ...placement } });
    engine.addUndoBoundary();
    return result(engine.proposalEngine.version() === version ? 'noop' : 'applied');
  }
  if (command.kind === 'replaceMatches') {
    if (!command.payload.targets.length) return result('noop');
    engine.beginUndoCapture();
    const author = command.payload.suggesting;
    const applied = engine.proposalEngine.replacePlaces({
      expectVersion: command.payload.expectVersion, text: command.payload.text,
      targets: command.payload.targets.map(({ story, start, end, view }) => ({ story, start, end, view })),
      ...(author ? { suggest: { author: author.name, date: author.date } } : {}),
    });
    if (!applied.ok) return { ...result('noop'), status: 'refused', reason: applied.failure.code };
    if (applied.applied) state.storedMarks = null;
    const projected = result(applied.applied ? 'applied' : 'noop');
    projected.editState!.replaced = { seq: command.seq, places: applied.replaced };
    return projected;
  }
  if (command.kind === 'undo' || command.kind === 'redo' || undoesTyped) {
    const remaining = cancelledPreeditRedo.get(state);
    if (command.kind === 'redo' && remaining === 0) return result('noop');
    const beforeHead = engine.selection()?.head ?? null;
    const tables = beforeHead ? liveTableAncestors(engine, beforeHead.story) : [];
    const nearby = tables.map((table) => nearTable(engine, table)).filter((at): at is YrsLoc => !!at);
    const note = state.activePart?.kind === 'footnote' ? footnoteAt(engine, { story: state.activePart.story, paraId: '', offset: 0 })?.reference ?? null : null;
    engine.addUndoBoundary();
    const changed = command.kind === 'redo' ? engine.redo() : engine.undo();
    if (!changed) return result('noop');
    if (undoesTyped) cancelledPreeditRedo.set(state, 0);
    else if (remaining !== undefined) cancelledPreeditRedo.set(state, command.kind === 'redo' ? remaining - 1 : remaining + 1);
    state.storedMarks = null;
    if (state.activePart && !engine.geometryReader.hasStory(state.activePart.story)) {
      const paragraph = engine.geometryReader.paragraphSpans('body')[0];
      if (paragraph) {
        const at = note && commandSelectionRange(engine, { anchor: note, focus: note }) ? note : { story: 'body', paraId: paragraph.paraId, offset: 0 };
        engine.setSelection(at, at);
        state.selection = mintCommandSelection(engine, state, { anchor: at, focus: at });
      }
      state.activePart = null;
    }
    const original = undoesTyped && prepared.typedOver ? typedCharacters.get(prepared.typedOver)?.replacedSelection : undefined;
    const restored = original ? readCommandSelection(engine, state, original) : null;
    const resolved = restored?.ok ? restored : state.selection ? readCommandSelection(engine, state) : null;
    const story = state.selection?.focus.story;
    const native = !story || engine.geometryReader.hasStory(story) ? engine.selection() : null;
    const selected = resolved?.ok ? resolved.selection : native && commandSelectionRange(engine, { anchor: native.anchor, focus: native.head })
      ? { anchor: native.anchor, focus: native.head } : null;
    const root = story && story !== 'body' && !story.startsWith('body:') ? story.split(':').slice(0, 2).join(':') : 'body';
    const fallbackStory = engine.geometryReader.hasStory(root) ? root : 'body';
    const near = nearby.map((at) => pastLeadingBlocks(engine, at)).find((at) => !!at) ?? null;
    const first = selected ? null : engine.geometryReader.paragraphSpans(fallbackStory)[0];
    const at = first ? { story: fallbackStory, paraId: first.paraId, offset: 0 } : null;
    const repaired = selected ?? (near ? { anchor: near, focus: near } : null) ?? (at ? { anchor: at, focus: at } : null);
    state.selection = repaired ? mintCommandSelection(engine, state, repaired) : null;
    if (state.selection) {
      engine.setSelection(state.selection.anchor, state.selection.focus);
      if (tables.length) syncCellSelectionWithCaret(engine, state.selection.focus.story);
    }
    return result('applied');
  }
  if (Object.hasOwn(reviewCommandKeys, command.kind)) {
    const applied = applyReviewCommand(engine, state, command as ReviewCommand);
    if (applied.status === 'refused') return { ...result('noop'), ...applied };
    repairCommandSelection(engine, state);
    state.storedMarks = null;
    const projected = result(applied.status);
    if (applied.comment) projected.editState!.comment = { seq: command.seq, ...applied.comment };
    if (applied.commentChange) projected.editState!.commentChange = { seq: command.seq, ...applied.commentChange };
    return projected;
  }
  if (command.kind === 'setReadOnly') {
    state.readOnly = command.payload.readOnly;
    return result('noop');
  }
  if (!range || !selection) throw new Error('Prepared command lacks selection');
  state.typed = undefined;
  const prior = state.selection ? readCommandSelection(engine, state) : null;
  const priorSelection = prior?.ok ? prior.selection : null;
  const publish = (selected: DocxCommandSelection, force = false) => {
    // Where the selection was set can read like `selected` and be another place by now.
    if (force || !sameSelection(state.selection, selected) || !sameSelection(priorSelection, selected)) {
      engine.setSelection(selected.anchor, selected.focus);
      state.selection = mintCommandSelection(engine, state, selected);
    }
  };
  if (command.kind === 'navigateCell') {
    if (!prepared.cellNavigation) throw new Error('Prepared command lacks cell navigation');
    const selected = applyCellNavigation(engine, prepared.cellNavigation, command.payload);
    state.storedMarks = null;
    publish(selected, true);
    return result(prepared.cellNavigation.insertRow ? 'applied' : 'noop');
  }
  if (command.kind === 'select' || command.kind === 'navigate' || command.kind === 'selectPoint' ||
    command.kind === 'extendSelection' || command.kind === 'selectTableCells') {
    if (!sameSelection(priorSelection, selection)) state.storedMarks = null;
    if (prepared.cells !== undefined) writeCellSelection(engine, prepared.cells);
    if (command.kind === 'navigate' && command.payload.extend && command.inputTime !== undefined) {
      // Control+Backspace extends by a word and deletes that at once, so a step back over a table was never seen selected, and
      // where a colleague took out what was selected the word beside it is not meant.
      const from = priorSelection?.focus;
      const first = from && command.payload.unit === 'word' && command.payload.direction === 'backward' && from.paraId !== selection.focus.paraId
        ? pastLeadingBlocks(engine, { ...from, offset: 0 })?.offset : 0;
      const over = first && (from!.offset >= first || (prior?.ok && collapsed(prior.range)));
      extensions.set(state, { time: command.inputTime, from: priorSelection, before: over || (prior?.ok && prior.emptied) ? priorSelection : null });
    } else extensions.delete(state);
    publish(selection, true);
    const note = pressedNotes.get(prepared);
    if (note) {
      const [kind, id] = note.story.split(':');
      state.activePart = { kind: kind === 'fn' ? 'footnote' : 'endnote', noteId: Number(id), section: 'final', page: note.pageIndex, story: note.story };
    }
    return result('noop');
  }
  if (prepared.cellRanges?.length === 0) {
    publish(selection);
    resetCellSelectionForEdit(engine, state, command.kind);
    return result('noop');
  }
  if (state.storedMarks && ((prepared.cellRanges && !PARAGRAPH_FORMATTING.has(command.kind)) || state.storedMarks.story !== selection.focus.story ||
    state.storedMarks.paraId !== selection.focus.paraId || !sameSelection(priorSelection, selection) ||
    selection.anchor.paraId !== selection.focus.paraId || selection.anchor.offset !== selection.focus.offset)) state.storedMarks = null;
  publish(selection);
  if (!prepared.cellRanges && collapsed(range) && INLINE_FORMATTING.has(command.kind)) {
    const current = state.storedMarks;
    const toolbar = command.kind === 'toggleMark' || command.kind === 'toggleStrike' ? engine.selectionContext(range) : undefined;
    const delta = command.kind === 'toggleStrike' ? { strike: withStoredMarks(toolbar!, current).strike !== true } : command.kind === 'toggleMark' ? markDelta(command.payload.mark, withStoredMarks(toolbar!, current)) :
      command.kind === 'formatRange' || command.kind === 'formatSelection' ? command.payload.delta : {};
    state.storedMarks = {
      story: range.story, paraId: range.start.paraId,
      clear: command.kind === 'clearFormatting' || (current?.clear ?? false),
      delta: command.kind === 'clearFormatting' ? {} : {
        ...current?.delta, ...delta,
        ...(current?.delta.other || delta.other ? { other: { ...current?.delta.other, ...delta.other } } : {}),
      },
    };
    return result('noop', toolbar);
  }
  resetCellSelectionForEdit(engine, state, command.kind);
  const trailing = trailingTypedRanges.get(prepared);
  if (emptyText && collapsed(range) && !trailing) return result('noop');
  if ((command.kind === 'deleteBackward' || command.kind === 'deleteForward') && collapsed(range) && !prepared.cellRanges) return result('noop');
  if ((command.kind === 'formatRange' || command.kind === 'formatSelection') && Object.keys(command.payload.delta).length === 0) return result('noop');
  if (command.kind === 'setParagraphAttrs' && Object.keys(command.payload.attrs).length === 0) return result('noop');
  const version = engine.proposalEngine.version();
  engine.beginUndoCapture();
  const ownStep = command.kind === 'replaceSelection' && command.payload.text !== '' && !collapsed(range);
  const cut = command.kind === 'replaceSelection' && command.payload.cut === true;
  const discrete = isDiscreteCommand(command.kind) || cut ||
    ((command.kind === 'deleteBackward' || command.kind === 'deleteForward') && prepared.cellRanges !== undefined);
  if (discrete || ownStep) engine.addUndoBoundary();
  const caret = (at: YrsLoc) => publish({ anchor: at, focus: at }, true);
  const caretInFirstCell = ({ table, createdStoryIds: [story] }: YrsTableReceipt) => {
    const paragraph = story ? engine.paragraphs(story)[0] : undefined;
    if (!story || !paragraph) throw new Error('Table receipt lacks cell');
    const cell = { ...table, row: 0, column: 0 };
    engine.setCellSelection({ anchor: cell, head: cell });
    caret({ story, paraId: paragraph.paraId, offset: 0 });
  };
  let replacePasteRefused: 'nothing-to-undo' | 'paste-changed' | null = null, pastedBy: string | undefined;
  let pastedOver: YrsStoryRange | null = null;
  let receipts: YrsFormatReceipt[] = [];
  let pastedMarks: DocxStoredMarks | null = null;
  const ranges = prepared.cellRanges ?? [range];
  switch (command.kind) {
    case 'setTabStops': {
      const { tabs } = command.payload;
      if (tabs && (prepared.cellRanges || range.start.paraId !== range.end.paraId)) {
        const { focus } = selection;
        const [shown] = paragraphTabStops(engine, [{ story: focus.story, start: focus, end: focus }]);
        for (const { at, tabs: own, stored } of paragraphTabStops(engine, ranges)) {
          const next = withTabStopChange(own, shown!.tabs, tabs);
          if (JSON.stringify(next) !== JSON.stringify(own)) engine.setParagraphAttrs(at, { tabs: next.map((tab) => stored[own.indexOf(tab)] ?? tab) });
        }
      } else for (const target of ranges) engine.setParagraphAttrs(target, { tabs });
      break;
    }
    case 'removeTabStop':
      for (const { at, tabs } of planTabStopRemoval(engine, ranges, command.payload.positionTwips)) engine.setParagraphAttrs(at, { tabs });
      break;
    case 'insertText': case 'replaceSelection': {
      // A composition step that empties the composition removes what it typed (one paragraph).
      const removal = command.kind === 'insertText' && command.payload.replaceBefore !== undefined && emptyText;
      for (const target of trailing ?? []) engine.deleteRange(target, command.payload.suggesting);
      if (removal && collapsed(range)) {
        caret({ story: range.story, ...range.start });
        break;
      }
      const stored = state.storedMarks;
      const replacedSelection = ownStep && command.inputTime !== undefined ? state.selection ?? undefined
        : prepared.typedOver && typedCharacters.get(prepared.typedOver)?.replacedSelection;
      // Text typed with cursor formatting goes in already formatted, as one edit, where the
      // engine can; otherwise it is typed and then formatted.
      const marked = stored && !stored.clear && !emptyText && !command.payload.suggesting &&
        Object.keys(stored.delta).length && engine.typeWithCaretMarks
        ? engine.typeWithCaretMarks(range, command.payload.text, stored.delta) : null;
      const receipt = marked ?? (collapsed(range)
        ? engine.insertText({ story: range.story, ...range.start }, command.payload.text, command.payload.suggesting)
        : removal ? engine.deleteRange(range, command.payload.suggesting)
        : engine.replaceRange(range, command.payload.text, command.payload.suggesting));
      if (!receipt.range) throw new Error('Text receipt lacks range');
      if (!marked && stored && command.payload.text && !collapsed(receipt.range)) {
        if (stored.clear) engine.clearFormatting(receipt.range);
        if (Object.keys(stored.delta).length) engine.formatRange(receipt.range, stored.delta);
      }
      caret({ story: receipt.range.story, ...receipt.range.end });
      state.typed = typedTextOf(engine, receipt.range, command.payload.text, state.selection?.focus.sticky, replacedSelection);
      const undoes = ownStep ? command.inputTime : prepared.typedOver?.undoes;
      if (state.typed && undoes !== undefined && undoes === command.inputTime) state.typed.undoes = undoes;
      break;
    }
    case 'deleteBackward': case 'deleteForward': {
      if (prepared.cellRanges) {
        let caretReceipt: ReturnType<typeof engine.deleteRange> | undefined;
        for (const target of prepared.cellRanges) {
          const receipt = engine.deleteRange(target, command.payload.suggesting);
          if (!receipt.range) throw new Error('Delete receipt lacks range');
          if (target.story === selection.focus.story || selection.focus.story.startsWith(`${target.story}:`)) caretReceipt = receipt;
        }
        if (caretReceipt?.range) caret({ story: caretReceipt.range.story, ...caretReceipt.range.start });
        break;
      }
      const receipt = engine.deleteRange(range, command.payload.suggesting);
      if (!receipt.range) throw new Error('Delete receipt lacks range');
      if (state.storedMarks?.story === range.story && state.storedMarks.paraId === range.start.paraId)
        state.storedMarks = { ...state.storedMarks, paraId: receipt.range.start.paraId };
      if (state.storedMarks && (state.storedMarks.story !== receipt.range.story ||
        state.storedMarks.paraId !== receipt.range.start.paraId)) state.storedMarks = null;
      const advance = command.kind === 'deleteForward' && command.payload.suggesting !== undefined &&
        selection.anchor.story === selection.focus.story && selection.anchor.paraId === selection.focus.paraId &&
        selection.anchor.offset === selection.focus.offset;
      caret({ story: receipt.range.story, ...(advance ? receipt.range.end : receipt.range.start) });
      break;
    }
    case 'lineBreak': {
      let at = { story: range.story, ...range.start };
      if (!collapsed(range)) {
        const removed = engine.deleteRange(range, command.payload.suggesting);
        if (!removed.range) throw new Error('Delete receipt lacks range');
        at = { story: removed.range.story, ...removed.range.start };
      }
      const receipt = engine.insertLineBreak(at, command.payload.suggesting);
      if (!receipt.range) throw new Error('Line break receipt lacks range');
      const stored = state.storedMarks;
      if (stored) {
        if (stored.clear) engine.clearFormatting(receipt.range);
        if (Object.keys(stored.delta).length) engine.formatRange(receipt.range, stored.delta);
      }
      caret({ story: receipt.range.story, ...receipt.range.end });
      break;
    }
    case 'paragraphBreak': {
      let at = { story: range.story, ...range.start };
      if (!collapsed(range)) {
        const receipt = engine.deleteRange(range, command.payload.suggesting);
        if (!receipt.range) throw new Error('Delete receipt lacks range');
        at = { story: receipt.range.story, ...receipt.range.start };
      }
      const nextStyle = engine.nextParagraphStyle(at);
      const receipt = engine.splitParagraph(at, command.payload.suggesting);
      const second = { story: at.story, paraId: receipt.secondParaId, offset: 0 };
      if (nextStyle) {
        engine.applyParagraphStyle({ story: at.story, start: second, end: second }, nextStyle);
        state.storedMarks = null;
      } else if (state.storedMarks) state.storedMarks = { ...state.storedMarks, story: at.story, paraId: receipt.secondParaId };
      caret(second);
      break;
    }
    case 'toggleList':
      // The button shows the list of the caret's paragraph, so that one has a say in taking the list off.
      if (ensuresLists(engine)) applyListToggle(engine, prepared.cellRanges?.some(({ story }) => story === range.story) ? [...ranges, range] : ranges, command.payload.kind, command.payload.suggesting);
      break;
    case 'changeIndent':
      for (const change of prepared.paragraphChanges ?? []) engine.setParagraphAttrs(change.range, change.attrs, command.payload.suggesting);
      break;
    case 'insertShape': {
      const receipt = engine.insertShape(range, command.payload.shape, command.payload.suggesting);
      if (!receipt.range) throw new Error('Shape receipt lacks range');
      state.storedMarks = null;
      caret({ story: receipt.range.story, ...receipt.range.end });
      break;
    }
    case 'insertEquation': {
      const receipt = engine.insertEquation(range, command.payload.omml, command.payload.suggesting);
      if (!receipt.range) throw new Error('Equation receipt lacks range');
      state.storedMarks = null;
      caret({ story: receipt.range.story, ...receipt.range.end });
      break;
    }
    case 'insertFootnote': case 'deleteFootnote': {
      const at = { story: range.story, ...range.end };
      const footnote = command.kind === 'deleteFootnote' ? footnoteAt(engine, at)! : null;
      if (footnote && hasOwnMark(engine, footnote.id)) return { ...result('noop'), status: 'refused', reason: 'unsupported-object' };
      state.storedMarks = null;
      engine.beginUndoCapture();
      engine.addUndoBoundary();
      if (!footnote) {
        const added = insertFootnote(engine, pastLeadingBlocks(engine, at) ?? at, environment?.collaboration === true);
        caret(added.caret);
        state.activePart = added.target;
      } else {
        const { reference } = footnote;
        const { story, ...start } = reference;
        engine.deleteRange({ story, start, end: { ...start, offset: start.offset + 1 } });
        caret(reference);
      }
      engine.addUndoBoundary();
      break;
    }
    case 'insertImage': case 'insertTable': case 'insertPageBreak': case 'insertSectionBreak': {
      let at = { story: range.story, ...range.start };
      if (!collapsed(range)) {
        const removed = engine.deleteRange(range, command.payload.suggesting);
        if (!removed.range) throw new Error('Delete receipt lacks range');
        at = { story: removed.range.story, ...removed.range.start };
      }
      state.storedMarks = null;
      if (command.kind === 'insertImage') {
        const receipt = engine.insertImage(at, command.payload.image, command.payload.suggesting);
        if (!receipt.range) throw new Error('Image receipt lacks range');
        caret({ story: receipt.range.story, ...receipt.range.end });
      } else if (command.kind === 'insertTable') {
        caretInFirstCell(engine.insertTable(at, command.payload.rows, command.payload.columns, command.payload.suggesting));
      } else {
        if (command.kind === 'insertPageBreak') {
          const target = engine.insertPageBreak(at);
          caret({ ...target, offset: target.offset + 1 });
        } else {
          const properties = collapsed(range) ? prepared.sectionBreakProperties : residentSectionPropertiesAt(engine, at);
          if (!properties) throw new Error('Prepared command lacks section properties');
          caret(engine.splitSection(at, properties, command.payload.type));
        }
      }
      break;
    }
    case 'convertTextToTable': {
      const { start, end, story } = range;
      const spans = engine.geometryReader.paragraphSpans(story);
      const at = spans.findIndex((span) => span.paraId === end.paraId);
      // A selection that ends where a paragraph starts holds nothing of that paragraph.
      const last = spans[end.offset === 0 && end.paraId !== start.paraId ? at - 1 : at];
      if (!last) throw new Error('Selection lacks its last paragraph');
      const { separator, columns } = command.payload;
      const receipt = engine.textToTable(story, start.paraId, last.paraId, separator, columns);
      state.storedMarks = null;
      caretInFirstCell(receipt);
      break;
    }
    case 'autoFitTable':
    case 'insertTableRow': case 'insertTableColumn': case 'deleteTableRow': case 'deleteTableColumn':
    case 'deleteTable': case 'convertTableToText': case 'mergeTableCells': case 'splitTableCell': case 'setTableCellShading': case 'setTableBorders': case 'setTableProperties':
    case 'setTableHeaderRows': {
      if (!prepared.table) throw new Error('Prepared command lacks table target');
      const focus = selection.focus;
      applyTableCommand(engine, state, prepared.command as TableCommandIntent, prepared.table,
        { story: focus.story, paraId: focus.paraId, offset: focus.offset },
        { caret, repair: () => repairCommandSelection(engine, state) });
      break;
    }
    case 'toggleStrike':
      receipts = prepared.cellRanges ? toggleAcross(engine, ranges, 'strike', command.payload.suggesting)
        : [engine.formatRange(range, { strike: engine.selectionContext(range).strike !== true }, command.payload.suggesting)];
      break;
    case 'pasteFragment': {
      pastedMarks = state.storedMarks ? structuredClone(state.storedMarks) : null;
      state.storedMarks = null;
      pastedOver = structuredClone(range);
      const author = command.payload.suggesting?.name;
      if (author !== undefined && !collapsed(range) && someSegmentIn(engine, range, (segment) => holdsUndeletableControl(engine, segment))) pastedBy = author;
      caret(applyClipboardFragment(engine, range, command.payload.fragment, command.payload.suggesting, command.payload.merge === true));
      break;
    }
    case 'replacePasteFragment': {
      state.storedMarks = null;
      const last = state.lastPaste;
      if (!last || last.version !== version) { replacePasteRefused = 'paste-changed'; break; }
      if (!engine.undo()) { replacePasteRefused = 'nothing-to-undo'; break; }
      const { story, start, end } = last.range;
      if (!commandSelectionRange(engine, { anchor: { story, ...start }, focus: { story, ...end } })) {
        engine.redo();
        replacePasteRefused = 'paste-changed';
        break;
      }
      pastedOver = structuredClone(last.range);
      pastedBy = last.only;
      pastedMarks = last.storedMarks;
      const after = applyClipboardFragment(engine, last.range, command.payload.fragment, command.payload.suggesting, command.payload.merge === true);
      caret(after);
      if (command.payload.plain && pastedMarks && (after.paraId !== start.paraId || after.offset !== start.offset)) {
        const typed = { story, start, end: { paraId: after.paraId, offset: after.offset } };
        if (pastedMarks.clear) engine.clearFormatting(typed);
        if (Object.keys(pastedMarks.delta).length) engine.formatRange(typed, pastedMarks.delta);
      }
      break;
    }
    case 'toggleMark': {
      const { mark, suggesting } = command.payload;
      if (!prepared.cellRanges || mark.type === 'fontFamily' || mark.type === 'fontSize' || mark.type === 'color') {
        receipts = ranges.map(target => engine.toggleMark(target, mark, suggesting));
      } else receipts = toggleAcross(engine, ranges, mark.type, suggesting);
      break;
    }
    case 'formatSelection': case 'formatRange':
      receipts = ranges.map(target => engine.formatRange(target, command.payload.delta, command.payload.suggesting));
      break;
    case 'clearFormatting': receipts = ranges.map(target => engine.clearFormatting(target, command.payload.suggesting)); break;
    case 'setParagraphAttrs':
      for (const target of ranges) engine.setParagraphAttrs(target, paragraphAttrs(command.payload.attrs), command.payload.suggesting);
      break;
    case 'applyParagraphStyle':
      for (const target of ranges) engine.applyParagraphStyle(target, command.payload.styleId, command.payload.suggesting);
      break;
  }
  resetCellSelectionForEdit(engine, state, command.kind);
  if (discrete) engine.addUndoBoundary();
  if (pastedOver) {
    state.lastPaste = inputPinned ? { range: pastedOver, version: engine.proposalEngine.version(), storedMarks: pastedMarks, ...(pastedBy === undefined ? {} : { only: pastedBy }) } : null;
  }
  if (replacePasteRefused) {
    state.lastPaste = null;
    return { ...result('noop'), status: 'refused', reason: replacePasteRefused };
  }
  const keepsLocked = prepared.keepsLocked || receipts.some(({ keptUnchanged }) => keptUnchanged.locked);
  return { ...result(engine.proposalEngine.version() === version ? 'noop' : 'applied'), ...(keepsLocked ? { reason: 'locked-target' } : {}) };
}

/** Marks the Word ids of the paragraphs as saved, as a save does. */
function publishParagraphIds(engine: DocxWorkerCommandEngine): void {
  const { paragraphs } = engine.paragraphIdentities();
  engine.recordSavedParagraphIds(paragraphs.flatMap(({ session, persisted }) => session && persisted ? [[session.paraId, persisted.paraId] as const] : []));
}

export const createResidentDocxCommandHooks: DocxCommandHooksFactory = (engine, init, environment) => {
  const recovery = init.recoveryState;
  const native = engine.selection();
  const first = !native && init.selection === undefined && engine.geometryReader.hasStory('body')
    ? engine.geometryReader.paragraphSpans('body')[0] : undefined;
  const fallback = first ? { story: 'body', paraId: first.paraId, offset: 0 } : null;
  const state: DocxWorkerCommandState = {
    readOnly: init.readOnly,
    selection: recovery ? structuredClone(recovery.selection) : init.selection !== undefined ? init.selection : native
      ? { anchor: native.anchor, focus: native.head } : fallback ? { anchor: fallback, focus: fallback } : null,
    storedMarks: structuredClone(recovery?.storedMarks ?? null),
    activePart: structuredClone(recovery?.activePart),
    stickyPositions: new Map(structuredClone(recovery?.stickyPositions ?? [])),
    // For a new session all updates come after the ranges the lost one kept, and what stands there counts as chosen with them.
    ranges: new Map(recovery?.ranges?.map(([key, kept]) => [key, kept.emptied ? kept : { ...kept, since: [0, 0xffffffff] as const }])),
    proposals: environment?.proposals ?? createProposalRegistry(engine.proposalEngine),
    ...(init.lostVersion === undefined ? {} : { lost: { version: init.lostVersion } }),
  };
  if (recovery) {
    state.proposals!.mirror({ version: engine.proposalEngine.version(), proposals: recovery.proposals });
    state.proposals!.mirror(null);
  }
  if (state.selection) {
    const selected = {
      anchor: { story: state.selection.anchor.story, paraId: state.selection.anchor.paraId, offset: state.selection.anchor.offset },
      focus: { story: state.selection.focus.story, paraId: state.selection.focus.paraId, offset: state.selection.focus.offset },
    };
    if (!commandSelectionRange(engine, selected)) throw new Error('Invalid initial command selection');
    engine.setSelection(selected.anchor, selected.focus);
    state.selection = mintCommandSelection(engine, state, selected, recovery && keptRange(state, state.selection));
  }
  if (recovery?.cellSelection) engine.setCellSelection(recovery.cellSelection);
  registerCommandAnchorState(engine, state);
  let projection: { version: string; selection: DocxCommandSelection | null; editState: ReturnType<typeof projectDocxEditState> } | null = null;
  const remember = (result: DocxCommandApplyResult) => {
    projection = { version: `${engine.proposalEngine.version()}:${state.proposals?.snapshot().previewVersion}`, selection: result.selection ?? null, editState: result.editState! };
    return result;
  };
  /**
   * What a lock refuses `at` the caret that stands changes nothing, and everybody knows where the caret is: the command did
   * nothing, and what was typed or clicked behind it goes on. Control+Backspace selected a word for it: that goes back too.
   * An equation that is not valid changes nothing either. What a lock refuses to change of a thing stays a refusal, and when
   * it was given for this very document, nothing hangs on it.
   */
  const declined = <T extends DocxCommandApplyResult>(result: T, { kind, inputTime, basis }: DocxCommandEnvelope, { currentVersion }: DocxCommandApplyContext, standing: DocxCommandSelection | null, at: DocxCommandSelection | null) => {
    if (result.status === 'refused' && result.reason === 'locked-target' && CHANGES_A_THING.has(kind) && basis.version === currentVersion) return { ...result, inert: true as const };
    if (result.status !== 'refused' || !staysAtCaret(kind) || !at || !sameSelection(standing, at)) return result;
    if (result.reason !== 'locked-target' && equationRefusal(result.reason) === null) return result;
    const extension = extensions.get(state);
    const before = (kind === 'deleteBackward' || kind === 'deleteForward') && extension?.from && extension.time === inputTime
      ? readCommandSelection(engine, state, extension.from) : null;
    if (before?.ok) {
      engine.setSelection(before.selection.anchor, before.selection.focus);
      state.selection = mintCommandSelection(engine, state, before.selection);
      projection = null;
    }
    return { ...result, selection: projected().selection, editState: projected().editState, status: 'noop' as const, declined: true as const };
  };
  const projected = () => {
    if (state.activePart && !engine.geometryReader.hasStory(state.activePart.story)) {
      const paragraph = engine.geometryReader.paragraphSpans('body')[0];
      if (paragraph) {
        const at = { story: 'body', paraId: paragraph.paraId, offset: 0 };
        engine.setSelection(at, at);
        state.selection = mintCommandSelection(engine, state, { anchor: at, focus: at });
      }
      state.activePart = null;
    }
    if (!projection || projection.version !== `${engine.proposalEngine.version()}:${state.proposals?.snapshot().previewVersion}`) {
      const resolved = state.selection ? readCommandSelection(engine, state) : null;
      remember({ status: 'noop', selection: resolved?.ok ? resolved.selection : null,
        editState: projectCommandEditState(engine, state, resolved) });
    }
    return projection!;
  };
  /** Selects where a click or an arrow key went on the lost worker, when it goes elsewhere here. */
  const landed = (command: DocxCommandEnvelope, context: DocxCommandApplyContext) => {
    const place = context.replayPreviouslyApplied ? command.again?.landed : undefined;
    const at = ({ story, paraId, offset }: DocxCommandSelection['anchor']) => ({ story, paraId, offset });
    if (!place || sameSelection(state.selection, place)) return null;
    const basis = { ...command.basis, version: context.currentVersion };
    const result = preflightDocxCommand(engine, state, { ...command, again: undefined, basis, kind: 'select',
      payload: { selection: { anchor: at(place.anchor), focus: at(place.focus) } } }, { ...context, basis }, environment);
    return result.status === 'ready' ? result : null;
  };
  return {
    preflight: (command, context) => {
      state.seq = command.seq;
      if (command.basis.epoch !== init.epoch && commandPolicy(command.kind)?.origin !== 'remote') {
        return { status: 'refused', reason: 'stale-epoch', selection: projected().selection, editState: projected().editState };
      }
      if (context.replayPreviouslyApplied && command.again) {
        const { saved, newStep } = command.again;
        if (saved) publishParagraphIds(engine);
        if (newStep) engine.addUndoBoundary();
      }
      const result = preflightDocxCommand(engine, state, atOwnVersion(engine, state, command, context), context, environment);
      const landing = result.status === 'refused' ? landed(command, context) : null;
      if (landing) return landing;
      // What stands in the document is not the paste that was just refused.
      if (result.status === 'refused' && command.kind === 'pasteFragment') state.lastPaste = null;
      if (result.status !== 'refused') return result;
      const at = staysAtCaret(command.kind) ? resolveCommandSelection(engine, state, atOwnVersion(engine, state, command, context), context) : null;
      const answer = declined(result, command, context, projected().selection, at?.ok ? at.selection : null);
      remember(answer);
      return answer;
    },
    apply: (prepared, context) => {
      const standing = projected().selection;
      const result = applyDocxCommand(engine, state, prepared, context, environment);
      if (result.status === 'refused' && prepared.command.kind === 'pasteFragment') state.lastPaste = null;
      // Only an update of other peers marks a selection as emptied, and every act of one's own ends that.
      if (commandPolicy(prepared.command.kind)?.origin === undefined) endEmptied(state);
      const landing = landed(prepared.command, context);
      return remember(landing ? applyDocxCommand(engine, state, landing.prepared, context, environment)
        : declined(result, prepared.command, context, standing, prepared.selection));
    },
    beforeRemoteMerge: () => {
      const standing = state.selection ? readCommandSelection(engine, state) : null;
      return !!standing?.ok && !collapsed(standing.range);
    },
    afterRemoteMerge: (context, held = false) => {
      if (!context) {
        const standing = state.selection ? readCommandSelection(engine, state) : null;
        if (standing?.ok ? standing.cut || (held && standing.emptied) : held) repairCommandSelection(engine, state, held);
        return;
      }
      state.proposals?.reconcile();
      const run = state.remoteMerges;
      const storedMarks = state.storedMarks;
      const resolved = state.selection ? readCommandSelection(engine, state) : null;
      repairCommandSelection(engine, state, held);
      const survived = resolved?.ok && sameSelection(state.selection, resolved.selection);
      if (survived && leftBy(state.typed, resolved.selection.focus)) state.selection = resolved.selection;
      state.remoteMerges = survived
        ? { from: run?.to === context.currentVersion ? run.from : context.currentVersion, to: context.currentVersion + 1 }
        : undefined;
      state.storedMarks = survived && storedMarks && state.selection && sameSelection({ anchor: state.selection.anchor, focus: state.selection.anchor }, state.selection)
        ? { ...storedMarks, story: state.selection.focus.story, paraId: state.selection.focus.paraId }
        : null;
      return { cause: 'remote' };
    },
    selection: () => projected().selection,
    editState: () => projected().editState,
    recoveryState: () => ({
      selection: projected().selection, storedMarks: state.storedMarks, activePart: state.activePart,
      stickyPositions: [...state.stickyPositions], ranges: [...state.ranges ?? []], cellSelection: readCellSelection(engine),
      proposals: state.proposals!.exportState(),
    }),
    end: () => ({ written: stateVectorClock(engine.encodeStateVector(), engine.clientId), steps: engine.undoSteps() }),
  };
};
