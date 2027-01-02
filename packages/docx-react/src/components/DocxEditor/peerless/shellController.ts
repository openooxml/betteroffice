import { paragraphSpacingAttrs } from '../../../commands/paragraphSpacing';
import { createT, deepMerge } from '@betteroffice/docx-i18n/runtime';
import { en } from '@betteroffice/docx-i18n/en';
import type { LocaleStrings } from '@betteroffice/docx-i18n';
import { equationRefusal, shapeRefusal, WASM32_MEMORY_LIMIT_BYTES, type DocxEditRequest, type DocxEditResult, type ResidentEngineWorkerClient, type ResidentEngineWorkerFrame,
  type DocxFontEnvironment, type DocxFontEnvironmentEvent, type WasmModuleMemory } from '@betteroffice/docx/yrs';
import { resolvedLocale } from '../../../i18n/LocaleContext';
import { formulaErrors } from '../../../commands/tableFormula';
import { computeSplitDialogDefaults, resolveColorToHex } from '@betteroffice/docx/utils';
import type { YrsCellBorders } from '@betteroffice/docx/yrs';
import { getBuiltinTableStyle } from '../../ui/TableStyleGallery';
import { normalizeFontFamilies } from '@betteroffice/docx/utils/fontOptions';
import { DEFAULT_FONTS } from '../../ui/FontPicker';
import { DEFAULT_STYLES } from '../../ui/StylePicker';
import { getPrimaryFontFamily } from '../../ui/fontPickerValue';
import { memoryPressureLevel, type DocxMemoryPressureLevel, type DocxMemoryStats } from '../memoryStats';
import type { DocxInput } from '@betteroffice/docx/utils';
import type { ImageLayoutTarget } from '@betteroffice/docx/docx';
import type { DocxCommandSelection, DocxDocumentRead, DocxDocumentReadValues } from '@betteroffice/docx/yrs';
import { createDocxCommandController, DocxCommandAdmissionError, type DocxCommandBinding } from '../../../commands/createDocxCommandStore';
import type { DocxCommandEnvironment } from '../../../commands/evaluate';
import type { DocxCommandArgs, DocxCommandId, DocxCommandResult, DocxImageTransform } from '../../../commands/types';
import type { DocxCommentInsertion, DocxDocumentChange, DocxEditorProps, DocxEditorRef, DocxEditorSaveInfo } from '../../DocxEditor';
import type { PeerlessEditSessionBinding } from '../hooks/usePeerlessEditSession';
import { paintedRowHeight } from './tableResize';
import type { TableProperties, TableSizeChange, TableSizes } from '../../dialogs/TablePropertiesDialog';
import { geometryMatchesDocument, type PeerlessViewSnapshot } from './viewStore';
import { sameShellView } from './shellSnapshot';
import { readWorkerSelection } from './clipboard';
import { selectedUnits } from './selection';
import type { PeerlessInputIntent } from './inputEvents';
import { caretInputsOf, flushAdmittedInput, type PeerlessAdmissionResult, type PeerlessFormattingIntent } from './inputAdmission';
import type { DocxHostSearch } from '../hooks/useHostSearch';
import type { SelectionState } from '../types';
import { yrsSelectionState } from '../hooks/useSelectionTracker';
import { toggledHeaderRows } from '../yrsCommands';
import { groupReview, groupRevisions } from '../revisionGroups';
import { changesStillInTurn, hostReviewComments } from '../../../../../../shared/office-session/docxReview';
import { readPresentedReview, reviewDescribes, reviewMatches, reviewVersionOf } from './workerReview';
import { workerRevisions, type WorkerRevisionState } from './workerRevisions';
import type { DocxProposalResult, DocxProposalSnapshot, DocxReviewSnapshot, DocxReviewTarget, YrsStoryRange } from '@betteroffice/docx/yrs';
import type { Comment } from '@betteroffice/docx/types/content';
import { yrsIdToNumericId } from '@betteroffice/docx/layout/render';
import { getCommentText } from '@betteroffice/docx/utils/comments';
import { withoutOrphanedComments } from './orphanedComments';
import { isWorkerEngineTrap } from '../../../../../../shared/office-session/trap';

import { LAYOUT_POLL_MS, LAYOUT_REFUSALS, LAYOUT_WAIT_MS, VIEWER_LAYOUT_WAIT_MS, type WorkerPageExportResult } from '../internals/workerOpenExport';
import { routeViewerRefAccess } from '../hooks/useDocxEditorRefApi';
import { DocxEditorNotReadyError, PeerlessSyncApiError } from './contracts';
export { DocxEditorNotReadyError, LEGACY_SYNC_API_PROP, PeerlessSyncApiError } from './contracts';

export class WorkerReadSupersededError extends Error {}

const OPEN_WAIT_MS = 120_000;
const MAX_WAITING_ROUNDS = 64;
/** How often a comment command is tried while others keep moving the document. */
const COMMENT_TRIES = 5;
/** How long the way to a tracked change is taken again while others keep moving the document. */
const REVIEW_WALK_MS = 3_000;
const REVIEW_WALK_PAUSE_MS = 30;
const COMMENT_CLEANUP_MS = 400;
const TABLE_LAYOUT_WAIT_MS = 3_000;
const PROPOSAL_FAILURES = {
  'stale-version': true, 'missing-target': true, 'ambiguous-target': true, 'content-mismatch': true, 'overlapping-steps': true,
  'locked-target': true, 'read-only': true, 'tracked-revision-conflict': true, unsupported: true, 'invalid-step': true,
  'limit-exceeded': true, 'stale-preview': true, 'unknown-proposal': true, 'proposal-id-conflict': true,
} satisfies Record<Extract<DocxProposalResult, { ok: false }>['failure']['code'], true>;

const FORMATTING_COMMANDS = new Set<DocxCommandId>(['bold', 'italic', 'underline', 'fontFamily', 'fontSize', 'textColor', 'highlightColor',
  'strikethrough', 'superscript', 'subscript', 'clearFormatting', 'alignment', 'lineSpacing', 'paragraphSpacing', 'setLtr', 'setRtl',
  'bulletList', 'numberedList', 'indent', 'outdent', 'paragraphStyle']);

export interface PeerlessWorkerQuery<K extends DocxDocumentRead['kind'] = DocxDocumentRead['kind']> {
  version: string;
  value: DocxDocumentReadValues[K];
  selection: DocxCommandSelection | null | undefined;
}

export interface WorkerCommentDraft { binding: PeerlessEditSessionBinding; selection: DocxCommandSelection }
export type WorkerCommentAction = { kind: 'add'; draft: WorkerCommentDraft; text: string } | { kind: 'reply'; id: number; text: string } |
  { kind: 'changeReply'; id: number; text: string } | { kind: 'resolve' | 'reopen' | 'delete'; id: number };

interface Options extends Pick<DocxEditorProps, 'i18n' | 'theme' | 'mode' | 'readOnly' | 'allowHostProposals' | 'onDocumentChange' | 'onSelectionChange' | 'onCommentsChange' | 'onCommentAdd' | 'onCommentResolve' | 'onCommentDelete' | 'onCommentReply' | 'onError' | 'onSave' | 'showFileOpen' | 'showHelpMenu' | 'author' | 'onModeChange' | 'fontFamilies' | 'onFontsLoaded' | 'onFirstPagePainted' | 'onReady' | 'onMemoryPressure' | 'memoryBudget'> {
  measurementFontProvider?: DocxEditorProps['measurementFontProvider'];
  reviewTimeoutMs?: number;
  openTimeoutMs?: number;
  imagePropertiesAvailable?: boolean;
  image?: { wrap: ImageLayoutTarget | null } | null;
  onImageWrap?: (wrap: ImageLayoutTarget) => void | boolean | Promise<boolean | DocxCommandResult>;
  onImageTransform?: (action: DocxImageTransform) => void | boolean | Promise<boolean | DocxCommandResult>;
  zoom: number;
  tableGridlines?: boolean;
  isDark?: boolean;
  focus(): void;
  blur?(): void;
  onZoom?(zoom: number): void;
  onTableGridlines?(visible: boolean): void;
  read: ResidentEngineWorkerClient['documentRead'];
  readAt?: ResidentEngineWorkerClient['documentReadAt'];
  layoutRequest?(): string | null;
  search?: DocxHostSearch;
  save?(onSaveReport: (info: DocxEditorSaveInfo | undefined) => void): Promise<ArrayBuffer>;
  loadBuffer?(buffer: DocxInput): Promise<void>;
  loadDocument?(document: NonNullable<DocxEditorProps['document']>): Promise<void>;
  print?(preview?: boolean): Promise<void>;
  currentPage?(): number;
  scrollToPage?(number: number): void;
  scrollToParagraph?: DocxEditorRef['scrollToParagraph'];
  scrollToRange?: DocxEditorRef['scrollToRange'];
  /** With `found`, the range it was just found at, others may edit until it is selected. */
  scrollToReviewTarget?(target: DocxReviewTarget, found?: YrsStoryRange): Promise<boolean>;
  comments?(): Comment[];
  hostComments?: Comment[];
  commentsSidebar?: { open: boolean; control: DocxCommandEnvironment['sidebarControl']; toggle(): void };
  readPositionAtPoint?(x: number, y: number): Promise<import('../types').DocxPointPosition | null>;
  perform?(id: DocxCommandId, args: unknown, clipboardText?: Promise<string>): Promise<DocxCommandResult>;
  pasteMerged?(): Promise<DocxCommandResult>;
  prepareFontFamily?(family: string): Promise<DocxFontEnvironment | void>;
  /** The worker accepted `environment` from {@link prepareFontFamily}. */
  fontEnvironmentApplied?(environment: DocxFontEnvironment): void;
  pickImage?(insert: (image: Readonly<Record<string, unknown>>) => Promise<DocxCommandResult>): void;
  openSplitCell?(defaults: { initialRows: number; initialCols: number; minRows: number; minCols: number },
    apply: (rows: number, columns: number) => Promise<DocxCommandResult>): void;
  openTableProperties?(initialProps: TableProperties, apply: (props: TableProperties, change?: TableSizeChange) => Promise<DocxCommandResult>, sizes: TableSizes): void;
  /** A size command, or a change applied in Table properties, was refused and changed nothing. */
  onTableChangeRefused?(): void;
  /** The worker refused a break that would move the end of a section. */
  onSectionEndRefused?(): void;
  openTableSort?(): void;
  openTableFormula?(): void;
}

const resetMissingPackReportKey = Symbol.for('betteroffice.docx.reset-missing-pack-report');

export function createPeerlessShellController(initial: Options) {
  let options = initial;
  const resetMissingPackReport = () => {
    const provider = options.measurementFontProvider as
      (NonNullable<DocxEditorProps['measurementFontProvider']> & { [resetMissingPackReportKey]?: () => void }) | undefined;
    try { provider?.[resetMissingPackReportKey]?.(); } catch {}
  };
  let binding: PeerlessEditSessionBinding | null = null;
  let unsubscribe: (() => void) | undefined;
  let snapshot: { status: 'empty' | 'opening' | 'ready' | 'failed'; view: PeerlessViewSnapshot | null; error: Error | null; recoveryFailed?: boolean; mode: NonNullable<DocxEditorProps['mode']>; preview: ResidentEngineWorkerFrame | null; previewPainted: boolean; readyFor: PeerlessEditSessionBinding | null } =
    { status: 'empty', view: null, error: null, mode: initial.mode ?? 'editing', preview: null, previewPainted: false, readyFor: null };
  const listeners = new Set<() => void>();
  let shellSnapshot = snapshot;
  const shellListeners = new Set<() => void>();
  const waits = new Set<() => void>();
  let closed = false;
  const changes = new Set<(change: DocxDocumentChange) => void>();
  const selections = new Set<(selection: SelectionState | null) => void>();
  const commands = createDocxCommandController();
  let translate = translation(options);
  let internalMode: NonNullable<DocxEditorProps['mode']> = 'editing';
  let fontRevision = 0;
  let fontFamilies: string[] = [];
  let metadata: { binding: PeerlessEditSessionBinding; version: number; value: DocxDocumentReadValues['toolbarMetadata'] } | null = null;
  // Kept while an edit has the metadata read again.
  let defaultText: DocxDocumentReadValues['toolbarMetadata']['defaultText'];
  let firstPainted = false;
  let readyAnnouncement: { cleanup?: () => void } | null = null;
  let workerMemory: WasmModuleMemory[] | null = null;
  let pressure: DocxMemoryPressureLevel = 'normal';
  let reviewValue: DocxReviewSnapshot | null = null;
  let reviewBinding: PeerlessEditSessionBinding | null = null;
  let reviewIdentity: PeerlessViewSnapshot['identity'] | null = null;
  let proposalTail: Promise<unknown> = Promise.resolve();
  let revisions: { binding: PeerlessEditSessionBinding; key: string; value: WorkerRevisionState; version: string; identity: PeerlessViewSnapshot['identity'] } | null = null;
  /** The list a decision being sent was pressed on, where that is not for the controller to tell. */
  let pressed: { version: string | undefined } | null = null;
  let revisionRead: { value: { ids: Set<string>; version: string; viewVersion: number } | null } = { value: null };
  const clearRevisionRead = () => { revisionRead = { value: null }; };
  let documentKey: unknown;
  let generation = 0;
  let nativeProbe: { binding: PeerlessEditSessionBinding; identity: PeerlessViewSnapshot['identity']; version: number; token: Promise<string> } | null = null;
  let borderPen: { style: string; size: number; color: { rgb: string } } = { style: 'single', size: 4, color: { rgb: '000000' } };
  const syncBorderPen = () => {
    const cellColor = snapshot.view?.editState?.tableContext?.cellBorderColor;
    const resolved = cellColor ? resolveColorToHex(cellColor, options.theme ?? undefined) : undefined;
    if (resolved) borderPen = { ...borderPen, color: { rgb: resolved } };
  };
  const waiting = new Set<(error: Error) => void>();
  const reviewReads = new WeakMap<PeerlessEditSessionBinding, { identity: PeerlessViewSnapshot['identity']; pending: Promise<DocxReviewSnapshot> }>();
  const memoryStats = (): DocxMemoryStats => ({ limitBytes: WASM32_MEMORY_LIMIT_BYTES, main: [],
    worker: workerMemory?.map(sample => ({ ...sample })) ?? null });
  const mode = () => options.mode ?? internalMode;
  const updateAuthor = () => binding?.admission.setSuggesting?.(mode() === 'suggesting' ? options.author ?? 'User' : null);
  const emit = <T>(listener: ((value: T) => void) | undefined, value: T) => {
    try { listener?.(value); } catch (error) {
      try { options.onError?.(error instanceof Error ? error : new Error(String(error))); } catch {}
    }
  };
  const closeReadyDocument = () => {
    const cleanup = readyAnnouncement?.cleanup;
    readyAnnouncement = null;
    if (cleanup) emit(() => cleanup(), undefined);
  };
  const selectionChanged = (view: PeerlessViewSnapshot | null) => {
    const selection = view?.workerSelection;
    const toolbar = view?.editState?.toolbar;
    const state = !selection ? null : toolbar ? yrsSelectionState({ context: toolbar, startParagraphIndex: -1, endParagraphIndex: -1 }) : {
      hasSelection: selection.anchor.story !== selection.focus.story || selection.anchor.paraId !== selection.focus.paraId || selection.anchor.offset !== selection.focus.offset,
      isMultiParagraph: selection.anchor.story !== selection.focus.story || selection.anchor.paraId !== selection.focus.paraId,
      textFormatting: {}, paragraphFormatting: {}, styleId: null, startParagraphIndex: -1, endParagraphIndex: -1,
    };
    emit(options.onSelectionChange, state);
    for (const listener of selections) emit(listener, state);
  };
  const reset = (status: typeof snapshot.status, error: Error | null = null, recoveryFailed = false) => {
    const selected = snapshot.view?.workerSelection;
    clearRevisionRead();
    fontRevision = 0; fontFamilies = []; metadata = null; defaultText = undefined; revisions = null; firstPainted = false; workerMemory = null;
    unsubscribe?.(); binding = null; reviewValue = null; reviewBinding = null; reviewIdentity = null; nativeProbe = null;
    resetCommentCleanup(); commentComposerOpen = false;
    batchResults.clear(); pageNumberResults.clear(); commentResults.clear(); replacedPlaces.clear(); appliedBatches.clear(); commentList = null;
    snapshot = { status, view: null, error, recoveryFailed, mode: mode(), preview: null, previewPainted: false, readyFor: null };
    closeReadyDocument();
    publish();
    if (selected) selectionChanged(null);
  };
  const publish = (frame = false) => {
    snapshot = { ...snapshot, mode: mode() };
    const shellChanged = !frame || shellSnapshot.status !== snapshot.status || shellSnapshot.error !== snapshot.error ||
      shellSnapshot.mode !== snapshot.mode || shellSnapshot.preview !== snapshot.preview ||
      shellSnapshot.previewPainted !== snapshot.previewPainted || shellSnapshot.readyFor !== snapshot.readyFor || !sameShellView(shellSnapshot.view, snapshot.view);
    if (shellChanged) shellSnapshot = snapshot;
    updateAuthor();
    if (shellChanged) commands.refresh();
    for (const listener of listeners) listener();
    if (shellChanged) for (const listener of shellListeners) listener();
    for (const wait of [...waits]) wait();
  };
  const painted = () => { if (firstPainted) return; firstPainted = true; emit(options.onFirstPagePainted, undefined); };
  const announceReady = (current: PeerlessEditSessionBinding) => {
    if (readyAnnouncement || closed || binding !== current || snapshot.readyFor !== current) return;
    const announcement: { cleanup?: () => void } = {};
    readyAnnouncement = announcement;
    const { onReady } = options;
    emit(api => {
      const cleanup = onReady?.(api);
      if (typeof cleanup !== 'function') return;
      if (readyAnnouncement === announcement) announcement.cleanup = cleanup;
      else cleanup();
    }, ref);
  };
  const reportMemory = () => {
    const stats = memoryStats();
    const next = memoryPressureLevel(stats, options.memoryBudget);
    if (next === pressure) return;
    pressure = next; emit(options.onMemoryPressure, { level: next, stats });
  };
  const environment = (): DocxCommandEnvironment => {
    const view = snapshot.view;
    const toolbar = view?.editState?.toolbar;
    const choices = normalizeFontFamilies(options.fontFamilies) ?? DEFAULT_FONTS;
    // A paragraph of an inserted table, or of a file without styles, names no font of its own.
    // Several fonts selected, in text or in cells, read as none too, so only a caret shows it.
    const caret = !toolbar?.hasSelection && !view?.editState?.tableContext?.hasMultiCellSelection;
    const paragraphText = toolbar?.paragraphProperties.defaultTextFormatting as { fontFamily?: unknown } | null | undefined;
    return {
      status: snapshot.status === 'failed' ? 'unavailable' : snapshot.status === 'opening' ? 'loading' : snapshot.status,
      readOnly: options.readOnly === true || (mode() !== 'viewing' && view?.editState?.readOnly === true),
      mode: mode(), modeControl: options.mode ? options.onModeChange ? 'host' : 'fixed' : 'internal',
      sidebarOpen: options.commentsSidebar?.open ?? false, sidebarControl: options.commentsSidebar?.control ?? 'fixed', zoom: options.zoom, zoomWhileOpening: true, footnotes: true, tableGridlines: options.tableGridlines === true, canOpen: options.showFileOpen !== false, canReportIssue: options.showHelpMenu !== false,
      bodyStory: (view?.workerSelection?.focus.story ?? 'body') === 'body' || view?.workerSelection?.focus.story.startsWith('body:') === true, pendingInput: false,
      supportedCommands: new Set(['zoom', 'commentsSidebar', 'tableGridlines', 'open', 'save', 'print', 'reportIssue', 'undo', 'redo', 'find', 'replace', 'editingMode', 'pageSetup', 'paragraphSpacingDialog', 'watermark', 'imageProperties', 'imageWrap', 'imageTransform', 'insertTable', 'insertImage', 'insertShape', 'insertEquation', 'setShape', 'tableAction',
        'insertPageBreak', 'insertFootnote', 'deleteFootnote', 'insertSectionBreakNextPage', 'insertSectionBreakContinuous', 'insertLink', 'reviewAccept', 'reviewReject', 'reviewNext', 'reviewPrevious', 'cut', 'copy', 'paste', 'pasteAsPlainText', 'selectAll', ...FORMATTING_COMMANDS]),
      tableActions: new Set(['autoFitContents', 'selectTable', 'selectRow', 'selectColumn', 'addRowAbove', 'addRowBelow', 'addColumnLeft',
        'addColumnRight', 'deleteRow', 'deleteColumn', 'deleteTable', 'mergeCells', 'splitCell', 'cellFillColor',
        'cellMargins', 'cellVerticalAlign', 'toggleNoWrap',
        'borderAll', 'borderOutside', 'borderInside', 'borderNone', 'borderTop', 'borderBottom', 'borderLeft', 'borderRight',
        'borderDiagonalDown', 'borderDiagonalUp', 'borderColor', 'borderWidth', 'cellBorder', 'applyTableStyle', 'tableProperties', 'openTableProperties',
        'rowHeight', 'rowCantSplit', 'distributeRows', 'columnWidth', 'distributeColumns', 'toggleHeaderRow', 'cellTextDirection',
        'sortTable', 'openTableSort',
        'tableFormula', 'openTableFormula', 'updateTableFormulas']),
      canUndo: view?.editState?.canUndo ?? false, canRedo: view?.editState?.canRedo ?? false,
      selection: toolbar ? { context: toolbar, fontFamily: toolbar.fontFamily ?? (caret ? view?.editState?.effectiveFormatting?.fontFamily
          ?? (paragraphText?.fontFamily ? null : defaultText?.fontFamily) : null) ?? null,
        fontSize: view?.editState?.effectiveFormatting?.fontSizePt ?? (caret ? defaultText?.fontSizePt : null) ?? null } : null,
      table: view?.editState?.tableContext ? { isInTable: true, ...view.editState.tableContext,
        table: { attrs: { justification: view.editState.tableContext.justification } } } : null,
      image: options.image !== undefined ? options.image : options.imagePropertiesAvailable ? { wrap: null } : null, ...revisionEnvironment(view),
      styles: workerStyleOptions(metadata && metadata.binding === binding && metadata.version === view?.version ? metadata.value.styles : [], translate), fonts: [
        ...choices.map(font => ({ args: { family: getPrimaryFontFamily(font.fontFamily) || font.name }, label: font.name,
          preview: { fontFamily: font.fontFamily, group: font.category ?? 'other' } })),
        ...fontFamilies.filter(family => !choices.some(font => font.name.toLowerCase() === family.toLowerCase()))
          .map(family => ({ args: { family }, label: family, preview: { group: 'document' } })),
      ], translate,
    };
  };
  /** The tracked change the toolbar stopped at or decided, and the list it stood in: several changes can share one place, so the place does not name it. */
  let atChange: { admission: PeerlessEditSessionBinding['admission']; inputs: number; revisionId: string; order: readonly string[]; listed: boolean; decided: boolean } | null = null;
  /** That change, until the person moves the caret or writes. */
  const stoppedAt = () => atChange && atChange.admission === binding?.admission && atChange.inputs === caretInputsOf(atChange.admission) ? atChange : null;
  /** The way to a change until the change is selected; whether it got there. */
  let underWay: Promise<boolean> | null = null;
  const onTheWay = <T>(way: Promise<T>, arrived: (end: T) => boolean): Promise<T> => {
    const end = way.then(arrived, () => false).finally(() => { if (underWay === end) underWay = null; });
    underWay = end;
    return way;
  };
  /** The step to the next change that follows a decision by itself; `inputs` once it selected that change. */
  type OwnStep = { over: boolean; end: Promise<unknown>; inputs?: number };
  let ownStep: OwnStep | null = null;
  /** Ends that step where the person goes to a change themselves; false when they moved the caret, wrote or opened another document meanwhile. */
  const endOwnStep = async (): Promise<boolean> => {
    const [step, current] = [ownStep, binding];
    ownStep = null;
    if (!step || !current) return true;
    const before = caretInputsOf(current.admission);
    step.over = true;
    await step.end;
    return current === binding && [before, step.inputs].includes(caretInputsOf(current.admission));
  };
  const isListed = (revisionId: string) => revisions?.binding === binding && revisions?.value.ids.has(revisionId) === true;
  const atRevision = (admission: PeerlessEditSessionBinding['admission'], inputs: number, revisionId: string) =>
    ({ admission, inputs, revisionId, order: revisionOrder(), listed: isListed(revisionId), decided: false });
  /** What Accept and Reject mean: that change, null once anybody decided it, as the next one is for the person to go to, and undefined at a caret of their own. */
  const markedRevision = () => {
    const at = stoppedAt();
    return at ? at.decided || (at.listed && !isListed(at.revisionId)) ? null : at.revisionId : undefined;
  };
  const revisionOrder = () => revisions?.binding === binding ? revisions?.value.navigation.map(({ revisionId }) => revisionId) ?? [] : [];
  const revisionEnvironment = (view: PeerlessViewSnapshot | null | undefined) => {
    const state = revisions?.binding === binding ? revisions?.value : null;
    const marked = markedRevision();
    const readIds = revisionRead.value?.ids;
    return { revisions: state?.navigation ?? [],
      revisionIds: readIds?.size ? new Set([...(state?.ids ?? []), ...readIds]) : state?.ids ?? new Set<string>(),
      currentRevisionId: marked === undefined ? view?.editState?.currentRevisionId ?? null : marked };
  };
  /** The document version of the tracked changes the page shows; undefined before it has read them from this worker, or read `revisionId` with them. */
  const listedVersion = (revisionId?: string | null) => revisions && revisions.binding === binding && sameIdentity(revisions.identity, binding.viewStore.getSnapshot().identity) &&
    (revisionId == null || revisions.value.ids.has(revisionId)) ? revisions.version : undefined;
  const queryOrigins = new WeakMap<object, { binding: PeerlessEditSessionBinding; identity: PeerlessViewSnapshot['identity']; version: number }>();
  const capture = () => binding;
  const currentQuery = (result: object) => {
    const origin = queryOrigins.get(result);
    const view = binding?.viewStore.getSnapshot();
    return !!origin && origin.binding === binding && !!view && sameIdentity(origin.identity, view.identity) && origin.version === view.version;
  };
  const ready = () => {
    if (!binding || snapshot.status !== 'ready') throw new DocxEditorNotReadyError();
    return binding;
  };
  const replace = () => { generation += 1; proposalTail = Promise.resolve(); };
  const opened = (): Promise<PeerlessEditSessionBinding> => {
    if (binding && snapshot.status === 'ready') return Promise.resolve(binding);
    if (closed || snapshot.status !== 'opening') return Promise.reject(new DocxEditorNotReadyError());
    if (waiting.size >= MAX_WAITING_ROUNDS) return Promise.reject(new Error('Too many calls are waiting for the document'));
    const awaited = generation;
    return new Promise((resolve, reject) => {
      const settle = (error: Error | null) => {
        clearTimeout(timer); waits.delete(check); waiting.delete(fail);
        if (error) reject(error); else resolve(binding!);
      };
      const fail = (error: Error) => settle(error);
      const check = () => {
        if (closed) settle(new Error('Editor was closed'));
        else if (snapshot.error) settle(snapshot.error);
        else if (generation !== awaited) settle(new Error('Document was replaced'));
        else if (binding && snapshot.status === 'ready') settle(null);
      };
      const timer = setTimeout(() => settle(new Error('The document did not open in time')), options.openTimeoutMs ?? OPEN_WAIT_MS);
      waits.add(check); waiting.add(fail); check();
    });
  };
  const flush = async () => {
    const current = ready();
    await flushAdmittedInput(current);
    if (current !== binding) throw new WorkerReadSupersededError('Document was replaced');
    return current;
  };
  const readVersioned = async <K extends DocxDocumentRead['kind']>(request: DocxDocumentRead & { kind: K }, settle = flush): Promise<{ version: string; value: DocxDocumentReadValues[K] }> => {
    const readGeneration = generation;
    const current = await settle();
    if (current !== binding || readGeneration !== generation) throw new WorkerReadSupersededError('Document was replaced');
    const view = current.viewStore.getSnapshot();
    const revisionReadAtStart = revisionRead;
    const result = await options.read<K>(request);
    if (current !== binding || readGeneration !== generation) throw new WorkerReadSupersededError('Document was replaced');
    if (view.version !== current.viewStore.getSnapshot().version || !sameIdentity(view.identity, current.viewStore.getSnapshot().identity)) throw new WorkerReadSupersededError('Worker read was superseded');
    const sites = request.kind === 'readRevisions' ? result.value as DocxDocumentReadValues['readRevisions']
      : request.kind === 'readReview' ? (result.value as DocxDocumentReadValues['readReview']).revisions : null;
    if (sites && revisionReadAtStart === revisionRead) {
      revisionRead.value = {
        ids: new Set(sites.map(site => site.revisionId)),
        version: result.version,
        viewVersion: view.version,
      };
      emit(commands.refresh, undefined);
    }
    return { version: result.version, value: result.value };
  };
  const read = async <K extends DocxDocumentRead['kind']>(request: DocxDocumentRead & { kind: K }): Promise<DocxDocumentReadValues[K]> =>
    (await readVersioned<K>(request)).value;
  const readAt = async <K extends DocxDocumentRead['kind']>(request: DocxDocumentRead & { kind: K }, token: string): Promise<DocxDocumentReadValues[K]> => {
    const current = await flush();
    const view = current.viewStore.getSnapshot();
    if (!options.readAt) throw new Error('Versioned worker reads are unavailable');
    const result = await options.readAt<K>(request, token);
    const latest = current.viewStore.getSnapshot();
    if (current !== binding) throw new WorkerReadSupersededError('Document was replaced');
    if (result.status !== 'ok' || result.version !== token || latest.version !== view.version || !sameIdentity(latest.identity, view.identity)) throw new WorkerReadSupersededError('Worker read was superseded');
    return result.value;
  };
  const subscribe = (listener: () => void) => { listeners.add(listener); return () => { listeners.delete(listener); }; };
  const currentReview = (matches: typeof reviewMatches) => binding && binding === reviewBinding && reviewIdentity &&
    sameIdentity(reviewIdentity, binding.viewStore.getSnapshot().identity) && reviewValue && matches(binding.viewStore.getSnapshot(), reviewValue) ? reviewValue : null;
  const reviewSnapshot = () => currentReview(reviewMatches);
  /** The last review read while it still describes the presented document and preview, whichever frame shows them. */
  const describedReview = () => currentReview(reviewDescribes);
  const readReview = (current: PeerlessEditSessionBinding, timeoutMs = options.reviewTimeoutMs ?? 30000): Promise<DocxReviewSnapshot> => {
    const identity = { ...current.viewStore.getSnapshot().identity };
    const pending = reviewReads.get(current);
    if (pending && sameIdentity(pending.identity, identity)) return pending.pending;
    const deadline = Date.now() + timeoutMs;
    const request = (async () => {
      while (Date.now() < deadline) {
        const value = await readPresentedReview({ binding: current, current: () => binding, subscribe,
          read: options.read, readAt: options.readAt, timeoutMs: Math.max(0, deadline - Date.now()) });
        if (binding !== current || !sameIdentity(identity, current.viewStore.getSnapshot().identity)) throw new Error('Document was replaced');
        if (!reviewMatches(current.viewStore.getSnapshot(), value)) continue;
        reviewBinding = current; reviewIdentity = { ...current.viewStore.getSnapshot().identity }; reviewValue = value;
        rememberComments(current, current.viewStore.getSnapshot(), value.uiComments); publish();
        if (reviewMatches(current.viewStore.getSnapshot(), value)) return value;
      }
      throw new Error('Review snapshot timed out');
    })().finally(() => { if (reviewReads.get(current)?.pending === request) reviewReads.delete(current); });
    reviewReads.set(current, { identity, pending: request });
    return request;
  };
  const presentedProposals = (current: PeerlessEditSessionBinding): Promise<DocxProposalSnapshot> => {
    const deadline = Date.now() + (options.reviewTimeoutMs ?? 30000);
    let timer: ReturnType<typeof setTimeout>;
    const expired = new Promise<never>((_, reject) => { timer = setTimeout(() => reject(new Error('Review snapshot timed out')), Math.max(0, deadline - Date.now())); });
    const select = async () => {
      while (Date.now() < deadline) {
        const value = await readReview(current, Math.max(0, deadline - Date.now()));
        if (binding !== current) throw new Error('Document was replaced');
        if (reviewMatches(current.viewStore.getSnapshot(), value)) return structuredClone(value.proposals);
      }
      throw new Error('Review snapshot timed out');
    };
    return Promise.race([select(), expired]).finally(() => { clearTimeout(timer!); });
  };
  const released = (result: PeerlessAdmissionResult) => result.status === 'held' ? result.released.catch(() => null) : Promise.resolve(result);
  type ProposalIntent = Extract<PeerlessInputIntent, { kind: 'propose' | 'setProposalStates' | 'withdrawProposals' }>;
  const proposalFailure = (current: PeerlessEditSessionBinding, intent: ProposalIntent, code: string): DocxProposalResult => {
    const view = current.viewStore.getSnapshot();
    const version = view.editState?.review?.version ?? view.editState?.documentVersion ?? view.geometry?.documentVersion ?? intent.payload.expectVersion;
    const ids = intent.kind === 'propose' ? intent.payload.proposals.map(input => input.id) : intent.kind === 'setProposalStates' ? intent.payload.changes.map(change => change.id) : intent.payload.ids;
    const known = Object.hasOwn(PROPOSAL_FAILURES, code);
    const message = code === 'read-only' ? 'The editor is read-only' : code === 'stale-version' ? 'the document changed since the expected version was read' : known ? undefined : code;
    const failure = (known ? code : code === 'invalid-payload' ? 'invalid-step' : 'unsupported') as keyof typeof PROPOSAL_FAILURES;
    return { ok: false, version, failure: { code: failure, ...(ids.length === 1 ? { proposalId: ids[0] } : {}), ...(message ? { message } : {}) } as Extract<DocxProposalResult, { ok: false }>['failure'] };
  };
  const proposalRound = <T>(operation: (current: PeerlessEditSessionBinding) => Promise<T>): Promise<T> => {
    const pending = Promise.all([opened(), proposalTail]).then(async ([current]) => {
      if (binding !== current) throw new Error('Document was replaced');
      await flush();
      return operation(current);
    });
    proposalTail = pending.catch(() => {});
    return pending;
  };
  const applyProposal = async (current: PeerlessEditSessionBinding, intent: ProposalIntent): Promise<DocxProposalResult> => {
    if (binding !== current) throw new Error('Document was replaced');
    const env = environment();
    if ((env.readOnly || env.mode === 'viewing') && !options.allowHostProposals) return proposalFailure(current, intent, 'read-only');
    let admitted = current.commands.submit(intent, { fence: true, hostProposal: options.allowHostProposals === true });
    try {
      while (admitted.status === 'held') admitted = await admitted.released;
    } catch (error) {
      if (binding !== current) throw new Error('Document was replaced');
      throw error;
    }
    if (binding !== current) throw new Error('Document was replaced');
    if (admitted.status === 'ignored') return proposalFailure(current, intent, admitted.reason);
    const outcome = await admitted.ticket.ack;
    if (binding !== current) throw new Error('Document was replaced');
    if (outcome.declined || (outcome.status !== 'applied' && outcome.status !== 'noop')) {
      if (!outcome.reason) throw new Error('The worker did not confirm the proposal command');
      return proposalFailure(current, intent, outcome.reason);
    }
    return { ok: true, snapshot: await presentedProposals(current) };
  };
  const mutateProposal = (intent: ProposalIntent): Promise<DocxProposalResult> => {
    const captured = structuredClone(intent);
    return proposalRound(current => applyProposal(current, captured));
  };
  const settleTicket = async (current: PeerlessEditSessionBinding, held: PeerlessAdmissionResult): Promise<{ result: DocxCommandResult; seq?: number }> => {
    const replaced = { result: { ok: false, failure: { code: 'document-replaced', message: 'Document was replaced.' } } } as const;
    const admitted = await released(held);
    if (current !== binding) return replaced;
    if (admitted?.status !== 'submitted') return { result: { ok: false, failure: { code: 'input-failed', message: 'Worker command was not admitted.' } } };
    const outcome = await admitted.ticket.ack;
    if (current !== binding) return replaced;
    if (!outcome.declined && (outcome.status === 'applied' || outcome.status === 'noop')) return { result: { ok: true, status: outcome.status === 'applied' ? 'executed' : 'noop' }, seq: outcome.seq };
    const code = outcome.reason === 'read-only' ? 'read-only' : outcome.reason === 'revision-required' ? 'revision-required'
      : outcome.reason === 'unknown-revision' ? 'revision-not-found' : outcome.reason === 'changed-revision' ? 'target-changed'
      : shapeRefusal(outcome.reason) || equationRefusal(outcome.reason) ? 'invalid-arguments' : 'command-failed';
    return { result: { ok: false, failure: { code, message: outcome.reason ?? 'Worker command failed.' } }, seq: outcome.seq };
  };
  const settleCommand = async (current: PeerlessEditSessionBinding, held: PeerlessAdmissionResult): Promise<DocxCommandResult> =>
    (await settleTicket(current, held)).result;
  const submit = (intent: PeerlessInputIntent): Promise<DocxCommandResult> => {
    const current = ready();
    return settleCommand(current, current.commands.submit(intent, { fence: true }));
  };
  const format = (intent: PeerlessFormattingIntent): Promise<DocxCommandResult> => {
    const current = ready();
    return settleCommand(current, current.commands.format(intent, { fence: true }));
  };
  const nativeVersion = (current: PeerlessEditSessionBinding, view: PeerlessViewSnapshot) => {
    const known = nativeProbe;
    if (known && known.binding === current && known.version === view.version && sameIdentity(known.identity, view.identity)) return { probe: known, cached: true };
    const probe = { binding: current, identity: { ...view.identity }, version: view.version,
      token: options.read({ kind: 'readParagraphs', request: { view: 'accepted', paraIds: [] } }).then(native => native.version) };
    nativeProbe = probe;
    probe.token.catch(() => { if (nativeProbe === probe) nativeProbe = null; });
    return { probe, cached: false };
  };
  /** `selectionIndependent` reads are kept across selection-only acknowledgements: they are superseded only by a new document version. */
  const query = async <K extends DocxDocumentRead['kind']>(request: DocxDocumentRead & { kind: K },
    { selectionIndependent = false }: { selectionIndependent?: boolean } = {}): Promise<PeerlessWorkerQuery<K>> => {
    const current = await flush();
    const view = current.viewStore.getSnapshot();
    const moved = () => {
      const latest = current.viewStore.getSnapshot();
      return current !== binding || !sameIdentity(view.identity, latest.identity) ||
        (selectionIndependent ? view.version !== latest.version : view.throughSeq !== latest.throughSeq);
    };
    const pinned = async () => {
      const { probe, cached } = nativeVersion(current, view);
      const token = await probe.token;
      if (moved()) throw new Error('Worker read was superseded');
      return { probe, cached, token };
    };
    const first = await pinned();
    let token = first.token;
    let value: DocxDocumentReadValues[K];
    try { value = await readAt<K>(request, token); } catch (error) {
      if (!first.cached || !(error instanceof WorkerReadSupersededError) || moved() || view.version !== current.viewStore.getSnapshot().version) throw error;
      if (nativeProbe === first.probe) nativeProbe = null;
      token = (await pinned()).token;
      value = await readAt<K>(request, token);
    }
    if (moved()) throw new Error('Worker read was superseded');
    if (request.kind === 'reviewSnapshot') rememberComments(current, view, (value as DocxDocumentReadValues['reviewSnapshot'])?.uiComments);
    const result = { version: token, value, selection: structuredClone(view.workerSelection) };
    queryOrigins.set(result, { binding: current, identity: view.identity, version: view.version });
    return result;
  };
  const applyQuery = async (origin: PeerlessWorkerQuery, intent: PeerlessInputIntent): Promise<DocxCommandResult> => {
    const issued = queryOrigins.get(origin);
    if (!issued || issued.binding !== binding || JSON.stringify(issued.identity) !== JSON.stringify(binding.viewStore.getSnapshot().identity)) return { ok: false, failure: { code: 'document-replaced', message: 'Document was replaced.' } };
    const current = await flush();
    if (issued.binding !== current || JSON.stringify(issued.identity) !== JSON.stringify(current.viewStore.getSnapshot().identity)) return { ok: false, failure: { code: 'document-replaced', message: 'Document was replaced.' } };
    return submit(intent);
  };
  const navigateCell = (direction: 'forward' | 'backward') => {
    const current = ready();
    const env = environment();
    return current.commands.submit({ kind: 'navigateCell', payload: { direction, extend: false,
      createLastRow: direction === 'forward' && !env.readOnly && env.mode !== 'viewing' && !current.admission.getSnapshot().readOnly,
    } }, { source: 'selection', fence: true });
  };
  const commandBinding: DocxCommandBinding = {
    environment,
    ordered: (id) => !FORMATTING_COMMANDS.has(id) && !['zoom', 'commentsSidebar', 'tableGridlines', 'open', 'print', 'reportIssue', 'insertTable', 'reviewAccept', 'reviewReject'].includes(id),
    admit: (operation, id) => {
      const run = (async () => {
        const current = binding;
        if (current && snapshot.status === 'ready') {
          await flushAdmittedInput(current);
          if (current !== binding) throw new DocxCommandAdmissionError('document-replaced');
        }
        return operation();
      })();
      return id === 'reviewNext' || id === 'reviewPrevious' ? onTheWay(run, (end) => {
        const { ok, status } = end as Partial<Extract<DocxCommandResult, { ok: true }>>;
        return ok === true && status === 'executed';
      }) : run;
    },
    readClipboardText: () => navigator.clipboard.readText(),
    async perform(id, args, _env, clipboardText) {
      if (id === 'editingMode') {
        const next = (args as { mode: NonNullable<DocxEditorProps['mode']> }).mode;
        if (options.mode) { emit(options.onModeChange, next); return { ok: true, status: 'requested' }; }
        internalMode = next; publish(); emit(options.onModeChange, next);
        return { ok: true, status: 'executed' };
      }
      if (id === 'undo' || id === 'redo') return submit({ kind: id, payload: {} });
      if (id === 'reviewAccept' || id === 'reviewReject') {
        const named = (args as DocxCommandArgs['reviewAccept'])?.revisionId;
        if (named === undefined && underWay) {
          // Pressed right behind Next: it means the change that leads to.
          if (!await underWay || !markedRevision()) return { ok: false, failure: { code: 'command-failed', message: 'The change was not reached.' } };
        }
        const at = stoppedAt();
        const revisionId = named ?? markedRevision() ?? undefined;
        const { admission } = ready();
        const meant = revisionId ?? environment().currentRevisionId;
        const press = meant && { ...atRevision(admission, caretInputsOf(admission), meant), order: at?.order ?? revisionOrder(), decided: true };
        const read = named !== undefined && revisionRead.value?.ids.has(named) ? revisionRead.value.version : undefined;
        const expectVersion = pressed ? pressed.version : read ?? listedVersion(revisionId ?? environment().currentRevisionId);
        const result = await submit({ kind: id === 'reviewAccept' ? 'acceptRevision' : 'rejectRevision',
          payload: { ...(revisionId ? { revisionId } : {}), ...(expectVersion ? { expectVersion } : {}) } });
        if (result.ok && press && (named === undefined || stoppedAt()?.revisionId === named)) {
          atChange = press;
          publish();
        }
        return result;
      }
      if (id === 'reviewNext' || id === 'reviewPrevious') {
        const current = binding;
        if (ownStep && !await endOwnStep()) {
          return current === binding ? { ok: true, status: 'noop' } : { ok: false, failure: { code: 'document-replaced', message: 'Document was replaced.' } };
        }
        return walkToRevision(id === 'reviewNext' ? 'next' : 'previous');
      }
      if (id === 'strikethrough') return format({ kind: 'toggleStrike', payload: {} });
      if (id === 'superscript' || id === 'subscript') return format({ kind: 'toggleMark', payload: { mark: { type: id } } });
      if (id === 'clearFormatting') return format({ kind: 'clearFormatting', payload: {} });
      if (id === 'alignment') return format({ kind: 'setParagraphAttrs', payload: { attrs: { alignment: (args as DocxCommandArgs['alignment']).value } } });
      if (id === 'lineSpacing') return format({ kind: 'setParagraphAttrs', payload: { attrs: { lineSpacing: (args as DocxCommandArgs['lineSpacing']).value, lineSpacingRule: 'auto' } } });
      if (id === 'paragraphSpacing') return format({ kind: 'setParagraphAttrs', payload: { attrs: paragraphSpacingAttrs(args as DocxCommandArgs['paragraphSpacing']) } });
      if (id === 'setLtr' || id === 'setRtl') return format({ kind: 'setParagraphAttrs', payload: { attrs: { bidi: id === 'setRtl' } } });
      if (id === 'bulletList' || id === 'numberedList') return format({ kind: 'toggleList', payload: { kind: id === 'bulletList' ? 'bullet' : 'numbered' } });
      if (id === 'indent' || id === 'outdent') return format({ kind: 'changeIndent', payload: { direction: id === 'indent' ? 'increase' : 'decrease' } });
      if (id === 'paragraphStyle') return format({ kind: 'applyParagraphStyle', payload: { styleId: (args as DocxCommandArgs['paragraphStyle']).styleId } });
      if (id === 'insertTable') return submit({ kind: 'insertTable', payload: args as DocxCommandArgs['insertTable'] });
      if (id === 'tableAction') {
        const key = typeof args === 'string' ? args : (args as { type?: string } | undefined)?.type;
        const target: 'table' | 'row' | 'column' | null = key === 'selectTable' ? 'table' : key === 'selectRow' ? 'row' : key === 'selectColumn' ? 'column' : null;
        if (target) {
          const current = ready();
          return settleCommand(current, current.commands.submit({ kind: 'selectTableCells', payload: { target } },
            { source: 'selection', fence: true }));
        }
        switch (key) {
          case 'addRowAbove': return submit({ kind: 'insertTableRow', payload: { side: 'above' } });
          case 'addRowBelow': return submit({ kind: 'insertTableRow', payload: { side: 'below' } });
          case 'addColumnLeft': return submit({ kind: 'insertTableColumn', payload: { side: 'left' } });
          case 'addColumnRight': return submit({ kind: 'insertTableColumn', payload: { side: 'right' } });
          case 'deleteRow': return submit({ kind: 'deleteTableRow', payload: {} });
          case 'deleteColumn': return submit({ kind: 'deleteTableColumn', payload: {} });
          case 'deleteTable': return submit({ kind: 'deleteTable', payload: {} });
          case 'mergeCells': return submit({ kind: 'mergeTableCells', payload: {} });
          case 'cellFillColor': {
            const color = (args as { color?: string | null }).color;
            const normalized = color === null || color === undefined || color === '' ? null : color.replace(/^#/, '');
            return submit({ kind: 'setTableCellShading', payload: { color: normalized } });
          }
          case 'cellMargins': {
            const { margins } = args as Extract<DocxCommandArgs['tableAction'], { type: 'cellMargins' }>;
            return submit({ kind: 'setTableProperties', payload: { op: 'format', patch: { cells: { margins: Object.fromEntries(
              Object.entries(margins).flatMap(([side, width]) => width === undefined ? [] : [[side, Math.round(width)]])) } } } });
          }
          case 'cellVerticalAlign':
            return submit({ kind: 'setTableProperties', payload: { op: 'format', patch: { cells: {
              verticalAlign: (args as Extract<DocxCommandArgs['tableAction'], { type: 'cellVerticalAlign' }>).align,
            } } } });
          case 'toggleNoWrap':
            return submit({ kind: 'setTableProperties', payload: { op: 'format', patch: { cells: {
              noWrap: !snapshot.view?.editState?.tableContext?.cellNoWrap,
            } } } });
          case 'cellTextDirection':
            return submit({ kind: 'setTableProperties', payload: { op: 'format', patch: { cells: {
              textDirection: (args as Extract<DocxCommandArgs['tableAction'], { type: 'cellTextDirection' }>).direction,
            } } } });
          case 'borderAll': case 'borderOutside': case 'borderInside': case 'borderNone':
          case 'borderTop': case 'borderBottom': case 'borderLeft': case 'borderRight': {
            const pen = borderPen;
            const none = { style: 'none', size: 0, color: { rgb: '000000' } };
            const all = (border: typeof pen): YrsCellBorders => ({ top: border, bottom: border, left: border, right: border, insideH: border, insideV: border });
            const borders: YrsCellBorders = key === 'borderAll' ? all(pen)
              : key === 'borderOutside' ? { top: pen, bottom: pen, left: pen, right: pen }
              : key === 'borderInside' ? { insideH: pen, insideV: pen }
              : key === 'borderNone' ? { ...all(none), tl2br: none, tr2bl: none }
              : { [key.slice('border'.length).toLowerCase()]: pen } as YrsCellBorders;
            return submit({ kind: 'setTableBorders', payload: { borders } });
          }
          case 'borderDiagonalDown': case 'borderDiagonalUp': {
            const down = key === 'borderDiagonalDown';
            const drawn = snapshot.view?.editState?.tableContext?.cellDiagonals?.[down ? 'down' : 'up'];
            // An explicit none: without it, a line of the table style would show in Word.
            const border = drawn ? { style: 'none', size: 0, color: { rgb: '000000' } } : borderPen;
            return submit({ kind: 'setTableBorders', payload: { borders: { [down ? 'tl2br' : 'tr2bl']: border } as YrsCellBorders } });
          }
          case 'borderColor': {
            borderPen = { ...borderPen, color: { rgb: (args as { color: string }).color.replace(/^#/, '') } };
            const pen = borderPen;
            return submit({ kind: 'setTableBorders', payload: { borders: { top: pen, bottom: pen, left: pen, right: pen, insideH: pen, insideV: pen } } });
          }
          case 'borderWidth': {
            borderPen = { ...borderPen, size: (args as { size: number }).size };
            const pen = borderPen;
            return submit({ kind: 'setTableBorders', payload: { borders: { top: pen, bottom: pen, left: pen, right: pen, insideH: pen, insideV: pen } } });
          }
          case 'cellBorder': {
            const action = args as { side: string; style: string; size: number; color: string };
            const border = { style: action.style, size: action.size, color: { rgb: action.color.replace(/^#/, '') } };
            const borders: YrsCellBorders = action.side === 'all'
              ? { top: border, bottom: border, left: border, right: border, insideH: border, insideV: border }
              : { [action.side]: border } as YrsCellBorders;
            return submit({ kind: 'setTableBorders', payload: { borders } });
          }
          case 'applyTableStyle': {
            const preset = getBuiltinTableStyle((args as { styleId: string }).styleId);
            if (!preset?.tableBorders) return { ok: true, status: 'noop' };
            return submit({ kind: 'setTableBorders', payload: { borders: preset.tableBorders } });
          }
          case 'autoFitContents':
            return tellRefused(await onShownTable(args as DocxCommandArgs['tableAction'], (at) => submit({ kind: 'autoFitTable', payload: at })));
          case 'splitCell': {
            if (!options.openSplitCell) break;
            const tableContext = snapshot.view?.editState?.tableContext;
            const defaults = computeSplitDialogDefaults(tableContext?.rowSpan ?? 1, tableContext?.columnSpan ?? 1);
            const deferred = commands.defer('tableAction', args as DocxCommandArgs['tableAction'], 'selection');
            options.openSplitCell(defaults, (rows, columns) =>
              deferred.complete(() => submit({ kind: 'splitTableCell', payload: { rows, columns } })));
            return { ok: true, status: 'opened' };
          }
          case 'tableProperties': {
            const { props } = args as Extract<DocxCommandArgs['tableAction'], { type: 'tableProperties' }>;
            return submit({ kind: 'setTableProperties', payload: { op: 'patch', patch: props } });
          }
          case 'rowHeight': {
            const { height, rule } = args as Extract<DocxCommandArgs['tableAction'], { type: 'rowHeight' }>;
            return submit({ kind: 'setTableProperties', payload: { op: 'format', patch: { rows: {
              height: height === null || rule === 'auto' ? 'auto' : rule === 'exact' ? { exact: Math.round(height) } : { atLeast: Math.round(height) },
            } } } });
          }
          case 'rowCantSplit':
            return submit({ kind: 'setTableProperties', payload: { op: 'format', patch: { rows: {
              cantSplit: (args as Extract<DocxCommandArgs['tableAction'], { type: 'rowCantSplit' }>).cantSplit,
            } } } });
          case 'distributeRows': case 'columnWidth': case 'distributeColumns': {
            const width = key === 'columnWidth' ? Math.round((args as Extract<DocxCommandArgs['tableAction'], { type: 'columnWidth' }>).width) : 'equal';
            return tellRefused(await onShownTable(args as DocxCommandArgs['tableAction'], (at) => submit({ kind: 'setTableProperties', payload:
              key === 'distributeRows' ? { op: 'equalRows', ...at } : { op: 'format', ...at, patch: { columns: { width } } } })));
          }
          case 'toggleHeaderRow': {
            const context = snapshot.view?.editState?.tableContext;
            if (!context) break;
            return submit({ kind: 'setTableHeaderRows',
              payload: { count: toggledHeaderRows(context) } });
          }
          case 'openTableProperties': {
            if (!options.openTableProperties) break;
            const deferred = commands.defer('tableAction', args as DocxCommandArgs['tableAction'], 'selection');
            const selected = snapshot.view?.workerSelection;
            if (!selected) return { ok: false, failure: { code: 'command-failed', message: 'Table selection is unavailable.' } };
            const cells = selectedCells();
            const originBinding = binding;
            const originMode = mode();
            await tableShown();
            if (binding !== originBinding) return tableNotShown(originBinding);
            const opened = await query({ kind: 'properties', target: { kind: 'tableSelection', selection: selected } });
            if (binding !== originBinding) return { ok: false, failure: { code: 'document-replaced', message: 'Document was replaced.' } };
            if (mode() !== originMode || !sameSelection(selected, snapshot.view?.workerSelection) || cells !== selectedCells()) {
              return { ok: false, failure: { code: 'target-changed', message: 'Table selection changed.' } };
            }
            if (opened.value?.kind !== 'table') return { ok: false, failure: { code: 'command-failed', message: 'Table properties are unavailable.' } };
            const captured = opened.selection ?? selected;
            const { rowHeight, rowCantSplit, cellMargins, tableIndent, tableCaption, tableDescription } = snapshot.view?.editState?.tableContext ?? {};
            const shownRowHeight = snapshot.view?.geometry?.documentVersion === opened.version ? paintedRowHeight(snapshot.view) : undefined;
            options.openTableProperties({ ...opened.value.properties, indent: tableIndent, caption: tableCaption, description: tableDescription }, async (props, change) => tellRefused(await deferred.complete(async () => {
              if (change?.columns && !await tableShown()) return tableNotShown(originBinding);
              if (change && cells !== selectedCells()) return { ok: false, failure: { code: 'target-changed', message: 'Table selection changed.' } };
              const denied = deniedNow(args as DocxCommandArgs['tableAction']);
              if (denied) return denied;
              const at = { expectVersion: opened.version, selection: captured };
              return unlessPending(originBinding, await applyQuery(opened, { kind: 'setTableProperties', payload: !change ? { op: 'patch', patch: props, ...at }
                : { op: 'format', ...at, patch: { table: props, ...change } } }));
            })), { rowHeight, rowCantSplit, columnWidth: opened.value.shownColumnWidth,
              shownRowHeight: opened.value.exactRowHeight ?? shownRowHeight, keptRowHeight: opened.value.keptRowHeight, cellMargins });
            return { ok: true, status: 'opened' };
          }
          case 'sortTable': {
            const { keys, header, rows } = args as Extract<DocxCommandArgs['tableAction'], { type: 'sortTable' }>;
            return submit({ kind: 'setTableProperties', payload: { op: 'sort',
              patch: { keys, header, rows, language: resolvedLocale(options.i18n?._lang) } } });
          }
          case 'openTableSort':
            if (!options.openTableSort) break;
            options.openTableSort();
            return { ok: true, status: 'opened' };
          case 'tableFormula':
          case 'updateTableFormulas': {
            const patch = { language: resolvedLocale(options.i18n?._lang), errors: formulaErrors(translate) };
            const { formula, format } = args as Extract<DocxCommandArgs['tableAction'], { type: 'tableFormula' }>;
            return submit({ kind: 'setTableProperties', payload: key === 'updateTableFormulas' ? { op: 'updateFormulas', patch }
              : { op: 'formula', patch: { ...patch, formula, ...(format ? { format } : {}) } } });
          }
          case 'openTableFormula':
            if (!options.openTableFormula) break;
            options.openTableFormula();
            return { ok: true, status: 'opened' };
          default: break;
        }
      }
      if (id === 'insertImage' && options.pickImage) {
        const picker = commands.defer('insertImage', null, 'selection');
        options.pickImage(image => picker.complete(() => submit({ kind: 'insertImage', payload: { image } })));
        return { ok: true, status: 'opened' };
      }
      if (id === 'bold' || id === 'italic' || id === 'underline') {
        const current = ready();
        return settleCommand(current, current.commands.format({ kind: 'toggleMark', payload: { mark: { type: id } } }, { fence: true }));
      }
      if (id === 'fontFamily' || id === 'fontSize') {
        const current = ready();
        if (id === 'fontFamily') {
          const fonts = await options.prepareFontFamily?.((args as { family: string }).family);
          if (current !== binding) return { ok: false, failure: { code: 'document-replaced', message: 'Document was replaced.' } };
          if (fonts) {
            try {
              const prepared = await settleCommand(current, current.commands.submit({ kind: 'setFontEnvironment', payload: fonts }, { fence: true }));
              if (!prepared.ok) return prepared;
              options.fontEnvironmentApplied?.(fonts);
            } finally { fonts.faces.length = 0; }
          }
        }
        const delta = id === 'fontFamily' ? { fontFamily: { ascii: (args as { family: string }).family, hAnsi: (args as { family: string }).family } } :
          { fontSize: (args as { points: number }).points };
        return settleCommand(current, current.commands.format({ kind: 'formatRange', payload: { delta } }, { fence: true }));
      }
      if (id === 'highlightColor') {
        const color = (args as DocxCommandArgs['highlightColor']).color;
        return format({ kind: 'formatRange', payload: { delta: { highlight: color && color !== 'none' ? color : null } } });
      }
      if (id === 'insertShape') return submit({ kind: 'insertShape', payload: { shape: args as DocxCommandArgs['insertShape'] } });
      if (id === 'setShape') {
        const { id: shape, ...change } = args as DocxCommandArgs['setShape'];
        return submit({ kind: 'setShape', payload: { ...(shape === undefined ? {} : { id: shape }), change } });
      }
      if (id === 'insertEquation') return submit({ kind: 'insertEquation', payload: { omml: (args as DocxCommandArgs['insertEquation']).omml } });
      if (id === 'insertFootnote' || id === 'deleteFootnote') return submit({ kind: id, payload: {} });
      if (id === 'insertPageBreak') return submit({ kind: 'insertPageBreak', payload: {} }).then((result) => {
        if (!result.ok && result.failure.message === 'unsupported-section-end') options.onSectionEndRefused?.();
        return result;
      });
      if (id === 'insertSectionBreakNextPage' || id === 'insertSectionBreakContinuous') {
        return submit({ kind: 'insertSectionBreak', payload: { type: id === 'insertSectionBreakNextPage' ? 'nextPage' : 'continuous' } });
      }
      if (id === 'textColor') {
        const current = ready();
        const color = (args as DocxCommandArgs['textColor']).color;
        const value = typeof color === 'object' ? { ...color } : null;
        const nativeColor = value && ('rgb' in value ? { rgb: value.rgb } : { themeColor: value.themeColor });
        const delta = { color: nativeColor, other: { textColor: value } };
        return settleCommand(current, current.commands.format({ kind: 'formatRange', payload: { delta } }, { fence: true }));
      }
      if (id === 'commentsSidebar' && options.commentsSidebar) {
        options.commentsSidebar.toggle();
        return { ok: true, status: options.commentsSidebar.control === 'internal' ? 'executed' : 'requested' };
      }
      if (id === 'zoom') {
        options = { ...options, zoom: (args as { scale: number }).scale };
        options.onZoom?.(options.zoom);
        publish();
        return { ok: true, status: 'executed' };
      }
      if (id === 'tableGridlines') {
        options = { ...options, tableGridlines: options.tableGridlines !== true };
        options.onTableGridlines?.(options.tableGridlines === true);
        publish();
        return { ok: true, status: 'executed' };
      }
      if (id === 'imageWrap') {
        const result = await options.onImageWrap?.((args as DocxCommandArgs['imageWrap']).wrap);
        if (result && typeof result === 'object' && 'ok' in result) return result;
        return result === false ? { ok: false, failure: { code: 'command-failed', message: 'Image wrap is unavailable.' } } : { ok: true, status: 'executed' };
      }
      if (id === 'imageTransform') {
        const result = await options.onImageTransform?.((args as DocxCommandArgs['imageTransform']).action);
        if (result && typeof result === 'object' && 'ok' in result) return result;
        return result === false ? { ok: false, failure: { code: 'command-failed', message: 'Image transform is unavailable.' } } : { ok: true, status: 'executed' };
      }
      return options.perform?.(id, args, clipboardText) ?? { ok: false, failure: { code: 'unsupported-command', message: translate('commands.reasons.unsupportedCommand') } };
    },
    capture: (target) => {
      const current = capture();
      return current ? { document: current, identity: { ...current.viewStore.getSnapshot().identity },
        selection: target === 'selection' ? structuredClone(current.viewStore.getSnapshot().workerSelection) : undefined } : null;
    },
    resume: (origin) => {
      const captured = origin as typeof origin & { identity: PeerlessViewSnapshot['identity']; selection?: DocxCommandSelection | null };
      if (captured.document !== binding || !binding || !sameIdentity(captured.identity, binding.viewStore.getSnapshot().identity)) return 'document-replaced';
      return captured.selection && !sameSelection(captured.selection, binding.viewStore.getSnapshot().workerSelection) ? 'target-changed' : null;
    },
    chrome: () => ({ i18n: options.i18n, isDark: options.isDark ?? false, theme: options.theme ?? null }),
    focusEditor: () => options.focus(),
    goOnReview: () => {
      // Not once the person has written or moved the caret since the decision.
      if (!stoppedAt()?.decided) return;
      const step: OwnStep = { over: false, end: Promise.resolve(null) };
      const way = walkToRevision('next', step);
      step.end = way.catch(() => {});
      ownStep = step;
      onTheWay(way, (end) => end.ok && end.status === 'executed').catch(() => {});
    },
  };
  commands.attach(commandBinding);
  commands.pasteMerged = async () => options.pasteMerged?.() ??
    { ok: false, failure: { code: 'editor-unavailable', message: translate('commands.reasons.editorUnavailable') } };
  const batchResults = new Map<number, DocxEditResult>();
  const pageNumberResults = new Map<number, { ok: true; changed: number; skipped?: string[] } | { ok: false; reason: 'no-source' | 'no-layout' | 'unsettled' | 'read-only' }>();
  const appliedBatches = new Map<{ readonly seq: number | undefined }, { binding: PeerlessEditSessionBinding; applied: (view: PeerlessViewSnapshot) => void }>();
  const commentResults = new Map<number, { id?: number; comments: Comment[] }>();
  const replacedPlaces = new Map<number, number>();
  let commentTail: Promise<unknown> = Promise.resolve();
  /** The version of the opened document, whose comments the page shows until the worker gives a list. */
  let openedVersion: number | undefined;
  /** The comment this page added last, until it shows another list. */
  let ownComment: Comment | undefined;
  let hadLiveAnchor = new Set<number>();
  const delisted = new Set<number>();
  const emptyComments: Comment[] = [];
  let displayed: { comments: Comment[]; filtered: Comment[] } | undefined;
  let commentComposerOpen = false;
  let orphanTimer: ReturnType<typeof setTimeout> | undefined;
  let orphanCheck: { view: PeerlessViewSnapshot; running: boolean; retries: number } | undefined;
  const cancelCommentCleanup = () => {
    clearTimeout(orphanTimer); orphanTimer = undefined; orphanCheck = undefined;
  };
  const resetCommentCleanup = () => {
    cancelCommentCleanup();
    hadLiveAnchor = new Set(); openedVersion = undefined; ownComment = undefined; delisted.clear(); displayed = undefined;
  };
  const transientCommentRead = (current: PeerlessEditSessionBinding, error: unknown) => {
    const code = error instanceof Error && 'code' in error ? error.code : undefined;
    return !isWorkerEngineTrap(error) && code !== 'trap' && code !== 'out-of-memory' &&
      (current.viewStore.getRecovering?.() || code === 'disposed' || code === 'superseded' || error instanceof WorkerReadSupersededError);
  };
  const seedCommentAnchors = (current: PeerlessEditSessionBinding, view: PeerlessViewSnapshot) => {
    if (options.hostComments || !engineComments().length) return;
    openedVersion ??= view.version;
    const known = hadLiveAnchor;
    const valid = () => current === binding && known === hadLiveAnchor &&
      sameIdentity(view.identity, current.viewStore.getSnapshot().identity);
    void options.read({ kind: 'commentLiveness' }).then(({ value }) => {
      if (valid()) for (const id of value.live) known.add(id);
    }).catch((error: unknown) => {
      if (!valid()) return;
      if (transientCommentRead(current, error)) scheduleCommentCleanup(current.viewStore.getSnapshot());
      else emit(options.onError, error instanceof Error ? error : new Error(String(error)));
    });
  };
  const queueCommentCleanup = () => {
    clearTimeout(orphanTimer);
    orphanTimer = setTimeout(() => {
      orphanTimer = undefined;
      void runCommentCleanup();
    }, COMMENT_CLEANUP_MS);
  };
  const runCommentCleanup = async () => {
    const current = binding;
    const pending = orphanCheck;
    if (!current || !pending || pending.running || commentComposerOpen || current.viewStore.getRecovering?.()) return;
    const { view } = pending;
    const known = hadLiveAnchor;
    const sameDocument = () => current === binding && known === hadLiveAnchor &&
      sameIdentity(current.viewStore.getSnapshot().identity, view.identity);
    const valid = () => {
      const latest = current.viewStore.getSnapshot();
      return orphanCheck === pending && sameDocument() && latest.version === view.version;
    };
    const retry = () => { if (pending.retries++ < 3) queueCommentCleanup(); };
    pending.running = true;
    try {
      const tail = commentTail;
      await tail;
      if (!valid() || commentComposerOpen || current.viewStore.getRecovering?.()) return;
      if (commentTail !== tail) { queueCommentCleanup(); return; }
      if (!engineComments().length) { orphanCheck = undefined; return; }
      const includeComments = !commentsMatch(view) || commentList!.version !== view.version;
      const { version, value } = await options.read({ kind: 'commentLiveness', includeComments });
      if (!valid() || commentComposerOpen || current.viewStore.getRecovering?.()) return;
      if (commentTail !== tail) { queueCommentCleanup(); return; }
      const latest = current.viewStore.getSnapshot();
      const expected = reviewVersionOf(latest).version;
      if (expected && expected !== version &&
        !(latest.geometry?.documentVersion === version && geometryMatchesDocument(latest))) {
        retry();
        return;
      }
      orphanCheck = undefined;
      rememberComments(current, latest, value.comments);
      const live = new Set(value.live);
      for (const id of live) known.add(id);
      const removed: Comment[] = [];
      let restored = false;
      for (const comment of engineComments()) {
        if (comment.parentId != null || live.has(comment.id)) {
          if (delisted.delete(comment.id)) restored = true;
        } else if (known.has(comment.id) && !delisted.has(comment.id)) {
          delisted.add(comment.id);
          removed.push(comment);
        }
      }
      if (!restored && !removed.length) return;
      displayed = undefined;
      for (const comment of removed) {
        if (!sameDocument()) return;
        emit(options.onCommentDelete, comment);
      }
      if (sameDocument()) emit(options.onCommentsChange, displayComments());
      if (sameDocument()) publish();
    } catch (error) {
      if (!valid()) return;
      if (transientCommentRead(current, error)) retry();
      else {
        orphanCheck = undefined;
        emit(options.onError, error instanceof Error ? error : new Error(String(error)));
      }
    } finally { pending.running = false; }
  };
  const scheduleCommentCleanup = (view: PeerlessViewSnapshot) => {
    if (options.hostComments || !engineComments().length) { cancelCommentCleanup(); return; }
    orphanCheck = { view, running: false, retries: 0 };
    queueCommentCleanup();
  };
  let commentList: { binding: PeerlessEditSessionBinding; identity: PeerlessViewSnapshot['identity']; version: number; comments: Comment[] } | null = null;
  const commentsMatch = (view: PeerlessViewSnapshot) => commentList?.binding === binding &&
    sameIdentity(commentList.identity, view.identity) && commentList.version <= view.version;
  const rememberComments = (current: PeerlessEditSessionBinding, view: PeerlessViewSnapshot, comments: Comment[] | undefined) => {
    const latest = current.viewStore.getSnapshot();
    if (!comments || current !== binding || !sameIdentity(view.identity, latest.identity) || view.version !== latest.version) return;
    if (commentList?.binding === current && sameIdentity(commentList.identity, view.identity) && commentList.version > view.version) return;
    const first = comments.length > 0 && !engineComments().length;
    commentList = { binding: current, identity: { ...view.identity }, version: view.version, comments };
    ownComment = undefined;
    if (first) scheduleCommentCleanup(view);
  };
  const flushComments = async () => {
    const current = ready();
    await commentTail;
    if (current !== binding) throw new WorkerReadSupersededError('Document was replaced');
    return flush();
  };
  const commentRound = <T>(refused: () => T, operation: (current: PeerlessEditSessionBinding) => Promise<T>, failed: (error: Error) => T = refused): Promise<T> => {
    const origin = binding;
    const pending = commentTail.then(async () => {
      const env = environment();
      if (!origin || origin !== binding || env.readOnly || env.mode === 'viewing') return refused();
      try {
        const current = await flush();
        return origin === current ? await operation(current) : refused();
      } catch (error) {
        const reported = error instanceof Error ? error : new Error(String(error));
        emit(options.onError, reported);
        return failed(reported);
      }
    });
    commentTail = pending.catch(() => null);
    return pending;
  };
  /** Resolves how many of the places were replaced, or null when the document changed before. */
  const replaceMatches = async (payload: Extract<PeerlessInputIntent, { kind: 'replaceMatches' }>['payload']): Promise<number | null> => {
    const { result, seq } = await settleTicket(ready(), ready().commands.submit({ kind: 'replaceMatches', payload }, { fence: true }));
    const places = seq === undefined ? undefined : replacedPlaces.get(seq);
    if (seq !== undefined) replacedPlaces.delete(seq);
    return result.ok ? places ?? 0 : result.failure.message === 'stale-version' ? null : 0;
  };
  const commentTicket = async (current: PeerlessEditSessionBinding, intent: PeerlessInputIntent) => {
    const { result, seq } = await settleTicket(current, current.commands.submit(intent, { fence: true }));
    const comment = seq === undefined ? undefined : commentResults.get(seq);
    if (seq !== undefined) commentResults.delete(seq);
    return { result, comment: result.ok && result.status === 'executed' && binding === current ? comment : undefined };
  };
  const engineComments = (): Comment[] =>
    (snapshot.view && commentsMatch(snapshot.view) ? commentList!.comments : options.comments?.() ?? emptyComments);
  const displayComments = () => {
    const comments = engineComments();
    if (!displayed || displayed.comments !== comments) displayed = { comments, filtered: withoutOrphanedComments(comments, delisted) };
    return displayed.filtered;
  };
  const knownComments = () => options.hostComments ?? engineComments();
  const commentsChanged = (current: PeerlessEditSessionBinding, receipt: { comments: Comment[] } | undefined, change: (comments: Comment[]) => Comment[]) => {
    const next = options.hostComments ? change(options.hostComments) : receipt && withoutOrphanedComments(receipt.comments, delisted);
    if (next && binding === current) emit(options.onCommentsChange, next);
  };
  const hostOnly = (commentId: number) => !!options.hostComments?.some(comment => comment.id === commentId);
  const addComment = async (current: PeerlessEditSessionBinding, payload: Extract<PeerlessInputIntent, { kind: 'addComment' }>['payload']) => {
    const { result, comment } = await commentTicket(current, { kind: 'addComment', payload });
    const added = comment?.comments.find(entry => entry.id === comment.id);
    if (added) {
      if (!options.hostComments) ownComment = added;
      commentsChanged(current, comment, comments => [...comments, added]);
    }
    return { result, added: added ?? null };
  };
  type AddedComment = { result: DocxCommandResult; added: Comment | null };
  /** The worker's own answer to an add decides, `executed` was added, `noop` was not; an app that holds the comments itself needs the receipt too. */
  const addedResult = ({ result, added }: AddedComment): DocxCommandResult =>
    result.ok && !added && (options.hostComments || result.status !== 'executed') ? failedComment : result;
  const moved = (result: DocxCommandResult) => !result.ok && result.failure.message === 'stale-version';
  /** Repeats a comment command the document moved under. The worker refuses such a command whole, so none is done twice. */
  const untilCurrent = async <T extends { result: DocxCommandResult }>(attempt: (again: boolean) => Promise<T>, limit = COMMENT_TRIES): Promise<T> => {
    for (let tries = 1; ; tries += 1) {
      try {
        const last = await attempt(tries > 1);
        if (tries === limit || !moved(last.result)) return last;
      } catch (error) {
        if (tries === limit || !(error instanceof Error) || error.message !== 'Worker read was superseded') throw error;
      }
    }
  };
  const insertComment = (request: DocxCommentInsertion): Promise<number | null> => commentRound(() => null, async current => (await untilCurrent(async (): Promise<AddedComment> => {
    const target = await query({ kind: 'commentInsertionRange', paraId: request.paraId,
      ...(request.search === undefined ? {} : { search: request.search }) });
    if (!target.value || 'status' in target.value || current !== binding) return { result: failedComment, added: null };
    return addComment(current, { ranges: [target.value], author: request.author, date: new Date().toISOString(), body: request.text, expectVersion: target.version });
  })).added?.id ?? null);
  const reply = (commentId: number, text: string, author: string) => commentRound<AddedComment>(() => ({ result: refusedComment(), added: null }), current => untilCurrent(async () => {
    const target = await query({ kind: 'reviewTarget', target: { kind: 'comment', id: commentId } });
    if (current !== binding) return { result: replacedComment, added: null };
    if (!target.value?.ranges.length) {
      if (target.value || !hostOnly(commentId)) return { result: unknownComment, added: null };
      const added: Comment = { id: hostCommentId([...knownComments(), ...commentList?.comments ?? []]), author, date: new Date().toISOString(), parentId: commentId,
        content: [{ type: 'paragraph', formatting: {}, content: [{ type: 'run', formatting: {}, content: [{ type: 'text', text }] }] }] };
      commentsChanged(current, undefined, comments => [...comments, added]);
      return { result: { ok: true, status: 'executed' }, added };
    }
    return addComment(current, { ranges: target.value.ranges, author, date: new Date().toISOString(), body: text,
      parentId: target.value.id, expectVersion: target.version });
  }), error => ({ result: { ok: false, failure: { code: 'command-failed', message: error.message } }, added: null }));
  /** Adds a reply anchored where its parent is; null when the parent does not exist or the editor is read-only. */
  const replyToComment = async (commentId: number, text: string, author: string): Promise<number | null> => (await reply(commentId, text, author)).added?.id ?? null;
  const refusedComment = (): DocxCommandResult => {
    const env = environment();
    return { ok: false, failure: env.mode === 'viewing' ? { code: 'viewing-mode', message: 'The editor is viewing.' }
      : env.readOnly ? { code: 'read-only', message: 'The editor is read-only.' } : { code: 'document-replaced', message: 'Document was replaced.' } };
  };
  const unknownComment: DocxCommandResult = { ok: false, failure: { code: 'command-failed', message: 'unknown-comment' } };
  const replacedComment: DocxCommandResult = { ok: false, failure: { code: 'document-replaced', message: 'Document was replaced.' } };
  const changedComment: DocxCommandResult = { ok: false, failure: { code: 'target-changed', message: 'changed-comment' } };
  /** Whether the thread of `root`, replies to replies too, holds nothing now that `shown` did not; what is gone from it may be missing. */
  const threadShown = (shown: readonly Comment[], now: readonly Comment[], root: number) => {
    const words = ({ id, author, content, blockContent }: Comment) => JSON.stringify([id, author, getCommentText(content), blockContent && getCommentText(blockContent)]);
    const seen = new Set(shown.map(words));
    const thread = new Set([root]);
    for (let size = 0; size < thread.size;) {
      size = thread.size;
      for (const { id, parentId } of [...shown, ...now]) if (parentId != null && thread.has(parentId)) thread.add(id);
    }
    return now.every(comment => !thread.has(comment.id) || seen.has(words(comment)));
  };
  /**
   * Changes comments in turn, the root of their thread last. Tried again, behind the first of them, or with a list from before the last
   * edit, one changes only while the thread holds nothing the page did not show; `answered` lets the comment the page just added pass. An
   * app that holds the comments itself may show others: there each gets its one try.
   */
  const changeComments = (commentIds: number[], intent: (id: string, expectVersion: string) => PeerlessInputIntent,
    change: (comments: Comment[], changed: number[]) => Comment[], answered = false): Promise<DocxCommandResult> => {
    const shown = options.hostComments ? null : engineComments();
    const root = commentIds.at(-1)!;
    const listed = snapshot.view && commentsMatch(snapshot.view) ? commentList!.version : openedVersion;
    const since = shown?.some(({ id }) => id === root) ? listed : undefined;
    return commentRound(refusedComment, async current => {
      let receipt: { comments: Comment[] } | undefined;
      const changed: number[] = [];
      for (const [index, commentId] of commentIds.entries()) {
        let id: string | undefined;
        const step = await untilCurrent(async (again): Promise<Awaited<ReturnType<typeof commentTicket>>> => {
          let version = '';
          if (id === undefined) {
            const target = await query({ kind: 'reviewTarget', target: { kind: 'comment', id: commentId } });
            if (current !== binding) return { result: replacedComment, comment: undefined };
            if (!target.value) return { result: unknownComment, comment: undefined };
            ({ value: { id }, version } = target as typeof target & { value: { id: string } });
          }
          const { identity, version: before } = current.viewStore.getSnapshot();
          if (shown && (again || index > 0 || (since !== undefined && since !== before))) {
            const now = await options.read({ kind: 'commentLiveness', includeComments: true });
            if (current !== binding) return { result: replacedComment, comment: undefined };
            const comments = now.value.comments ?? [];
            if (!comments.some(comment => comment.id === commentId)) return { result: unknownComment, comment: undefined };
            if (!threadShown(answered && ownComment ? [...shown, ownComment] : shown, comments, root)) {
              // The page shows from now on what came in, so the next press is about that.
              if (!commentList || commentList.version <= before) commentList = { binding: current, identity: { ...identity }, version: before, comments };
              ownComment = undefined;
              publish();
              return { result: changedComment, comment: { comments } };
            }
            version = now.version;
          }
          return commentTicket(current, intent(id, version));
        }, shown ? undefined : 1);
        if (step.result === replacedComment) return replacedComment;
        if (step.result === unknownComment) {
          if (hostOnly(commentId)) { changed.push(commentId); continue; }
          if (commentId !== root) continue;
        }
        if (!step.result.ok) {
          if (changed.length) commentsChanged(current, step.comment ?? receipt, comments => change(comments, changed));
          return step.result;
        }
        receipt = step.comment ?? receipt;
        changed.push(commentId);
      }
      commentsChanged(current, receipt, comments => change(comments, changed));
      return { ok: true, status: 'executed' };
    }, error => ({ ok: false, failure: { code: 'command-failed', message: error.message } }));
  };
  /** Marks a comment done or open again through the worker command queue. */
  const setCommentDone = (commentId: number, done: boolean) => changeComments([commentId],
    (id, expectVersion) => ({ kind: 'updateComment', payload: { id, patch: { done }, expectVersion } }),
    comments => comments.map(comment => comment.id === commentId ? { ...comment, done: done || undefined } : comment), done);
  /** Removes a comment through the worker command queue. */
  const removeComment = (commentId: number) => changeComments([commentId],
    (id, expectVersion) => ({ kind: 'removeComment', payload: { id, expectVersion } }),
    comments => comments.filter(comment => comment.id !== commentId));
  const removeThread = (commentId: number) => changeComments(
    [...knownComments().filter(comment => comment.parentId === commentId).map(comment => comment.id), commentId],
    (id, expectVersion) => ({ kind: 'removeComment', payload: { id, expectVersion } }),
    (comments, removed) => comments.filter(comment => !removed.includes(comment.id) && !(removed.includes(commentId) && comment.parentId === commentId)));
  const commentable = (range: YrsStoryRange | null): range is YrsStoryRange => !!range && (range.story === 'body' || range.story.startsWith('body:')) &&
    (range.start.paraId !== range.end.paraId || range.start.offset !== range.end.offset);
  const editable = () => { const env = environment(); return !env.readOnly && env.mode !== 'viewing'; };
  /** Captures the current body selection a new comment anchors; null when nothing commentable is selected. */
  const beginComment = async (): Promise<WorkerCommentDraft | null> => {
    if (!binding || snapshot.status !== 'ready' || !editable()) return null;
    const current = await flush();
    const selection = current.viewStore.getSnapshot().workerSelection;
    if (!selection) return null;
    const target = await query({ kind: 'commentSelectionRange', selection });
    if (!commentable(target.value) || current !== binding || !editable() || JSON.stringify(target.selection) !== JSON.stringify(selection)) return null;
    return { binding: current, selection: structuredClone(selection) };
  };
  const notTextChange: DocxCommandResult = { ok: false, failure: { code: 'command-failed', message: 'Replies are supported only on tracked text changes in the document body.' } };
  /**
   * The body range of a change's first run of inserted or deleted text; null when the change is anything else or the run
   * holds an object. An object reads as U+FFFC, as its inner text or as nothing, and takes one offset. Deleted text must be
   * found whole at its own offset, as a search never crosses an object.
   */
  const changedTextRange = async (change: number): Promise<{ version: string; range: YrsStoryRange } | null> => {
    const pair = revisions?.binding === binding ? revisions?.value?.entries.find(entry => entry.revisionId === change)?.insertionRevisionId : undefined;
    const { version, value } = await query({ kind: 'readRevisions' });
    const sites = (value ?? []).filter(({ revisionId }) => [change, pair].includes(yrsIdToNumericId(revisionId)));
    if (sites.some(({ kind, range }) => ['trIns', 'trDel', 'tableIns', 'tableDel'].includes(kind) || !(range.story === 'body' || range.story.startsWith('body:')))) return null;
    const [first, ...rest] = sites.filter(({ kind }) => kind === 'insertion' || kind === 'deletion');
    if (!first) return null;
    const run = [first];
    for (const site of rest) {
      const { story, end } = run.at(-1)!.range;
      if (site.range.story === story && site.range.start.paraId === end.paraId && site.range.start.offset === end.offset) run.push(site);
    }
    const range = { ...first.range, end: run.at(-1)!.range.end };
    if (range.start.paraId !== range.end.paraId || !commentable(range)) return null;
    for (const { kind, range: { story, start, end } } of run) {
      const length = end.offset - start.offset;
      const selection = { anchor: { story, ...start }, focus: { story, ...end } };
      if (kind === 'deletion') {
        const deleted = (await query({ kind: 'clipboardSlice', selection, cells: null })).value?.text ?? '';
        const found = (await query({ kind: 'searchText', query: deleted, caseSensitive: true })).value?.matches ?? [];
        const match = found.find(entry => entry.story === story && entry.paraId === start.paraId && entry.start === start.offset);
        if (!match || (deleted.length !== length && match.displayTo - match.displayFrom !== length)) return null;
        continue;
      }
      const { value: inserted } = await query({ kind: 'rawSelectionInfo', selection });
      if (!inserted || selectedUnits(inserted).length !== length || inserted.selectedText.includes('\uFFFC')) return null;
    }
    return { version, range };
  };
  const invalidRange: DocxCommandResult = { ok: false, failure: { code: 'command-failed', message: 'invalid-range' } };
  const failedComment: DocxCommandResult = { ok: false, failure: { code: 'command-failed', message: 'Worker command failed.' } };
  /** Runs a comment sidebar action and reports it to the host callbacks the way the hybrid editor does. */
  const comment = async (action: WorkerCommentAction): Promise<DocxCommandResult> => {
    const author = options.author ?? 'User';
    const target = action.kind === 'add' || action.kind === 'changeReply' ? undefined : knownComments().find(entry => entry.id === action.id);
    if (action.kind === 'add' || action.kind === 'changeReply') {
      const { result, added } = await commentRound<AddedComment>(() => ({ result: refusedComment(), added: null }), current => untilCurrent(async () => {
        if (action.kind === 'changeReply') {
          const target = await changedTextRange(action.id);
          if (current !== binding) return { result: replacedComment, added: null };
          if (!target) return { result: notTextChange, added: null };
          return addComment(current, { ranges: [target.range], author, date: new Date().toISOString(), body: action.text, expectVersion: target.version });
        }
        if (current !== action.draft.binding) return { result: replacedComment, added: null };
        const target = await query({ kind: 'commentSelectionRange', selection: action.draft.selection });
        if (current !== binding) return { result: replacedComment, added: null };
        if (!commentable(target.value)) return { result: invalidRange, added: null };
        return addComment(current, { ranges: [target.value], author, date: new Date().toISOString(), body: action.text, expectVersion: target.version });
      }), error => ({ result: { ok: false, failure: { code: 'command-failed', message: error.message } }, added: null }));
      if (added) emit(options.onCommentAdd, added);
      return addedResult({ result, added });
    }
    if (action.kind === 'reply') {
      const { result, added } = await reply(action.id, action.text, author);
      if (added && target) emit<[Comment, Comment]>(options.onCommentReply && (([value, parent]: [Comment, Comment]) => options.onCommentReply?.(value, parent)), [added, target]);
      return addedResult({ result, added });
    }
    if (action.kind === 'delete') {
      const result = await removeThread(action.id);
      if (result.ok && target) emit(options.onCommentDelete, target);
      return result;
    }
    const result = await setCommentDone(action.id, action.kind === 'resolve');
    if (result.ok && action.kind === 'resolve' && target) emit(options.onCommentResolve, { ...target, done: true });
    return result;
  };
  const getComments = (): Comment[] => snapshot.status !== 'ready' ? [] : structuredClone(options.hostComments ?? displayComments());
  /** Selects a comment's or revision's first anchored range and scrolls it into view; false when it does not exist. */
  const revealReviewTarget = (target: DocxReviewTarget, found?: YrsStoryRange): Promise<boolean> =>
    (found ? options.scrollToReviewTarget?.(target, found) : options.scrollToReviewTarget?.(target)) ?? Promise.resolve(false);
  /** Goes to a tracked change with `reveal`, which selects it in one step, and remembers it as the one the person is at unless they go elsewhere meanwhile. */
  const stopAt = async (revisionId: string, reveal: () => Promise<boolean>) => {
    const admission = binding?.admission;
    if (!admission) return { reached: await reveal(), elsewhere: false };
    const [from, before] = [atChange, caretInputsOf(admission)];
    const here = atRevision(admission, before + 1, revisionId);
    atChange = here;
    let reached = false;
    try {
      reached = await reveal();
    } finally {
      const inputs = caretInputsOf(admission);
      // A decision made meanwhile on its card stands.
      if (atChange === here) atChange = reached && inputs > before && inputs <= here.inputs ? atRevision(admission, inputs, revisionId) : from;
    }
    if (reached) publish();
    return { reached, elsewhere: caretInputsOf(admission) > here.inputs };
  };
  /** Where a comment or revision stands, with sticky positions that follow what others edit until it is selected; null when it is gone or cannot be held. */
  const heldPlace = async (target: DocxReviewTarget, until: number,
    look: (request: { kind: 'reviewTarget'; target: DocxReviewTarget }) => Promise<{ version: string; value: DocxDocumentReadValues['reviewTarget'] }> = request => options.read(request)): Promise<YrsStoryRange | null> => {
    const held = (at: YrsStoryRange['start'], sticky: Uint8Array) => ({ ...at, sticky });
    for (;;) {
      const { version, value } = await look({ kind: 'reviewTarget', target });
      const place = value?.ranges[0];
      if (!place || !options.readAt) return place ?? null;
      const locs = [place.start, place.end].map(at => ({ story: place.story, ...at }));
      const anchors = await options.readAt({ kind: 'stickyAnchors', locs, version }, version);
      const [start, end] = anchors.status === 'ok' ? anchors.value : [];
      if (start && end) return { story: place.story, start: held(place.start, start.encoded), end: held(place.end, end.encoded) };
      if (anchors.status === 'ok' || Date.now() >= until) return null;
    }
  };
  /** Goes to a tracked change that a program or its dot names; false when the document changes while it is looked up. */
  const goToChange = (revisionId: string): Promise<boolean> => {
    const target = { kind: 'revision', revisionId } as const;
    if (!binding) return revealReviewTarget(target);
    return onTheWay((async () => {
      let place: YrsStoryRange | null = null;
      try {
        if (ownStep && !await endOwnStep()) return false;
        const current = await flush();
        const inputs = caretInputsOf(current.admission);
        place = await heldPlace(target, Date.now() + REVIEW_WALK_MS, readVersioned);
        if (binding !== current || caretInputsOf(current.admission) !== inputs) return false;
      } catch (error) {
        if (error instanceof WorkerReadSupersededError) return false;
      }
      return place ? (await stopAt(revisionId, () => revealReviewTarget(target, place))).reached : revealReviewTarget(target);
    })(), Boolean);
  };
  /**
   * Selects the tracked change behind or before the one the toolbar stopped at, or before or behind the selection. An edit of somebody else can overtake that; then the way to the same
   * change is taken again, or to the one that takes its place. The person's next input ends it. With `step`, the editor's own, the change is not selected, so that a letter typed there takes nothing away.
   */
  const walkToRevision = async (direction: 'next' | 'previous', step?: OwnStep): Promise<DocxCommandResult> => {
    const { admission } = ready();
    let inputs = caretInputsOf(admission);
    const current = await flush();
    const selection = current.viewStore.getSnapshot().workerSelection ?? null;
    const request = { kind: 'adjacentRevision', selection, direction } as const;
    const until = Date.now() + REVIEW_WALK_MS;
    const from = stoppedAt();
    const inTurn = from ? changesStillInTurn(revisionOrder(), from, direction) : [];
    let revisionId: string | undefined;
    for (let again = false; ; again = true) {
      const last = Date.now() >= until;
      const { version } = current.viewStore.getSnapshot();
      const kept = revisionId !== undefined;
      // The change is looked up by its id, so each answer may come from a later document than the one before.
      revisionId ??= inTurn.shift() ?? (await options.read(request)).value?.revisionId;
      const target = revisionId === undefined ? null : { kind: 'revision', revisionId } as const;
      const found = target && await heldPlace(target, until);
      if (current !== binding) return { ok: false, failure: { code: 'document-replaced', message: 'Document was replaced.' } };
      if (step?.over || caretInputsOf(admission) !== inputs) return { ok: true, status: 'noop' };
      if (target && found) {
        // A letter somebody types right behind the change would join the selection, so the last try only places the caret.
        const place = last || step ? { ...found, end: found.start } : found;
        const { reached, elsewhere } = await stopAt(target.revisionId, () => revealReviewTarget(target, place));
        inputs = caretInputsOf(admission);
        if (step && !elsewhere) step.inputs = inputs;
        if (reached) return { ok: true, status: 'executed' };
        if (elsewhere) return { ok: true, status: 'noop' };
      } else {
        revisionId = undefined;
        if (kept || (inTurn.length && !last)) continue;
      }
      if (current !== binding) return { ok: false, failure: { code: 'document-replaced', message: 'Document was replaced.' } };
      const view = current.viewStore.getSnapshot();
      if (view.version === version || last) {
        return again && revisionId !== undefined && view.editState?.currentRevisionId === revisionId ? { ok: true, status: 'executed' }
          : { ok: false, failure: { code: 'command-failed', message: 'Worker command failed.' } };
      }
      await new Promise(resolve => setTimeout(resolve, REVIEW_WALK_PAUSE_MS));
    }
  };
  const batchPolicy = (request: DocxEditRequest) => {
    const env = environment();
    if (env.readOnly || env.mode === 'viewing') return { ok: false as const, version: request.expectVersion, failure: { code: 'read-only' as const, message: 'The editor is read-only' } };
    const stepIndex = request.steps.findIndex(step => !('suggest' in step && step.suggest));
    if (env.mode === 'suggesting' && stepIndex >= 0) return { ok: false as const, version: request.expectVersion, failure: { code: 'invalid-step' as const, stepIndex, message: 'Suggesting mode requires suggest metadata' } };
    return null;
  };
  /** `applied` runs with the view that first shows the batch applied, before that view is published. */
  const applyEdits = async (request: DocxEditRequest, authorize: () => unknown = () => null, applied?: (view: PeerlessViewSnapshot) => void) => {
    const current = await flush();
    const denied = authorize();
    if (denied) return denied as DocxEditResult;
    const policy = batchPolicy(request);
    if (policy) return policy;
    const admitted = current.commands.submit({ kind: 'applyEdits', payload: { request } }, { fence: true });
    if (admitted.status !== 'submitted') return { ok: false as const, version: request.expectVersion, failure: { code: 'read-only' as const, message: 'Worker batch was not admitted' } };
    if (applied) appliedBatches.set(admitted.ticket, { binding: current, applied });
    const outcome = await admitted.ticket.ack.finally(() => appliedBatches.delete(admitted.ticket));
    if (binding !== current) throw new Error('Document was replaced');
    const receipt = outcome.seq === undefined ? undefined : batchResults.get(outcome.seq);
    if (outcome.seq !== undefined) batchResults.delete(outcome.seq);
    if (receipt) return receipt;
    return { ok: false as const, version: request.expectVersion, failure: { code: (outcome.reason ?? 'unsupported') as import('@betteroffice/docx/yrs').DocxEditFailureCode, message: outcome.reason ?? 'Worker batch failed' } };
  };
  const refreshPageNumbersResult = async (current: PeerlessEditSessionBinding, ticket: Extract<PeerlessAdmissionResult, { status: 'submitted' }>['ticket']): ReturnType<DocxEditorRef['refreshPageNumbers']> => {
    const outcome = await ticket.ack;
    if (binding !== current) throw new Error('Document was replaced');
    const receipt = outcome.seq === undefined ? undefined : pageNumberResults.get(outcome.seq);
    if (outcome.seq !== undefined) pageNumberResults.delete(outcome.seq);
    if (receipt) return receipt;
    return { ok: false, reason: outcome.reason === 'read-only' ? 'read-only' : 'unsupported' };
  };
  const refreshPageNumbers: DocxEditorRef['refreshPageNumbers'] = async () => {
    if (mode() === 'suggesting') return { ok: false, reason: 'suggesting' };
    if (options.readOnly === true || mode() === 'viewing') return { ok: false, reason: 'read-only' };
    const current = await flush();
    if (mode() === 'suggesting') return { ok: false, reason: 'suggesting' };
    const env = environment();
    if (env.readOnly || env.mode === 'viewing') return { ok: false, reason: 'read-only' };
    const admitted = current.commands.submit({ kind: 'refreshPageNumbers', payload: {} }, { fence: true });
    if (admitted.status === 'held') {
      const released = await admitted.released;
      if (released.status !== 'submitted') return { ok: false, reason: released.status === 'ignored' && released.reason === 'read-only' ? 'read-only' : 'unsupported' };
      return refreshPageNumbersResult(current, released.ticket);
    }
    if (admitted.status !== 'submitted') return { ok: false, reason: admitted.reason === 'read-only' ? 'read-only' : 'unsupported' };
    return refreshPageNumbersResult(current, admitted.ticket);
  };
  /** Resolves with the view once pending input is applied and `settled` holds for what is shown. */
  const whenLayout = (settled: (view: PeerlessViewSnapshot) => boolean, timeoutMs: number) => new Promise<PeerlessViewSnapshot>((resolve, reject) => {
    let current: PeerlessEditSessionBinding | null = null;
    let flushed = false;
    let stop: (() => void) | undefined;
    const settle = (error: Error | null) => {
      clearTimeout(timeout); waits.delete(check); stop?.(); stop = undefined;
      if (error) reject(error); else resolve(current!.viewStore.getSnapshot());
    };
    const check = () => {
      if (closed) return settle(new Error('Editor was closed'));
      if (snapshot.error) return settle(snapshot.error);
      if (current) {
        if (binding !== current) return settle(new Error('Document was replaced'));
        const view = current.viewStore.getSnapshot();
        if (flushed && view.geometry && !view.geometry.layoutProvisional && settled(view)) settle(null);
        return;
      }
      if (snapshot.status !== 'ready' || !binding) return;
      const opened = binding;
      current = opened;
      void flushAdmittedInput(opened).then(() => {
        if (!waits.has(check)) return;
        flushed = true; stop = opened.viewStore.subscribe(check); check();
      }, (error: unknown) => { if (waits.has(check)) settle(error instanceof Error ? error : new Error(String(error))); });
    };
    const timeout = setTimeout(() => settle(new Error('Layout timed out')), timeoutMs);
    waits.add(check);
    check();
  });
  const whenLayoutComplete: DocxEditorRef['whenLayoutComplete'] = async ({ timeoutMs = 30000 } = {}) =>
    (await whenLayout((view) => view.presentedThroughSeq >= view.throughSeq, timeoutMs)).geometry?.pages.length ?? 0;
  const tableNotShown = (origin: PeerlessEditSessionBinding | null): DocxCommandResult => ({ ok: false, failure: binding === origin
    ? { code: 'command-failed', message: 'The table is not laid out yet.' } : { code: 'document-replaced', message: 'Document was replaced.' } });
  const unlessPending = (origin: PeerlessEditSessionBinding | null, result: DocxCommandResult) =>
    result.ok || result.failure.message !== 'layout-pending' ? result : tableNotShown(origin);
  const tellRefused = (result: DocxCommandResult) => {
    if (!result.ok && result.failure.code !== 'document-replaced') options.onTableChangeRefused?.();
    return result;
  };
  /** Whether the current document is laid out in time. */
  const tableShown = () => whenLayout(geometryMatchesDocument, TABLE_LAYOUT_WAIT_MS).then(() => true, () => false);
  /** The table cells that are selected. Extending them with the keyboard leaves both ends of the text selection. */
  const selectedCells = () => {
    const context = snapshot.view?.editState?.tableContext;
    return context && JSON.stringify([context.story, context.tableIndex, context.rowIndex, context.columnIndex, context.cells]);
  };
  /** Why a table command is not allowed any more after a wait. */
  const deniedNow = (action: DocxCommandArgs['tableAction']): DocxCommandResult | null => {
    const state = commands.store.getState('tableAction', action);
    return state.enabled ? null : { ok: false, failure: state.disabledReason };
  };
  let shownTableTurn: Promise<unknown> = Promise.resolve();
  /**
   * Runs `change` once the table is laid out, one after another, as each needs the layout the one before
   * leads to. Refused when other cells are selected meanwhile or the document may not be edited any more.
   */
  const onShownTable = (action: DocxCommandArgs['tableAction'], change: (at: { selection?: DocxCommandSelection }) => Promise<DocxCommandResult>) => {
    const originBinding = binding;
    const before = snapshot.view?.workerSelection;
    const cells = selectedCells();
    const run = async (): Promise<DocxCommandResult> => {
      if (binding !== originBinding || !await tableShown()) return tableNotShown(originBinding);
      const selection = snapshot.view?.workerSelection;
      if (before && (!sameParagraphs(before, selection) || cells !== selectedCells())) {
        return { ok: false, failure: { code: 'target-changed', message: 'Table selection changed.' } };
      }
      return deniedNow(action) ?? unlessPending(originBinding, await change(selection ? { selection } : {}));
    };
    const done = shownTableTurn.then(run);
    shownTableTurn = done.catch(() => {});
    return done;
  };
  const exportStructuredWithPages: DocxEditorRef['exportStructuredWithPages'] = async (config) => {
    const current = await opened();
    await flush();
    const view = current.viewStore.getSnapshot();
    let request: string | null = null;
    let superseded = false;
    const assertCurrent = () => { if (binding !== current) throw new WorkerReadSupersededError('Document was replaced'); };
    const moved = (): WorkerPageExportResult => {
      superseded = true;
      return { ok: false, version: view.editState?.documentVersion ?? view.geometry?.documentVersion ?? '',
        failure: { code: 'stale-document', target: null, message: 'The document changed while exporting.' } };
    };
    const attempt = async (): Promise<WorkerPageExportResult> => {
      assertCurrent();
      request = options.layoutRequest?.() ?? null;
      if (request === null) return { ok: false, version: view.editState?.documentVersion ?? '',
        failure: { code: 'layout-unavailable', target: null, message: 'The fonts this document uses are not loaded yet.' } };
      try {
        const value = await read({ kind: 'exportStructuredWithPages', options: config, currentRequest: request, workerFonts: true });
        assertCurrent();
        return JSON.parse(value) as WorkerPageExportResult;
      } catch (error) {
        assertCurrent();
        if (error instanceof WorkerReadSupersededError) return moved();
        throw error;
      }
    };
    const showsMarkup = () => {
      if (request === null) return false;
      const preview = (JSON.parse(request) as { renderEnv?: { revisionPreview?: object } }).renderEnv?.revisionPreview;
      return !preview || Object.keys(preview).length === 0;
    };
    let result = await attempt();
    if (config.expectLayoutVersion !== undefined || superseded) return result;
    if (!result.ok && (LAYOUT_REFUSALS.has(result.failure.code) ||
      (result.failure.code === 'unsupported-revision-layout' && showsMarkup()))) {
      await whenLayoutComplete({ timeoutMs: VIEWER_LAYOUT_WAIT_MS }).catch(() => {});
      assertCurrent();
      result = await attempt();
      if (superseded) return result;
    }
    const deadline = Date.now() + LAYOUT_WAIT_MS;
    while (!result.ok && LAYOUT_REFUSALS.has(result.failure.code) && Date.now() < deadline) {
      await new Promise(resolve => setTimeout(resolve, LAYOUT_POLL_MS));
      result = await attempt();
      if (superseded) return result;
    }
    return result;
  };
  let openText: (() => Promise<void>) | null = null;
  const save = async (mode: 'manual' | 'autosave') => {
    // An automatic save leaves the text somebody is typing in a field where it is.
    if (mode === 'manual') await openText?.();
    const current = await flushComments();
    let info: DocxEditorSaveInfo | undefined;
    const result = await options.save?.(report => { info = report; });
    if (current !== binding) throw new Error('Document was replaced');
    if (!result) return null;
    if (!options.onSave) return mode === 'autosave' ? null : result;
    options.onSave(result, {
      keptUnchanged: info?.keptUnchanged,
      structureDropped: info?.structureDropped,
    });
    return result;
  };
  const getProposals = () => proposalRound(presentedProposals);
  const implemented = {
    commands: commands.store,
    insertComment,
    insertCommentReply: replyToComment,
    resolveComment: (commentId) => { void setCommentDone(commentId, true); },
    getComments,
    proposeChanges: request => mutateProposal({ kind: 'propose', payload: request }),
    setProposalStates: request => mutateProposal({ kind: 'setProposalStates', payload: request }),
    withdrawProposals: request => mutateProposal({ kind: 'withdrawProposals', payload: request }),
    getProposals,
    readProposals: async () => ({ ...await getProposals(), ok: true as const }),
    validateEdits: async (request) => { await flush(); return batchPolicy(request) ?? read({ kind: 'validateEdits', request }); },
    applyEdits: (request) => applyEdits(request),
    readPositionAtPoint: (x, y) => options.readPositionAtPoint?.(x, y) ?? Promise.resolve(null),
    whenLayoutComplete,
    exportStructuredWithPages,
    flushPendingInput: async () => { await flushComments(); },
    version: async () => (await readVersioned({ kind: 'readParagraphs', request: { view: 'accepted', paraIds: [] } }, flushComments)).version,
    readDocument: async () => {
      const { version, value } = await readVersioned({ kind: 'document' }, flushComments);
      return { version, document: value };
    },
    readParagraphs: (request) => read({ kind: 'readParagraphs', request }),
    readRevisions: async () => {
      const { version, value } = await readVersioned({ kind: 'readRevisions' });
      return { version, revisions: groupRevisions(value) };
    },
    readReview: async () => {
      const { version, value } = await readVersioned({ kind: 'readReview' }, flushComments);
      return groupReview(version, options.hostComments
        ? { ...value, comments: hostReviewComments(options.hostComments, value.comments) } : value);
    },
    getParagraphIdentities: () => read({ kind: 'paragraphIdentities' }),
    resolveParagraphAnchors: async (anchors) => {
      const current = await flush();
      const result = await options.read({ kind: 'resolveParagraphAnchors', anchors: [...anchors] });
      if (current !== binding) throw new Error('Document was replaced');
      return { version: result.version, ...result.value };
    },
    search: (query, config) => options.search?.search(query, config) ?? Promise.reject(new Error('Worker search is unavailable')),
    searchNext: () => options.search?.searchNext() ?? null,
    searchPrevious: () => options.search?.searchPrevious() ?? null,
    searchGoTo: (index) => options.search?.searchGoTo(index) ?? null,
    clearSearch: () => options.search?.clearSearch(),
    getSearchState: () => options.search?.getSearchState() ?? null,
    onSearchChange: (listener) => options.search?.onSearchChange(listener) ?? (() => {}),
    findText: (request) => read({ kind: 'findText', request }),
    readSelectionInfo: async () => {
      const current = await flush();
      const result = await readWorkerSelection({ binding: current, isCurrent: () => binding === current,
        readSelection: (selection) => read({ kind: 'rawSelectionInfo', selection }) });
      return result?.info ?? null;
    },
    clearSelection: async () => {
      const current = await flush();
      if (current !== binding) throw new WorkerReadSupersededError('Document was replaced');
      const focus = current.viewStore.getSnapshot().workerSelection?.focus;
      if (!focus) return;
      const result = await settleCommand(current, current.commands.submit(
        { kind: 'select', payload: { selection: { anchor: focus, focus } } }, { source: 'selection', fence: true }
      ));
      if (!result.ok) throw new Error(result.failure.message);
    },
    findParagraphs: (query, config) => read({ kind: 'findParagraphs', query, ...config }),
    listContentControls: (config) => read({ kind: 'listContentControls', options: config ?? {} }),
    findContentControls: (query, config) => read({ kind: 'findContentControls', query, options: config ?? {} }),
    readShape: async (config) => {
      const current = await flush();
      const { version, value } = await readVersioned({ kind: 'shape', ...(config?.id === undefined
        ? { selection: structuredClone(current.viewStore.getSnapshot().workerSelection) } : { id: config.id }) });
      return { version, shape: value };
    },
    save: () => save('manual'),
    loadDocumentBuffer: (buffer) => {
      resetMissingPackReport();
      return options.loadBuffer?.(buffer) ?? Promise.reject(new Error('Worker loading is unavailable'));
    },
    loadDocument: (document) => {
      resetMissingPackReport();
      void options.loadDocument?.(document).catch(() => {});
    },
    print: () => { void options.print?.().catch(() => {}); },
    refreshPageNumbers,
    openPrintPreview: () => { void options.print?.(true).catch(() => {}); },
    getCurrentPage: () => options.currentPage?.() ?? 1,
    getTotalPages: () => snapshot.view?.geometry?.pages.length ?? 0,
    scrollToPage: (number) => options.scrollToPage?.(number),
    scrollToParagraph: (...args) => options.scrollToParagraph?.(...args) ?? Promise.resolve(false),
    scrollToRange: (range) => options.scrollToRange?.(range) ?? Promise.resolve(false),
    scrollToComment: (commentId) => Number.isSafeInteger(commentId) ? revealReviewTarget({ kind: 'comment', id: commentId }) : Promise.resolve(false),
    scrollToChange: (revisionId) => goToChange(String(revisionId)),
    focus: () => options.focus(),
    blur: () => options.blur?.(),
    setZoom: (zoom) => { if (!Number.isFinite(zoom) || zoom <= 0) return;
      options = { ...options, zoom }; options.onZoom?.(zoom); publish(); },
    getZoom: () => options.zoom,
    getMemoryStats: memoryStats,
    onDocumentChange: (listener) => { changes.add(listener); return () => { changes.delete(listener); }; },
    onSelectionChange: (listener) => { selections.add(listener); return () => { selections.delete(listener); }; },
  } satisfies Partial<DocxEditorRef>;
  const syncRef = new Proxy(implemented as DocxEditorRef, {
    get(target, member) {
      if (member in target) return Reflect.get(target, member);
      return () => { throw new PeerlessSyncApiError(String(member)); };
    },
  });
  const viewer = () => options.readOnly === true || mode() === 'viewing';
  const viewerRef = routeViewerRefAccess(syncRef, viewer, {
    getPositionAtPoint: () => null,
    onContentChange: () => () => {},
    proposeChange: request => {
      if (!options.allowHostProposals || (!request.search && !request.replaceWith)) return false;
      const captured = { ...request };
      void proposalRound(async current => {
        const identities = await query({ kind: 'paragraphIdentities' });
        const paragraph = identities.value.paragraphs.find(({ session }) => session?.paraId === captured.paraId &&
          (session.story === 'body' || session.story.startsWith('body:')))?.session;
        const intent: ProposalIntent = { kind: 'propose', payload: {
          expectVersion: identities.version,
          proposals: [{ id: crypto.randomUUID(), paragraph: { kind: 'session', sessionId: identities.value.sessionId,
            story: paragraph?.story ?? 'body', paraId: captured.paraId },
          suggest: { author: captured.author, date: new Date().toISOString() },
          ...(captured.search ? { op: 'replaceText', search: captured.search, replaceWith: captured.replaceWith }
            : { op: 'insertText', at: 'end', text: captured.replaceWith }) }],
        } };
        return paragraph ? applyProposal(current, intent) : proposalFailure(current, intent, 'missing-target');
      }).then(result => {
        if (!result.ok) throw new Error(result.failure.message ?? result.failure.code);
      }).catch(error => emit(options.onError, error instanceof Error ? error : new Error(String(error))));
      return true;
    },
  });
  const ref = new Proxy(viewerRef, {
    get: (target, member) => member in target ? Reflect.get(target, member) : Reflect.get(syncRef, member),
  });
  return {
    commands, ref, read, readAt, query, applyQuery, submit, replaceMatches, navigateCell, environment, applyEdits, reviewSnapshot, describedReview, revealReviewTarget, goToChange, markedRevision,
    autosave: () => save('autosave'),
    /** Has `write` write the text that stands in an open field ahead of each manual save, until the returned function is called. */
    onManualSave: (write: () => Promise<void>) => { openText = write; return () => { if (openText === write) openText = null; }; },
    replyToComment, setCommentDone, removeComment, beginComment, comment,
    displayComments,
    commentComposer(open: boolean) {
      if (open === commentComposerOpen) return;
      commentComposerOpen = open;
      if (!open && orphanTimer === undefined) void runCommentCleanup();
    },
    review: async () => readReview(await flush()),
    getSnapshot: () => snapshot,
    subscribe,
    /** @internal Stable across frames that change only paint epochs or display page content. */
    getShellSnapshot: () => shellSnapshot,
    /** @internal Notifies when shell state changes; full frame consumers use subscribe. */
    subscribeShell(listener: () => void) { shellListeners.add(listener); return () => { shellListeners.delete(listener); }; },
    update(next: Options) {
      const controlChanged = !!next.hostComments !== !!options.hostComments;
      options = next; translate = translation(next); syncBorderPen();
      if (controlChanged) {
        resetCommentCleanup();
        if (binding && snapshot.view) seedCommentAnchors(binding, snapshot.view);
      }
      if (snapshot.mode !== mode()) publish(); else { updateAuthor(); commands.refresh(); }
      reportMemory();
    },
    opening(document?: unknown) {
      if (document === undefined || document !== documentKey) replace();
      documentKey = document;
      reset('opening');
    },
    preview(frame: ResidentEngineWorkerFrame) {
      if (snapshot.status !== 'opening') return;
      snapshot = { ...snapshot, preview: frame, previewPainted: false }; publish();
    },
    previewPresented(frame: ResidentEngineWorkerFrame) {
      if (snapshot.preview !== frame || snapshot.status !== 'opening') return;
      snapshot = { ...snapshot, previewPainted: true }; publish();
    },
    painted,
    announceReady,
    stalled(error: Error) {
      if (snapshot.status === 'opening') for (const fail of [...waiting]) fail(error);
    },
    failOpening(error: Error) {
      if (snapshot.status === 'opening') { snapshot = { ...snapshot, error }; publish(); }
    },
    toolbarMetadata(result: PeerlessWorkerQuery<'toolbarMetadata'> | null) {
      const origin = result && queryOrigins.get(result);
      const view = binding?.viewStore.getSnapshot();
      if (!result) metadata = null;
      else if (origin && origin.binding === binding && view && sameIdentity(origin.identity, view.identity) && origin.version === view.version) {
        metadata = { binding: origin.binding, version: origin.version, value: result.value };
        defaultText = result.value.defaultText;
      }
      commands.refresh();
    },
    revisions(review: PeerlessWorkerQuery<'reviewSnapshot'> | null, sidebar: PeerlessWorkerQuery<'sidebar'> | null) {
      if (!review?.value || !currentQuery(review) || (sidebar && (!currentQuery(sidebar) || sidebar.version !== review.version))) return;
      const value = workerRevisions(review.value, sidebar?.value ?? null);
      if (!value) return;
      const key = JSON.stringify([[...value.ids], value.navigation, value.entries, [...value.anchors]]);
      const read = revisionRead.value;
      const caughtUp = read && (review.version === read.version || queryOrigins.get(review)!.version > read.viewVersion);
      if (caughtUp) revisionRead.value = null;
      const { version } = review, { identity } = queryOrigins.get(review)!;
      if (revisions?.binding === binding && revisions.key === key) {
        revisions = { ...revisions, version, identity };
        if (caughtUp) commands.refresh();
        return;
      }
      revisions = { binding: binding!, key, value, version, identity };
      publish();
    },
    trackedChanges: () => revisions?.binding === binding ? revisions?.value ?? null : null,
    /** Sends decisions on the tracked changes as they are listed now, however late each is sent. */
    pressTrackedChanges: () => {
      const press = { version: listedVersion() };
      return <T>(send: () => T): T => {
        pressed = press;
        try { return send(); } finally { pressed = null; }
      };
    },
    fontChoices(families: string[]) { fontFamilies = [...families]; publish(); },
    fontEnvironment(event: DocxFontEnvironmentEvent) {
      if (event.phase !== 'ready' || event.revision <= fontRevision || snapshot.status === 'empty' || snapshot.status === 'failed') return;
      fontRevision = event.revision; fontFamilies = [...event.families]; publish(); emit(options.onFontsLoaded, undefined);
    },
    memory(samples: WasmModuleMemory[]) { workerMemory = samples.map(sample => ({ ...sample })); reportMemory(); },
    empty() { replace(); documentKey = undefined; reset('empty'); },
    fail(error: Error, recoveryFailed = binding !== null) { replace(); reset('failed', error, recoveryFailed); },
    attach(next: PeerlessEditSessionBinding) {
      if (next === binding) return;
      clearRevisionRead();
      let interruptedCleanup = orphanCheck !== undefined;
      cancelCommentCleanup();
      unsubscribe?.(); binding = next;
      const accept = () => {
        if (binding !== next) return;
        const view = next.viewStore.getSnapshot();
        const previous = snapshot.view;
        const identityChanged = previous && !sameIdentity(previous.identity, view.identity);
        const newDocument = previous && previous.identity.session !== view.identity.session;
        if (newDocument) resetCommentCleanup();
        if (identityChanged) openedVersion = undefined;
        if (!commentsMatch(view)) commentList = null;
        if (view.editState?.batch) {
          batchResults.set(view.editState.batch.seq, view.editState.batch.result);
          if (batchResults.size > 256) batchResults.delete(batchResults.keys().next().value!);
        }
        if (view.editState?.pageNumbers) {
          pageNumberResults.set(view.editState.pageNumbers.seq, view.editState.pageNumbers.result);
          if (pageNumberResults.size > 256) pageNumberResults.delete(pageNumberResults.keys().next().value!);
        }
        if (view.editState?.replaced) {
          replacedPlaces.set(view.editState.replaced.seq, view.editState.replaced.places);
          if (replacedPlaces.size > 256) replacedPlaces.delete(replacedPlaces.keys().next().value!);
        }
        for (const comment of [view.editState?.comment, view.editState?.commentChange]) {
          if (!comment || comment === snapshot.view?.editState?.comment || comment === snapshot.view?.editState?.commentChange) continue;
          rememberComments(next, view, comment.comments);
          if (!options.hostComments && 'id' in comment && typeof comment.id === 'number') hadLiveAnchor.add(comment.id);
          commentResults.set(comment.seq, comment);
          if (commentResults.size > 256) commentResults.delete(commentResults.keys().next().value!);
        }
        if (identityChanged) fontRevision = 0;
        const ready = view.presentedThroughSeq >= 0;
        if (identityChanged || (!ready && snapshot.status === 'ready')) clearRevisionRead();
        const presented = ready && view.geometry?.pages.some(page => page.displayPage?.unbuilt !== true);
        snapshot = { ...snapshot, status: ready ? 'ready' : 'opening', view, error: null, mode: mode(),
          preview: ready ? null : snapshot.preview, readyFor: presented || snapshot.readyFor === next ? next : null };
        if (!previous || newDocument) seedCommentAnchors(next, view);
        else if (identityChanged || view.version !== previous.version || interruptedCleanup ||
          (orphanCheck && orphanTimer === undefined &&
            (reviewVersionOf(view).version !== reviewVersionOf(previous).version ||
              view.geometry?.documentVersion !== previous.geometry?.documentVersion))) {
          scheduleCommentCleanup(view);
        }
        interruptedCleanup = false;
        syncBorderPen();
        const batch = view.editState?.batch;
        if (batch?.result.ok) {
          for (const [ticket, own] of appliedBatches) {
            if (own.binding !== next || ticket.seq !== batch.seq) continue;
            appliedBatches.delete(ticket);
            emit(own.applied, view);
          }
        }
        publish(true);
        if (presented) painted();
        if (previous && view.version !== previous.version) {
          const change = { version: String(view.version) };
          emit(options.onDocumentChange, change);
          for (const listener of changes) emit(listener, change);
        }
        if ((previous || view.workerSelection) &&
          (JSON.stringify(previous?.workerSelection) !== JSON.stringify(view.workerSelection) ||
            JSON.stringify(previous?.editState?.toolbar) !== JSON.stringify(view.editState?.toolbar))) selectionChanged(view);
      };
      const stop = next.viewStore.subscribe(accept);
      const stopRecovering = next.viewStore.subscribeRecovering?.(() => {
        if (orphanCheck && orphanTimer === undefined && !next.viewStore.getRecovering?.()) {
          scheduleCommentCleanup(next.viewStore.getSnapshot());
        }
      });
      unsubscribe = () => { stop(); stopRecovering?.(); };
      accept();
    },
    detach(previous: PeerlessEditSessionBinding) {
      if (binding !== previous) return;
      replace();
      reset('empty');
    },
    dispose() {
      resetCommentCleanup(); clearRevisionRead(); unsubscribe?.(); binding = null; batchResults.clear(); pageNumberResults.clear(); commentResults.clear(); replacedPlaces.clear(); appliedBatches.clear();
      closed = true; closeReadyDocument(); publish(); commands.detach(commandBinding); listeners.clear(); shellListeners.clear(); changes.clear(); selections.clear();
    },
  };
}

/** A free number for a comment only the app holds: far above those each session counts up from the document's, and at random, as another person may answer at the same moment. */
function hostCommentId(used: readonly Comment[]): number {
  for (;;) {
    const id = 2 ** 30 + (crypto.getRandomValues(new Uint32Array(1))[0]! >>> 3);
    if (!used.some(comment => comment.id === id)) return id;
  }
}

function sameIdentity(first: PeerlessViewSnapshot['identity'], second: PeerlessViewSnapshot['identity']) {
  return first.session === second.session && first.incarnation === second.incarnation && first.epoch === second.epoch;
}

function sameSelection(first: DocxCommandSelection, second: DocxCommandSelection | null | undefined) {
  return second && (['anchor', 'focus'] as const).every(key => first[key].story === second[key].story &&
    first[key].paraId === second[key].paraId && first[key].offset === second[key].offset);
}

/** Like `sameSelection`, but typing in between may have moved the caret. */
function sameParagraphs(first: DocxCommandSelection, second: DocxCommandSelection | null | undefined) {
  return second && (['anchor', 'focus'] as const).every(key => first[key].story === second[key].story && first[key].paraId === second[key].paraId);
}

function workerStyleOptions(styles: DocxDocumentReadValues['toolbarMetadata']['styles'], translate: DocxCommandEnvironment['translate']): DocxCommandEnvironment['styles'] {
  return (styles.length ? styles : DEFAULT_STYLES).map(style => {
    const nameKey = DEFAULT_STYLES.find(option => option.styleId === style.styleId)?.nameKey;
    const preview: NonNullable<DocxCommandEnvironment['styles'][number]['preview']> = {};
    if (style.fontSize != null) preview.fontSize = style.fontSize / 2;
    if (style.bold != null) preview.bold = style.bold;
    if (style.italic != null) preview.italic = style.italic;
    if (style.color != null) preview.color = style.color;
    return { args: { styleId: style.styleId }, label: nameKey ? translate(nameKey) : style.name,
      ...(Object.keys(preview).length ? { preview } : {}) };
  });
}

function translation(options: Options) {
  const strings = deepMerge(en as Record<string, unknown>, options.i18n as Record<string, unknown> | undefined) as LocaleStrings;
  return createT(strings, typeof options.i18n?._lang === 'string' ? options.i18n._lang : 'en');
}
