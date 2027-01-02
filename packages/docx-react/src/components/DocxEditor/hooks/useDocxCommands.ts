import { readClipboardFragment } from '../internals/clipboardHtml';
import { useEffect, useMemo, useRef, useState } from 'react';
import { createT, deepMerge } from '@betteroffice/docx-i18n/runtime';
import { en } from '@betteroffice/docx-i18n/en';
import type { LocaleStrings, Translations } from '@betteroffice/docx-i18n';
import type { ImageLayoutTarget } from '@betteroffice/docx/docx';
import { captureInlinePositionEmuFromDisplayList } from '@betteroffice/docx/layout/render';
import type { DisplayList, DisplayListQueries } from '@betteroffice/docx/layout/render';
import { createYrsSidebarProjection, yrsIdToNumericId } from '@betteroffice/docx/layout/render';
import type { createStyleResolver } from '@betteroffice/docx/styles';
import type { ColorValue, Document, Theme } from '@betteroffice/docx/types/document';
import { resolveParagraphStyleOptions } from '@betteroffice/docx/utils/stylePreview';
import {
  inheritedTableLook,
  isLockedContentRefusal,
  keepSelection,
  keptSelection,
  shapeRefusal,
  equationRefusal,
  sameYrsSelection,
  tableStyleOptions,
  type DocxTableStyleOption,
  type YrsChangeTarget,
  type YrsKeptSelection,
  type YrsRevisionInfo,
  type YrsSession,
  type YrsStoryRange,
} from '@betteroffice/docx/yrs';
import {
  createDocxCommandController,
  DocxCommandAdmissionError,
  type DocxCommandBinding,
  type DocxCommandController,
  type DocxCommandOrigin,
  type DocxDeferredCommand,
  type DocxDeferredTarget,
} from '../../../commands/createDocxCommandStore';
import {
  contributedCommandGate,
  type DocxCommandEnvironment,
  type DocxCommandControl,
  type DocxRevisionEnvironment,
  type DocxSelectionEnvironment,
} from '../../../commands/evaluate';
import type {
  DocxCommandArgs,
  DocxCommandId,
  DocxCommandOption,
  DocxCommandResult,
  DocxTableAction,
} from '../../../commands/types';
import type { useFindReplace } from '../../dialogs/FindReplaceDialog';
import type { useHyperlinkDialog } from '../../dialogs/HyperlinkDialog';
import { openReportIssue } from '../../reportIssue';
import { DEFAULT_FONTS, type FontOption } from '../../ui/FontPicker';
import { getPrimaryFontFamily } from '../../ui/fontPickerValue';
import { normalizeFontFamilies } from '../../ui/normalizeFontFamilies';
import { DEFAULT_STYLES } from '../../ui/StylePicker';
import type { EditorMode } from '../internals/editing-modes';
import { editorStyles } from '../internals/editorStyles';
import { readSessionVersion } from '../internals/layoutProvenance';
import type { PagedEditorRef } from '../PagedEditor';
import {
  yrsHyperlinkAtSelection,
  yrsSelectedText,
  yrsTableSelectionStories,
} from '../yrsCommands';
import type { YrsToolbarSelection } from '../yrsToolbar';
import type { DocxPrintJob } from './useFileIO';
import type {
  PagedEditorCommandBridge,
  PagedEditorSelectedImage,
} from './usePagedEditorRefApi';
import { workerOpenReplicaPending } from '../internals/workerOpenReplica';
import { changeBeside, changesStillInTurn } from '../../../../../../shared/office-session/docxReview';

/** Outcome of the built-in save workflow. */
export type DocxSaveOutcome = 'saved' | 'requested' | 'failed';

/** Table routing result: changed, unchanged, or a dialog opened. */
export type DocxTableActionOutcome = boolean | 'opened';

type StyleResolver = ReturnType<typeof createStyleResolver>;

/** Everything the command binding reads from the editor, refreshed every render. */
export interface DocxCommandInputs {
  experimentalWorkerOpen?: boolean;
  pagedEditorRef: React.RefObject<PagedEditorRef | null>;
  bridgeRef: React.RefObject<PagedEditorCommandBridge | null>;
  isLoading: boolean;
  parseError: string | null;
  document: Document | null;
  session: YrsSession | null;
  readOnly: boolean;
  viewerSession?: boolean;
  mode: EditorMode;
  modeControlled: boolean;
  onModeChange: ((mode: EditorMode) => void) | undefined;
  setEditingMode: (mode: EditorMode) => void;
  sidebarOpen: boolean;
  sidebarControlled: boolean;
  sidebarHasSetter: boolean;
  setShowCommentsSidebar: React.Dispatch<React.SetStateAction<boolean>>;
  setExpandedSidebarItem: React.Dispatch<React.SetStateAction<string | null>>;
  zoom: number;
  setZoom: (zoom: number) => void;
  showFileOpen: boolean;
  showHelpMenu: boolean;
  partEditing: boolean;
  /** Whether others edit the document too. */
  shared?: boolean;
  fontFamilies: ReadonlyArray<string | FontOption> | undefined;
  documentFonts: readonly FontOption[];
  theme: Theme | null;
  i18n: Translations | undefined;
  isDark: boolean;
  displayListQueries: DisplayListQueries | null;
  getCachedStyleResolver: (styles: Parameters<typeof createStyleResolver>[0]) => StyleResolver;
  hyperlinkDialog: ReturnType<typeof useHyperlinkDialog>;
  findReplace: ReturnType<typeof useFindReplace>;
  save: () => Promise<DocxSaveOutcome>;
  /** Opens the print window while the user gesture is still active. */
  reservePrint: () => DocxPrintJob;
  /** The display list once it shows the document as it is now. */
  renderedDisplayList: () => Promise<DisplayList>;
  openDocument: () => void;
  /** Opens the image picker; `insert` places the chosen picture. */
  pickImage: (insert: DocxImageInsert) => void;
  tableAction: (action: DocxTableAction) => DocxTableActionOutcome;
  openImageProperties: (image: PagedEditorSelectedImage) => void;
  openPageSetup: () => void;
  openParagraphSpacing: () => void;
  openWatermark: () => void;
  refreshTrackedChanges: (session: YrsSession) => void;
}

const IMMEDIATE_COMMANDS: ReadonlySet<DocxCommandId> = new Set<DocxCommandId>([
  'editingMode',
  'commentsSidebar',
  'tableGridlines',
  'open',
  'save',
  'print',
  'find',
  'replace',
  'reportIssue',
  'zoom',
  'cut',
  'copy',
  'paste',
  'pasteAsPlainText',
  'selectAll',
  'insertImage',
  'imageProperties',
  'pageSetup',
  'watermark',
]);

const CELL_STORY = /:t\d+:r\d+c\d+/;

function clipboardRefused(env: DocxCommandEnvironment): DocxCommandResult {
  return {
    ok: false,
    failure: { code: 'command-failed', message: env.translate('commands.reasons.commandFailed') },
  };
}

/** Inserts a decoded picture at the selection its picker was opened for. */
export type DocxImageInsert = (
  image: Readonly<Record<string, unknown>>
) => Promise<DocxCommandResult>;

/** Dialogs a command opens and a later submission completes. */
export type DocxCommandDialog =
  | 'link'
  | 'linkPopup'
  | 'imageProperties'
  | 'splitCell'
  | 'tableProperties'
  | 'pageSetup'
  | 'paragraphSpacingDialog'
  | 'watermark'
  | 'replace';

const DIALOG_COMMANDS: {
  readonly [D in DocxCommandDialog]: readonly [DocxCommandId, unknown, DocxDeferredTarget];
} = {
  link: ['insertLink', null, 'selection'],
  linkPopup: ['insertLink', null, 'selection'],
  imageProperties: ['imageProperties', null, 'document'],
  splitCell: ['tableAction', 'splitCell', 'selection'],
  tableProperties: ['tableAction', { type: 'openTableProperties' }, 'selection'],
  pageSetup: ['pageSetup', null, 'document'],
  paragraphSpacingDialog: ['paragraphSpacingDialog', null, 'selection'],
  watermark: ['watermark', null, 'document'],
  replace: ['replace', null, 'document'],
};

interface EditorOrigin extends DocxCommandOrigin {
  readonly document: YrsSession;
  readonly selection: YrsKeptSelection | null;
  readonly cells: readonly [string, string] | null;
  readonly pasteTargetChanged?: (current: YrsSession | null) => boolean;
}

function sameCells(a: readonly [string, string] | null, b: readonly [string, string] | null) {
  return a === b || (a !== null && b !== null && a[0] === b[0] && a[1] === b[1]);
}

function control(controlled: boolean, hasSetter: boolean): DocxCommandControl {
  return controlled ? (hasSetter ? 'host' : 'fixed') : 'internal';
}

/** `executed` when something changed, else `noop`. */
export function commandOutcome(changed: boolean): DocxCommandResult {
  return { ok: true, status: changed ? 'executed' : 'noop' };
}

const executed = commandOutcome;

const OPENED: DocxCommandResult = { ok: true, status: 'opened' };

function finiteNumber(value: unknown): number | null {
  return typeof value === 'number' && Number.isFinite(value) ? value : null;
}

/** Word's wrap target for projected image attributes. */
export function imageWrapTarget(attrs: Readonly<Record<string, unknown>>): ImageLayoutTarget | null {
  const wrapType = typeof attrs.wrapType === 'string' ? attrs.wrapType : 'inline';
  if (attrs.displayMode === 'float' && attrs.cssFloat === 'left') return 'squareLeft';
  if (attrs.displayMode === 'float' && attrs.cssFloat === 'right') return 'squareRight';
  switch (wrapType) {
    case 'inline':
    case 'square':
    case 'tight':
    case 'through':
    case 'topAndBottom':
    case 'behind':
    case 'inFront':
      return wrapType;
    default:
      return null;
  }
}

function styleOptions(
  document: Document | null,
  t: (key: Parameters<ReturnType<typeof createT>>[0]) => string
): DocxCommandOption<'paragraphStyle'>[] {
  const resolved = resolveParagraphStyleOptions(document?.package.styles?.styles);
  const source = resolved.length > 0 ? resolved : DEFAULT_STYLES;
  return source.map((style) => {
    const nameKey = DEFAULT_STYLES.find((option) => option.styleId === style.styleId)?.nameKey;
    const preview: NonNullable<DocxCommandOption['preview']> = {};
    if (style.fontSize != null) preview.fontSize = style.fontSize / 2;
    if (style.bold != null) preview.bold = style.bold;
    if (style.italic != null) preview.italic = style.italic;
    if (style.color != null) preview.color = style.color;
    return {
      args: { styleId: style.styleId },
      label: nameKey ? t(nameKey) : style.name,
      ...(Object.keys(preview).length > 0 ? { preview } : {}),
    };
  });
}

function fontOptions(
  fontFamilies: ReadonlyArray<string | FontOption> | undefined,
  documentFonts: readonly FontOption[]
): DocxCommandOption<'fontFamily'>[] {
  const fonts = normalizeFontFamilies(fontFamilies) ?? DEFAULT_FONTS;
  const listed = new Set(fonts.map((font) => font.name.toLowerCase()));
  const option = (font: FontOption, group: string): DocxCommandOption<'fontFamily'> => ({
    args: { family: getPrimaryFontFamily(font.fontFamily) || font.name },
    label: font.name,
    preview: { fontFamily: font.fontFamily, group },
  });
  return [
    ...documentFonts
      .filter((font) => !listed.has(font.name.toLowerCase()))
      .map((font) => option(font, 'document')),
    ...fonts.map((font) => option(font, font.category ?? 'other')),
  ];
}

interface RevisionIndex {
  session: YrsSession;
  version: string;
  ids: ReadonlySet<string>;
  navigation: DocxRevisionEnvironment[];
  spans: { revisionId: string; story: string; start: number; end: number }[];
}

function revisionIndex(session: YrsSession, version: string): RevisionIndex {
  const revisions = session.listRevisions();
  const projection = createYrsSidebarProjection(session);
  const ids = new Set(revisions.map((revision) => revision.revisionId));
  const navigation: DocxRevisionEnvironment[] = [];
  const spans: RevisionIndex['spans'] = [];
  const seen = new Set<string>();
  for (const revision of revisions) {
    const story = revision.range.story;
    try {
      spans.push({
        revisionId: revision.revisionId,
        // The caret in a cell means a change of the cell's own, not the one of a row around it.
        story: revision.story,
        start:
          session.locateParagraph(story, revision.range.start.paraId).start +
          revision.range.start.offset,
        end:
          session.locateParagraph(story, revision.range.end.paraId).start +
          revision.range.end.offset,
      });
    } catch {
      continue;
    }
    if (seen.has(revision.revisionId)) continue;
    const point = projection.locToDisplayPoint({ story, ...revision.range.start });
    if (!point || point.hfRid) continue;
    seen.add(revision.revisionId);
    navigation.push({ revisionId: revision.revisionId, position: point.position });
  }
  navigation.sort((a, b) => a.position - b.position);
  return { session, version, ids, navigation, spans };
}

function listedReviewStamp(stamp: unknown, ids: ReadonlySet<string>): boolean {
  if (!stamp || typeof stamp !== 'object' || Array.isArray(stamp)) return false;
  const value = stamp as Record<string, unknown>;
  const identity = 'info' in value ? value.info : value;
  if (!identity || typeof identity !== 'object' || Array.isArray(identity)) return false;
  const fields = identity as Record<string, unknown>;
  const id = 'id' in fields ? fields.id : fields.revisionId;
  if (typeof id === 'string') return ids.has(id);
  return typeof id === 'number' && Number.isSafeInteger(id) && !Object.is(id, -0) && ids.has(String(id));
}

function listedReviewPropertyChanges(changes: unknown, ids: ReadonlySet<string>): boolean {
  return Array.isArray(changes) && changes.every((stamp) => listedReviewStamp(stamp, ids));
}

function fullReviewRange(
  session: YrsSession,
  story: string,
  revisions: readonly YrsRevisionInfo[]
): YrsStoryRange | null {
  // Structural deletions can move paragraph boundaries or discard cell stories between accepts.
  if (revisions.some(({ kind }) => kind === 'pPrDel' || kind === 'trDel' || kind === 'tableDel')) {
    return null;
  }
  const ids = new Set(revisions.map(({ revisionId }) => revisionId));
  const segments = session.storySegments(story);
  const last = segments.at(-1);
  if (last?.kind !== 'pilcrow') return null;

  let first: string | undefined;
  let offset = 0;
  for (const segment of segments) {
    const { attributes } = segment;
    if (
      ('ins' in attributes && !listedReviewStamp(attributes.ins, ids)) ||
      ('del' in attributes && !listedReviewStamp(attributes.del, ids)) ||
      ('rPrChange' in attributes && !listedReviewPropertyChanges(attributes.rPrChange, ids))
    ) return null;

    if (segment.kind === 'pilcrow') {
      const { paraId, properties } = segment;
      if (
        !paraId || 'del' in attributes || 'pPrDel' in properties ||
        ('pPrIns' in properties && !listedReviewStamp(properties.pPrIns, ids)) ||
        ('pPrChange' in properties && !listedReviewPropertyChanges(properties.pPrChange, ids))
      ) return null;

      if (segment === last) {
        // The range ends before the final paragraph mark.
        if ('ins' in attributes || 'pPrIns' in properties || 'pPrChange' in properties) return null;
        break;
      }
      if (paraId === last.paraId) return null;
      first ??= paraId;
      offset = 0;
    } else if (segment.kind === 'text') {
      offset += segment.text.length;
    } else {
      // Table and inline control payloads can carry nested revisions.
      if (segment.embedKind === 'table' || segment.embedKind === 'sdt') return null;
      offset += 1;
    }
  }
  if (first === undefined && offset === 0) return null;
  return {
    story,
    start: { paraId: first ?? last.paraId, offset: 0 },
    end: { paraId: last.paraId, offset },
  };
}

function selectionEnvironment(
  toolbar: YrsToolbarSelection,
  inputs: DocxCommandInputs
): DocxSelectionEnvironment {
  const { context } = toolbar;
  let fontFamily = context.fontFamily;
  let halfPoints = context.fontSize;
  const defaults = context.paragraphProperties.defaultTextFormatting;
  if (halfPoints == null && defaults && typeof defaults === 'object') {
    const size = (defaults as { fontSize?: unknown }).fontSize;
    halfPoints =
      finiteNumber(size) ??
      (size && typeof size === 'object' ? finiteNumber((size as { size?: unknown }).size) : null);
  }
  const styles = editorStyles(inputs.document);
  if ((!fontFamily || halfPoints == null) && styles && context.styleId) {
    const resolved = inputs.getCachedStyleResolver(styles).resolveParagraphStyle(context.styleId);
    fontFamily ||=
      resolved.runFormatting?.fontFamily?.ascii ?? resolved.runFormatting?.fontFamily?.hAnsi ?? null;
    halfPoints ??= resolved.runFormatting?.fontSize ?? null;
  }
  return {
    context,
    fontFamily: fontFamily || null,
    fontSize: halfPoints == null ? null : halfPoints / 2,
  };
}

export interface DocxCommandsHandle {
  controller: DocxCommandController;
  /** Opens `dialog` outside a command, capturing its document and target now. */
  open(dialog: DocxCommandDialog): void;
  /** Finishes `dialog` against the document and target it opened for. */
  complete(
    dialog: DocxCommandDialog,
    write: () => DocxCommandResult | Promise<DocxCommandResult>
  ): Promise<DocxCommandResult>;
}

interface DocxCommandBindingHandle extends DocxCommandsHandle {
  /** The tracked change the toolbar stopped at, for the card that opens. */
  markedRevision(): string | undefined;
  /** A program went to a tracked change: the toolbar means it, also when another one has the same place. */
  stopAtRevision(revisionId: string | number): void;
  acceptReviewChanges(revisionIds: readonly number[]): Promise<void>;
}

/** Creates the editor's command store and binds it to live editor state. */
export function useDocxCommandBinding(inputs: DocxCommandInputs, showTableGridlines?: boolean): DocxCommandBindingHandle {
  const [controller] = useState(createDocxCommandController);
  const tableGridlines = useRef(showTableGridlines === true);
  /** The tracked change the toolbar stopped at or decided, and the list it stood in, for as long as the selection stays: several changes can share one place. */
  const stop = useRef<{ session: YrsSession; selection: string | null; revisionId: string; order: readonly string[]; decided: boolean } | null>(null);
  useEffect(() => {
    tableGridlines.current = showTableGridlines === true;
    controller.refresh();
  }, [controller, showTableGridlines]);
  const tableStyleCache = useRef<{ key: unknown; options: DocxTableStyleOption[] } | null>(null);
  const latest = useRef(inputs);
  latest.current = inputs;
  const documentVersion = useRef(0);
  const revisions = useRef<RevisionIndex | null>(null);
  const continuations = useRef(new Map<DocxCommandDialog, DocxDeferredCommand>());
  const openDialog = useRef((dialog: DocxCommandDialog): void => {
    const [id, args, target] = DIALOG_COMMANDS[dialog];
    continuations.current.set(dialog, controller.defer(id, args as never, target));
  }).current;

  const translation = useMemo(() => {
    const merged = deepMerge(
      en as Record<string, unknown>,
      inputs.i18n as Record<string, unknown> | undefined
    ) as LocaleStrings;
    return createT(merged, typeof inputs.i18n?._lang === 'string' ? inputs.i18n._lang : 'en');
  }, [inputs.i18n]);
  const translationRef = useRef(translation);
  translationRef.current = translation;

  const styleCache = useRef<{
    key: unknown;
    t: unknown;
    options: DocxCommandOption<'paragraphStyle'>[];
  } | null>(null);
  const fontCache = useRef<{
    families: unknown;
    documentFonts: unknown;
    options: DocxCommandOption<'fontFamily'>[];
  } | null>(null);

  const binding = useMemo<DocxCommandBinding>(() => {
    const bridge = () => latest.current.bridgeRef.current;
    const viewer = () => latest.current.viewerSession || latest.current.pagedEditorRef.current?.isWorkerViewer?.() === true;
    const capturePasteTarget = (session: YrsSession | null) => {
      const target = () =>
        JSON.stringify([
          documentVersion.current,
          readSessionVersion(session),
          session?.selection() ?? null,
          session?.cellSelection() ?? null,
        ]);
      const opened = target();
      return (current: YrsSession | null) => current !== session || target() !== opened;
    };

    const selectionOf = (session: YrsSession) => JSON.stringify(session.selection());
    const stoppedAt = (session: YrsSession) => {
      // Once the selection has moved, coming back to the same place does not count.
      if (stop.current && (stop.current.session !== session || ![null, selectionOf(session)].includes(stop.current.selection))) stop.current = null;
      return stop.current;
    };
    const environment = (executing: boolean): DocxCommandEnvironment => {
      const current = latest.current;
      const editor = bridge();
      const authoritySession = current.session;
      const session = viewer() ? null : authoritySession;
      const t = translationRef.current;
      const status: DocxCommandEnvironment['status'] = current.isLoading
        ? 'loading'
        : current.parseError || !current.document
          ? 'empty'
          : !authoritySession || !editor || editor.session() !== authoritySession
            ? 'loading'
            : 'ready';
      let toolbar: YrsToolbarSelection | null | undefined;
      const readToolbar = () => {
        if (viewer()) return null;
        if (toolbar === undefined) toolbar = editor?.toolbarSelection(executing) ?? null;
        return toolbar;
      };
      let selectionMemo: DocxCommandEnvironment['selection'] | undefined;
      let imageMemo: DocxCommandEnvironment['image'] | undefined;
      let currentRevision: string | null | undefined;
      const index = () => {
        if (!session) return null;
        const cached = revisions.current;
        // The session's own version has moved by the time any update listener
        // runs, including one that refreshes before ours counts the update.
        const version = `${documentVersion.current}:${readSessionVersion(session) ?? ''}`;
        if (cached && cached.session === session && cached.version === version) {
          return cached;
        }
        revisions.current = revisionIndex(session, version);
        return revisions.current;
      };
      return {
        status,
        readOnly: current.readOnly,
        mode: current.mode,
        modeControl: control(current.modeControlled, current.onModeChange !== undefined),
        sidebarOpen: current.sidebarOpen,
        sidebarControl: control(current.sidebarControlled, current.sidebarHasSetter),
        tableGridlines: tableGridlines.current,
        zoom: current.zoom,
        canOpen: current.showFileOpen,
        canReportIssue: current.showHelpMenu,
        bodyStory: !current.partEditing && (editor?.rootStory() ?? 'body') === 'body',
        pendingInput: !executing && (editor?.hasPendingInput() ?? false),
        canUndo: status === 'ready' && (session?.canUndo() ?? false),
        canRedo: status === 'ready' && (session?.canRedo() ?? false),
        get selection() {
          if (selectionMemo !== undefined) return selectionMemo;
          const read = status === 'ready' ? readToolbar() : null;
          selectionMemo = read
            ? selectionEnvironment(read, current)
            : !viewer() && status === 'ready' && editor?.hasSelection()
              ? 'unsupported'
              : null;
          return selectionMemo;
        },
        get table() {
          const read = status === 'ready' ? readToolbar() : null;
          if (read?.tableContext?.isInTable) {
            const pkg = current.document?.package;
            if (tableStyleCache.current?.key !== pkg?.styles) {
              tableStyleCache.current = { key: pkg?.styles, options: tableStyleOptions(pkg?.styles, pkg?.theme) };
            }
            return {
              ...read.tableContext,
              tableLook: read.tableContext.tableLook ?? inheritedTableLook(pkg?.styles, read.tableContext.tableStyleId),
              tableStyles: tableStyleCache.current?.options,
              sharedTableStyle: current.shared,
            };
          }
          const story = session?.selection()?.head.story;
          return status === 'ready' && story && CELL_STORY.test(story)
            ? { isInTable: true, canSplitCell: true }
            : null;
        },
        get image() {
          if (imageMemo !== undefined) return imageMemo;
          const selected = !viewer() && status === 'ready' ? (editor?.selectedImage() ?? null) : null;
          imageMemo = selected ? { wrap: imageWrapTarget(selected.attrs) } : null;
          return imageMemo;
        },
        get revisions() {
          return status === 'ready' ? (index()?.navigation ?? []) : [];
        },
        get revisionIds() {
          return status === 'ready' ? (index()?.ids ?? new Set<string>()) : new Set<string>();
        },
        get currentRevisionId() {
          if (currentRevision !== undefined) return currentRevision;
          currentRevision = null;
          const at = status === 'ready' && session ? stoppedAt(session) : null;
          if (at) return (currentRevision = at.decided || !index()?.ids.has(at.revisionId) ? null : at.revisionId);
          const head = status === 'ready' ? session?.selection()?.head : null;
          const spans = head ? index()?.spans : null;
          if (session && head && spans) {
            try {
              const offset = session.locateParagraph(head.story, head.paraId).start + head.offset;
              currentRevision =
                spans.find(
                  (span) => span.story === head.story && span.start <= offset && offset <= span.end
                )?.revisionId ?? null;
            } catch {
              currentRevision = null;
            }
          }
          return currentRevision;
        },
        get styles() {
          const key = current.document?.package.styles;
          const cachedStyles = styleCache.current;
          if (cachedStyles && cachedStyles.key === key && cachedStyles.t === t) {
            return cachedStyles.options;
          }
          const options = styleOptions(current.document, t);
          styleCache.current = { key, t, options };
          return options;
        },
        get fonts() {
          const cached = fontCache.current;
          if (
            cached &&
            cached.families === current.fontFamilies &&
            cached.documentFonts === current.documentFonts
          ) {
            return cached.options;
          }
          const options = fontOptions(current.fontFamilies, current.documentFonts);
          fontCache.current = {
            families: current.fontFamilies,
            documentFonts: current.documentFonts,
            options,
          };
          return options;
        },
        translate: (key) => t(key),
      };
    };

    const format = (action: Parameters<PagedEditorCommandBridge['format']>[0]) =>
      executed(bridge()?.format(action) ?? false);

    const perform = <K extends DocxCommandId>(
      id: K,
      rawArgs: DocxCommandArgs[K],
      env: DocxCommandEnvironment,
      clipboardText?: Promise<string>
    ): DocxCommandResult | Promise<DocxCommandResult> => {
      const current = latest.current;
      const editor = bridge();
      const args = rawArgs as never;
      switch (id) {
        case 'undo':
        case 'redo':
          return executed(editor?.history(id === 'redo') ?? false);
        case 'bold':
        case 'italic':
        case 'underline':
        case 'strikethrough':
        case 'superscript':
        case 'subscript':
        case 'clearFormatting':
        case 'bulletList':
        case 'numberedList':
        case 'indent':
        case 'outdent':
        case 'setLtr':
        case 'setRtl':
          return format(id as 'bold');
        case 'paragraphStyle':
          return format({
            type: 'applyStyle',
            value: (args as DocxCommandArgs['paragraphStyle']).styleId,
          });
        case 'fontFamily':
          return format({ type: 'fontFamily', value: (args as DocxCommandArgs['fontFamily']).family });
        case 'fontSize':
          return format({ type: 'fontSize', value: (args as DocxCommandArgs['fontSize']).points });
        case 'textColor': {
          const { color } = args as DocxCommandArgs['textColor'];
          return format({
            type: 'textColor',
            value: color === 'auto' ? { auto: true } : (color as ColorValue),
          });
        }
        case 'highlightColor':
          return format({
            type: 'highlightColor',
            value: (args as DocxCommandArgs['highlightColor']).color,
          });
        case 'alignment':
          return format({ type: 'alignment', value: (args as DocxCommandArgs['alignment']).value });
        case 'lineSpacing':
          return format({
            type: 'lineSpacing',
            value: (args as DocxCommandArgs['lineSpacing']).value,
          });
        case 'paragraphSpacing':
          return format({ type: 'paragraphSpacing', ...(args as DocxCommandArgs['paragraphSpacing']) });
        case 'paragraphSpacingDialog':
          openDialog('paragraphSpacingDialog');
          current.openParagraphSpacing();
          return OPENED;
        case 'insertLink': {
          const session = editor?.session();
          if (!session) return executed(false);
          const selectedText = yrsSelectedText(session);
          const existing = yrsHyperlinkAtSelection(session);
          openDialog('link');
          if (existing) {
            current.hyperlinkDialog.openEdit({
              url: existing.href,
              displayText: selectedText || existing.text,
              tooltip: existing.tooltip,
            });
          } else {
            current.hyperlinkDialog.openInsert(selectedText);
          }
          return OPENED;
        }
        case 'insertImage': {
          const picker = controller.defer('insertImage', null, 'selection');
          current.pickImage((image) =>
            picker.complete(() => {
              const target = bridge();
              if (!target) throw new DocxCommandAdmissionError('editor-unavailable');
              return executed(target.command({ type: 'insertImage', image }));
            })
          );
          return OPENED;
        }
        case 'insertTable': {
          const { rows, columns } = args as DocxCommandArgs['insertTable'];
          return executed(editor?.command({ type: 'insertTable', rows, columns }) ?? false);
        }
        case 'insertShape':
        case 'setShape':
          try {
            if (id === 'setShape') {
              const { id: shape, ...change } = args as DocxCommandArgs['setShape'];
              return executed(editor?.command({ type: 'setShape', id: shape, change }) ?? false);
            }
            return executed(editor?.command({ type: 'insertShape', shape: args as DocxCommandArgs['insertShape'] }) ?? false);
          } catch (error) {
            if (isLockedContentRefusal(error)) return executed(false);
            const message = shapeRefusal(error);
            if (message === null) throw error;
            return { ok: false, failure: { code: 'invalid-arguments', message } };
          }
        case 'insertEquation':
          try {
            return executed(editor?.command({ type: 'insertEquation', ...(args as DocxCommandArgs['insertEquation']) }) ?? false);
          } catch (error) {
            if (isLockedContentRefusal(error)) return executed(false);
            const message = equationRefusal(error);
            if (message === null) throw error;
            return { ok: false, failure: { code: 'invalid-arguments', message } };
          }
        case 'insertPageBreak':
          return executed(editor?.command({ type: 'insertPageBreak' }) ?? false);
        case 'insertSectionBreakNextPage':
        case 'insertSectionBreakContinuous':
          return executed(
            editor?.command({
              type: 'insertSectionBreak',
              breakType: id === 'insertSectionBreakNextPage' ? 'nextPage' : 'continuous',
            }) ?? false
          );
        case 'imageWrap':
        case 'imageTransform':
        case 'imageProperties': {
          const image = editor?.selectedImage();
          if (!image) return executed(false);
          if (id === 'imageProperties') {
            openDialog('imageProperties');
            current.openImageProperties(image);
            return OPENED;
          }
          if (id === 'imageTransform') {
            return executed(
              editor!.command({
                type: 'imageTransform',
                pmPos: image.pos,
                action: (args as DocxCommandArgs['imageTransform']).action,
              })
            );
          }
          const target = (args as DocxCommandArgs['imageWrap']).wrap;
          const initialPositionEmu =
            imageWrapTarget(image.attrs) === 'inline' &&
            target !== 'inline' &&
            current.displayListQueries
              ? captureInlinePositionEmuFromDisplayList(current.displayListQueries, image.pos)
              : undefined;
          return executed(
            editor!.command({
              type: 'imageWrap',
              pmPos: image.pos,
              target,
              options: initialPositionEmu ? { initialPositionEmu } : undefined,
            })
          );
        }
        case 'tableAction': {
          const action = args as DocxTableAction;
          const outcome = current.tableAction(action);
          if (outcome !== 'opened') return executed(outcome);
          openDialog(action === 'splitCell' ? 'splitCell' : 'tableProperties');
          return OPENED;
        }
        case 'pageSetup':
          openDialog('pageSetup');
          current.openPageSetup();
          return OPENED;
        case 'watermark':
          openDialog('watermark');
          current.openWatermark();
          return OPENED;
        case 'editingMode': {
          const { mode } = args as DocxCommandArgs['editingMode'];
          if (mode === current.mode) return executed(false);
          current.setEditingMode(mode);
          if (mode === 'suggesting') current.setShowCommentsSidebar(true);
          return { ok: true, status: current.modeControlled ? 'requested' : 'executed' };
        }
        case 'reviewAccept':
        case 'reviewReject': {
          const session = editor?.session();
          const target = args as DocxCommandArgs['reviewAccept'];
          const revisionId = target?.revisionId ?? env.currentRevisionId;
          if (!session || !revisionId) return executed(false);
          const at = stoppedAt(session);
          const order = at?.order ?? env.revisions.map((revision) => revision.revisionId);
          if (id === 'reviewAccept') session.acceptChange({ revisionId });
          else session.rejectChange({ revisionId });
          if (!target?.revisionId || at?.revisionId === revisionId)
            stop.current = { session, selection: selectionOf(session), revisionId, order, decided: true };
          current.pagedEditorRef.current?.syncYrsInputState(true);
          current.refreshTrackedChanges(session);
          return executed(true);
        }
        case 'reviewPrevious':
        case 'reviewNext': {
          const session = editor?.session();
          const selection = current.pagedEditorRef.current?.getSelectionRange();
          const navigation = env.revisions;
          if (!session || navigation.length === 0) return executed(false);
          const direction = id === 'reviewNext' ? 'next' : 'previous';
          const listed = navigation.map((revision) => revision.revisionId);
          const at = stoppedAt(session);
          const next = (at ? changesStillInTurn(listed, at, direction)[0] : undefined) ??
            changeBeside(navigation, selection ?? null, direction, ({ revisionId }) => {
              const range = session.listRevisions().find((candidate) => candidate.revisionId === revisionId)?.range;
              return !!range && (range.start.paraId !== range.end.paraId || range.start.offset !== range.end.offset);
            })!.revisionId;
          const revision = session.listRevisions().find((candidate) => candidate.revisionId === next);
          if (!revision) return executed(false);
          const story = revision.range.story;
          // The selection tells the page which card to open while it changes.
          const from = stop.current;
          stop.current = { session, selection: null, revisionId: next, order: listed, decided: false };
          let selected = false;
          try {
            selected = editor!.select(
              { story, ...revision.range.start },
              { story, ...revision.range.end }
            );
          } finally {
            stop.current = selected ? { session, selection: selectionOf(session), revisionId: next, order: listed, decided: false } : from;
          }
          return executed(selected);
        }
        case 'commentsSidebar':
          current.setShowCommentsSidebar((open) => !open);
          current.setExpandedSidebarItem(null);
          return { ok: true, status: current.sidebarControlled ? 'requested' : 'executed' };
        case 'tableGridlines':
          tableGridlines.current = !tableGridlines.current;
          return executed(true);
        case 'open':
          current.openDocument();
          return OPENED;
        case 'save':
          return current.save().then(
            (outcome): DocxCommandResult =>
              outcome === 'saved'
                ? { ok: true, status: 'executed' }
                : outcome === 'requested'
                  ? { ok: true, status: 'requested' }
                  : {
                      ok: false,
                      failure: {
                        code: 'command-failed',
                        message: env.translate('commands.reasons.commandFailed'),
                      },
                    }
          );
        case 'print': {
          const job = current.reservePrint();
          const session = editor?.session() ?? null;
          const assertCurrent = () => {
            if (bridge()?.session() !== session) {
              throw new DocxCommandAdmissionError('document-replaced');
            }
          };
          return (async (): Promise<DocxCommandResult> => {
            try {
              if (!editor || !session) throw new DocxCommandAdmissionError('editor-unavailable');
              if (!viewer()) await editor.runAfterPendingInput(() => undefined);
              const displayList = await latest.current.renderedDisplayList();
              assertCurrent();
              await job.prepare(displayList);
              assertCurrent();
              return executed(job.print());
            } catch (error) {
              job.cancel();
              throw error;
            }
          })();
        }
        case 'find':
        case 'replace': {
          const pagedEditor = current.pagedEditorRef.current;
          if (pagedEditor?.isWorkerViewer?.() === true) {
            return (async () => {
              let timer: ReturnType<typeof setTimeout> | undefined;
              let selectedText = '';
              try {
                selectedText = (await Promise.race([
                  Promise.resolve(pagedEditor.readSelectedText()),
                  new Promise<string>((resolve) => { timer = setTimeout(() => resolve(''), 500); }),
                ])) ?? '';
              } catch {} finally {
                clearTimeout(timer);
              }
              openDialog('replace');
              if (id === 'find') current.findReplace.openFind(selectedText);
              else current.findReplace.openReplace(selectedText);
              return OPENED;
            })();
          }
          const session = editor?.session();
          const selectedText = session ? yrsSelectedText(session) : '';
          openDialog('replace');
          if (id === 'find') current.findReplace.openFind(selectedText);
          else current.findReplace.openReplace(selectedText);
          return OPENED;
        }
        case 'reportIssue':
          openReportIssue();
          return OPENED;
        case 'selectAll':
          current.pagedEditorRef.current?.selectAll();
          return executed(true);
        case 'copy':
        case 'cut': {
          const paged = current.pagedEditorRef.current;
          if (!paged) return executed(false);
          const read = paged.readSelectedText();
          if (!read) return executed(paged.copySelection(id === 'cut'));
          return read.then((text) => navigator.clipboard.writeText(text)).then(
            () => executed(true),
            () => clipboardRefused(env)
          );
        }
        case 'paste':
        case 'pasteAsPlainText': {
          const paged = current.pagedEditorRef.current;
          if (!paged) return executed(false);
          return (async () => {
            const fragmentRead = id === 'paste' ? readClipboardFragment() : Promise.resolve(null);
            const textRead = clipboardText ?? navigator.clipboard.readText();
            fragmentRead.catch(() => {});
            textRead.catch(() => {});
            await paged.flushPendingInput().catch(() => {});
            const pasteTargetChanged = capturePasteTarget(paged.getYrsSession());
            try {
              const fragment = await fragmentRead;
              const text = await textRead;
              if (!text && !fragment) return executed(false);
              if (pasteTargetChanged(paged.getYrsSession())) {
                return {
                  ok: false,
                  failure: { code: 'target-changed', message: env.translate('commands.reasons.targetChanged') },
                };
              }
              paged.pasteContent(text, fragment);
              return executed(true);
            } catch {
              return clipboardRefused(env);
            }
          })();
        }
        case 'zoom': {
          const { scale } = args as DocxCommandArgs['zoom'];
          if (scale === current.zoom) return executed(false);
          current.setZoom(scale);
          return executed(true);
        }
        default:
          return {
            ok: false,
            failure: {
              code: 'unsupported-command',
              message: env.translate('commands.reasons.unsupportedCommand'),
            },
          };
      }
    };

    return {
      isViewer: viewer,
      environment,
      ordered: (id, args) => {
        if (
          (id === 'reviewAccept' || id === 'reviewReject' || id === 'reviewNext' || id === 'reviewPrevious') &&
          viewer()
        ) return false;
        const session = latest.current.session;
        if (
          latest.current.experimentalWorkerOpen && session && workerOpenReplicaPending(session) &&
          (((id === 'find' || id === 'replace') &&
            latest.current.pagedEditorRef.current?.isWorkerViewer?.() !== true) || id === 'insertImage' ||
            id === 'imageProperties' || id === 'pageSetup' || id === 'watermark')
        ) return true;
        return (
          !IMMEDIATE_COMMANDS.has(id) &&
          !(
            id === 'tableAction' &&
            (args === 'splitCell' ||
              (typeof args === 'object' &&
                args !== null &&
                (args as { type?: string }).type === 'openTableProperties'))
          )
        );
      },
      admit(operation) {
        const editor = bridge();
        if (!editor) return Promise.reject(new DocxCommandAdmissionError('editor-unavailable'));
        return editor.runAfterPendingInput(operation);
      },
      perform,
      capture(target): EditorOrigin | null {
        const session = bridge()?.session() ?? null;
        if (!session) return null;
        const chosen = target === 'selection' ? session.selection() : null, ends = chosen && session.encodeSelection();
        return {
          document: session,
          // The two positions it has, and what tells what others write at its edges from now on.
          selection: chosen && ends && { ...keepSelection(session, chosen.anchor, chosen.head),
            anchor: { story: ends.story, encoded: ends.anchor }, head: { story: ends.story, encoded: ends.head } },
          cells: target === 'selection' ? yrsTableSelectionStories(session) : null,
          pasteTargetChanged: target === 'paste' ? capturePasteTarget(session) : undefined,
        };
      },
      resume(origin) {
        const { document, selection, cells, pasteTargetChanged } = origin as EditorOrigin;
        const session = bridge()?.session() ?? null;
        if (!session) return 'editor-unavailable';
        if (session !== document) return 'document-replaced';
        if (pasteTargetChanged) return pasteTargetChanged(session) ? 'target-changed' : null;
        if (selection) {
          const opened = keptSelection(session, selection);
          if (!opened || !sameYrsSelection(opened, session.selection())) return 'target-changed';
        }
        if (cells && !sameCells(cells, yrsTableSelectionStories(session))) return 'target-changed';
        return null;
      },
      chrome: () => ({
        i18n: latest.current.i18n,
        isDark: latest.current.isDark,
        theme: latest.current.theme,
      }),
      focusEditor: () => latest.current.pagedEditorRef.current?.focus(),
    };
  }, []);

  useEffect(() => {
    controller.attach(binding);
    return () => controller.detach(binding);
  }, [binding, controller]);

  const { session } = inputs;
  useEffect(() => {
    if (!session) return;
    documentVersion.current += 1;
    return session.onUpdate(() => {
      documentVersion.current += 1;
    });
  }, [session]);

  const subscription = useRef<{ bridge: PagedEditorCommandBridge; release: () => void } | null>(
    null
  );
  useEffect(() => {
    const bridge = latest.current.bridgeRef.current;
    if (subscription.current?.bridge !== bridge) {
      subscription.current?.release();
      subscription.current = bridge
        ? { bridge, release: bridge.subscribe(controller.refresh) }
        : null;
    }
    controller.refresh();
  });
  useEffect(
    () => () => {
      subscription.current?.release();
      subscription.current = null;
    },
    []
  );

  return useMemo(() => {
    const acceptReviewChanges = async (revisionIds: readonly number[]) => {
      const { session } = latest.current;
      if (!session || binding.isViewer?.() || revisionIds.length === 0) return;

      try {
        await binding.admit(() => {
          const current = latest.current;
          const editor = current.pagedEditorRef.current;
          if (
            !editor || current.session !== session || editor.getYrsSession() !== session ||
            binding.isViewer?.() || contributedCommandGate(true, binding.environment(true))
          ) return;

          const sidebarIds = new Map<number, string>();
          const stories = new Map<string, YrsRevisionInfo[]>();
          for (const revision of session.listRevisions()) {
            const sidebarId = yrsIdToNumericId(revision.revisionId);
            if (!sidebarIds.has(sidebarId)) sidebarIds.set(sidebarId, revision.revisionId);
            // A table alone in a content control has its changes placed in one of its cells.
            const { story } = revision;
            const listed = stories.get(story) ?? [];
            listed.push(revision);
            stories.set(story, listed);
          }
          const requested = new Set<string>();
          for (const sidebarId of revisionIds) {
            const revisionId = sidebarIds.get(sidebarId);
            if (revisionId !== undefined) requested.add(revisionId);
          }
          if (requested.size === 0) return;

          let changed = false;
          const accept = (target: YrsChangeTarget) => {
            try {
              if (session.acceptChange(target).revisionIds.length === 0) return false;
              changed = true;
              return true;
            } catch (error) {
              const message = error instanceof Error ? error.message : error;
              if (
                'revisionId' in target && typeof message === 'string' &&
                /^tracked change ".*" was not found$/.test(message)
              ) return false;
              console.error('[docx commands] reviewAccept failed', error);
              return false;
            }
          };
          const byId = new Set<string>();
          const undoMode = session.undoCaptureMode();
          const grouped = undoMode !== 'manual';
          session.beginUndoCapture();
          if (grouped) {
            session.addUndoBoundary();
            session.setUndoCaptureMode('manual');
          }
          try {
            for (const [story, listed] of stories) {
              try {
                if (!session.hasStory(story)) continue;
                if (listed.every(({ revisionId }) => requested.has(revisionId))) {
                  const range = fullReviewRange(session, story, listed);
                  if (range && accept(range)) continue;
                }
              } catch (error) {
                console.error('[docx commands] reviewAccept failed', error);
              }
              for (const { revisionId } of listed) byId.add(revisionId);
            }
            for (const revisionId of requested) {
              if (byId.has(revisionId)) accept({ revisionId });
            }
            // What somebody else wrote in a new fraction of an equation is listed once that one is
            // accepted. A change of the file has a plain number, one just made in an editor has not.
            const known = new Set([...stories.values()].flat().map(({ revisionId }) => revisionId));
            for (let more = byId.size > 0 && requested.size === sidebarIds.size; more;) {
              const next = session.listRevisions().filter(({ revisionId }) => /^\d+$/.test(revisionId) && !known.has(revisionId));
              for (const { revisionId } of next) {
                known.add(revisionId);
                accept({ revisionId });
              }
              more = next.length > 0;
            }
          } finally {
            if (grouped && latest.current.session === session) {
              try {
                session.setUndoCaptureMode(undoMode);
                session.addUndoBoundary();
              } catch (error) {
                console.error('[docx commands] reviewAccept failed', error);
              }
            }
            const currentEditor = latest.current.pagedEditorRef.current;
            if (changed && currentEditor?.getYrsSession() === session) {
              try {
                currentEditor.syncYrsInputState(true);
              } finally {
                if (latest.current.pagedEditorRef.current?.getYrsSession() === session) {
                  latest.current.refreshTrackedChanges(session);
                }
              }
            }
          }
        });
      } catch (error) {
        if (!(error instanceof DocxCommandAdmissionError)) {
          console.error('[docx commands] reviewAccept failed', error);
        }
      }
    };
    const complete: DocxCommandsHandle['complete'] = (dialog, write) => {
      const continuation = continuations.current.get(dialog);
      if (continuation) return continuation.complete(write);
      return Promise.resolve({
        ok: false,
        failure: {
          code: 'editor-unavailable',
          message: translationRef.current('commands.reasons.editorUnavailable'),
        },
      });
    };
    const current = () => latest.current.session;
    const markedRevision = () => {
      const session = current();
      if (!session) return undefined;
      // Asked at every change of the selection, so a stop that is left is forgotten at once.
      if (stop.current && ![null, JSON.stringify(session.selection())].includes(stop.current.selection)) stop.current = null;
      return stop.current?.session === session && !stop.current.decided ? stop.current.revisionId : undefined;
    };
    const stopAtRevision = (id: string | number) => {
      const session = current();
      const revisionId = session?.listRevisions().find((revision) => revision.revisionId === String(id) || yrsIdToNumericId(revision.revisionId) === Number(id))?.revisionId;
      stop.current = session && revisionId ? { session, selection: JSON.stringify(session.selection()), revisionId, order: binding.environment(false).revisions.map((revision) => revision.revisionId), decided: false } : null;
      controller.refresh();
    };
    return { controller, open: openDialog, complete, acceptReviewChanges, markedRevision, stopAtRevision };
  }, [binding, controller, openDialog]);
}
