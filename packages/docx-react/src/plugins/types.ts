import type { ComponentType } from 'react';
import type { RenderedDomContext } from '@betteroffice/docx/plugin-api';
import type {
  DocxEditRequest,
  DocxEditResult,
  DocxFindTextRequest,
  DocxFindTextResult,
  DocxParagraphAnchor,
  DocxReadParagraphsRequest,
  DocxReadParagraphsResult,
  DocxListStoriesResult,
  DocxReadStoriesRequest,
  DocxReadStoriesResult,
  DocxReservation,
  DocxTextRange,
  DocxValidationResult,
} from '@betteroffice/docx/yrs';
import type { CommandState } from '@betteroffice/shared/host-contracts/commands';
import type {
  MaybePromise,
  PluginCleanupReason,
  PluginError,
  PluginErrorPhase,
  PluginFailureCode,
  PluginFocusChangeEvent,
  PluginGrant,
  PluginLoadReason,
  PluginLocaleChangeEvent,
  PluginRefusal,
  PluginSelectionSettleEvent,
  PluginViewportChangeEvent,
} from '@betteroffice/shared/host-contracts/plugins';
import type {
  DocxCommandArgs,
  DocxCommandDescriptor,
  DocxCommandId,
  DocxCommandResult,
  DocxCommandState,
  DocxPluginCommandDescriptor,
  DocxPluginCommandId,
  DocxPluginCommandResult,
  DocxPluginCommandState,
} from '../commands/types';
import type { EditorMode } from '../components/DocxEditor/internals/editing-modes';
import type { DocxPointPosition, SelectionState } from '../components/DocxEditor/types';
import type { DocxOccurrence } from './proposalPreview';

export type {
  MaybePromise,
  PluginCleanupReason,
  PluginGrant,
  PluginLoadReason,
} from '@betteroffice/shared/host-contracts/plugins';
export type {
  DocxReservation,
  DocxReservationAnchor,
  DocxReservationParagraph,
} from '@betteroffice/docx/yrs';

/**
 * What the host lets one plugin do. Without a grant a plugin reads, validates and navigates only.
 * Built-in commands need their id listed and, when they mutate, `document: 'write'`; edit
 * batches need `document: 'write'` and `editBatches`, and `history: 'none'` also needs
 * `untrackedHistory`. Viewing mode and `readOnly` refuse every write regardless.
 *
 * @experimental The plugin API may change in minor releases.
 */
export type DocxPluginGrant = PluginGrant<DocxCommandId>;

export type DocxPluginFailureCode = PluginFailureCode;

/**
 * A client call refused before it reached the document.
 *
 * @experimental The plugin API may change in minor releases.
 */
export type DocxPluginRefusal = PluginRefusal<DocxPluginFailureCode>;

/**
 * Versioned document reads. Each flushes pending input first.
 *
 * @experimental The plugin API may change in minor releases.
 */
export interface DocxPluginReadClient {
  version(): Promise<{ ok: true; version: string } | DocxPluginRefusal>;
  readParagraphs(
    request: DocxReadParagraphsRequest
  ): Promise<DocxReadParagraphsResult | DocxPluginRefusal>;
  /** Every story with its kind, container and, for a header or footer, its part and uses. */
  listStories(): Promise<DocxListStoriesResult | DocxPluginRefusal>;
  /**
   * The paragraphs of the selected stories in one read; a story that cannot be read reports
   * why, and the read stops at its limits with `truncated`.
   */
  readStories(
    request: DocxReadStoriesRequest
  ): Promise<DocxReadStoriesResult | DocxPluginRefusal>;
  findText(request: DocxFindTextRequest): Promise<DocxFindTextResult | DocxPluginRefusal>;
  /** Checks a batch without granting anything; a later apply is checked again. */
  validateEdits(request: DocxEditRequest): Promise<DocxValidationResult | DocxPluginRefusal>;
}

/**
 * Granted edit batches; grant, mode and document policy are checked when the batch applies.
 *
 * @experimental The plugin API may change in minor releases.
 */
export interface DocxPluginEditClient {
  applyEdits(request: DocxEditRequest): Promise<DocxEditResult | DocxPluginRefusal>;
}

/**
 * The editor's commands as this plugin may use them.
 *
 * @experimental The plugin API may change in minor releases.
 */
export interface DocxPluginCommandClient {
  getDescriptor<K extends DocxCommandId>(id: K): DocxCommandDescriptor<K>;
  getDescriptor(id: DocxPluginCommandId): DocxPluginCommandDescriptor | null;
  getState<K extends DocxCommandId>(
    id: K,
    args?: DocxCommandArgs[K]
  ): DocxCommandState<K> | { enabled: false; disabledReason: DocxPluginRefusal['failure'] };
  getState(id: DocxPluginCommandId, args?: null): DocxPluginCommandState;
  subscribe(listener: () => void): () => void;
  execute<K extends DocxCommandId>(
    id: K,
    args: DocxCommandArgs[K]
  ): Promise<DocxCommandResult | DocxPluginRefusal>;
  /** Only this plugin's own contributed commands. */
  execute(
    id: DocxPluginCommandId,
    args: null
  ): Promise<DocxPluginCommandResult | DocxPluginRefusal>;
}

/** A rectangle in the units of the space it is used in. */
export interface DocxPluginRect {
  x: number;
  y: number;
  width: number;
  height: number;
}

/** A rendered layout and the document version its pixels show. */
export interface DocxPluginLayout {
  /** Changes with every rendered frame; unrelated to document versions. */
  id: string;
  version: string;
  /** The proposal preview its pixels show. */
  previewVersion: number;
  /** The `version` of the reservation sets its pixels include; null or absent before any. */
  reservationsVersion?: string | null;
  zoom: number;
  pageCount: number;
}

export interface DocxPluginSelection {
  /** Formatting at the selection; its paragraph indices are not edit targets. */
  formatting: SelectionState | null;
  /**
   * Display positions in the layout `layoutId` names; never an edit range. When the layout is replaced
   * under an unchanged selection, the in-thread editor may keep the previous range, still carrying the
   * previous layout's id, until the new layout maps it; the worker editor shows null in that window.
   * Either way one selection change follows the remap. Compare `layoutId` with `snapshot.layout?.id`
   * before positioning anything by it.
   */
  displayRange: { story: string; from: number; to: number; layoutId: string } | null;
}

export interface DocxPluginSnapshot {
  /** @experimental Focus inside the document surface. */
  focused: boolean;
  /**
   * @experimental Focus on the document's text input itself; false while focus is in other editor
   * UI inside the document surface, such as a content control, a menu or a dialog.
   */
  inputFocused: boolean;
  /** @experimental The editor's resolved locale tag. */
  locale: string;
  /** The open document; changes when a document replaces it. */
  generation: string;
  version: string;
  mode: EditorMode;
  /** Whether writes are refused: host `readOnly` or viewing mode. */
  readOnly: boolean;
  grant: DocxPluginGrant;
  selection: DocxPluginSelection;
  /** @experimental Whether the selection has finished changing. */
  selectionSettled: boolean;
  /** Null while no rendered layout shows `version`. */
  layout: DocxPluginLayout | null;
}

/** A text position under the pointer, with the layout it was resolved against. */
export type DocxPluginPointPosition = DocxPointPosition & { layoutId: string };

export interface DocxAnchorRect extends DocxPluginRect {
  /** Zero-based display-list page. */
  pageIndex: number;
}

/** A page box in overlay-layer pixels; `built` is false while its content is not laid out. */
export interface DocxPluginPageRect extends DocxAnchorRect {
  built: boolean;
}

export type DocxGeometryTarget =
  /** @experimental Selection anchors are live-only; use a range target to keep a position. */
  | { kind: 'selection' }
  | { kind: 'proposal'; id: string }
  | { kind: 'revision'; revisionId: string }
  | { kind: 'paragraph'; paragraph: DocxParagraphAnchor }
  | {
      kind: 'search';
      paragraph: DocxParagraphAnchor;
      text: string;
      occurrence?: DocxOccurrence;
    }
  | { kind: 'range'; version: string; range: DocxTextRange }
  | { kind: 'drawing'; paragraph: DocxParagraphAnchor; offset: number; index?: number }
  /** This plugin's reservation: its box, or a hidden range's boundary. */
  | { kind: 'reservation'; id: string };

export type DocxAnchorGeometryResult =
  | {
      ok: true;
      version: string;
      previewVersion: number;
      layoutId: string;
      rects: readonly DocxAnchorRect[];
      anchor: DocxAnchorRect;
      pageRect: DocxPluginRect;
      /** Pages the target reaches that are not built yet; the answer is provisional while set. */
      unbuiltPages?: readonly number[];
    }
  | {
      ok: false;
      failure: {
        code: DocxPluginNavigationFailureCode | 'unknown-proposal' | 'pending' | 'read-failed';
        message: string;
      };
    };

/**
 * Local geometry of the rendered layout. `dom` answers in pages-container units divided by zoom;
 * `toOverlayRect` converts one of those rectangles into overlay-layer pixels. `toOverlayRect` and
 * `getPositionAtPoint` return null once the layout is no longer rendered.
 */
export interface DocxPluginGeometry {
  /** @experimental The visible document area in overlay-layer pixels. */
  viewport: DocxPluginRect;
  layout: DocxPluginLayout;
  /** @experimental DOM access that a data-only geometry facade may replace in a minor release. */
  dom: RenderedDomContext;
  toOverlayRect(rect: DocxPluginRect): DocxPluginRect | null;
  /** Returns the text under client coordinates without moving selection or focus.
   * @deprecated Use {@link readPositionAtPoint}. Worker viewers return a cached answer or null. */
  getPositionAtPoint(clientX: number, clientY: number): DocxPluginPointPosition | null;
  /** Reads the point after pending input commits; returns null if this layout changes while waiting. */
  readPositionAtPoint(clientX: number, clientY: number): Promise<DocxPluginPointPosition | null>;
  /**
   * Every visible fragment in overlay-layer pixels. The anchor is the collapsed end of the
   * last fragment, a wholly hidden target's boundary, or its paragraph; pageRect is its page.
   * A header or footer target has fragments on every built page that paints it and anchors on
   * the first; one that no laid-out page paints, built or not, is `missing-target` once the
   * layout is complete and `layout-unavailable` before. A `drawing` target answers with the
   * drawn frame box of the drawing atom at its `offset`, on every page that paints it; an
   * optional `index` addresses a drawing inside a content-control atom. Invalid offsets or
   * indices are `missing-target`. Refuses stale or unrendered layouts.
   * A selection awaiting its display range, or a worker-only target still being read, is `pending`.
   * A failed worker read is `read-failed`; overlays render again once either read settles.
   * A `selection` target answers `layout-unavailable` once the context's selection is superseded.
   */
  getAnchorGeometry(target: DocxGeometryTarget): DocxAnchorGeometryResult;
  /**
   * {@link getAnchorGeometry} of every target, in order; it never answers `pending` and never
   * rejects. Selection targets wait for mapping or a display range for up to two seconds, then
   * answer `layout-unavailable`. Other targets await worker-only reads, batched in one tick.
   * The hybrid editor answers right away, with `layout-unavailable` while reading.
   * It stays available through 0.x and is planned for removal in 1.0.0.
   * A target whose read failed answers `read-failed` and is read again only when this method asks
   * for it, so retry with backoff.
   * Answers come from the layout current when the reads land, so a newer layout gives its own
   * `layoutId` or `stale-version`. `layout-unavailable` means no presented layout of this document
   * showed the target then (an edit, zoom or proposal preview not yet painted, or the document
   * was replaced); ask again on `layout-change`.
   */
  readAnchorGeometries(targets: readonly DocxGeometryTarget[]): Promise<DocxAnchorGeometryResult[]>;
  /** Page `pageIndex` in overlay-layer pixels; null when no rendered layout places it. */
  getPageRect(pageIndex: number): DocxPluginPageRect | null;
  /**
   * Whether page `pageIndex` is laid out, without measuring the DOM; false, like `getPageRect`'s
   * null, once this layout is no longer shown.
   */
  isPageBuilt(pageIndex: number): boolean;
}

export type DocxPluginNavigationFailureCode =
  | 'stale-version'
  | 'missing-target'
  | 'ambiguous-target'
  | 'layout-unavailable'
  | 'unsupported';

/** @experimental The plugin API may change in minor releases. */
export interface DocxPluginNavigation {
  /**
   * Scrolls a body paragraph, including one in a table cell, into view once pending input and the
   * layout are current. Focus and selection stay where they are unless `focus` is set. Header and
   * footer paragraphs refuse with `unsupported`.
   */
  scrollToParagraph(
    target: { story: string; paraId: string },
    options: {
      expectVersion: string;
      focus?: boolean;
      /**
       * Where the paragraph's first line goes in the space below `offset`: at the top, in the
       * middle, or only as far as needed. Without both options the editor uses its default place.
       */
      block?: 'start' | 'center' | 'nearest';
      /**
       * Top inset in CSS pixels, 0 by default, for example a sticky toolbar's height. Supplying
       * only an inset selects start alignment; a negative or non-finite inset counts as 0.
       */
      offset?: number;
    }
  ): Promise<
    | { ok: true }
    | DocxPluginRefusal
    | { ok: false; failure: { code: DocxPluginNavigationFailureCode; message: string } }
  >;
}

/** @experimental The plugin API may change in minor releases. */
export type DocxPluginFocusChangeEvent = PluginFocusChangeEvent;

/** @experimental The plugin API may change in minor releases. */
export type DocxPluginLocaleChangeEvent = PluginLocaleChangeEvent;

/** @experimental The plugin API may change in minor releases. */
export type DocxPluginViewportChangeEvent = PluginViewportChangeEvent<DocxPluginRect>;

/** @experimental The plugin API may change in minor releases. */
export type DocxPluginSelectionSettleEvent = PluginSelectionSettleEvent<DocxPluginSelection>;

/**
 * Lifecycle notifications describe current state; several changes may arrive as one.
 * `layout-change` repeats once the pages have painted a layout that arrived before its pixels.
 */
export type DocxPluginEvent =
  | DocxPluginSelectionSettleEvent
  | DocxPluginFocusChangeEvent
  | DocxPluginLocaleChangeEvent
  | DocxPluginViewportChangeEvent
  | { type: 'load'; generation: string; version: string; reason: PluginLoadReason }
  | { type: 'document-change'; generation: string; version: string }
  | { type: 'proposal-change'; generation: string; version: string; previewVersion: number }
  | {
      type: 'selection-change';
      generation: string;
      version: string;
      selection: DocxPluginSelection;
    }
  | { type: 'mode-change'; generation: string; mode: EditorMode; readOnly: boolean }
  | { type: 'layout-change'; generation: string; layout: DocxPluginLayout | null }
  | { type: 'grants-change'; generation: string; grant: DocxPluginGrant };

/**
 * What a hook, renderer or action receives. Clients refuse once it is superseded or ended.
 *
 * @experimental The plugin API may change in minor releases.
 */
export interface DocxPluginContext<S> {
  pluginId: string;
  snapshot: DocxPluginSnapshot;
  readonly state: Readonly<S>;
  /** Aborted when this hook is superseded or the plugin ends. */
  signal: AbortSignal;
  /** Aborted when this activation ends. */
  lifetimeSignal: AbortSignal;
  read: DocxPluginReadClient;
  commands: DocxPluginCommandClient;
  /** Null without an edit batch grant. */
  edits: DocxPluginEditClient | null;
  /** Null while the layout is unavailable or behind the document. */
  geometry: DocxPluginGeometry | null;
  navigation: DocxPluginNavigation;
  /**
   * Replaces the plugin's state. Returns false for a superseded context, an ended plugin, or when
   * the document is no longer at `atVersion`, which defaults to `snapshot.version`.
   */
  setState(next: S | ((previous: S) => S), atVersion?: string): boolean;
  /** Registers a disposer; after the plugin ended it runs at once. */
  onCleanup(cleanup: (reason: PluginCleanupReason) => MaybePromise<void>): void;
  /** Runs an event-handler action with a fresh context, isolating its failure. */
  run(action: (context: DocxPluginContext<S>) => MaybePromise<void>): Promise<void>;
  /**
   * @experimental Moves focus to the document's text input without changing the selection or
   * scrolling. `{ ok: true }` means the input has focus now; otherwise a refusal. Never throws.
   */
  focusDocument(): { ok: true } | DocxPluginRefusal;
}

export interface DocxPluginPanel<S> {
  title: string;
  placement: 'left' | 'right' | 'bottom';
  /** Width for side panels, height for the bottom panel, in CSS pixels. */
  preferredSize?: number;
  defaultCollapsed?: boolean;
  render: ComponentType<{ context: DocxPluginContext<S>; width: number; height: number }>;
}

/**
 * The layout space a plugin reserves, computed at document `version` (normally
 * `context.snapshot.version`). Applied only while the document is still at `version`.
 *
 * @experimental The plugin API may change in minor releases.
 */
export interface DocxReservationSet {
  version: string;
  items: readonly DocxReservation[];
}

export interface DocxPluginSidebarItem<S> {
  /** Unique within the plugin. */
  id: string;
  /** Shown only while the document is at `version` and the paragraph resolves uniquely. */
  anchor: { version: string; story: string; paraId: string };
  priority?: number;
  estimatedHeight?: number;
  /**
   * Draws the card; one component can draw them all from `item`. A card keeps its React state
   * while the plugin returns its `id`, and resets for a new id or document.
   */
  render: ComponentType<{
    context: DocxPluginContext<S>;
    /** This item as `getSidebarItems` returned it. */
    item: DocxPluginSidebarItem<S>;
    isExpanded: boolean;
    onToggleExpand(): void;
    measureRef(element: HTMLDivElement | null): void;
  }>;
}

/** A command registered as `plugin:<pluginId>/<id>`. */
export interface DocxPluginCommand<S> {
  id: string;
  label: string;
  /** Disables the command in viewing and read-only modes; grants nothing. */
  mutatesDocument: boolean;
  /** Chords such as `Mod+Shift+R`; built-in shortcuts take precedence. */
  shortcuts?: readonly string[];
  getState?(context: DocxPluginContext<S>): CommandState;
  execute(context: DocxPluginContext<S>): MaybePromise<DocxPluginCommandResult>;
}

/**
 * A plugin. `createState`, renderers, `getSidebarItems`, `reservations` and command `getState`
 * must be pure; `initialize`, `onEvent`, command `execute` and `context.run` are managed effects.
 *
 * @experimental The plugin API may change in minor releases.
 */
export interface DocxPluginDefinition<S> {
  id: string;
  /** Changing it restarts the plugin; other definition changes keep its state. */
  revision?: string | number;
  createState(): S;
  initialize?(context: DocxPluginContext<S>): MaybePromise<void>;
  onEvent?(context: DocxPluginContext<S>, event: DocxPluginEvent): MaybePromise<void>;
  panel?: DocxPluginPanel<S>;
  /**
   * May render during a pending layout with `context.geometry` and `context.snapshot.layout` null;
   * `geometry` is then the previous layout's.
   */
  overlay?: ComponentType<{ context: DocxPluginContext<S>; geometry: DocxPluginGeometry }>;
  getSidebarItems?(context: DocxPluginContext<S>): readonly DocxPluginSidebarItem<S>[];
  /**
   * Layout space to reserve; the editor lays it out and paints nothing there. Evaluated on load,
   * state and document changes, never on layout changes. An invalid set fails the plugin with
   * `invalid-payload`.
   */
  reservations?(context: DocxPluginContext<S>): DocxReservationSet | null;
  commands?: readonly DocxPluginCommand<S>[];
  /** Local command ids, in display order. */
  toolbar?: readonly string[];
}

declare const docxPluginBrand: unique symbol;

/**
 * An installable plugin, created by `defineDocxPlugin`.
 *
 * @experimental The plugin API may change in minor releases.
 */
export interface DocxPlugin {
  readonly id: string;
  readonly revision?: string | number;
  readonly [docxPluginBrand]: true;
}

export type DocxPluginErrorPhase = PluginErrorPhase | 'sidebar' | 'reservations';

/**
 * A plugin failure; the failing activation has already been stopped and cleaned up.
 *
 * @experimental The plugin API may change in minor releases.
 */
export type DocxPluginError = PluginError<DocxPluginErrorPhase>;

/** @experimental The plugin API may change in minor releases. */
export interface DocxEditorPluginProps {
  /** @experimental The plugin API may change in minor releases. */
  plugins?: readonly DocxPlugin[];
  /**
   * Keyed by plugin id; omitted plugins read, validate and navigate only.
   *
   * @experimental The plugin API may change in minor releases.
   */
  pluginGrants?: Readonly<Record<string, DocxPluginGrant>>;
  /** @experimental The plugin API may change in minor releases. */
  onPluginError?(error: DocxPluginError): void;
}
