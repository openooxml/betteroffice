import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  useSyncExternalStore,
} from 'react';
import { createT, deepMerge } from '@betteroffice/docx-i18n/runtime';
import { en } from '@betteroffice/docx-i18n/en';
import type { LocaleStrings, Translations } from '@betteroffice/docx-i18n';
import {
  effectiveZoom,
  resolveDisplayPageClientRect,
  type DisplayListQueries,
} from '@betteroffice/docx/layout/render';
import type { RenderedDomContext } from '@betteroffice/docx/plugin-api';
import type { DocxDocumentReadValues } from '@betteroffice/docx/yrs/residentEngineWorkerProtocol';
import {
  anchorDisplayRoot,
  anchorFailure,
  createYrsInputPositionMap,
  createYrsPositionProjection,
  resolveReservations,
  subscribeYrsSelection,
  yrsSelectionCause,
  type AnchorGeometryTarget,
  type DocxReservationsPayload,
  type DocxResolvedReservations,
  type ResidentEngineWorkerClient,
  type YrsSession,
} from '@betteroffice/docx/yrs';
import { createSelectionSettle } from '@betteroffice/shared/plugin-host/selectionSettle';
import { trackFocus } from '@betteroffice/shared/plugin-host/focusTracker';
import { resolvedLocale } from '../i18n/LocaleContext';
import type { DocxCommandController } from '../commands/createDocxCommandStore';
import type { EditorMode } from '../components/DocxEditor/internals/editing-modes';
import {
  isPresented,
  keyResolvedReservations,
  onPresented,
  readSessionVersion,
  resolvedReservationsKey,
  sourceVersionOf,
  presentedWorkerVersion,
} from '../components/DocxEditor/internals/layoutProvenance';
import { displayWindowOf } from '../components/DocxEditor/internals/displayWindow';
import { resolvePointPosition } from '../components/DocxEditor/internals/pointPosition';
import { workerProposalAuthority, workerProposalRoundAuthority, hasEditorWorkerProposalRounds, subscribeEditorWorkerProposalAuthority } from '../components/DocxEditor/internals/workerProposalAuthority';
import { workerOpenReplicaReady } from '../components/DocxEditor/internals/workerOpenReplica';
import type { PagedEditorRef } from '../components/DocxEditor/PagedEditor';
import type { SelectionState } from '../components/DocxEditor/types';
import { yrsSelectionState } from '../components/DocxEditor/hooks/useSelectionTracker';
import { currentYrsToolbarSelection, withStoredYrsFormatting } from '../components/DocxEditor/yrsToolbar';
import type { ViewerSelectionChange } from '../components/DocxEditor/internals/viewerSelectionController';
import type { ReactSidebarItem } from '../plugin-api/types';
import {
  createDocxPluginHost,
  type DocxPluginActivation,
  type DocxPluginHost,
} from './createDocxPluginHost';
import { resolveParagraph } from './createPluginClients';
import { createPluginGeometry, pluginLayout, readPluginPositionAtPoint, visibleViewport } from './geometry';
import { managedSidebarItems } from './PluginSidebarItems';
import { docxSelectionIdentity } from './selectionIdentity';
import { usePluginReservations } from './reservations';
import { currentPreviewKey } from './proposalPreview';
import type {
  DocxEditorPluginProps,
  DocxPluginGeometry,
  DocxPluginLayout,
  DocxPluginSelection,
  DocxPluginSidebarItem,
} from './types';

const NO_ACTIVATIONS: readonly DocxPluginActivation[] = Object.freeze([]);

type RenderedDom = { context: RenderedDomContext; queries: DisplayListQueries };

export interface UseDocxPluginHostOptions extends DocxEditorPluginProps {
  locale?: string;
  focusRoot?: () => Element | null;
  scrollContainerRef?: React.RefObject<HTMLElement | null>;
  editorRootRef?: React.RefObject<HTMLElement | null>;
  pagedEditorRef: React.RefObject<PagedEditorRef | null>;
  experimentalWorkerOpen?: boolean;
  writeModeRef: React.RefObject<EditorMode>;
  mode: EditorMode;
  /** Host `readOnly` or viewing mode. */
  readOnly: boolean;
  viewerSelection?: boolean;
  commands: DocxCommandController;
  /** Changes with the host's shortcut map, so contributed chords follow it. */
  shortcutsKey?: string;
  /** The authoritative session once a document is ready, else null. */
  session: YrsSession | null;
  /** Changes whenever a new document load starts. */
  loadGeneration: number;
  queries: DisplayListQueries | null;
  viewerDocumentRead?: ResidentEngineWorkerClient['documentRead'];
  layoutError: Error | null;
  zoom: number;
  canvasHostRef: React.RefObject<HTMLDivElement | null>;
  overlayTarget: HTMLElement | null;
  selectionChangeSubscribersRef: React.RefObject<Set<(state: SelectionState | null) => void>>;
  i18n: Translations | undefined;
  onRenderedDomContextReady: ((context: RenderedDomContext) => void) | undefined;
}

export interface DocxPluginHostBinding {
  host: DocxPluginHost;
  /** Whether any plugin is installed; raw geometry overrides step aside then. */
  managed: boolean;
  activations: readonly DocxPluginActivation[];
  sidebarItems: ReactSidebarItem[];
  /** The editor's own rendered-DOM context. */
  renderedDomContext: RenderedDomContext | null;
  /** The geometry overlays draw with while the host's own layout is behind or not yet built. */
  heldGeometry: DocxPluginGeometry | null;
  overlayLayerRef: (element: HTMLDivElement | null) => void;
  /** Receives each rendered-DOM context the paged editor builds. */
  onRenderedDomContext(context: RenderedDomContext, queries: DisplayListQueries): void;
  /** Ends every plugin activation as a new document starts loading. */
  beginLoad(): void;
  /** Publishes the current selection to plugins. */
  publishSelection(): void;
  publishViewerSelection(selection: ViewerSelectionChange): void;
  /** The plugins' reservations resolved at the version they were computed at, or null. */
  reservations: DocxResolvedReservations | null;
  reservationSets: DocxReservationsPayload | null;
}

/** Whether `queries` show the editor's whole, final layout. */
function layoutComplete(editor: PagedEditorRef | null, queries: DisplayListQueries | null): boolean {
  const layout = editor?.getLayout();
  return (
    !!queries &&
    !!layout &&
    !layout.partial &&
    sourceVersionOf(layout) === sourceVersionOf(queries) &&
    queries.pageCount() === layout.pages.length
  );
}

function readSelection(session: YrsSession | null | undefined) {
  const selection = session?.selection();
  return selection && [selection.anchor, selection.head].every((point) =>
    typeof point?.story === 'string' && typeof point.paraId === 'string' &&
    Number.isInteger(point.offset) && point.offset >= 0
  ) ? selection : null;
}

/** Owns the plugin host of one `DocxEditor` and binds it to the editor's authority. */
export function useDocxPluginHost(options: UseDocxPluginHostOptions): DocxPluginHostBinding {
  const latest = useRef(options);
  latest.current = options;
  const translate = useMemo(() => {
    const merged = deepMerge(
      en as Record<string, unknown>,
      options.i18n as Record<string, unknown> | undefined
    ) as LocaleStrings;
    return createT(merged, typeof options.i18n?._lang === 'string' ? options.i18n._lang : 'en');
  }, [options.i18n]);
  const translateRef = useRef(translate);
  translateRef.current = translate;
  const geometryRef = useRef<DocxPluginGeometry | null>(null);
  const adoptedRef = useRef<{ session: YrsSession; geometry: DocxPluginGeometry } | null>(null);
  const queriesCurrentRef = useRef(false);
  const heldCandidate = (): DocxPluginGeometry | null => {
    const held = adoptedRef.current;
    const { session, layoutError } = latest.current;
    return held && held.session === session && !layoutError ? held.geometry : null;
  };
  const layoutRef = useRef<DocxPluginLayout | null>(null);
  const readSelectionRef = useRef<NonNullable<Parameters<typeof createDocxPluginHost>[0]['readSelection']>>(() => null);
  const viewerSelectionRef = useRef<ViewerSelectionChange | null>(null);
  const layoutListeners = useRef(new Set<() => void>());
  const detachAuthority = useRef<(() => void) | null>(null);

  const [host] = useState<DocxPluginHost>(() =>
    createDocxPluginHost({
      readSelection: (cause) => readSelectionRef.current(cause),
      selectionPublished: (key) => settleRef.current?.notifySelectionChange(key),
      pagedEditorRef: options.pagedEditorRef,
      writeMode: () => latest.current.writeModeRef.current ?? 'viewing',
      viewer: () => latest.current.viewerDocumentRead !== undefined,
      workerOpen: () => latest.current.experimentalWorkerOpen === true,
      commands: () => latest.current.commands,
      translate: (key) => translateRef.current(key),
      geometry: () => geometryRef.current,
      layout() {
        const queries = latest.current.queries;
        return {
          queries,
          complete: layoutComplete(latest.current.pagedEditorRef.current, queries),
          failed: latest.current.layoutError !== null,
        };
      },
      subscribeLayout(listener) {
        layoutListeners.current.add(listener);
        const unsubscribe = host.subscribe(listener);
        return () => {
          layoutListeners.current.delete(listener);
          unsubscribe();
        };
      },
    })
  );

  const selectionRef = useRef<DocxPluginSelection>({ formatting: null, displayRange: null });
  const selectionPublicationRef = useRef<{ owner: YrsSession | null; generation: string | null; story: string | null; cleared: boolean } | null>(null);
  /** The range last published from a layout of the current version, and the selection it was mapped for. */
  const mappedSelectionRef = useRef<{ owner: YrsSession | null; generation: string | null; key: string | null;
    range: DocxPluginSelection['displayRange'] } | null>(null);
  const laidOutGenerationRef = useRef<string | null>(null);
  const selectionReadyRef = useRef(true);
  const settleRef = useRef<ReturnType<typeof createSelectionSettle> | null>(null);
  const managed = (options.plugins?.length ?? 0) > 0;
  const locale = resolvedLocale(options.locale ?? options.i18n?._lang);
  useLayoutEffect(() => { host.localeChanged(locale); }, [host, locale]);
  useLayoutEffect(() => {
    if (!managed) return;
    const roots = (): Element[] => {
      const root = latest.current.focusRoot?.();
      if (!root) return [];
      const inputId = root.getAttribute('data-docx-input');
      const input = inputId ? root.ownerDocument.getElementById(inputId) : null;
      return input ? [root, input] : [root];
    };
    const tracker = trackFocus(roots, (focused) => host.focusChanged(focused));
    const input = trackFocus(() => roots().slice(1), (focused) => host.inputFocusChanged(focused));
    host.setFocusCheck(() => { tracker.recheck(); input.recheck(); });
    return () => {
      host.setFocusCheck(null);
      tracker();
      input();
    };
  }, [host, managed]);

  useLayoutEffect(() => {
    for (const listener of layoutListeners.current) listener();
  });

  useEffect(() => {
    const queries = options.queries;
    if (!queries || queries.sourceState().status !== 'loading') return;
    let cancelled = false;
    const ready = () => {
      if (cancelled) return;
      for (const listener of layoutListeners.current) listener();
    };
    void queries.whenReady().then(ready, ready);
    return () => {
      cancelled = true;
    };
  }, [options.queries]);

  useLayoutEffect(() => {
    host.setReporter(options.onPluginError);
  });

  useLayoutEffect(() => {
    host.modeChanged(options.mode, options.readOnly);
  }, [host, options.mode, options.readOnly]);

  useLayoutEffect(() => {
    host.setGrants(options.pluginGrants);
  });

  useLayoutEffect(() => {
    host.setPlugins(options.plugins);
  }, [host, options.plugins]);

  useEffect(() => () => host.close('unmounted'), [host]);

  useEffect(() => {
    if (!options.session) return;
    host.open(options.session);
    const update = () => {
      host.geometryChanged();
      if (layoutRef.current) host.layoutPresented(layoutRef.current);
    };
    const unsubscribe = workerProposalAuthority(options.session)?.subscribe(update);
    const unsubscribeEditor = subscribeEditorWorkerProposalAuthority(options.session, update);
    let attached = true;
    const detach = () => {
      if (!attached) return;
      attached = false;
      unsubscribe?.();
      unsubscribeEditor();
      if (detachAuthority.current === detach) detachAuthority.current = null;
    };
    detachAuthority.current = detach;
    return () => {
      detach();
      host.close('document-replaced');
    };
  }, [host, options.session, options.loadGeneration]);

  useEffect(() => {
    host.syncCommands();
    return host.subscribe(() => host.syncCommands());
  }, [host, options.shortcutsKey]);

  const activations = useSyncExternalStore(host.subscribe, host.activations, () => NO_ACTIVATIONS);
  const reservationsPayload = usePluginReservations(host, managed ? activations : NO_ACTIVATIONS);
  const reservationSerial = useRef(0);
  const resolvedRef = useRef<{
    payload: DocxReservationsPayload | null;
    session: YrsSession | null;
    resolved: DocxResolvedReservations | null;
    serial: number;
  }>({ payload: null, session: null, resolved: null, serial: 0 });
  const reservations = useMemo((): DocxResolvedReservations | null => {
    const kept = resolvedRef.current;
    const session = options.viewerSelection ? null : options.session;
    if (kept.payload === reservationsPayload && kept.session === session) return kept.resolved;
    if (reservationsPayload && session && readSessionVersion(session) !== reservationsPayload.version) {
      return kept.session === session ? kept.resolved : null;
    }
    let resolved: DocxResolvedReservations | null = null;
    const serial = ++reservationSerial.current;
    if (reservationsPayload && session) {
      resolved = resolveReservations(session, reservationsPayload, reservationsPayload.version,
        kept.session === session ? kept.resolved : null);
      keyResolvedReservations(resolved, reservationsPayload.version, serial, reservationsPayload);
    }
    resolvedRef.current = { payload: reservationsPayload, session, resolved, serial };
    return resolved;
  }, [reservationsPayload, options.session, options.viewerSelection]);
  const reservationSets = useMemo(() => {
    const payload = options.viewerSelection ? reservationsPayload : null;
    if (payload) keyResolvedReservations(payload, payload.version, ++reservationSerial.current, payload);
    return payload;
  }, [reservationsPayload, options.viewerSelection]);
  const reservationsRef = useRef({ resolved: reservations, payload: reservationSets });
  reservationsRef.current = { resolved: reservations, payload: reservationSets };

  const refreshSelection = useCallback((cause: 'remote' | 'seed' | undefined) => {
    if (latest.current.viewerSelection || latest.current.viewerDocumentRead) {
      const selection = { formatting: null, displayRange: viewerSelectionRef.current?.displayRange ?? null };
      const range = selection.displayRange;
      const identity = range
        ? [range.story, range.from, range.to, viewerSelectionRef.current?.head ?? range.to] : null;
      const selectionIdentity = { settleKey: JSON.stringify(identity), stickyKey: JSON.stringify(identity),
        resolvedKey: JSON.stringify(identity) };
      selectionRef.current = selection;
      selectionReadyRef.current = true;
      selectionPublicationRef.current = { owner: null, generation: host.generation(), story: range?.story ?? null, cleared: false };
      return { selection, identity: selectionIdentity };
    }
    const editor = latest.current.pagedEditorRef.current;
    const session = editor?.getYrsSession() ?? latest.current.session;
    let live = readSelection(session);
    let anchor = 0;
    let focus = 0;
    if (live && session) {
      try {
        anchor = session.locateParagraph(live.anchor.story, live.anchor.paraId).start + live.anchor.offset;
        focus = session.locateParagraph(live.head.story, live.head.paraId).start + live.head.offset;
      } catch { live = null; }
    }
    const published = selectionPublicationRef.current;
    if (live && cause === 'seed' && published !== null && published.owner === session &&
      published.generation === host.generation() && published.cleared) {
      return null;
    }
    const root = live ? anchorDisplayRoot(live.head.story) : null;
    const focusRoot = latest.current.focusRoot?.();
    const inputId = focusRoot?.getAttribute('data-docx-input');
    const inputStory = inputId ? focusRoot!.ownerDocument.getElementById(inputId)?.getAttribute('data-yrs-story') : null;
    const inputCurrent = !inputStory || inputStory === root;
    let range = live && inputCurrent ? editor?.getSelectionRange() ?? null : null;
    const generation = host.generation();
    const latestLayout = layoutRef.current;
    const layout = latestLayout && latestLayout.version === host.version() &&
      latestLayout.previewVersion === host.previewVersion() ? latestLayout : null;
    if (layout) laidOutGenerationRef.current = generation;
    if (!range && live && session && root && (!inputCurrent || root.startsWith('hf:')) &&
      layout && layout.pageCount > 0) {
      const projection = createYrsPositionProjection(session, root);
      const anchor = projection?.positionForLoc(live.anchor);
      const focus = projection?.positionForLoc(live.head);
      if (anchor != null && focus != null) range = { from: Math.min(anchor, focus), to: Math.max(anchor, focus) };
    }
    const map = live && session ? createYrsInputPositionMap(live.head.story,
      session.paragraphs(live.head.story).map(paragraph => ({ paraId: paragraph.paraId, length: paragraph.text.length }))) : null;
    const toolbar = session && map ? currentYrsToolbarSelection(session, map) : null;
    const encoded = live ? session?.encodeSelection?.() : null;
    const key = live ? JSON.stringify([[live.anchor.story, live.anchor.paraId, live.anchor.offset], [live.head.story, live.head.paraId, live.head.offset],
      encoded ? [encoded.story, Array.from(encoded.anchor), Array.from(encoded.head)] : null]) : null;
    const pending = !!live && !layout && generation !== null && laidOutGenerationRef.current === generation &&
      latest.current.layoutError === null;
    const mapped = mappedSelectionRef.current;
    const displayRange = pending
      ? mapped && mapped.owner === (session ?? null) && mapped.generation === generation && mapped.key === key ? mapped.range : null
      : live && range && layout ? { story: live.head.story, from: range.from, to: range.to, layoutId: layout.id } : null;
    if (!pending) mappedSelectionRef.current = { owner: session ?? null, generation, key, range: displayRange };
    selectionReadyRef.current = !pending;
    const selection = {
      formatting: toolbar ? yrsSelectionState(withStoredYrsFormatting(toolbar, inputCurrent ? editor?.getYrsStoredFormatting?.() ?? null : null)) : null,
      displayRange,
    };
    const direction = Math.sign(focus - anchor);
    const collapsed = !!live && live.anchor.story === live.head.story &&
      live.anchor.paraId === live.head.paraId && live.anchor.offset === live.head.offset;
    const identity = docxSelectionIdentity(0, encoded
      ? [encoded.story, Array.from(encoded.anchor), Array.from(encoded.head), direction] : null,
      live ? [live.anchor.story, anchor, live.head.story, focus, direction] : null, collapsed);
    selectionRef.current = selection;
    selectionPublicationRef.current = { owner: session, generation: host.generation(), story: live?.head.story ?? null,
      cleared: !live && published !== null && published.owner === session && published.generation === host.generation() &&
        (published.story !== null || published.cleared) };
    return { selection, identity, owner: session ?? host, ready: !pending };
  }, [host]);

  readSelectionRef.current = refreshSelection;

  const publishSelection = useCallback(() => {
    if (!latest.current.plugins?.length) return;
    if (latest.current.viewerSelection || latest.current.viewerDocumentRead) {
      host.markSelectionDirty();
      return;
    }
    const session = latest.current.pagedEditorRef.current?.getYrsSession() ?? latest.current.session;
    host.markSelectionDirty(session ? yrsSelectionCause(session) : undefined);
  }, [host]);

  useEffect(() => {
    if (!managed || !options.session) return;
    let generation = host.generation();
    const settled = (source: 'pointer' | 'touch' | 'keyboard') => {
      host.selectionSettled(source, generation);
    };
    const machine = createSelectionSettle({
      root: () => latest.current.focusRoot?.() ?? null,
      restartOnTyping: false,
      isEditorTarget: (target) => {
        if (target instanceof Element && latest.current.canvasHostRef.current?.contains(target) &&
          (target.matches('.canvas-page') ||
            target.closest('canvas[data-page-index], .canvas-page-mirror .layout-run-image'))) return true;
        const id = latest.current.focusRoot?.()?.getAttribute('data-docx-input');
        return !!id && target instanceof Element && target.id === id;
      },
      canSettle: () => {
        if (!generation || host.generation() !== generation || !selectionReadyRef.current) return false;
        const selection = selectionRef.current;
        if (selection.displayRange !== null || latest.current.viewerSelection === true) return true;
        const story = selectionPublicationRef.current?.story ?? null;
        const result = story === null || !(story === 'body' || story.startsWith('body:'));
        return result;
      },
      onUnsettle: () => { generation = host.generation(); host.selectionUnsettled(generation); },
      onSettle: settled,
      onResettle: settled,
    });
    settleRef.current = machine;
    return () => { machine.dispose(); settleRef.current = null; };
  }, [host, managed, options.session, options.loadGeneration, refreshSelection]);

  useEffect(() => {
    if (!managed || options.viewerSelection || options.viewerDocumentRead || !options.session) return;
    return subscribeYrsSelection(options.session, () => { publishSelection(); });
  }, [managed, options.session, options.viewerSelection, options.viewerDocumentRead, publishSelection]);

  const publishViewerSelection = useCallback((selection: ViewerSelectionChange) => {
    viewerSelectionRef.current = selection;
    if (!latest.current.plugins?.length) return;
    publishSelection();
  }, [publishSelection]);

  useEffect(() => {
    if (!managed) return;
    const subscribers = options.selectionChangeSubscribersRef.current;
    const listener = () => { publishSelection(); };
    subscribers.add(listener);
    return () => {
      subscribers.delete(listener);
    };
  }, [managed, options.selectionChangeSubscribersRef, publishSelection]);

  const domRef = useRef<RenderedDom | null>(null);
  const [dom, setDom] = useState<RenderedDom | null>(null);
  const onRenderedDomContext = useCallback(
    (context: RenderedDomContext, queries: DisplayListQueries) => {
      domRef.current = { context, queries };
      setDom(domRef.current);
      for (const listener of layoutListeners.current) listener();
    },
    []
  );
  useEffect(() => {
    if (!dom) return;
    try {
      latest.current.onRenderedDomContextReady?.(dom.context);
    } catch (error) {
      console.error('[DocxEditor] onRenderedDomContextReady threw', error);
    }
  }, [dom]);

  const [layer, setLayer] = useState<HTMLDivElement | null>(null);
  const [moved, setMoved] = useState(0);
  useEffect(() => {
    const pages = options.canvasHostRef.current;
    const target = options.overlayTarget;
    const scroller = options.scrollContainerRef?.current;
    if (!managed || !pages || !target) return;
    let frame = 0;
    const bump = () => {
      if (frame) return;
      frame = requestAnimationFrame(() => {
        frame = 0;
        setMoved((value) => value + 1);
      });
    };
    const observer = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(bump);
    observer?.observe(pages);
    observer?.observe(target);
    pages.addEventListener('transitionend', bump);
    scroller?.addEventListener('scroll', bump, { passive: true });
    if (scroller) observer?.observe(scroller);
    window.addEventListener('resize', bump);
    return () => {
      if (frame) cancelAnimationFrame(frame);
      observer?.disconnect();
      pages.removeEventListener('transitionend', bump);
      scroller?.removeEventListener('scroll', bump);
      window.removeEventListener('resize', bump);
    };
  }, [managed, options.canvasHostRef, options.overlayTarget, options.queries, options.scrollContainerRef]);

  const version = useSyncExternalStore(host.subscribe, host.version, host.version);
  const previewVersion = useSyncExternalStore(
    host.subscribe,
    host.previewVersion,
    host.previewVersion
  );
  const previewKey = currentPreviewKey(options.session);
  const publishedZoom = dom && dom.queries === options.queries ? dom.context.zoom : options.zoom;
  const layout = useMemo(
    () =>
      pluginLayout(options.queries, managed ? version : null, publishedZoom, {
        key: previewKey,
        previewVersion,
      }),
    [managed, options.queries, publishedZoom, version, previewKey, previewVersion]
  );
  const layoutStable = useRef<DocxPluginLayout | null>(null);
  if (
    layout?.id !== layoutStable.current?.id ||
    layout?.version !== layoutStable.current?.version ||
    layout?.previewVersion !== layoutStable.current?.previewVersion ||
    (layout?.reservationsVersion ?? null) !== (layoutStable.current?.reservationsVersion ?? null) ||
    layout?.zoom !== layoutStable.current?.zoom
  ) {
    layoutStable.current = layout;
  }
  const currentLayout = layoutStable.current;
  layoutRef.current = currentLayout;

  const viewerReservationTargets = useRef<{
    read: ResidentEngineWorkerClient['documentRead'];
    version: string;
    targets: Map<string, DocxDocumentReadValues['anchorTargets'][number]>;
    pending: Set<string>;
  } | null>(null);
  const viewerReservationTarget = useCallback((target: Exclude<AnchorGeometryTarget, { kind: 'proposal' }>) => {
    const read = latest.current.viewerDocumentRead;
    const version = host.version();
    if (!read || !version) return undefined;
    if (viewerReservationTargets.current?.version !== version || viewerReservationTargets.current.read !== read) {
      viewerReservationTargets.current = { read, version, targets: new Map(), pending: new Set() };
    }
    const cache = viewerReservationTargets.current;
    const key = JSON.stringify(target);
    if (!cache.targets.has(key) && !cache.pending.has(key)) {
      cache.pending.add(key);
      void read({ kind: 'anchorTargets', targets: [target] }).then((reply) => {
        if (viewerReservationTargets.current !== cache || latest.current.viewerDocumentRead !== read ||
          host.version() !== version || reply.version !== version || !reply.value[0]) return;
        cache.targets.set(key, reply.value[0]);
        setMoved((value) => value + 1);
      }, () => undefined).finally(() => cache.pending.delete(key));
    }
    return cache.targets.get(key);
  }, [host]);

  const geometry = useMemo(() => {
    if (!currentLayout || !dom || dom.queries !== options.queries || !layer) return null;
    const shownList = dom.queries.displayList;
    let proposalTarget = false;
    const created: DocxPluginGeometry = createPluginGeometry(
      currentLayout,
      dom.context,
      layer,
      () =>
        host.layoutId() === currentLayout.id &&
        host.previewVersion() === currentLayout.previewVersion &&
        latest.current.zoom === currentLayout.zoom &&
        domRef.current?.queries === dom.queries &&
        domRef.current?.context.zoom === dom.context.zoom &&
        domRef.current?.context.pagesContainer === dom.context.pagesContainer &&
        layer.isConnected &&
        dom.context.pagesContainer.isConnected,
      (hit) =>
        resolvePointPosition(
          latest.current.pagedEditorRef.current,
          hit,
          dom.context.pagesContainer,
          dom.queries
        ),
      dom.queries,
      (reservation = false) => {
        const editor = latest.current.pagedEditorRef.current;
        const session = editor?.getYrsSession();
        const active = session && hasEditorWorkerProposalRounds(session);
        const authority = session
          ? active
            ? proposalTarget || reservation ? workerProposalRoundAuthority(session) : null
            : workerProposalAuthority(session)
          : null;
        const proposalGeometry = authority?.geometry();
        return editor && session && (!active || reservation || proposalTarget || workerOpenReplicaReady(session))
          ? {
              session,
              editor,
              presented: isPresented(dom.context.pagesContainer, dom.queries.displayList),
              reservations: () => ({
                key: resolvedReservationsKey(reservationsRef.current.payload ?? reservationsRef.current.resolved),
                ...reservationsRef.current,
              }),
              ...(authority && proposalGeometry
                ? { proposalGeometry, anchorTarget: reservation && latest.current.viewerSelection
                    ? viewerReservationTarget : authority.anchorTarget }
                : {}),
            }
          : null;
      },
      () =>
        heldCandidate() === created &&
        latest.current.zoom === currentLayout.zoom &&
        dom.context.pagesContainer.isConnected &&
        (isPresented(dom.context.pagesContainer, shownList) || queriesCurrentRef.current),
      (clientX, clientY) => readPluginPositionAtPoint(
        latest.current.pagedEditorRef, clientX, clientY, latest.current.experimentalWorkerOpen === true
      ),
      () => layoutComplete(latest.current.pagedEditorRef.current, dom.queries),
      () => visibleViewport(latest.current.scrollContainerRef?.current ?? layer,
        latest.current.editorRootRef?.current ?? layer, layer),
      () => {
        const range = selectionRef.current.displayRange;
        if (!range) return null;
        if (latest.current.viewerSelection || latest.current.viewerDocumentRead) {
          const head = viewerSelectionRef.current?.head;
          return { ...range, viewer: true, ...(typeof head === 'number' ? { focus: head } : {}) };
        }
        const editor = latest.current.pagedEditorRef.current;
        const head = readSelection(editor?.getYrsSession())?.head;
        const focus = head && editor?.yrsLocToDisplayPosition(head);
        return range && head?.story === range.story && typeof focus === 'number' &&
          focus >= Math.min(range.from, range.to) && focus <= Math.max(range.from, range.to)
          ? { ...range, focus } : range;
      },
      host.subscribe,
      () => selectionPublicationRef.current?.story ?? null
    );
    const resolveAnchor = created.getAnchorGeometry;
    created.getAnchorGeometry = (target) => {
      host.flushSelection();
      if (target.kind === 'selection' && (!isPresented(dom.context.pagesContainer, shownList) ||
        latest.current.pagedEditorRef.current?.hasPendingInput())) {
        return anchorFailure('layout-unavailable', 'No rendered layout shows this selection yet');
      }
      const previous = proposalTarget;
      proposalTarget = target.kind === 'proposal';
      try { return resolveAnchor(target); }
      finally { proposalTarget = previous; }
    };
    const readAnchors = created.readAnchorGeometries;
    created.readAnchorGeometries = (targets) => { host.flushSelection(); return readAnchors(targets); };
    return created;
    // `moved` rebuilds the geometry when its elements move without a new frame.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [host, currentLayout, dom, options.queries, layer, moved, viewerReservationTarget]);
  geometryRef.current = geometry;
  // Overlays keep the geometry the host last adopted until geometry for its next layout exists.
  const adopted = geometry && host.layoutId() === geometry.layout.id ? geometry : null;
  const heldGeometry = adopted ?? heldCandidate();
  useLayoutEffect(() => {
    if (adopted && options.session) {
      adoptedRef.current = { session: options.session, geometry: adopted };
    } else if (!managed || !heldCandidate()) {
      adoptedRef.current = null;
    }
    // Pages that show a layout of the current version get its geometry next.
    queriesCurrentRef.current = layout !== null;
  });
  // A frame painted during the hold may retire the held geometry.
  const holding = !adopted && heldGeometry !== null;
  useEffect(() => {
    if (!holding) return;
    return onPresented(() => host.geometryChanged());
  }, [host, holding]);

  useLayoutEffect(() => {
    host.layoutChanged(currentLayout);
    publishSelection();
    host.flushSelection();
  }, [host, currentLayout, options.layoutError, publishSelection]);

  useLayoutEffect(() => {
    if (!managed) return;
    return displayWindowOf(options.queries)?.subscribe(() => {
      host.geometryChanged();
      if (layoutRef.current) host.layoutPresented(layoutRef.current);
    });
  }, [host, managed, options.queries]);

  useEffect(() => {
    host.geometryChanged();
    if (!geometry || !dom) return;
    const shown = () => isPresented(dom.context.pagesContainer, dom.queries.displayList);
    if (shown()) {
      host.geometryPresented(geometry.layout);
      return;
    }
    let frame = 0;
    const settle = () => {
      if (!shown()) {
        frame = requestAnimationFrame(settle);
        return;
      }
      host.geometryChanged();
      host.layoutPresented(geometry.layout);
    };
    frame = requestAnimationFrame(settle);
    return () => cancelAnimationFrame(frame);
  }, [host, geometry, dom]);

  const viewerTargets = useRef<{
    read: ResidentEngineWorkerClient['documentRead'];
    version: string;
    targets: Map<string, DocxDocumentReadValues['navigationTarget']>;
    pending: Set<string>;
  } | null>(null);
  const place = useCallback(
    (anchor: DocxPluginSidebarItem<unknown>['anchor']) => {
      const { queries, zoom, canvasHostRef, overlayTarget, viewerDocumentRead } = latest.current;
      const pages = canvasHostRef.current;
      if (!queries || !pages || !overlayTarget) return null;
      let resolved: DocxDocumentReadValues['navigationTarget'];
      if (viewerDocumentRead) {
        const version = presentedWorkerVersion(queries);
        if (version === null) return null;
        if (viewerTargets.current?.version !== version || viewerTargets.current.read !== viewerDocumentRead) {
          viewerTargets.current = { read: viewerDocumentRead, version, targets: new Map(), pending: new Set() };
        }
        if (anchor.version !== host.version() || anchor.version !== version) return null;
        const cache = viewerTargets.current;
        const key = `${anchor.version}\u0000${anchor.story}\u0000${anchor.paraId}`;
        const target = cache.targets.get(key);
        if (target === undefined) {
          if (!cache.pending.has(key)) {
            cache.pending.add(key);
            void viewerDocumentRead({ kind: 'navigationTarget', story: anchor.story, paraId: anchor.paraId })
              .then((reply) => {
                if (viewerTargets.current !== cache || latest.current.viewerDocumentRead !== viewerDocumentRead ||
                  presentedWorkerVersion(latest.current.queries) !== version || host.version() !== version ||
                  reply.version !== version) return;
                if (typeof reply.value === 'object' && reply.value !== null) {
                  cache.targets.set(key, reply.value);
                  setMoved((value) => value + 1);
                }
              }, () => undefined)
              .finally(() => cache.pending.delete(key));
          }
          return null;
        }
        resolved = target;
      } else {
        const session = latest.current.pagedEditorRef.current?.getYrsSession() ?? null;
        if (!session || anchor.version !== host.version() || sourceVersionOf(queries) !== anchor.version) return null;
        resolved = resolveParagraph(session, anchor);
      }
      if (typeof resolved === 'string') return null;
      const rect = queries.anchorRect(resolved.position);
      if (!rect) return null;
      const pageRect = resolveDisplayPageClientRect(pages, queries, rect.pageIndex);
      const pageSize = queries.pageSize(rect.pageIndex);
      if (!pageRect || !pageSize || pageSize.height <= 0) return null;
      const y =
        pageRect.top -
        overlayTarget.getBoundingClientRect().top +
        rect.y * (pageRect.height / pageSize.height);
      const scale = (zoom > 0 ? zoom : 1) * effectiveZoom(overlayTarget);
      return { position: resolved.position, y: y / scale };
    },
    [host]
  );

  const sidebarItems = useMemo(
    () => (activations.length > 0 ? managedSidebarItems(host, activations, place) : []),
    // `moved` re-places cards when the pages move without a new frame.
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [host, activations, place, options.queries, options.zoom, version, moved]
  );

  const beginLoad = useCallback(() => {
    viewerSelectionRef.current = null;
    detachAuthority.current?.();
    host.close('document-replaced');
  }, [host]);

  return {
    host,
    managed,
    activations: managed ? activations : NO_ACTIVATIONS,
    reservations,
    reservationSets,
    sidebarItems,
    renderedDomContext: dom?.context ?? null,
    heldGeometry,
    overlayLayerRef: setLayer,
    onRenderedDomContext,
    beginLoad,
    publishSelection,
    publishViewerSelection,
  };
}
