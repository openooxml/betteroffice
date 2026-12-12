import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { missingWorkerRenderCapabilities } from '../../../shared/office-session/render/workerCapabilities';
import { useAutosave, type AutosaveProps } from '../../../shared/autosave/useAutosave';
import type {
  WorkerSessionProps, XlsxAsyncEditorProps, XlsxEditorProps, XlsxLegacyEditorProps,
  XlsxWorkerEditorProps, XlsxWorkerViewerProps,
} from './XlsxEditor.types';
import { LegacyXlsxEditorLoader, XlsxAsyncInThreadSessionLoader } from './XlsxEditorLoader';
import { LocaleProvider } from './i18n';
import { LEGACY_SYNC_API } from './runtimeOptions';
import { warnXlsxEngine } from './engineWarnings';
import { prefetchPeerlessXlsxEditor, XlsxWorkerEditor } from './worker/XlsxWorkerEditor';

export { XlsxSaveRefusedError } from './XlsxSaveRefusedError';
export type {
  XlsxEditorProps, XlsxDocumentChange, XlsxInThreadEditorProps, XlsxLegacyEditorProps, XlsxEditorApi,
  XlsxPointPosition, XlsxEditorCollaborationOptions, XlsxWorkerViewerApi, XlsxWorkerViewerProps,
  XlsxAsyncEditorProps, XlsxWorkerEditorProps,
} from './XlsxEditor.types';
import type { XlsxDocumentChange, XlsxEditorApi, XlsxWorkerViewerApi } from './XlsxEditor.types';
import type { XlsxAsyncEditorApi } from './worker/createAsyncEditorApi';
import type { XlsxWorkerEditorApi } from './worker/createWorkerEditorApi';

function XlsxAsyncEditorSession(props: Omit<XlsxAsyncEditorProps, 'file'> & { file?: Uint8Array }) {
  const inThread = props.experimentalWorkerOpen === false;
  const identity = useMemo(() => ({}), [props.file, props.collaboration, inThread]);
  const start = () => {
    if (inThread) return { identity, reason: 'deprecated' as const };
    const [missing] = missingWorkerRenderCapabilities(['Worker', 'OffscreenCanvas'], { firstOnly: true });
    return { identity, reason: missing === 'Worker' ? 'no-worker' as const
      : missing === 'OffscreenCanvas' ? 'no-offscreen-canvas' as const : undefined };
  };
  const [choice, setChoice] = useState(start);
  const engine = choice.identity === identity ? choice : start();
  if (choice !== engine) setChoice(engine);
  useEffect(() => { if (engine.reason) warnXlsxEngine(engine.reason); }, [engine.reason]);
  if (!engine.reason) prefetchPeerlessXlsxEditor();
  return engine.reason ? <XlsxAsyncInThreadSessionLoader {...props} /> : <XlsxWorkerEditor {...props} backend="peerless" />;
}

type XlsxAutosaveApi = { save?: () => Promise<Uint8Array | null> | Uint8Array | null };

/** Every API shape an engine route hands to `onReady`. */
type XlsxEditorAnyApi = XlsxAsyncEditorApi | XlsxEditorApi | XlsxWorkerEditorApi | XlsxWorkerViewerApi;
type XlsxReadyHandler = (api: XlsxEditorAnyApi) => void | (() => void);

/**
 * The save the autosave timer runs. The async editor's `save()` commits pending
 * input, hands its bytes to `onSave` and never downloads; the deprecated
 * in-thread save only returns them, so autosave stays off on that route rather
 * than write a file the host never hears about.
 */
async function savedBytesOf(api: XlsxAutosaveApi | null): Promise<number | null> {
  if (!api?.save) return null;
  const result = api.save();
  if (!result || typeof (result as Promise<Uint8Array | null>).then !== 'function') return null;
  const bytes = await (result as Promise<Uint8Array | null>);
  return bytes ? bytes.byteLength : null;
}

/** The autosave props, on top of whichever engine route the host chose. */
type XlsxAutosaveEditorProps = AutosaveProps & {
  onDocumentChange?: (change: XlsxDocumentChange) => void;
  onReady?: (api: unknown) => void | (() => void);
};

/**
 * `<XlsxEditor />`: the editor shell. A dpr-aware canvas paints the grid; DOM
 * overlays (selection marquee, active-cell outline, in-cell editor) sit above it,
 * positioned from the same display-list geometry the painter uses. A top bar
 * holds the name box, formula bar, and save/undo/redo; an offscreen `role=grid`
 * mirror serves screen readers. All compute lives in `@betteroffice/xlsx`; this
 * layer is framework glue: keyboard/mouse wiring, focus flow, and DOM chrome.
 */
export function XlsxEditor(props: XlsxAsyncEditorProps): React.JSX.Element;
export function XlsxEditor(props: XlsxLegacyEditorProps): React.JSX.Element;
export function XlsxEditor(props: XlsxWorkerViewerProps): React.JSX.Element;
export function XlsxEditor(props: XlsxWorkerEditorProps): React.JSX.Element;
export function XlsxEditor(props: WorkerSessionProps): React.JSX.Element;
export function XlsxEditor(props: XlsxEditorProps): React.JSX.Element;
export function XlsxEditor(props: XlsxEditorProps | XlsxLegacyEditorProps | XlsxWorkerViewerProps | XlsxWorkerEditorProps | WorkerSessionProps): React.JSX.Element {
  const file = useMemo(() => props.file instanceof ArrayBuffer ? new Uint8Array(props.file) : props.file, [props.file]);
  const host = props as typeof props & XlsxAutosaveEditorProps;
  const api = useRef<XlsxAutosaveApi | null>(null);
  const autosave = useAutosave({
    autosave: host.autosave,
    autosavePaused: host.autosavePaused,
    onSaveState: host.onSaveState,
    save: () => savedBytesOf(api.current),
  });
  const onChangeRef = useRef(host.onDocumentChange);
  onChangeRef.current = host.onDocumentChange;
  const onReadyRef = useRef<XlsxReadyHandler | undefined>(host.onReady as unknown as XlsxReadyHandler | undefined);
  onReadyRef.current = host.onReady as unknown as XlsxReadyHandler | undefined;
  const changed = useCallback((change: XlsxDocumentChange) => {
    autosave.changed(change.version);
    onChangeRef.current?.(change);
  }, [autosave]);
  const ready = useCallback((value: XlsxEditorAnyApi) => {
    api.current = value as XlsxAutosaveApi;
    const cleanup = onReadyRef.current?.(value);
    return () => {
      if (api.current === (value as unknown as XlsxAutosaveApi)) api.current = null;
      if (typeof cleanup === 'function') cleanup();
    };
  }, []);
  const normalized = { ...props, file };
  // With autosave off the host's own callbacks pass through untouched; the
  // wrappers fit every route's callback shape and each still receives its own API.
  const autosaveHandlers = Boolean(host.autosave) ? { onDocumentChange: changed, onReady: ready } : {};
  return <LocaleProvider i18n={props.i18n}>
    {normalized[LEGACY_SYNC_API] === true
      ? <LegacyXlsxEditorLoader {...normalized} {...autosaveHandlers} />
      : <XlsxAsyncEditorSession {...normalized} {...autosaveHandlers} />}
  </LocaleProvider>;
}
