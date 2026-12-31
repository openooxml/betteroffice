import { forwardRef, useEffect, useMemo, useState } from 'react';
import { editorFile } from '@betteroffice/shared/editorFile';
import { missingWorkerRenderCapabilities } from '@betteroffice/shared/office-session/render/workerCapabilities';
import type {
  WorkerSessionProps, XlsxAsyncEditorProps, XlsxAsyncSessionProps, XlsxEditorProps, XlsxLegacyEditorProps,
  XlsxWorkerEditorProps, XlsxWorkerViewerProps,
} from './XlsxEditor.types';
import type { XlsxAsyncEditorApi } from './worker/createAsyncEditorApi';
import { BlobXlsxEditorLoader, LegacyXlsxEditorLoader, XlsxAsyncInThreadSessionLoader } from './XlsxEditorLoader';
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

function missingCapability() {
  return missingWorkerRenderCapabilities(['Worker', 'OffscreenCanvas'], { firstOnly: true })[0];
}

function XlsxAsyncEditorSession(props: XlsxAsyncSessionProps) {
  const inThread = props.experimentalWorkerOpen === false;
  const identity = useMemo(() => ({}), [props.file, props.collaboration, inThread]);
  const start = () => {
    if (inThread) return { identity, reason: 'deprecated' as const };
    const missing = missingCapability();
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

interface XlsxEditorComponent {
  (props: XlsxAsyncEditorProps): React.JSX.Element;
  (props: XlsxLegacyEditorProps): React.JSX.Element;
  (props: XlsxWorkerViewerProps): React.JSX.Element;
  (props: XlsxWorkerEditorProps): React.JSX.Element;
  (props: WorkerSessionProps): React.JSX.Element;
  (props: XlsxEditorProps): React.JSX.Element;
}

/**
 * `<XlsxEditor />`: the editor shell. A dpr-aware canvas paints the grid; DOM
 * overlays (selection marquee, active-cell outline, in-cell editor) sit above it,
 * positioned from the same display-list geometry the painter uses. A top bar
 * holds the name box, formula bar, and save/undo/redo; an offscreen `role=grid`
 * mirror serves screen readers. All compute lives in `@betteroffice/xlsx`; this
 * layer is framework glue: keyboard/mouse wiring, focus flow, and DOM chrome.
 */
export const XlsxEditor = forwardRef<XlsxAsyncEditorApi,
  XlsxEditorProps | XlsxLegacyEditorProps | XlsxWorkerViewerProps | XlsxWorkerEditorProps | WorkerSessionProps
>(function XlsxEditor(props, editorRef) {
  const input = useMemo(() => editorFile(props.file), [props.file]);
  const blob = (input as Blob | undefined)?.arrayBuffer ? input as Blob : undefined;
  if (blob && !props[LEGACY_SYNC_API] && props.experimentalWorkerOpen !== false && !missingCapability()) prefetchPeerlessXlsxEditor();
  const render = (file?: Uint8Array) => props[LEGACY_SYNC_API] === true
    ? <LegacyXlsxEditorLoader {...props} file={file} /> : <XlsxAsyncEditorSession {...props} file={file} editorRef={editorRef} />;
  return <LocaleProvider i18n={props.i18n}>
    {blob ? <BlobXlsxEditorLoader {...props} file={blob}>{render}</BlobXlsxEditorLoader> : render(input as Uint8Array | undefined)}
  </LocaleProvider>;
}) as XlsxEditorComponent;
