import { useCallback, useRef } from 'react';
import { useAutosave } from '../../../shared/autosave/useAutosave';
import type { XlsxAsyncEditorProps, XlsxDocumentChange, XlsxEditorApi } from './XlsxEditor.types';
import type { XlsxAsyncEditorApi } from './worker/createAsyncEditorApi';
import { XlsxEditorContent, type XlsxInThreadHostFunctions } from './XlsxEditorContent';
import { XlsxCommandAdmissionError } from './commands/createXlsxCommandStore';
import { createInThreadAsyncEditorApi } from './createInThreadAsyncEditorApi';

export function XlsxAsyncInThreadSession(props: Omit<XlsxAsyncEditorProps, 'file'> & { file?: Uint8Array }) {
  const latest = useRef(props);
  latest.current = props;
  const current = useRef<XlsxEditorApi | null>(null);
  const asyncApi = useRef<XlsxAsyncEditorApi | null>(null);
  const autosavePolicy = props.onSave && !props.readOnly && !props.collaboration ? props.autosave : false;
  const autosave = useAutosave({
    autosave: autosavePolicy,
    autosavePaused: props.autosavePaused,
    onSaveState: props.onSaveState,
    save: async () => (await asyncApi.current?.save())?.byteLength ?? null,
  }, props.file);
  const changed = (change: XlsxDocumentChange) => {
    autosave.changed(change.version);
    props.onDocumentChange?.(change);
  };
  const asyncHostRef = useRef<XlsxInThreadHostFunctions | undefined>(undefined);
  const ready = useCallback((api: XlsxEditorApi) => {
    const host = asyncHostRef.current;
    asyncHostRef.current = undefined;
    current.current = api;
    const value = createInThreadAsyncEditorApi(api, props.collaboration !== undefined, () => {
      if (current.current !== api) throw new XlsxCommandAdmissionError('document-replaced');
    }, () => latest.current.onSave, () => latest.current.defaultFonts, host?.saveWithWarnings, host?.afterInput, host?.recalculate);
    asyncApi.current = value;
    const cleanup = props.onReady?.(value);
    return () => {
      if (current.current === api) current.current = null;
      if (asyncApi.current === value) asyncApi.current = null;
      cleanup?.();
    };
  }, [props.onReady, props.collaboration]);
  return <XlsxEditorContent {...props} experimentalWorkerOpen={false} onReady={ready} asyncHostRef={asyncHostRef}
    onDocumentChange={autosavePolicy ? changed : props.onDocumentChange} />;
}
