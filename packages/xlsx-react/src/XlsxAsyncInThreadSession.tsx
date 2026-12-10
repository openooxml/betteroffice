import type { SaveResult } from '@betteroffice/xlsx';
import { useCallback, useRef } from 'react';
import type { XlsxAsyncEditorProps, XlsxEditorApi } from './XlsxEditor.types';
import { XlsxEditorContent } from './XlsxEditorContent';
import { XlsxCommandAdmissionError } from './commands/createXlsxCommandStore';
import { createInThreadAsyncEditorApi } from './createInThreadAsyncEditorApi';

export function XlsxAsyncInThreadSession(props: Omit<XlsxAsyncEditorProps, 'file'> & { file?: Uint8Array }) {
  const latest = useRef(props);
  latest.current = props;
  const current = useRef<XlsxEditorApi | null>(null);
  const saveWithWarningsRef = useRef<(() => SaveResult) | undefined>(undefined);
  const ready = useCallback((api: XlsxEditorApi) => {
    const saveWithWarnings = saveWithWarningsRef.current;
    saveWithWarningsRef.current = undefined;
    current.current = api;
    const cleanup = props.onReady?.(createInThreadAsyncEditorApi(api, props.collaboration !== undefined, () => {
      if (current.current !== api) throw new XlsxCommandAdmissionError('document-replaced');
    }, () => latest.current.onSave, () => latest.current.defaultFonts, saveWithWarnings));
    return () => {
      if (current.current === api) current.current = null;
      cleanup?.();
    };
  }, [props.onReady, props.collaboration]);
  return <XlsxEditorContent {...props} experimentalWorkerOpen={false} onReady={ready} saveWithWarningsRef={saveWithWarningsRef} />;
}
