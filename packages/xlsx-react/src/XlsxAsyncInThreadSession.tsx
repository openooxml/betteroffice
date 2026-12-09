import { useCallback, useRef } from 'react';
import type { XlsxAsyncEditorProps, XlsxEditorApi } from './XlsxEditor.types';
import { XlsxEditorContent } from './XlsxEditorContent';
import { XlsxCommandAdmissionError } from './commands/createXlsxCommandStore';
import { createInThreadAsyncEditorApi } from './createInThreadAsyncEditorApi';

export function XlsxAsyncInThreadSession({ onReady, ...props }: Omit<XlsxAsyncEditorProps, 'file'> & { file?: Uint8Array }) {
  const latest = useRef(props);
  latest.current = props;
  const current = useRef<XlsxEditorApi | null>(null);
  const ready = useCallback((api: XlsxEditorApi, afterInput: <T>(operation: () => T) => Promise<T>) => {
    current.current = api;
    const cleanup = onReady?.(createInThreadAsyncEditorApi(api, props.collaboration !== undefined, () => {
      if (current.current !== api) throw new XlsxCommandAdmissionError('document-replaced');
    }, () => latest.current.onSave, () => latest.current.defaultFonts, afterInput));
    return () => {
      if (current.current === api) current.current = null;
      cleanup?.();
    };
  }, [onReady, props.collaboration]);
  return <XlsxEditorContent {...props} experimentalWorkerOpen={false} onAsyncReady={ready} />;
}
