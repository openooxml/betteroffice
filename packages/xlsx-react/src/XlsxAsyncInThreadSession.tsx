import { useCallback, useRef } from 'react';
import { useEditorRef } from '../../../shared/editorRef';
import type { XlsxAsyncSessionProps, XlsxEditorApi } from './XlsxEditor.types';
import { XlsxEditorContent, type XlsxInThreadHostFunctions } from './XlsxEditorContent';
import { XlsxCommandAdmissionError } from './commands/createXlsxCommandStore';
import { createInThreadAsyncEditorApi } from './createInThreadAsyncEditorApi';
import { useInThreadFonts } from './useInThreadFonts';

export function XlsxAsyncInThreadSession(props: XlsxAsyncSessionProps) {
  const publish = useEditorRef(props.editorRef, props.file);
  const latest = useRef(props);
  latest.current = props;
  const current = useRef<XlsxEditorApi | null>(null);
  const asyncHostRef = useRef<XlsxInThreadHostFunctions | undefined>(undefined);
  const openedFonts = useInThreadFonts(props);
  const latestFonts = useRef(openedFonts);
  latestFonts.current = openedFonts;
  const ready = useCallback((api: XlsxEditorApi) => {
    const host = asyncHostRef.current;
    asyncHostRef.current = undefined;
    current.current = api;
    const cleanup = publish(() => createInThreadAsyncEditorApi(api, props.collaboration !== undefined, () => {
      if (current.current !== api) throw new XlsxCommandAdmissionError('document-replaced');
    }, () => latest.current.onSave, () => latest.current.defaultFonts, host?.saveWithWarnings, host?.afterInput, host?.recalculate,
    () => latestFonts.current), props.onReady, () => host?.isOpen() ?? true);
    return () => {
      if (current.current === api) current.current = null;
      cleanup();
    };
  }, [props.onReady, props.collaboration, publish]);
  return <XlsxEditorContent {...props} experimentalWorkerOpen={false} onReady={ready} asyncHostRef={asyncHostRef} openedFonts={openedFonts} />;
}
