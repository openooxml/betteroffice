import { useEffect, useMemo, useRef, useState } from 'react';
import { useEditorRef } from '../../../shared/editorRef';
import type { PptxAsyncEditorInternalProps, PptxEditorApi } from './PptxEditor';
import { PptxEditorContent } from './PptxEditorContent';
import { createInThreadAsyncEditorApi, asyncCollaboration } from './createInThreadAsyncEditorApi';

export function PptxAsyncInThreadSession(props: PptxAsyncEditorInternalProps) {
  const callbacks = useRef(props);
  callbacks.current = props;
  const publish = useEditorRef(props.editorRef, props.file);
  const [ready, setReady] = useState<{ api: PptxEditorApi; publish: typeof publish } | null>(null);
  const opened = useRef<{ api: PptxEditorApi; close?: () => void } | null>(null);
  const asyncHost = useMemo(() => ({ close() {
    const { close } = opened.current ?? {};
    opened.current = null;
    setReady(null);
    close?.();
  } }), []);
  const collaborationIdentity = useMemo(() => ({}), [Boolean(props.collaboration), props.collaboration?.roomId]);
  const onReplica = useMemo(() => asyncCollaboration(props.collaboration)?.onReplica, [props.collaboration?.onReplica]);
  const collaboration = props.collaboration ? { ...props.collaboration, onReplica } : undefined;
  useEffect(() => {
    const file = opened.current;
    if (ready?.publish !== publish || file?.api !== ready.api) return;
    const close = publish(() => createInThreadAsyncEditorApi(ready.api, () => Boolean(callbacks.current.readOnly),
      (bytes) => callbacks.current.onSave?.(bytes)), callbacks.current.onReady, () => opened.current === file);
    file.close = close;
    return close;
  }, [ready, publish]);
  return <PptxEditorContent {...props} asyncHost={asyncHost} collaboration={collaboration}
    collaborationIdentity={collaborationIdentity} onReady={(api) => { opened.current = { api }; setReady({ api, publish }); }} />;
}
