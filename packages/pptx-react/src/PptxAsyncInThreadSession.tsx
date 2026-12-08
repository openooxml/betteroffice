import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { PptxAsyncEditorInternalProps, PptxEditorApi } from './PptxEditor';
import { PptxEditorContent } from './PptxEditorContent';
import type { PptxAsyncEditorApi } from './worker/createPeerlessEditorApi';
import { createInThreadAsyncEditorApi, asyncCollaboration } from './createInThreadAsyncEditorApi';

export function PptxAsyncInThreadSession(props: PptxAsyncEditorInternalProps) {
  const callbacks = useRef(props);
  callbacks.current = props;
  const [api, setApi] = useState<PptxAsyncEditorApi | null>(null);
  const readOnly = useRef(props.readOnly);
  readOnly.current = props.readOnly;
  const ready = useCallback((value: PptxEditorApi, requireActive: () => void) => {
    setApi(createInThreadAsyncEditorApi(value, () => Boolean(readOnly.current), requireActive,
      (bytes) => callbacks.current.onSave?.(bytes)));
  }, []);
  const collaborationIdentity = useMemo(() => ({}), [Boolean(props.collaboration), props.collaboration?.roomId]);
  const onReplica = useMemo(() => asyncCollaboration(props.collaboration)?.onReplica, [props.collaboration?.onReplica]);
  const collaboration = props.collaboration ? { ...props.collaboration, onReplica } : undefined;
  useEffect(() => {
    if (!api) return;
    const cleanup = callbacks.current.onReady?.(api);
    return typeof cleanup === 'function' ? cleanup : undefined;
  }, [api]);
  return <PptxEditorContent {...props} collaboration={collaboration} collaborationIdentity={collaborationIdentity} onReady={ready} />;
}
