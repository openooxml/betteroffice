import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { useAutosave } from '../../../shared/autosave/useAutosave';
import type { PptxAsyncEditorInternalProps, PptxDocumentChange, PptxEditorApi } from './PptxEditor';
import { PptxEditorContent } from './PptxEditorContent';
import type { PptxAsyncEditorApi } from './worker/createPeerlessEditorApi';
import { createInThreadAsyncEditorApi, asyncCollaboration } from './createInThreadAsyncEditorApi';

export function PptxAsyncInThreadSession(props: PptxAsyncEditorInternalProps) {
  const callbacks = useRef(props);
  callbacks.current = props;
  const [opened, setOpened] = useState<{ file: PptxAsyncEditorInternalProps['file']; api: PptxAsyncEditorApi } | null>(null);
  const readOnly = useRef(props.readOnly);
  readOnly.current = props.readOnly;
  const ready = useCallback((value: PptxEditorApi) => {
    setOpened({ file: callbacks.current.file,
      api: createInThreadAsyncEditorApi(value, () => Boolean(readOnly.current), (bytes) => callbacks.current.onSave?.(bytes)) });
  }, []);
  const collaborationIdentity = useMemo(() => ({}), [Boolean(props.collaboration), props.collaboration?.roomId]);
  const onReplica = useMemo(() => asyncCollaboration(props.collaboration)?.onReplica, [props.collaboration?.onReplica]);
  const collaboration = props.collaboration ? { ...props.collaboration, onReplica } : undefined;
  const api = opened?.api;
  const autosavePolicy = opened?.file === props.file && api && props.onSave && !props.readOnly && !collaboration
    ? props.autosave : false;
  const autosave = useAutosave({
    autosave: autosavePolicy,
    autosavePaused: props.autosavePaused,
    onSaveState: props.onSaveState,
    save: async () => (await api?.save())?.byteLength ?? null,
  }, api);
  const changed = (change: PptxDocumentChange) => {
    autosave.changed(change.version);
    props.onDocumentChange?.(change);
  };
  useEffect(() => {
    if (!api) return;
    const cleanup = callbacks.current.onReady?.(api);
    return typeof cleanup === 'function' ? cleanup : undefined;
  }, [api]);
  return <PptxEditorContent {...props} collaboration={collaboration} collaborationIdentity={collaborationIdentity} onReady={ready}
    onDocumentChange={autosavePolicy ? changed : props.onDocumentChange} />;
}
