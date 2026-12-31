import { lazy, StrictMode, Suspense, useMemo, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { CollaborationProvider as DocxProvider, type CollaborationReplica as DocxReplica,
  type CollaborationTransport, type CollaborationTransportEvent } from '@betteroffice/docx/collaboration';
import { CollaborationProvider as XlsxProvider, type CollaborationReplica as XlsxReplica } from '@betteroffice/xlsx/collaboration';
import { CollaborationProvider as PptxProvider, type AsyncCollaborationReplica } from '@betteroffice/pptx/collaboration';
import { DocxEditor } from '@betteroffice/docx-react';
import { XlsxEditor } from '@betteroffice/xlsx-react';
import { PptxEditor } from '@betteroffice/pptx-react';
import { classifyFrame, RetainedUpdateLog } from '../../../apps/relay/src/retention';
import { MAX_COLLABORATION_FRAME_BYTES } from '../../../shared/collaboration-limits';
import '@betteroffice/docx-react/styles.css';

const query = new URLSearchParams(location.search);
const editor = query.get('editor');
const probe = { ready: 0, errors: [] as string[], saves: [] as number[][], workers: 0, order: [] as string[], hideOnEdit: false };
Object.assign(window, { __hiddenEditor: probe });

const NativeWorker = window.Worker;
window.Worker = class extends NativeWorker {
  constructor(url: string | URL, options?: WorkerOptions) { super(url, options); probe.workers++; probe.order.push('start'); }
  private stopped = false;
  terminate() { if (!this.stopped) { this.stopped = true; probe.workers--; probe.order.push('end'); } super.terminate(); }
};

const panel = (name: string) => lazy(() => new Promise<{ default: () => React.JSX.Element }>((resolve) => {
  setTimeout(() => resolve({ default: () => <aside>{name} panel</aside> }), Number(query.get('panel') ?? 600));
}));
const panels = { Comments: panel('Comments'), History: panel('History') };

const log = new RetainedUpdateLog(512, MAX_COLLABORATION_FRAME_BYTES);
function room(): CollaborationTransport {
  const listeners = new Set<(event: CollaborationTransportEvent) => void>();
  const emit = (event: CollaborationTransportEvent) => { for (const listener of listeners) listener(event); };
  return {
    connect() { emit({ type: 'open' }); emit({ type: 'message', data: log.syncRequest() }); },
    disconnect() {},
    onEvent(listener) { listeners.add(listener); return () => { listeners.delete(listener); }; },
    send(data) {
      if (classifyFrame(data).kind === 'document') log.retain(data);
      for (const response of log.responses(data)) queueMicrotask(() => emit({ type: 'message', data: response }));
      return true;
    },
  };
}

function useRoom<P extends { connect(): void; destroy(): void }, R>(create: (replica: R) => P) {
  return useMemo(() => {
    let provider: P | undefined;
    return { clientId: 5300, onReplica(replica: R | null) {
      provider?.destroy();
      provider = replica ? create(replica) : undefined;
      provider?.connect();
    } };
  }, []);
}

function Page() {
  const [file, setFile] = useState<Uint8Array>();
  const [open, setOpen] = useState<(keyof typeof panels)[]>([]);
  const [shown, setShown] = useState(true);
  const [copy, setCopy] = useState(0);
  const docx = useRoom((replica: DocxReplica) => new DocxProvider(replica, room()));
  const xlsx = useRoom((replica: XlsxReplica) => new XlsxProvider(replica, room()));
  const pptx = useRoom((replica: AsyncCollaborationReplica) => new PptxProvider(replica, room()));
  const shared = query.has('shared');
  const props = {
    downloadOnSave: false,
    ...(query.has('page') ? { experimentalWorkerOpen: false as const } : {}),
    autosave: query.has('autosave') ? { idleMs: Number(query.get('autosave')) || 60_000 } : undefined,
    onReady() { probe.ready++; },
    onSaveState(state: string) {
      if (state !== 'dirty' || !probe.hideOnEdit) return;
      probe.hideOnEdit = false;
      setOpen((names) => [...names, 'Comments']);
    },
    onError(error: Error) { probe.errors.push(error.message); },
    onSave(bytes: ArrayBuffer | Uint8Array) {
      probe.saves.push(Array.from(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes)));
    },
  };
  return <>
    <div>
      <input type="file" aria-label="Choose file" onChange={async ({ currentTarget }) => {
        const selected = currentTarget.files?.[0];
        if (selected) setFile(new Uint8Array(await selected.arrayBuffer()));
      }} />
      {(['Comments', 'History'] as const).map((name) =>
        <button key={name} type="button" onClick={() => setOpen((names) => [...names, name])}>Open {name}</button>)}
      <button type="button" onClick={() => setShown((value) => !value)}>Toggle editor</button>
      <button type="button" onClick={() => setCopy((value) => value + 1)}>Another editor</button>
    </div>
    <Suspense fallback={<p>Loading panel</p>}>
      <main key={copy} onKeyDownCapture={(event) => {
        if (query.has('close') && event.key === 's' && (event.ctrlKey || event.metaKey)) setTimeout(() => setShown(false));
      }}>
        {shown && file && editor === 'docx' && <DocxEditor {...props} documentBuffer={file} collaboration={shared ? docx : undefined} />}
        {shown && file && editor === 'xlsx' && <XlsxEditor {...props} file={file} collaboration={shared ? xlsx : undefined} />}
        {shown && file && editor === 'pptx' && <PptxEditor {...props} file={file} collaboration={shared ? pptx : undefined} />}
      </main>
      {open.map((name) => { const Panel = panels[name]; return <Panel key={name} />; })}
    </Suspense>
  </>;
}

createRoot(document.getElementById('root')!).render(query.has('strict') ? <StrictMode><Page /></StrictMode> : <Page />);
