import { createRef } from 'react';
import { createRoot } from 'react-dom/client';
import { DocxEditor, type DocxEditorRef } from '@betteroffice/docx-react';
import { CollaborationProvider as DocxProvider, type CollaborationReplica as DocxReplica,
  type AsyncReplicaAdapter as DocxAdapter, type CollaborationTransport, type CollaborationTransportEvent } from '@betteroffice/docx/collaboration';
import { decodeMessages, stateVectorClock } from '@betteroffice/docx/collaboration/protocol';
import { setGoogleFontsEnabled } from '@betteroffice/docx/utils';
import { XlsxEditor, type XlsxAsyncEditorApi } from '@betteroffice/xlsx-react';
import { CollaborationProvider as XlsxProvider, type CollaborationReplica as XlsxReplica,
  type AsyncReplicaAdapter as XlsxAdapter } from '@betteroffice/xlsx/collaboration';
import { PptxEditor, type PptxAsyncEditorApi } from '@betteroffice/pptx-react';
import { CollaborationProvider as PptxProvider, type AsyncCollaborationReplica } from '@betteroffice/pptx/collaboration';
import { peerlessViewStoreFactory } from '../../../packages/pptx-react/src/worker/usePeerlessPresentation';
import { RetainedUpdateLog, classifyFrame } from '../../../apps/relay/src/retention';
import { MAX_COLLABORATION_FRAME_BYTES } from '../../../shared/collaboration-limits';
import { roomFullError } from '../../../shared/collaboration-errors';
import fontUrl from '../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf?url';
import { syntheticDocument, workbook, deck } from './relay-fixtures';
import type { ConnectionEndedProbe } from './connection-ended-probe';
import '@betteroffice/docx-react/styles.css';

const format = new URLSearchParams(location.search).get('format');
const root = createRoot(document.getElementById('root')!);
const sample = 'MMMMMM\nOOOOOO\nHHHHHH';
const clientId = 5300;
const log = new RetainedUpdateLog(512, MAX_COLLABORATION_FRAME_BYTES);
const listeners = new Set<(event: CollaborationTransportEvent) => void>();
function emit(event: CollaborationTransportEvent) {
  for (const listener of listeners) listener(event);
}

let online = false;
function open() {
  online = true;
  emit({ type: 'open' });
  emit({ type: 'message', data: log.syncRequest() });
}

const transport: CollaborationTransport = {
  connect() { if (connects === 1) open(); },
  disconnect() { online = false; },
  onEvent(listener) { listeners.add(listener); return () => { listeners.delete(listener); }; },
  send(data) {
    if (!online) return false;
    if (classifyFrame(data).kind === 'document') log.retain(data);
    for (const response of log.responses(data)) queueMicrotask(() => emit({ type: 'message', data: response }));
    return true;
  },
};

let connects = 0;
let readOnly = false;
let provider: DocxProvider | XlsxProvider | PptxProvider | undefined;
let replica: Pick<AsyncCollaborationReplica, 'clientId' | 'encodeStateVector'>;
let render: () => void;
let text: ConnectionEndedProbe['text'];
let slidePoint: ConnectionEndedProbe['slidePoint'] = () => { throw new Error('No slide'); };

function attach(next: typeof provider, source?: typeof replica) {
  provider?.destroy();
  provider = next;
  if (!next) return;
  if (!source) throw new Error('Missing worker replica');
  replica = source;
  const connect = next.connect.bind(next);
  next.connect = () => { connects++; connect(); };
  render();
  next.connect();
}

if (format === 'docx') {
  setGoogleFontsEnabled(false);
  const file = await syntheticDocument(sample);
  const fonts = { resolve: () => async () => (await fetch(fontUrl)).arrayBuffer() };
  const editor = createRef<DocxEditorRef>();
  const onReplica = (value: DocxReplica | null) =>
    attach(value ? new DocxProvider(value, transport) : undefined, (value as DocxAdapter | null)?.async);
  render = () => root.render(<DocxEditor ref={editor} documentBuffer={file} measurementFontProvider={fonts}
    showRuler={false} showOutlineButton={false} readOnly={readOnly}
    collaboration={{ clientId, onReplica, presence: provider instanceof DocxProvider ? provider : undefined }} />);
  text = async () => {
    const result = await editor.current!.readParagraphs({ story: 'body', view: 'accepted' });
    if (!result.ok) throw new Error(result.failure.message);
    return result.paragraphs.map(paragraph => paragraph.text);
  };
} else if (format === 'xlsx') {
  const file = await workbook();
  let api: XlsxAsyncEditorApi | undefined;
  const onReplica = (value: XlsxReplica | null) =>
    attach(value ? new XlsxProvider(value, transport) : undefined, (value as XlsxAdapter | null)?.async);
  render = () => root.render(<XlsxEditor file={file} readOnly={readOnly} showSheetHeaders
    onReady={editor => { api = editor; }}
    collaboration={{ clientId, onReplica, provider: provider instanceof XlsxProvider ? provider : undefined }} />);
  text = async () => {
    if (!api?.hydrated) return [];
    const result = await api.readCells({ ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A1:A6' } }] });
    if (!result.ok) throw new Error(result.failure.message);
    return result.ranges[0]!.cells.map(row => row[0]!.displayText);
  };
} else if (format === 'pptx') {
  const file = await deck(sample);
  const fonts = [{ family: 'Liberation Sans', bytes: new Uint8Array(await (await fetch(fontUrl)).arrayBuffer()) }];
  let api: PptxAsyncEditorApi | undefined;
  const createStore = peerlessViewStoreFactory.create;
  let store: ReturnType<typeof createStore>;
  peerlessViewStoreFactory.create = (...args) => {
    store = createStore(...args);
    return store;
  };
  const onReplica = (value: AsyncCollaborationReplica | null) =>
    attach(value ? new PptxProvider(value, transport) : undefined, value ?? undefined);
  render = () => root.render(<PptxEditor file={file} fonts={fonts} clientId={clientId} readOnly={readOnly}
    onReady={editor => { api = editor; }}
    collaboration={{ clientId, onReplica, presence: provider instanceof PptxProvider ? provider : undefined }} />);
  text = async () => {
    if (!api?.hydrated) return [];
    await api.flushPendingInput();
    const result = await api.readContent();
    if (!result.ok) throw new Error(result.failure.message);
    return result.stories.flatMap(story => story.text.split('\n'));
  };
  slidePoint = lineIndex => {
    const canvas = document.querySelector<HTMLCanvasElement>('[data-testid="pptx-slide-canvas"]')!;
    const list = store.getSnapshot().confirmed!.displayList;
    const box = list.primitives.find(primitive => primitive.kind === 'textBox');
    if (box?.kind !== 'textBox') throw new Error('Missing slide text');
    const line = box.lines[lineIndex]!;
    const stop = line.caretStops.find(stop => stop.position === line.start + 3)!;
    const bounds = canvas.getBoundingClientRect();
    const scale = bounds.width / list.width;
    return { x: bounds.left + (stop.x + 0.1) * scale, y: bounds.top + (line.y + line.height / 2) * scale };
  };
} else {
  throw new Error('Unknown editor');
}

window.__connectionEnded = {
  status: () => ({ status: provider?.status, synced: provider?.synced, connects }),
  end(full) {
    online = false;
    emit({ type: 'error', error: full ? roomFullError() : new Error('offline') });
  },
  open,
  readOnly() { readOnly = true; render(); },
  text,
  slidePoint,
  async localClock() { return stateVectorClock(await replica.encodeStateVector(), replica.clientId); },
  relayClock() {
    const request = decodeMessages(log.syncRequest())[0];
    if (request?.type !== 'sync-step-1') throw new Error('Missing relay state vector');
    return stateVectorClock(request.stateVector, replica.clientId);
  },
};
render();
