import { Suspense, use } from 'react';
import { createRoot } from 'react-dom/client';
import { CollaborationProvider as DocxProvider, type CollaborationTransport, type CollaborationTransportEvent } from '@betteroffice/docx/collaboration';
import { CollaborationProvider as XlsxProvider } from '@betteroffice/xlsx/collaboration';
import { CollaborationProvider as PptxProvider } from '@betteroffice/pptx/collaboration';
import { DocxEditor } from '@betteroffice/docx-react';
import { XlsxEditor } from '@betteroffice/xlsx-react';
import { PptxEditor } from '@betteroffice/pptx-react';
import { classifyFrame, RetainedUpdateLog } from '../../../apps/relay/src/retention';
import { MAX_COLLABORATION_FRAME_BYTES } from '../../../shared/collaboration-limits';
import { deck, syntheticDocument, workbook } from './relay-fixtures';
import '@betteroffice/docx-react/styles.css';

const query = new URLSearchParams(location.search);
const format = query.get('editor')!;
const hidden = Number(query.get('hidden') ?? 0);

type Socket = (event: CollaborationTransportEvent) => void;
interface Replica { encodeStateAsUpdate(): Uint8Array | Promise<Uint8Array>; async?: Replica }
interface Provider { connect(): void; destroy(): void; readonly synced: boolean; readonly peers: readonly { cursor?: unknown; state?: { cursor?: unknown } }[]; onError(listener: (error: Error) => void): () => void }

const log = new RetainedUpdateLog(512, MAX_COLLABORATION_FRAME_BYTES);
const sockets = new Set<Socket>();
const cut = [false, false];
const deliver = (socket: Socket, data: Uint8Array) => setTimeout(() => { if (sockets.has(socket)) socket({ type: 'message', data }); }, 0);
const people = [0, 1].map(() => ({ socket: undefined as Socket | undefined, provider: undefined as Provider | undefined,
  replica: null as Replica | null, replicas: 0, ready: 0, saves: [] as number[][], errors: [] as string[] }));

function join(index: number) {
  const { socket } = people[index]!;
  if (!socket || cut[index]) return;
  sockets.add(socket);
  socket({ type: 'open' });
  for (const frame of log.snapshot()) deliver(socket, frame);
  deliver(socket, log.syncRequest());
}

function transport(index: number): CollaborationTransport {
  const listeners = new Set<Socket>();
  const socket: Socket = (event) => { for (const listener of listeners) listener(event); };
  return {
    connect() { people[index]!.socket = socket; join(index); },
    disconnect() { sockets.delete(socket); socket({ type: 'close' }); },
    send(data) {
      if (!sockets.has(socket)) return false;
      const bytes = data.slice();
      for (const response of log.responses(bytes)) deliver(socket, response);
      if (classifyFrame(bytes).kind === 'document') log.retain(bytes);
      for (const peer of sockets) if (peer !== socket) deliver(peer, bytes.slice());
      return true;
    },
    onEvent(listener) { listeners.add(listener); return () => { listeners.delete(listener); }; },
  };
}

const Provider = { docx: DocxProvider, xlsx: XlsxProvider, pptx: PptxProvider }[format] as unknown as
  new (replica: Replica, transport: CollaborationTransport, options: { user: { name: string } }) => Provider;
const onReplica = people.map((person, index) => (replica: Replica | null) => {
  person.provider?.destroy();
  person.provider = undefined;
  person.replica = replica;
  if (!replica) { render(); return; }
  person.replicas++;
  const provider = new Provider(replica, transport(index), { user: { name: index ? 'Joiner' : 'Writer' } });
  provider.onError((error) => person.errors.push(error.message));
  person.provider = provider;
  provider.connect();
  queueMicrotask(render);
});

let count = 1;
let gone = false;
let seed: Uint8Array | undefined;
let file: Uint8Array;
let loading: Promise<void> | undefined;
let loaded = () => {};
const root = createRoot(document.getElementById('root')!);

function Panel({ panel }: { panel: Promise<void> }) { use(panel); return <aside>Panel</aside>; }

function Editor({ index }: { index: number }) {
  const person = people[index]!;
  const props = {
    downloadOnSave: false,
    onReady() { person.ready++; },
    onError(error: Error) { person.errors.push(error.message); },
    onSave(bytes: ArrayBuffer | Uint8Array) { person.saves.push(Array.from(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes))); },
    collaboration: { clientId: 6400 + index, initialUpdate: index ? seed : undefined, onReplica: onReplica[index], presence: person.provider } as never,
  };
  return format === 'docx' ? <DocxEditor {...props} documentBuffer={file} /> : format === 'xlsx' ? <XlsxEditor {...props} file={file} />
    : <PptxEditor {...props} file={file} />;
}

function render() {
  root.render(<div style={{ display: 'flex', height: '100%' }}>{Array.from({ length: count }, (_, index) =>
    <section key={index} data-person={index} style={{ width: '50%', height: '100%', minWidth: 0, overflow: 'auto' }}>
      {index !== hidden ? <main style={{ height: '95%' }}><Editor index={index} /></main> : !gone &&
        <Suspense fallback={<p>Loading panel</p>}><main style={{ height: '95%' }}><Editor index={index} /></main>{loading && <Panel panel={loading} />}</Suspense>}
    </section>)}</div>);
}

const until = async (check: () => boolean) => {
  for (let attempt = 0; attempt < 1_200 && !check(); attempt++) await new Promise((resolve) => setTimeout(resolve, 50));
  if (!check()) throw new Error('Timed out');
};

const probe = {
  people,
  ready: (async () => {
    file = format === 'docx' ? await syntheticDocument('Seed') : format === 'xlsx' ? await workbook() : await deck('Seed');
    render();
    await until(() => people[0]!.ready > 0 && people[0]!.provider?.synced === true);
    seed = await (people[0]!.replica!.async ?? people[0]!.replica!).encodeStateAsUpdate();
    count = 2;
    render();
    await until(() => people[1]!.ready > 0 && people[1]!.provider?.synced === true);
  })(),
  hide() { loading = new Promise((resolve) => { loaded = resolve; }); render(); },
  show() { loaded(); },
  leave() { gone = true; render(); },
  cut(index: number) {
    cut[index] = true;
    const { socket } = people[index]!;
    if (socket && sockets.delete(socket)) socket({ type: 'close' });
  },
  mend(index: number) { cut[index] = false; join(index); },
  /** How many of the others this person sees, and how many of those with a cursor. */
  sees(index: number) {
    const peers = people[index]!.provider?.peers ?? [];
    return `${peers.length}/${peers.filter((peer) => peer.cursor ?? peer.state?.cursor).length}`;
  },
};
Object.assign(window, { __hiddenShared: probe });
