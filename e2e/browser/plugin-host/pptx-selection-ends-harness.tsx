import { createRoot } from 'react-dom/client';
import { PptxEditor, type PptxAsyncEditorApi } from '@betteroffice/pptx-react';
import { CollaborationProvider, type AsyncCollaborationReplica, type CollaborationTransport, type CollaborationTransportEvent } from '@betteroffice/pptx/collaboration';

type Socket = (event: CollaborationTransportEvent) => void;
const sockets = new Set<Socket>();
/** A room of this page: what one editor sends reaches the others. */
function transport(): CollaborationTransport {
  const listeners = new Set<Socket>();
  const socket: Socket = (event) => { for (const listener of listeners) listener(event); };
  return {
    connect() { sockets.add(socket); socket({ type: 'open' }); },
    disconnect() { sockets.delete(socket); socket({ type: 'close' }); },
    send(data) {
      const bytes = data.slice();
      for (const other of sockets) if (other !== socket) setTimeout(() => { if (sockets.has(other)) other({ type: 'message', data: bytes.slice() }); }, 0);
      return true;
    },
    onEvent(listener) { listeners.add(listener); return () => { listeners.delete(listener); }; },
  };
}

const errors: string[] = [];
const [file, font] = await Promise.all(['/selection-ends.pptx', '/selection-ends.ttf'].map(async (path) => new Uint8Array(await (await fetch(path)).arrayBuffer())));
const fonts = [{ family: 'Liberation Sans', bytes: font! }];
const providers: (CollaborationProvider | undefined)[] = [];
const onReplica = [0, 1].map((index) => (replica: AsyncCollaborationReplica | null) => {
  providers[index]?.destroy();
  providers[index] = undefined;
  if (!replica) return;
  const provider = new CollaborationProvider(replica, transport(), { user: { name: `Person ${index}` } });
  provider.onError((error) => errors.push(error.message));
  providers[index] = provider;
  provider.connect();
});
const ready = Promise.all([0, 1].map((index) => new Promise<PptxAsyncEditorApi>((resolve) => {
  const slot = document.getElementById('root')!.appendChild(document.createElement('div'));
  slot.dataset.editor = String(index);
  slot.style.cssText = 'float: left; width: 50%; height: 100%';
  createRoot(slot).render(<PptxEditor file={file!.slice()} fonts={fonts} clientId={6100 + index} collaboration={{ clientId: 6100 + index, onReplica: onReplica[index] } as never}
    onError={(error) => errors.push(error.message)} onReady={resolve} />);
})));

declare global {
  interface Window { __selectionEnds: { ready: Promise<unknown>; errors: string[]; text(index: number): Promise<string> } }
}
window.__selectionEnds = { ready: ready.then(() => true), errors, async text(index) {
  const result = await (await ready)[index]!.readContent();
  if (!result.ok) throw new Error(result.failure.message);
  return result.stories.map(({ text }) => text).join('|');
} };
