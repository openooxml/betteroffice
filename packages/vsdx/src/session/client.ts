import { createSessionClient } from '../../../../shared/office-session/client';
import { createWorkerTransport } from '../../../../shared/office-session/transport';
import type { VsdxFontFace } from '../types';
import type { OpenDiagramOptions } from '../wasm/loader';
import { diagramOperationNames, type AsyncDiagramSession, type DiagramEvents, type DiagramMirror, type DiagramWorkerMethods } from './protocol';
import { createSessionWorker } from './sessionWorker';

export type { AsyncDiagramSession } from './protocol';

const mirrors = new WeakMap<AsyncDiagramSession, () => DiagramMirror | undefined>();

export function readDiagramSessionMirror(session: AsyncDiagramSession): DiagramMirror | undefined {
  return mirrors.get(session)?.();
}

function copyBytes(bytes: Uint8Array, transfer: Transferable[]): Uint8Array<ArrayBuffer> {
  const copy = new Uint8Array(bytes);
  transfer.push(copy.buffer);
  return copy;
}

function copyFont(face: VsdxFontFace, transfer: Transferable[]): VsdxFontFace {
  return { family: face.family, bold: face.bold, italic: face.italic, bytes: copyBytes(face.bytes, transfer) };
}

export async function openDiagramSession(
  bytes: Uint8Array, options: OpenDiagramOptions = {},
): Promise<AsyncDiagramSession> {
  const transfer: Transferable[] = [];
  const document = copyBytes(bytes, transfer);
  const input: OpenDiagramOptions = {
    clientId: options.clientId,
    fonts: options.fonts?.map((face) => copyFont(face, transfer)),
    initialUpdate: options.initialUpdate && copyBytes(options.initialUpdate, transfer),
  };
  const methods = Object.fromEntries(
    ['open', 'renderPng', ...diagramOperationNames].map((name) => [name, true]),
  ) as Record<keyof DiagramWorkerMethods, true>;
  const client = createSessionClient<DiagramWorkerMethods, DiagramEvents>(
    createWorkerTransport(createSessionWorker()), { methods },
  );
  const { open: _open, ...call } = client.call;
  const assertActive = () => { if (client.failure) throw client.failure; };
  try {
    const { clientId, ...initialMirror } = await client.callWithTransfer('open', [document, input], transfer);
    let mirror: DiagramMirror = initialMirror;
    client.on('changed', (change) => { mirror = change; });

    const session: AsyncDiagramSession = {
      ...call,
      clientId,
      async registerFont(face) {
        assertActive();
        const transfer: Transferable[] = [];
        return client.callWithTransfer('registerFont', [copyFont(face, transfer)], transfer);
      },
      async renderPng(target, { scale, signal } = {}) {
        assertActive();
        signal?.throwIfAborted();
        if (!signal) return call.renderPng(target, scale);
        const { port1, port2 } = new MessageChannel();
        const abort = () => port1.postMessage(null);
        signal.addEventListener('abort', abort, { once: true });
        try {
          const bytes = await client.callWithTransfer('renderPng', [target, scale, port2], [port2]);
          signal.throwIfAborted();
          return bytes;
        } catch (error) {
          signal.throwIfAborted();
          throw error;
        } finally {
          signal.removeEventListener('abort', abort);
          port1.close();
        }
      },
      async encodeStateAsUpdate(vector) {
        assertActive();
        if (vector === undefined) return call.encodeStateAsUpdate();
        const transfer: Transferable[] = [];
        return client.callWithTransfer('encodeStateAsUpdate', [copyBytes(vector, transfer)], transfer);
      },
      async encodeDiff(vector) {
        assertActive();
        const transfer: Transferable[] = [];
        return client.callWithTransfer('encodeDiff', [copyBytes(vector, transfer)], transfer);
      },
      async applyUpdate(update) {
        assertActive();
        const transfer: Transferable[] = [];
        return client.callWithTransfer('applyUpdate', [copyBytes(update, transfer)], transfer);
      },
      onUpdate(listener) {
        assertActive();
        if (typeof listener !== 'function') throw new TypeError('update listener must be a function');
        return client.on('update', ({ update, origin }) => listener(update.slice(), origin));
      },
      onResync(listener) {
        assertActive();
        if (typeof listener !== 'function') throw new TypeError('resync listener must be a function');
        return client.on('resync', ({ update }) => listener({ update: update.slice() }));
      },
      dispose() {
        mirrors.delete(session);
        void client.dispose();
      },
    };
    mirrors.set(session, () => client.failure ? undefined : mirror);
    return session;
  } catch (error) {
    await client.dispose();
    throw error;
  }
}
