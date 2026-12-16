import { createSessionClient } from '@betteroffice/shared/office-session/client';
import { PngExportError } from '@betteroffice/shared/office-session/pngExportError';
import { createWorkerTransport } from '@betteroffice/shared/office-session/transport';
import type { SessionFailure } from '@betteroffice/shared/office-session/types';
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
    ['open', 'renderPng', 'subscribe', 'unsubscribe', ...diagramOperationNames].map((name) => [name, true]),
  ) as Record<keyof DiagramWorkerMethods, true>;
  const client = createSessionClient<DiagramWorkerMethods, DiagramEvents>(
    createWorkerTransport(await createSessionWorker()), { methods },
  );
  const { open: _open, subscribe, unsubscribe, ...call } = client.call;
  const assertActive = () => { if (client.failure) throw client.failure; };
  try {
    const { clientId, ...initialMirror } = await client.callWithTransfer('open', [document, input], transfer);
    let mirror: DiagramMirror = initialMirror;
    client.on('changed', (change) => { mirror = change; });
    const failureListeners = new Set<(failure: SessionFailure) => void>();
    const notifyFailure = (failure: SessionFailure) => {
      for (const listener of failureListeners) {
        try { listener(failure); } catch {}
      }
      failureListeners.clear();
    };
    client.onFailure(notifyFailure);
    const subscribers = { update: 0, resync: 0 };
    function observe<K extends keyof typeof subscribers>(event: K, listener: (data: DiagramEvents[K]) => void) {
      const off = client.on(event, listener);
      if (subscribers[event]++ === 0) void subscribe(event).catch(() => {});
      let active = true;
      return () => {
        if (!active) return;
        active = false;
        off();
        if (--subscribers[event] === 0 && !client.failure) void unsubscribe(event).catch(() => {});
      };
    }

    const session: AsyncDiagramSession = {
      ...call,
      clientId,
      get failure() { return client.failure; },
      onFailure(listener) {
        if (!client.failure) failureListeners.add(listener);
        return () => { failureListeners.delete(listener); };
      },
      async registerFont(face) {
        assertActive();
        const transfer: Transferable[] = [];
        return client.callWithTransfer('registerFont', [copyFont(face, transfer)], transfer);
      },
      async renderPng(target, { scale, signal } = {}) {
        assertActive();
        signal?.throwIfAborted();
        const channel = signal && new MessageChannel();
        const abort = () => channel?.port1.postMessage(null);
        signal?.addEventListener('abort', abort, { once: true });
        try {
          const bytes = channel
            ? await client.callWithTransfer('renderPng', [target, scale, channel.port2], [channel.port2])
            : await call.renderPng(target, scale);
          signal?.throwIfAborted();
          return bytes;
        } catch (error) {
          signal?.throwIfAborted();
          if (error instanceof Error && error.name === 'PngExportError' && 'code' in error &&
            (error.code === 'canvas-unavailable' || error.code === 'canvas-too-large' ||
             error.code === 'font-unavailable' || error.code === 'picture-unavailable')) {
            throw new PngExportError(error.code, error.message);
          }
          throw error;
        } finally {
          signal?.removeEventListener('abort', abort);
          channel?.port1.close();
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
        return observe('update', ({ update, origin }) => listener(update.slice(), origin));
      },
      onResync(listener) {
        assertActive();
        if (typeof listener !== 'function') throw new TypeError('resync listener must be a function');
        return observe('resync', ({ update }) => listener({ update: update.slice() }));
      },
      dispose() {
        mirrors.delete(session);
        const active = !client.failure;
        void client.dispose();
        if (active && client.failure) notifyFailure(client.failure);
      },
    };
    mirrors.set(session, () => client.failure ? undefined : mirror);
    return session;
  } catch (error) {
    await client.dispose();
    throw error;
  }
}
