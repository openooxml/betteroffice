import { markEngineLoadError } from './engineLoad';
import { attachFontPackSource } from './fontPackSource';
import { SessionFailure } from './types';

/** Endpoint seam: ordered reliable delivery; ports and sockets may copy instead of transfer. */
export interface SessionTransport {
  post(message: unknown, transfer?: Transferable[]): void;
  listen(listener: (message: unknown) => void): () => void;
  onError(listener: (error: unknown) => void): () => void;
  close(): void;
}

export interface SessionScope {
  postMessage(message: unknown, transfer: Transferable[]): void;
  addEventListener(type: string, listener: EventListener): void;
  removeEventListener(type: string, listener: EventListener): void;
  close?(): void;
  start?(): void;
}

function transportFor(scope: SessionScope, close: () => void): SessionTransport {
  const cleanups = new Set<() => void>();
  let closed = false;
  let heard = false;
  function subscribe(type: string, listener: EventListener): () => void {
    if (closed) return () => {};
    scope.addEventListener(type, listener);
    const remove = () => {
      scope.removeEventListener(type, listener);
      cleanups.delete(remove);
    };
    cleanups.add(remove);
    scope.start?.();
    return remove;
  }
  return {
    post(message, transfer = []) {
      if (closed) throw new SessionFailure('disposed', 'Session transport is closed');
      scope.postMessage(message, transfer);
    },
    listen(listener) {
      return subscribe('message', (event) => {
        heard = true;
        listener((event as MessageEvent).data);
      });
    },
    onError(listener) {
      const crash = subscribe('error', (event) => {
        const { message } = event as ErrorEvent;
        const failure = new SessionFailure('crash', message || 'Session worker crashed');
        // A worker whose script could not be loaded has sent nothing, and its error has no message.
        listener(message || heard ? failure : markEngineLoadError(failure));
      });
      const message = subscribe('messageerror', () => listener(new SessionFailure(
        'message', 'Session transport received an unreadable message'
      )));
      return () => { crash(); message(); };
    },
    close() {
      if (closed) return;
      closed = true;
      for (const cleanup of [...cleanups]) cleanup();
      close();
    },
  };
}

/** Adapts an existing worker without constructing one. */
export function createWorkerTransport(worker: Worker): SessionTransport {
  const detach = attachFontPackSource(worker);
  return transportFor(worker, () => {
    detach?.();
    worker.terminate();
  });
}

/** Adapts a worker scope or message port. */
export function createScopeTransport(scope: SessionScope): SessionTransport {
  return transportFor(scope, () => scope.close?.());
}
