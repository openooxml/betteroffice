import { createSessionHost } from '@betteroffice/shared/office-session/host';
import { transferable } from '@betteroffice/shared/office-session/protocol';
import { createScopeTransport, type SessionScope } from '@betteroffice/shared/office-session/transport';
import type { MethodHandlers, MethodPolicies } from '@betteroffice/shared/office-session/types';
import { packagedWasmInput } from '@betteroffice/shared/office-session/readWasmAsset';
import { wasmAssetUrl } from '../wasm/asset';
import { initWasm, openDiagram, type DiagramHandle } from '../wasm/loader';
import {
  diagramOperationNames, diagramOperations, type DiagramEvents, type DiagramMirror, type DiagramWorkerMethods,
} from './protocol';

const WORKER_STARTED = Symbol.for('betteroffice.vsdx.worker.started');

function mirror(diagram: DiagramHandle): DiagramMirror {
  return { canUndo: diagram.canUndo(), canRedo: diagram.canRedo() };
}

function transferBytes(value: unknown): unknown {
  return value instanceof Uint8Array && value.buffer instanceof ArrayBuffer
    ? transferable(value, [value.buffer])
    : value;
}

export function startSessionWorker(scope: SessionScope): void {
  const flags = scope as unknown as Record<symbol, unknown>;
  if (flags[WORKER_STARTED]) return;
  flags[WORKER_STARTED] = true;
  let diagram: DiagramHandle | undefined;
  let disposed = false;
  const events: Array<() => void> = [];
  const subscriptions: Partial<Record<'update' | 'resync', () => void>> = {};

  function requireDiagram(): DiagramHandle {
    if (!diagram) throw new Error('Diagram session is not open');
    return diagram;
  }

  const handlers = Object.fromEntries(diagramOperationNames.map((method) => [
    method,
    (_context: undefined, ...args: unknown[]) => {
      const current = requireDiagram();
      let result: unknown;
      try {
        result = Reflect.apply(current[method], current, args);
        if (diagramOperations[method] === 'change') host.emit('changed', mirror(current));
      } catch (error) {
        const queued = events.splice(0);
        if (queued.length) {
          queueMicrotask(() => {
            for (const emit of queued) {
              try { emit(); } catch {}
            }
          });
        }
        throw error;
      }
      for (const emit of events.splice(0)) emit();
      return transferBytes(result);
    },
  ])) as Pick<MethodHandlers<DiagramWorkerMethods, undefined>, keyof typeof diagramOperations>;
  const operations = ['open', 'renderPng', 'subscribe', 'unsubscribe', ...diagramOperationNames];
  const policies = Object.fromEntries(
    operations.map((method) => [method, { lane: 'input' }]),
  ) as MethodPolicies<DiagramWorkerMethods>;

  const host = createSessionHost<DiagramWorkerMethods, DiagramEvents, undefined>(createScopeTransport(scope), {
    context: undefined,
    policies,
    handlers: {
      ...handlers,
      async open(_context, bytes, options) {
        if (diagram) throw new Error('Diagram session is already open');
        await initWasm(packagedWasmInput(wasmAssetUrl()));
        if (disposed) throw new Error('Diagram session was disposed');
        diagram = openDiagram(bytes, options);
        return { clientId: diagram.clientId, ...mirror(diagram) };
      },
      subscribe(_context, event) {
        const current = requireDiagram();
        if (event === 'update' && !subscriptions.update) {
          subscriptions.update = current.onUpdate((update, origin) => {
            events.push(() => host.emit('update', { update, origin }, [update.buffer as ArrayBuffer]));
          });
        } else if (event === 'resync' && !subscriptions.resync) {
          subscriptions.resync = current.onResync((resync) => {
            events.push(() => host.emit('resync', resync, [resync.update.buffer as ArrayBuffer]));
          });
        }
      },
      unsubscribe(_context, event) {
        if (event !== 'update' && event !== 'resync') return;
        subscriptions[event]?.();
        delete subscriptions[event];
      },
      async renderPng(_context, target, scale, abort) {
        const controller = abort && new AbortController();
        if (abort && controller) abort.onmessage = () => controller.abort();
        try {
          const bytes = await requireDiagram().renderPng(target, { scale, signal: controller?.signal });
          return transferable(bytes, [bytes.buffer as ArrayBuffer]);
        } finally {
          abort?.close();
        }
      },
    },
    onDispose() {
      disposed = true;
      diagram?.dispose();
      diagram = undefined;
    },
  });
}
