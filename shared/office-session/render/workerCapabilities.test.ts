import { expect, mock, test } from 'bun:test';
import { missingWorkerRenderCapabilities } from './workerCapabilities';

test('reports only the requested missing capabilities in order', () => {
  const globals = [
    ['Worker', undefined],
    ['OffscreenCanvas', undefined],
    ['HTMLCanvasElement', undefined],
    ['createImageBitmap', () => {}],
  ] as const;
  const descriptors = globals.map(([name]) => [name, Object.getOwnPropertyDescriptor(globalThis, name)] as const);
  try {
    for (const [name, value] of globals) Object.defineProperty(globalThis, name, { configurable: true, value });

    expect(missingWorkerRenderCapabilities(['OffscreenCanvas', 'createImageBitmap', 'Worker'])).toEqual([
      'OffscreenCanvas', 'Worker',
    ]);

    Object.defineProperty(globalThis, 'createImageBitmap', { configurable: true, value: undefined });
    expect(missingWorkerRenderCapabilities()).toEqual([
      'Worker', 'OffscreenCanvas', 'HTMLCanvasElement.prototype.transferControlToOffscreen', 'createImageBitmap',
    ]);
  } finally {
    for (const [name, descriptor] of descriptors) {
      if (descriptor) Object.defineProperty(globalThis, name, descriptor);
      else Reflect.deleteProperty(globalThis, name);
    }
  }
});

test('can stop checking after the first missing capability', () => {
  const worker = Object.getOwnPropertyDescriptor(globalThis, 'Worker');
  const offscreenCanvas = Object.getOwnPropertyDescriptor(globalThis, 'OffscreenCanvas');
  const readOffscreenCanvas = mock(() => undefined);
  try {
    Object.defineProperty(globalThis, 'Worker', { configurable: true, value: undefined });
    Object.defineProperty(globalThis, 'OffscreenCanvas', { configurable: true, get: readOffscreenCanvas });

    expect(missingWorkerRenderCapabilities(['Worker', 'OffscreenCanvas'], { firstOnly: true })).toEqual(['Worker']);
    expect(readOffscreenCanvas).not.toHaveBeenCalled();
  } finally {
    if (worker) Object.defineProperty(globalThis, 'Worker', worker);
    else Reflect.deleteProperty(globalThis, 'Worker');
    if (offscreenCanvas) Object.defineProperty(globalThis, 'OffscreenCanvas', offscreenCanvas);
    else Reflect.deleteProperty(globalThis, 'OffscreenCanvas');
  }
});
