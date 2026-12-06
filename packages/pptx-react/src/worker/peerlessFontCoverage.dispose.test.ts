import { expect, mock, test } from 'bun:test';
import type { PresentationCommandClient } from '@betteroffice/pptx/worker';
import { createPeerlessFontCoverage } from './peerlessFontCoverage';

test('a disposed page paint waits for its reply and drops the stale revision', async () => {
  const originalDocument = Object.getOwnPropertyDescriptor(globalThis, 'document');
  const originalFontFace = Object.getOwnPropertyDescriptor(globalThis, 'FontFace');
  const add = mock((_face: FontFace) => {});
  Object.defineProperty(globalThis, 'document', { configurable: true, value: {
    documentElement: { dir: 'ltr' }, fonts: { add, delete() {} },
  } });
  Object.defineProperty(globalThis, 'FontFace', { configurable: true, value: class {
    constructor(readonly family: string) {}
    async load() { return this; }
  } });
  const name = 'Noto Sans JP';
  const state = { slicedFamilies: [name] } as PresentationCommandClient['state'];
  let markRequested!: () => void;
  const requested = new Promise<void>((resolve) => { markRequested = resolve; });
  let reply!: (read: { revision: number; bytes: ArrayBuffer }) => void;
  const pending = new Promise<{ revision: number; bytes: ArrayBuffer }>((resolve) => { reply = resolve; });
  const readCoverageFont = mock(async (_family: string, text: string, _have: number | null) => {
    if (text === '日') {
      markRequested();
      return pending;
    }
    return { revision: 3, bytes: new ArrayBuffer(8) };
  });
  const coverage = createPeerlessFontCoverage({ state, readCoverageFont }, () => true);
  try {
    const settled = mock((_family: string) => {});
    const painting = coverage.prepare(name, '日');
    void painting.then(settled);
    await requested;
    coverage.dispose();
    await new Promise((resolve) => setTimeout(resolve, 0));
    const settledBeforeReply = settled.mock.calls.length;
    reply({ revision: 2, bytes: new ArrayBuffer(8) });

    expect(await painting).toBe(name);
    expect(settledBeforeReply).toBe(0);
    expect(add).not.toHaveBeenCalled();
    expect(coverage.latest?.(name)).toBeUndefined();
    expect(await coverage.prepare(name, '本')).toMatch(/^Noto Sans JP s\d+ r3$/);
    expect(readCoverageFont.mock.calls).toEqual([[name, '日', null], [name, '本', null]]);
    expect(add).toHaveBeenCalledTimes(1);
  } finally {
    coverage.dispose();
    if (originalDocument) Object.defineProperty(globalThis, 'document', originalDocument);
    else Reflect.deleteProperty(globalThis, 'document');
    if (originalFontFace) Object.defineProperty(globalThis, 'FontFace', originalFontFace);
    else Reflect.deleteProperty(globalThis, 'FontFace');
  }
});
