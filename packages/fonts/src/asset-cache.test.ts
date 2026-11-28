import { expect, test } from 'bun:test';
import { acquire } from './asset-cache';

test('entry removed after the last terminal: the next lease fetches again', async () => {
  const first = acquire('last-font-lease');
  const second = acquire('last-font-lease');
  let reads = 0;
  const fetch = async () => Uint8Array.of(++reads).buffer;
  try {
    expect(new Uint8Array(await first.read(fetch))[0]).toBe(1);
    first.release();
    first.release();
    expect(new Uint8Array(await second.read(fetch))[0]).toBe(1);
    second.release();

    const later = acquire('last-font-lease');
    try {
      expect(new Uint8Array(await later.read(fetch))[0]).toBe(2);
    } finally {
      later.release();
    }
  } finally {
    first.release();
    second.release();
  }
});

test('invalid bytes and fetch failures: another lease can fetch fresh while the first is held', async () => {
  const first = acquire('invalid-font-lease');
  const second = acquire('invalid-font-lease');
  const failure = new Error('Offline');
  let reads = 0;
  const fetch = async () => Uint8Array.of(++reads).buffer;
  try {
    expect(new Uint8Array(await first.read(fetch))[0]).toBe(1);
    first.invalidate();
    await expect(first.read(async () => { throw failure; })).rejects.toBe(failure);
    expect(new Uint8Array(await second.read(fetch))[0]).toBe(2);
  } finally {
    first.release();
    second.release();
  }
});

test('unrelated font reads complete while other resources remain pending', async () => {
  const gate = Promise.withResolvers<ArrayBuffer>();
  const slow = acquire('slow-font-lease');
  const fast = acquire('fast-font-lease');
  const pending = slow.read(() => gate.promise);
  try {
    expect(new Uint8Array(await fast.read(async () => Uint8Array.of(42).buffer))[0]).toBe(42);
  } finally {
    gate.resolve(new ArrayBuffer(0));
    await pending;
    slow.release();
    fast.release();
  }
});
