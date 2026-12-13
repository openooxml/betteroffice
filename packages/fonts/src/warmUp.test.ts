import { expect, test } from 'bun:test';
import { fontProvider } from './provider';
import { warmUpBundledFonts } from './warmUp';
import { BASE_LATIN_FAMILY } from './manifest';

function recordingProvider(fail?: (file: string) => boolean) {
  const loaded: string[] = [];
  const provider = fontProvider(async (face) => {
    loaded.push(face.file);
    if (fail?.(face.file)) throw new Error(`no bytes for ${face.file}`);
    return new ArrayBuffer(0);
  });
  return { loaded, provider };
}

test('warms the four Office default families without anyone asking for them', async () => {
  const { loaded, provider } = recordingProvider();
  const result = await warmUpBundledFonts(provider);
  expect(result.loaded).toBe(4);
  expect(result.failed).toEqual([]);
  expect(result.missing).toEqual([]);
  expect(new Set(loaded).size).toBe(4);
  expect(loaded).toContain('Carlito-Regular.ttf.zst');
});

test('loads each face once when several requests resolve to it', async () => {
  const { loaded, provider } = recordingProvider();
  const result = await warmUpBundledFonts(provider, {
    families: [{ family: 'Calibri' }, { family: 'Calibri' }, { family: 'calibri' }],
  });
  expect(loaded).toEqual(['Carlito-Regular.ttf.zst']);
  expect(result.loaded).toBe(1);
});

test('names a bundled family as well as a document family', async () => {
  const { loaded, provider } = recordingProvider();
  const result = await warmUpBundledFonts(provider, { families: [{ family: BASE_LATIN_FAMILY, bold: true }] });
  expect(loaded).toEqual(['BetterOfficeBaseLatin-Bold.ttf.zst']);
  expect(result.loaded).toBe(1);
});

test('reports families with no bundled face instead of fetching nothing quietly', async () => {
  const { loaded, provider } = recordingProvider();
  const result = await warmUpBundledFonts(provider, { families: [{ family: 'Nonexistent Font' }] });
  expect(result).toEqual({ loaded: 0, missing: ['Nonexistent Font'], failed: [] });
  expect(loaded).toEqual([]);
});

test('collects failures, and only throws for them when strict', async () => {
  const failing = recordingProvider((file) => file === 'Carlito-Regular.ttf.zst');
  const result = await warmUpBundledFonts(failing.provider);
  expect(result.loaded).toBe(3);
  expect(result.failed.map((entry) => entry.family)).toEqual(['Calibri']);
  expect(String((result.failed[0].error as Error).message)).toContain('no bytes');

  const strict = recordingProvider((file) => file === 'Carlito-Regular.ttf.zst');
  await expect(warmUpBundledFonts(strict.provider, { strict: true })).rejects.toThrow('no bytes');
});

test('leaves last-resort faces alone: they are only correct after a primary face failed', async () => {
  let calls = 0;
  const lastResort = Object.assign(async () => {
    calls += 1;
    return new ArrayBuffer(0);
  }, { onlyIfPrimaryFails: true });
  const base = fontProvider(async () => new ArrayBuffer(0));
  const result = await warmUpBundledFonts({ ...base, resolve: () => lastResort }, { families: [{ family: 'Calibri' }] });
  expect(calls).toBe(0);
  expect(result.loaded).toBe(0);
});
