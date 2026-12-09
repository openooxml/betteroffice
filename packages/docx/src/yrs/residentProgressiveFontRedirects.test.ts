import { expect, test } from 'bun:test';
import { readFontAsset } from '../../../fonts/src/asset';
import { spyOnFontFetch } from '../../../fonts/src/fontFetch.test-support';
import { ResidentProgressiveFonts } from './residentProgressiveFonts';

for (const rejectRedirects of [true, undefined] as const) {
  test(`worker slice fetches from a ${rejectRedirects ? 'versioned' : 'flat'} root respect its redirect policy`, async () => {
    const root = rejectRedirects ? 'https://worker-fonts.example/cjk/1.2.3/' : 'https://worker-fonts.example/';
    const openingFiles = ['index.json', 'skeleton.zst', 'core.zst'];
    const outlineFile = 'outline.zst';
    const files = [...openingFiles, outlineFile];
    const urls = Object.fromEntries(files.map(file => [file, new URL(file, root).href]));
    const source = { ref: { format: 1, index: 'index.json', indexSha256: '' }, urls, rejectRedirects };
    const fetch = spyOnFontFetch(async () => new Response(Uint8Array.of(42)));
    const resident = new ResidentProgressiveFonts([{ slot: 0, source }], [10], [], { updateFontOutlines() {} },
      async bytes => bytes, undefined, async () => ({
        readFontAsset,
        async openProgressiveFace(_ref, { read }) {
          for (const file of openingFiles) await read(file);
          let outline: ArrayBuffer | undefined;
          return {
            get revision() { return outline ? 2 : 1; },
            bytes: () => outline!,
            async ensureGlyphs() {
              outline = await read(outlineFile);
              return 2;
            },
            complete: () => outline !== undefined,
          };
        },
      }));
    try {
      expect(await resident.ensure(new Map([[10, new Set([1])]]))).toEqual(new Set([10]));
      expect(fetch.mock.calls.map(([url, init]) => [String(url), init])).toEqual(
        files.map(file => [urls[file], rejectRedirects ? { redirect: 'error' } : undefined]),
      );
    } finally {
      resident.dispose();
      fetch.mockRestore();
    }
  });
}
