import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { runInNewContext } from 'node:vm';
import { version as fontsLatinVersion } from '../../packages/fonts-latin/package.json';
import { version as fontsVersion } from '../../packages/fonts/package.json';
import { version as fontsCjkVersion } from '../../packages/fonts-cjk/package.json';
import { version as fontsIntlVersion } from '../../packages/fonts-intl/package.json';
import { isAllowedFontRequest } from './network-policy.mjs';

const latin = (version = fontsLatinVersion, file = 'Carlito-Regular.ttf.zst') =>
  `https://cdn.jsdelivr.net/npm/@betteroffice/fonts-latin@${version}/assets/${file}`;
const cjk = (version = fontsCjkVersion) =>
  `https://cdn.jsdelivr.net/npm/@betteroffice/fonts-cjk@${version}/assets/NotoSansJP-Regular.otf.zst`;
const intl = (version = fontsIntlVersion) =>
  `https://cdn.jsdelivr.net/npm/@betteroffice/fonts-intl@${version}/assets/NotoSansThai-Regular.ttf.zst`;
const decoder = (version = fontsVersion) =>
  `https://cdn.jsdelivr.net/npm/@betteroffice/fonts@${version}/dist/decoder/fontpack.wasm`;
const next = (version: string) => version.replace(/\d+$/, (patch) => String(Number(patch) + 1));

function request(url, overrides = {}) {
  return {
    url,
    method: 'GET',
    bodyBytes: 0,
    referer: null,
    cookie: null,
    ...overrides,
  };
}

describe('font network policy', () => {
  test('allows the font package versions the capture harness requests', () => {
    expect(isAllowedFontRequest(request(latin()))).toBe(true);
    expect(isAllowedFontRequest(request(cjk()))).toBe(true);
    expect(isAllowedFontRequest(request(intl()))).toBe(true);
    expect(isAllowedFontRequest(request(decoder()))).toBe(true);
  });

  test('blocks other versions and query strings', () => {
    const blocked = [
      latin(next(fontsLatinVersion)),
      latin('0.0.0'),
      latin('latest'),
      latin(fontsLatinVersion.replaceAll('.', 'x')),
      cjk(next(fontsCjkVersion)),
      intl(next(fontsIntlVersion)),
      decoder(next(fontsVersion)),
      decoder('latest'),
      decoder(fontsVersion.replaceAll('.', 'x')),
      `${decoder()}?v=1`,
      `${decoder()}#fragment`,
      `${intl()}?v=1`,
      `${latin()}?v=1`,
      `${latin()}?foo=bar`,
    ];
    for (const url of blocked) expect(isAllowedFontRequest(request(url))).toBe(false);
  });

  test('blocks other hosts and asset paths', () => {
    const blocked = [
      latin().replace('cdn.jsdelivr.net/npm', 'unpkg.com'),
      latin().replace('assets/Carlito-Regular.ttf', 'dist/cdn.js'),
      latin(fontsVersion, 'Carlito-Regular.woff2'),
      intl().replace('.ttf.zst', '.ttf'),
      cjk().replace('.otf.zst', '.otf'),
      decoder().replace('cdn.jsdelivr.net/npm', 'unpkg.com'),
      decoder().replace('dist/decoder/', 'assets/decoder/'),
      decoder().replace('fontpack.wasm', 'other.wasm'),
      decoder().replace('/fonts@', '/fonts-intl@'),
      `${decoder()}/extra`,
      decoder().replace('https:', 'http:'),
      `${latin()}/extra`,
      'https://fonts.googleapis.com/css2?family=Carlito',
      latin().replace('https:', 'http:'),
    ];
    for (const url of blocked) expect(isAllowedFontRequest(request(url))).toBe(false);
  });

  test('blocks unsafe request properties', () => {
    for (const url of [latin(), cjk(), intl(), decoder()]) {
      expect(isAllowedFontRequest(request(url, { method: 'POST' }))).toBe(false);
      expect(isAllowedFontRequest(request(url, { bodyBytes: 12 }))).toBe(false);
      expect(
        isAllowedFontRequest(request(url, { referer: 'http://127.0.0.1:4178/' })),
      ).toBe(false);
      expect(isAllowedFontRequest(request(url, { cookie: 'a=b' }))).toBe(false);
    }
  });
});

async function serverConfiguration(env: Record<string, string>, files: Record<string, string> = {}) {
  const source = readFileSync(new URL('./server.mjs', import.meta.url), 'utf8')
    .replace(/^import .*;\n/gm, '');
  let config: any;
  await runInNewContext(`(async () => { ${source} })()`, {
    createServer: async (options: unknown) => {
      config = options;
      return { listen: async () => {}, resolvedUrls: { local: ['http://127.0.0.1:4178/'] } };
    },
    existsSync: (path: string) => Object.hasOwn(files, path),
    readFileSync: (path: string, ...rest: any[]) => files[String(path)] ?? (readFileSync as any)(path, ...rest),
    resolve,
    qualityRendererPlugin: (_format: string, options: unknown) => ({ name: 'quality-renderer', options }),
    docxFontsPlugin: (options: unknown) => ({ name: 'docx-fonts', options }),
    process: { env, cwd: () => process.cwd() },
    console: { log() {} },
  });
  return config;
}

test('remote captures use the pinned provider defaults', async () => {
  const config = await serverConfiguration({});
  expect(JSON.parse(config.define.__QUALITY_FONT_BASE__)).toBeNull();
  expect(JSON.parse(config.define.__QUALITY_FONT_BASE_CJK__)).toBeNull();
});

for (const format of ['docx', 'pptx', 'xlsx', 'vsdx']) {
  test(`${format} local captures serve packs and the shipped decoder from the font root`, async () => {
    for (const assets of [undefined, resolve('/tmp/quality-font-assets')]) {
      const config = await serverConfiguration({
        QUALITY_FORMAT: format,
        QUALITY_LOCAL_ONLY: '1',
        ...(assets === undefined ? {} : { QUALITY_FONT_ASSETS: assets }),
      });
      const prefix = `/@fs${assets ?? resolve('packages/fonts-latin/assets')}/`;
      expect(JSON.parse(config.define.__QUALITY_FONT_BASE__)).toBe(prefix);
      expect(JSON.parse(config.define.__QUALITY_FONT_BASE_CJK__))
        .toBe(`/@fs${resolve('packages/fonts-cjk/assets')}/`);
      let middleware!: (request: { url: string }, response: unknown, next: () => void) => void;
      config.plugins[0].configureServer({
        middlewares: { use: (handler: typeof middleware) => { middleware = handler; } },
      });
      for (const [file, target] of [
        ['decoder/fontpack.wasm', `/@fs${resolve('packages/fonts/dist/decoder/fontpack.wasm')}`],
        ['NotoSansThai-Regular.ttf.zst', `/@fs${resolve('packages/fonts-intl/assets/NotoSansThai-Regular.ttf.zst')}`],
        ['BetterOfficeBaseLatin-Regular.ttf.zst', `/@fs${resolve('packages/fonts/assets')}/BetterOfficeBaseLatin-Regular.ttf.zst`],
        ['Carlito-Regular.ttf.zst', `${prefix}Carlito-Regular.ttf.zst`],
        ['decoder/other.wasm', `${prefix}decoder/other.wasm`],
      ]) {
        const request = { url: `${prefix}${file}` };
        let continued = false;
        middleware(request, {}, () => { continued = true; });
        expect(request.url).toBe(target);
        expect(continued).toBe(true);
      }
    }
  });
}

test('a published-channel capture fetches no font remotely: its release packages are served locally', () => {
  const published = { QUALITY_PUBLISHED_FONTS: '0.4.2' };
  for (const url of [
    'https://cdn.jsdelivr.net/npm/@betteroffice/fonts@0.4.2/assets/LiberationSans-Regular.ttf',
    'https://cdn.jsdelivr.net/npm/@betteroffice/fonts-cjk@0.4.2/assets/NotoSansJP-Regular.otf',
    latin(),
    cjk(),
    intl(),
    decoder(),
    'https://other.example/assets/Carlito-Regular.ttf.zst',
  ]) {
    expect({ url, allowed: isAllowedFontRequest(request(url), published as any) }).toEqual({ url, allowed: false });
    expect({ url, allowed: isAllowedFontRequest(request(url), { QUALITY_PUBLISHED_FONTS: '0.0.0-stage' } as any) }).toEqual({ url, allowed: false });
    expect(isAllowedFontRequest(request(url), { QUALITY_PUBLISHED_FONTS: '0.5.0' } as any)).toBe(false);
  }
  expect(isAllowedFontRequest(request(latin()), {} as any)).toBe(true);
  expect(isAllowedFontRequest(request('https://cdn.jsdelivr.net/npm/@betteroffice/fonts@0.4.2/assets/LiberationSans-Regular.ttf'), {} as any)).toBe(false);
});

for (const format of ['docx', 'pptx', 'xlsx']) {
  test(`a ${format} published capture serves the release's fonts and fonts-cjk packages from the viewer`, async () => {
    const fontsRoot = resolve('/tmp/quality-packages/fonts');
    const cjkRoot = resolve('/tmp/quality-packages/fonts-cjk');
    const config = await serverConfiguration({
      QUALITY_FORMAT: format,
      QUALITY_FONTS_ROOT: fontsRoot,
      QUALITY_FONTS_CJK_ROOT: cjkRoot,
      QUALITY_FONT_ASSETS: resolve('/tmp/quality-font-assets'),
      QUALITY_LOCAL_ONLY: '1',
    }, {
      [resolve(fontsRoot, 'package.json')]: JSON.stringify({ exports: { '.': { import: './dist/index.js' }, './cdn': { import: './dist/cdn.js' } } }),
    });
    expect(Array.from(config.resolve.alias, (alias: any) => `${String(alias.find)} ${alias.replacement}`))
      .toContain(`${String(/^@betteroffice\/fonts\/cdn$/)} ${resolve(fontsRoot, 'dist/cdn.js')}`);
    expect(JSON.parse(config.define.__QUALITY_FONT_BASE__)).toBe(`/@fs${fontsRoot}/assets/`);
    expect(JSON.parse(config.define.__QUALITY_FONT_BASE_CJK__)).toBe(`/@fs${cjkRoot}/assets/`);
    expect(Array.from(config.server.fs.allow)).toEqual(expect.arrayContaining([fontsRoot, cjkRoot]));
    expect(Array.from(config.plugins, (plugin: any) => plugin.name)).toEqual([format === 'docx' ? 'docx-fonts' : 'quality-renderer']);
    expect(config.plugins[0].options).toEqual({ publishedFonts: true });
  });

  test(`a split ${format} release serves its Latin faces and decoder through encoded URLs`, async () => {
    const root = resolve('/tmp/quality output');
    const fonts = resolve(root, 'fonts');
    const latin = resolve(root, 'fonts-latin');
    const intl = resolve(root, 'fonts-intl');
    const cjk = resolve(root, 'fonts-cjk');
    const config = await serverConfiguration({
      QUALITY_FORMAT: format,
      QUALITY_FONTS_ROOT: fonts,
      QUALITY_FONTS_LATIN_ROOT: latin,
      QUALITY_FONTS_CJK_ROOT: cjk,
      ...(format === 'docx' ? { QUALITY_FONTS_INTL_ROOT: intl } : {}),
      QUALITY_FONT_ASSETS: resolve('/tmp/ignored-workspace-assets'),
    }, {
      [resolve(fonts, 'package.json')]: JSON.stringify({ exports: { './cdn': './dist/cdn.js' } }),
      [resolve(latin, 'package.json')]: JSON.stringify({ exports: { '.': { import: './dist/index.js' } } }),
      [resolve(intl, 'package.json')]: JSON.stringify({ exports: { '.': { import: './dist/index.js' } } }),
      [resolve(fonts, 'assets/BetterOfficeBaseLatin-Regular.ttf.zst')]: 'base',
      [resolve(fonts, 'dist/decoder/fontpack.wasm')]: 'decoder',
      [resolve(latin, 'assets/Carlito-Regular.ttf.zst')]: 'latin',
      [resolve(intl, 'assets/NotoSansThai-Regular.ttf.zst')]: 'intl',
    });
    const aliases = Array.from(config.resolve.alias, (alias: any) => `${String(alias.find)} ${alias.replacement}`);
    expect(aliases).toContain(`${String(/^@betteroffice\/fonts-latin$/)} ${resolve(latin, 'dist/index.js')}`);
    expect(aliases.includes(`${String(/^@betteroffice\/fonts-intl$/)} ${resolve(intl, 'dist/index.js')}`)).toBe(format === 'docx');
    const prefix = JSON.parse(config.define.__QUALITY_FONT_BASE__);
    expect(prefix).toBe(`/@fs${fonts}/assets/`);
    expect(JSON.parse(config.define.__QUALITY_FONT_BASE_CJK__)).toBe(`/@fs${cjk}/assets/`);
    expect(Array.from(config.server.fs.allow)).toContain(latin);
    expect(Array.from(config.server.fs.allow).includes(intl)).toBe(format === 'docx');
    let middleware!: (request: { url: string }, response: unknown, next: () => void) => void;
    config.plugins[0].configureServer({
      middlewares: { use: (handler: typeof middleware) => { middleware = handler; } },
    });
    for (const [file, target] of [
      ['Carlito-Regular.ttf.zst', `${latin}/assets/Carlito-Regular.ttf.zst`],
      ['NotoSansThai-Regular.ttf.zst', `${format === 'docx' ? intl : fonts}/assets/NotoSansThai-Regular.ttf.zst`],
      ['BetterOfficeBaseLatin-Regular.ttf.zst', `${fonts}/assets/BetterOfficeBaseLatin-Regular.ttf.zst`],
      ['decoder/fontpack.wasm', `${fonts}/dist/decoder/fontpack.wasm`],
      ['decoder/other.wasm', `${fonts}/assets/decoder/other.wasm`],
      ['%2e%2e/Carlito-Regular.ttf.zst'],
      ['%ZZ.ttf.zst'],
    ]) {
      const url = `${encodeURI(prefix)}${file}`;
      const request = { url };
      let continued = false;
      middleware(request, {}, () => { continued = true; });
      expect(request.url).toBe(target ? encodeURI(`/@fs${target}`) : url);
      expect(continued).toBe(true);
    }
  });
}

test('a published font root without its CJK package refuses to start', async () => {
  await expect(serverConfiguration({ QUALITY_FORMAT: 'docx', QUALITY_FONTS_ROOT: resolve('/tmp/quality-packages/fonts') }))
    .rejects.toThrow('QUALITY_FONTS_ROOT needs QUALITY_FONTS_CJK_ROOT');
});

test('a split release whose Latin pack has no exports map refuses to start, naming the pack', async () => {
  const root = resolve('/tmp/quality-packages');
  const latin = resolve(root, 'fonts-latin');
  await expect(serverConfiguration({
    QUALITY_FORMAT: 'docx',
    QUALITY_FONTS_ROOT: resolve(root, 'fonts'),
    QUALITY_FONTS_CJK_ROOT: resolve(root, 'fonts-cjk'),
    QUALITY_FONTS_LATIN_ROOT: latin,
  }, {
    [resolve(root, 'fonts/package.json')]: JSON.stringify({ exports: { './cdn': './dist/cdn.js' } }),
    [resolve(latin, 'package.json')]: JSON.stringify({ main: './dist/index.js' }),
  })).rejects.toThrow(`@betteroffice/fonts-latin at ${latin} has no exports map to alias`);
});

test('a split release whose Latin pack exports a single entry point aliases it as the package root', async () => {
  const root = resolve('/tmp/quality-packages');
  const latin = resolve(root, 'fonts-latin');
  const config = await serverConfiguration({
    QUALITY_FORMAT: 'docx',
    QUALITY_FONTS_ROOT: resolve(root, 'fonts'),
    QUALITY_FONTS_CJK_ROOT: resolve(root, 'fonts-cjk'),
    QUALITY_FONTS_LATIN_ROOT: latin,
  }, {
    [resolve(root, 'fonts/package.json')]: JSON.stringify({ exports: { './cdn': './dist/cdn.js' } }),
    [resolve(latin, 'package.json')]: JSON.stringify({ exports: './dist/index.js' }),
  });
  expect(Array.from(config.resolve.alias, (alias: any) => `${String(alias.find)} ${alias.replacement}`))
    .toContain(`${String(/^@betteroffice\/fonts-latin$/)} ${resolve(latin, 'dist/index.js')}`);
});

test('a docx commit capture takes the checkout font sources and the workspace font assets', async () => {
  const assets = resolve('/tmp/quality-font-assets');
  const config = await serverConfiguration({ QUALITY_FORMAT: 'docx', QUALITY_FONT_ASSETS: assets, QUALITY_FONTS_CJK_ROOT: resolve('/tmp/ignored') });
  expect(JSON.parse(config.define.__QUALITY_FONT_BASE__)).toBe(`/@fs${assets}/`);
  expect(JSON.parse(config.define.__QUALITY_FONT_BASE_CJK__)).toBe(`/@fs${resolve('packages/fonts-cjk/assets')}/`);
  expect(Array.from(config.server.fs.allow)).not.toContain(resolve('/tmp/ignored'));
  expect(config.plugins.at(-1)).toEqual({ name: 'docx-fonts', options: { publishedFonts: false } });
});
