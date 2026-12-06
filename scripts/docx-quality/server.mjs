import { createServer } from 'vite';
import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { docxFontsPlugin, qualityRendererPlugin } from '../office-quality/renderer.mjs';

const packageRoot = process.env.QUALITY_PACKAGE_ROOT;
const reactRoot = process.env.QUALITY_REACT_ROOT;
const fontsRoot = process.env.QUALITY_FONTS_ROOT;
const fontsCjkRoot = fontsRoot ? process.env.QUALITY_FONTS_CJK_ROOT?.trim() : undefined;
const fontsLatinRoot = fontsRoot ? process.env.QUALITY_FONTS_LATIN_ROOT?.trim() : undefined;
const fontsIntlRoot = fontsLatinRoot ? process.env.QUALITY_FONTS_INTL_ROOT?.trim() : undefined;
if (fontsRoot && !fontsCjkRoot)
  throw new Error('QUALITY_FONTS_ROOT needs QUALITY_FONTS_CJK_ROOT: a published release serves its own CJK package');
const format = process.env.QUALITY_FORMAT ?? 'docx';
if (!['docx', 'pptx', 'xlsx', 'vsdx'].includes(format)) throw new Error('Invalid format');
const aliases = [];
for (const [name, override] of [
  [format, packageRoot],
  ['docx-react', reactRoot],
  ['fonts', fontsRoot],
  ['fonts-latin', fontsLatinRoot],
  ['fonts-intl', fontsIntlRoot],
]) {
  if (!override) continue;
  const manifest = JSON.parse(readFileSync(resolve(override, 'package.json')));
  const exports = typeof manifest.exports === 'string' ? { '.': manifest.exports } : manifest.exports;
  if (typeof exports !== 'object' || exports === null)
    throw new Error(`@betteroffice/${name} at ${override} has no exports map to alias`);
  for (const [key, value] of Object.entries(exports)) {
    const target = typeof value === 'string' ? value : value.import ?? value.default;
    if (typeof target !== 'string') continue;
    aliases.push({
      find: new RegExp(`^@betteroffice/${name}${key === '.' ? '' : key.slice(1)}$`),
      replacement: resolve(override, target),
    });
  }
}
// Fonts this checkout has not published yet cannot come from the pinned CDN,
// so an explicit assets directory is served from the viewer's own origin.
// A published release's fonts are served from its unpacked packages instead.
const fontAssets = fontsRoot ? undefined : process.env.QUALITY_FONT_ASSETS?.trim() ||
  (process.env.QUALITY_LOCAL_ONLY === '1' ? 'packages/fonts-latin/assets' : undefined);
const releaseAssets = (root) => `/@fs${resolve(root, 'assets')}/`;
const server = await createServer({
  configFile: false,
  define: {
    __QUALITY_FONT_BASE__: JSON.stringify(
      fontsRoot ? releaseAssets(fontsRoot) : fontAssets ? `/@fs${resolve(fontAssets)}/` : null
    ),
    __QUALITY_FONT_BASE_CJK__: JSON.stringify(
      fontsRoot
        ? releaseAssets(fontsCjkRoot)
        : fontAssets
          ? `/@fs${resolve(process.env.QUALITY_FONT_ASSETS_CJK ?? 'packages/fonts-cjk/assets')}/`
          : null
    ),
  },
  plugins: [
    ...(fontsLatinRoot ? [{
      name: 'quality-release-font-assets',
      configureServer(server) {
        const prefix = releaseAssets(fontsRoot);
        const roots = [fontsRoot, fontsLatinRoot, fontsIntlRoot].filter(Boolean);
        server.middlewares.use((request, _response, next) => {
          let path;
          try {
            path = decodeURI(request.url ?? '');
          } catch {
            return next();
          }
          const file = path.startsWith(prefix) ? path.slice(prefix.length) : '';
          if (file === 'decoder/fontpack.wasm') {
            request.url = encodeURI(`/@fs${resolve(fontsRoot, 'dist', file)}`);
          } else if (/^[A-Za-z0-9-]+\.ttf\.zst$/.test(file)) {
            const root = roots.find((root) => existsSync(resolve(root, 'assets', file)));
            if (root) request.url = encodeURI(`${releaseAssets(root)}${file}`);
          }
          next();
        });
      },
    }] : []),
    ...(fontAssets ? [{
      name: 'quality-intl-font-assets',
      configureServer(server) {
        const latinFiles = Object.fromEntries(JSON.parse(readFileSync(
          resolve('packages/fonts-latin/assets/manifest.json'), 'utf8',
        )).faces.map((face) => [face.file, true]));
        const baseLatinFiles = Object.fromEntries(JSON.parse(readFileSync(
          resolve('packages/fonts/assets/base-latin.json'), 'utf8',
        )).faces.map((face) => [face.file, true]));
        const intlAssets = resolve(process.env.QUALITY_FONT_ASSETS_INTL ?? 'packages/fonts-intl/assets');
        const prefix = `/@fs${resolve(fontAssets)}/`;
        server.middlewares.use((request, _response, next) => {
          const file = request.url?.startsWith(prefix) ? request.url.slice(prefix.length) : '';
          if (Object.hasOwn(baseLatinFiles, file)) {
            request.url = `/@fs${resolve('packages/fonts/assets')}/${file}`;
          } else if (/^[A-Za-z0-9-]+\.ttf\.zst$/.test(file) &&
              !Object.hasOwn(latinFiles, file)) {
            request.url = `/@fs${intlAssets}/${file}`;
          } else if (file === 'decoder/fontpack.wasm') {
            request.url = `/@fs${resolve('packages/fonts/dist/decoder/fontpack.wasm')}`;
          }
          next();
        });
      },
    }] : []),
    format === 'docx'
      ? docxFontsPlugin({ publishedFonts: Boolean(fontsRoot) })
      : qualityRendererPlugin(format, { publishedFonts: Boolean(fontsRoot) }),
  ],
  cacheDir: resolve(
    `.source/docx-quality/vite-cache-${process.env.QUALITY_PORT ?? 4178}`
  ),
  root: resolve(format === 'docx' ? 'scripts/docx-quality' : 'scripts/office-quality'),
  resolve: {
    alias: aliases,
    dedupe: [
      'react',
      'react-dom',
      'clsx',
      'sonner',
      '@radix-ui/react-select',
      '@betteroffice/docx-i18n',
    ],
  },
  server: {
    host: '127.0.0.1',
    port: Number(process.env.QUALITY_PORT ?? 4178),
    strictPort: true,
    watch: null,
    hmr: false,
    fs: {
      allow: [
        process.cwd(),
        ...(packageRoot ? [packageRoot] : []),
        ...(reactRoot ? [reactRoot] : []),
        ...(fontsRoot ? [fontsRoot] : []),
        ...(fontsCjkRoot ? [fontsCjkRoot] : []),
        ...(fontsLatinRoot ? [fontsLatinRoot] : []),
        ...(fontsIntlRoot ? [fontsIntlRoot] : []),
      ],
    },
  },
  optimizeDeps: {
    noDiscovery: true,
    include: [
      ...(format === 'docx' ? [] : ['jszip']),
      'react',
      'react-dom',
      'react-dom/client',
      'react/jsx-runtime',
      'react/jsx-dev-runtime',
      'clsx',
      'sonner',
      '@radix-ui/react-select',
    ],
    exclude: [
      '@betteroffice/docx',
      '@betteroffice/docx-react',
      '@betteroffice/pptx',
      '@betteroffice/xlsx',
      '@betteroffice/vsdx',
    ],
  },
  esbuild: { jsx: 'automatic' },
});
await server.listen();
console.log(server.resolvedUrls.local[0]);
