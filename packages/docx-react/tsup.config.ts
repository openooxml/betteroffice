import { defineConfig, type Options } from 'tsup';
import { fileURLToPath } from 'node:url';
import { packageBoundary } from '../../scripts/package-boundary';

export const library: Options = {
  entry: {
    index: 'src/index.ts',
    'peerless-harness': 'src/components/DocxEditor/peerless/browserHarness.ts',
    'mini-toolbar': 'src/mini-toolbar.ts',
  },
  format: ['esm'],
  dts: true,
  splitting: true,
  sourcemap: false,
  clean: true,
  treeshake: true,
  minify: true,
  define: {
    'globalThis.__DOCX_PEERLESS_HARNESS__': JSON.stringify(process.env.DOCX_PEERLESS_HARNESS === '1'),
  },
  external: ['react', 'react-dom', '@betteroffice/fonts'],
  esbuildPlugins: [packageBoundary(fileURLToPath(new URL('.', import.meta.url)))],
  injectStyle: false,
  esbuildOptions(options) {
    options.chunkNames = 'chunk-[hash]';
  },
};

export default defineConfig(library);
