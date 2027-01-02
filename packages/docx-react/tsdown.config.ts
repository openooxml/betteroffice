import { fileURLToPath } from 'node:url';
import { defineConfig, type UserConfig } from 'tsdown';
import { packageBoundary } from '../../scripts/package-boundary.ts';

export const library: UserConfig = {
  entry: {
    index: 'src/index.ts',
    'peerless-harness': 'src/components/DocxEditor/peerless/browserHarness.ts',
    'mini-toolbar': 'src/mini-toolbar.ts',
  },
  format: ['esm'],
  dts: { sourcemap: false },
  sourcemap: false,
  clean: true,
  treeshake: true,
  minify: true,
  define: {
    'globalThis.__DOCX_PEERLESS_HARNESS__': JSON.stringify(process.env.DOCX_PEERLESS_HARNESS === '1'),
  },
  external: ['react', 'react-dom', '@betteroffice/fonts'],
  plugins: [packageBoundary(fileURLToPath(new URL('.', import.meta.url)))],
  outputOptions: { chunkFileNames: 'chunk-[hash].mjs' },
};

export default defineConfig(library);
