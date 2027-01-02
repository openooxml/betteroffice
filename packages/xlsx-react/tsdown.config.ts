import { fileURLToPath } from 'node:url';
import { defineConfig, type UserConfig } from 'tsdown';
import { packageBoundary } from '../../scripts/package-boundary.ts';

export const library: UserConfig = {
  entry: {
    index: 'src/index.ts',
  },
  format: ['esm'],
  dts: { sourcemap: false },
  sourcemap: false,
  clean: true,
  treeshake: true,
  minify: true,
  fixedExtension: false,
  external: ['react', 'react-dom', '@betteroffice/xlsx', '@betteroffice/fonts'],
  plugins: [packageBoundary(fileURLToPath(new URL('.', import.meta.url)))],
  outputOptions: { chunkFileNames: 'chunk-[hash].js' },
};

export default defineConfig(library);
