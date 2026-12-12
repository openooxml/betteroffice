import { defineConfig } from 'tsup';
import { readLocaleCodes } from './locale-files.ts';

const localeCodes = readLocaleCodes(import.meta.dirname);

export default defineConfig({
  entry: [
    'src/index.ts',
    // Locale-free helpers on their own entry: a host that loads the published
    // dist over HTTP without a bundler cannot tree-shake the locale imports out
    // of the root entry, so `createT`/`deepMerge` must be reachable without them.
    'src/runtime.ts',
    ...localeCodes.map((code) => `src/${code}.ts`),
  ],
  format: ['esm'],
  dts: { resolve: true },
  splitting: false,
  sourcemap: false,
  clean: true,
  minify: false,
  esbuildOptions(options) {
    options.charset = 'utf8';
  },
});
