import { defineConfig } from 'tsdown';
import { readLocaleCodes } from './locale-files.ts';

// One config per entry keeps every dist file self-contained instead of
// letting rolldown hoist shared helpers and locale data into hashed chunks
// (the layout tsup produced with `splitting: false`). The locale list comes
// from `locale-files.ts`, the same source the i18n validator reads.
const localeCodes = readLocaleCodes(import.meta.dirname);

export default defineConfig(
  [
    'src/index.ts',
    'src/editor.ts',
    'src/runtime.ts',
    'src/proposals.ts',
    'src/menus.ts',
    ...localeCodes.map((code) => `src/${code}.ts`),
  ].map((entry, index) => ({
    entry: [entry],
    format: ['esm'],
    dts: true,
    clean: index === 0,
    sourcemap: false,
    minify: false,
  })),
);
