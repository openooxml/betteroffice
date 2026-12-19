import { defineConfig } from 'tsdown';
import { readLocaleCodes } from './locale-files.ts';

// Each shipped locale gets its own subpath entry
// (`@betteroffice/docx-i18n/<code>`) so consumer bundlers can code-split
// a single locale instead of pulling the whole locales map. One config per
// entry keeps every dist file self-contained (rolldown would otherwise move
// the shared runtime and locale data into hashed chunks), the same layout
// the previous tsup setup produced with `splitting: false`. The locale list
// comes from `locale-files.ts` — same source `scripts/validate-i18n.mjs`
// reads, so the build and codegen can't drift on the BCP-47 filename rule.
const localeCodes = readLocaleCodes(import.meta.dirname);

export default defineConfig(
  [
    'src/index.ts',
    // Locale-free helpers on their own entry: a host that loads the published
    // dist over HTTP without a bundler cannot tree-shake the locale imports out
    // of the root entry, so `createT`/`deepMerge` must be reachable without them.
    'src/runtime.ts',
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
