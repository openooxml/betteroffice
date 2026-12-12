import { defineConfig } from 'tsup';
import { readLocaleCodes } from './locale-files.ts';

// Each shipped locale gets its own subpath entry
// (`@betteroffice/docx-i18n/<code>`) so consumer bundlers can code-split
// a single locale instead of pulling the whole locales map. `splitting: false`
// keeps each entry self-contained. The locale list comes from `locale-files.ts`
// — same source `scripts/validate-i18n.mjs` reads, so the build and codegen
// can't drift on the BCP-47 filename rule.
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
  // Keep non-ASCII characters raw instead of `\uHHHH`-escaping them. esbuild
  // defaults to `ascii` for max compatibility, but every script and tag in
  // these JSONs is BMP UTF-8 that consumers' bundlers handle natively.
  // Hebrew shrinks ~40% (54 KB → 32 KB), Chinese ~20% (34 KB → 27 KB),
  // and the index bundle drops in lockstep.
  esbuildOptions(options) {
    options.charset = 'utf8';
  },
});
