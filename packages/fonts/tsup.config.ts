import { fileURLToPath } from 'node:url';
import { defineConfig } from 'tsup';

// Plain Node cannot type-strip packages; dist remains beside assets so
// import.meta.url paths stay valid.
export default defineConfig({
  entry: {
    index: 'src/index.ts',
    cdn: 'src/cdn.ts',
    options: 'src/fontOptions.ts',
    progressive: 'src/progressive-entry.ts',
    remote: 'src/remote.ts',
  },
  format: ['esm'],
  dts: { resolve: true },
  splitting: false,
  sourcemap: false,
  // scripts/build-fonts-decoder.ts writes decoder/ on its own, so a rebuild here must not delete it.
  clean: ['!decoder/**'],
  minify: false,
  esbuildPlugins: [{
    name: 'shared-font-options',
    setup(build) {
      const optionsEntry = fileURLToPath(new URL('./src/fontOptions.ts', import.meta.url));
      build.onResolve({ filter: /^\.\/fontOptions$/ }, ({ importer }) => {
        if (importer !== optionsEntry) return { path: './options.js', external: true };
      });
    },
  }],
  // The Word-family alias table is full of CJK; esbuild would otherwise
  // `\uHHHH`-escape every entry.
  esbuildOptions(options) {
    options.charset = 'utf8';
  },
});
