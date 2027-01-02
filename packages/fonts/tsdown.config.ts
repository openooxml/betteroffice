import { fileURLToPath } from 'node:url';
import { defineConfig } from 'tsdown';

// Plain Node cannot type-strip packages; dist remains beside assets so
// import.meta.url paths stay valid.
const optionsEntry = fileURLToPath(new URL('./src/fontOptions.ts', import.meta.url));

/**
 * The `options` entry is published on its own, so every other entry imports the built file
 * instead of inlining a second copy of the font-options runtime.
 */
function sharedFontOptions() {
  return {
    name: 'shared-font-options',
    resolveId(source: string, importer: string | undefined) {
      if (source !== './fontOptions' || importer === undefined || importer === optionsEntry) return null;
      return { id: './options.js', external: true };
    },
  };
}

const entries: Record<string, string> = {
  index: 'src/index.ts',
  cdn: 'src/cdn.ts',
  options: 'src/fontOptions.ts',
  progressive: 'src/progressive-entry.ts',
  remote: 'src/remote.ts',
};

// One config per entry keeps every published entry self-contained, the same layout the previous
// tsup build produced with splitting disabled.
export default defineConfig((inline) => {
  const outDir = inline.outDir ?? 'dist';
  // scripts/build-fonts-decoder.ts writes decoder/ on its own, so a rebuild must not delete it.
  const clean = [outDir, '!' + outDir + '/decoder', '!' + outDir + '/decoder/**'];
  return Object.entries(entries).map(([name, entry], index) => ({
    entry: { [name]: entry },
    outDir,
    format: ['esm'],
    dts: true,
    sourcemap: false,
    clean: index === 0 ? clean : false,
    minify: false,
    fixedExtension: false,
    plugins: [sharedFontOptions()],
    // The Word-family alias table is full of CJK; keep it as written instead of escaping it.
    outputOptions: { charset: 'utf8' as const, codeSplitting: false },
  }));
});
