import { defineConfig } from 'tsdown';

// Plain Node cannot type-strip packages; dist remains beside assets so
// import.meta.url paths stay valid.
export default defineConfig({
  entry: ['src/index.ts'],
  format: ['esm'],
  dts: true,
  clean: true,
  minify: false,
  fixedExtension: false,
});
