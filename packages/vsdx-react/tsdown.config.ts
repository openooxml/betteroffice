import { fileURLToPath } from 'node:url';
import { defineConfig } from 'tsdown';
import { packageBoundary } from '../../scripts/package-boundary.ts';

export default defineConfig({
  entry: { index: 'src/index.ts' },
  format: ['esm'],
  dts: { sourcemap: false },
  sourcemap: false,
  clean: true,
  treeshake: true,
  minify: true,
  fixedExtension: false,
  external: ['react', 'react-dom', '@betteroffice/vsdx', '@betteroffice/vsdx-i18n'],
  plugins: [packageBoundary(fileURLToPath(new URL('.', import.meta.url)))],
});
