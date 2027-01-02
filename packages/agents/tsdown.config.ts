import { defineConfig } from 'tsdown';

export default defineConfig({
  entry: ['src/index.ts', 'src/mcp.ts', 'src/render.ts', 'src/cli.ts', 'src/engines.node.ts', 'src/engines.browser.ts'],
  format: ['esm'],
  dts: true,
  fixedExtension: false,
  minify: false,
  clean: true,
  external: [/^@betteroffice\//, '#agents-engines', '@napi-rs/canvas'],
  outputOptions: { chunkFileNames: 'chunk-[hash].js' },
});
