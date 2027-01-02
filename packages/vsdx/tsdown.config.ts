import { copyFile, mkdir, rename } from 'node:fs/promises';
import { join } from 'node:path';
import { defineConfig } from 'tsdown';
import { buildWorkerStubs } from '../../scripts/worker-stub.ts';

export default defineConfig((inline) => ({
  entry: {
    index: 'src/index.ts',
    'vsdxSessionWorker.node': 'src/session/worker.node.ts',
    'sessionWorker.node': 'src/session/sessionWorker.node.ts',
    'sessionWorker.missing': 'src/session/sessionWorker.missing.ts',
  },
  format: ['esm'],
  dts: { sourcemap: false },
  fixedExtension: false,
  external: ['#session-worker'],
  sourcemap: false,
  clean: true,
  treeshake: true,
  minify: true,
  outputOptions: { chunkFileNames: 'chunk-[hash].js' },
  onSuccess: async () => {
    const out = inline.outDir ?? 'dist';
    await buildWorkerStubs('vsdx', out, { browserFonts: true });
    await rename(join(out, 'vsdxSessionWorker.node.js'), join(out, 'vsdxSessionWorker.node.mjs'));
    await mkdir(join(out, 'generated'), { recursive: true });
    await copyFile('src/wasm/generated/vsdx_wasm_bg.wasm', join(out, 'generated/vsdx_wasm_bg.wasm'));
  },
}));
