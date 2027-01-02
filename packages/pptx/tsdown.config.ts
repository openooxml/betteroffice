import { copyFile, mkdir, rename } from 'node:fs/promises';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { defineConfig } from 'tsdown';
import { packageBoundary } from '../../scripts/package-boundary.ts';
import { buildWorkerStubs } from '../../scripts/worker-stub.ts';

export default defineConfig((inline) => ({
  entry: {
    index: 'src/index.ts',
    'wasm-preflight': 'src/wasm/preflight.ts',
    worker: 'src/worker.ts',
    collaboration: 'src/collaboration/index.ts',
    pptxWorkerStart: 'src/session/workerStart.ts',
    'pptxSessionWorker.node': 'src/session/worker.node.ts',
    'sessionWorker.node': 'src/session/sessionWorker.node.ts',
    'sessionWorker.missing': 'src/session/sessionWorker.missing.ts',
  },
  format: ['esm'],
  dts: { sourcemap: false },
  fixedExtension: false,
  external: ['#session-worker'],
  noExternal: [/^hyperfly/],
  sourcemap: false,
  clean: true,
  treeshake: true,
  minify: true,
  plugins: [packageBoundary(fileURLToPath(new URL('.', import.meta.url)))],
  outputOptions: { chunkFileNames: 'chunk-[hash].js' },
  onSuccess: async () => {
    const out = inline.outDir ?? 'dist';
    await buildWorkerStubs('pptx', out, { browserFonts: true });
    await rename(join(out, 'pptxSessionWorker.node.js'), join(out, 'pptxSessionWorker.node.mjs'));
    await mkdir('dist/generated', { recursive: true });
    await mkdir(join(out, 'generated/preflight'), { recursive: true });
    await copyFile('src/wasm/generated/preflight/pptx_preflight_bg.wasm', join(out, 'generated/preflight/pptx_preflight_bg.wasm'));
    await copyFile('src/wasm/generated/metafile_svg_wasm_bg.wasm', 'dist/generated/metafile_svg_wasm_bg.wasm');
    await copyFile('src/wasm/generated/pptx_wasm_bg.wasm', 'dist/generated/pptx_wasm_bg.wasm');
    await copyFile('src/wasm/generated/pptx_wasm_lean_bg.wasm', 'dist/generated/pptx_wasm_lean_bg.wasm');
  },
}));
