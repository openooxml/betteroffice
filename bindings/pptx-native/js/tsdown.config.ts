import { rename, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { defineConfig } from 'tsdown';
import { nativeEngineEsbuildPlugin, nativeEnginePlugin } from '../../../scripts/native-engine.ts';
import { packageBoundary } from '../../../scripts/package-boundary.ts';
import { buildWorkerStubs } from '../../../scripts/worker-stub.ts';

const source = '../../../packages/pptx';
const dist = '../dist';
const fonts = ['@betteroffice/fonts', '@betteroffice/fonts-cjk', '@betteroffice/fonts-intl', '@betteroffice/fonts-latin'];
const external = ['node:*', /^@betteroffice\/fonts(-cjk|-intl|-latin)?(\/|$)/, '#session-worker'];
export const esbuildExternal = ['node:*', ...fonts.flatMap((name) => [name, name + '/*']), '#session-worker'];
const browser = 'throw new Error("@betteroffice/pptx-native runs on Node.js, Bun and Deno; use @betteroffice/pptx in browsers");\n';

export default defineConfig({
  entry: {
    index: `${source}/src/index.ts`,
    'wasm-preflight': `${source}/src/wasm/preflight.ts`,
    worker: `${source}/src/worker.ts`,
    collaboration: `${source}/src/collaboration/index.ts`,
    pptxWorkerStart: `${source}/src/session/workerStart.ts`,
    'pptxSessionWorker.node': `${source}/src/session/worker.node.ts`,
    'sessionWorker.node': `${source}/src/session/sessionWorker.node.ts`,
    'sessionWorker.missing': `${source}/src/session/sessionWorker.missing.ts`,
  },
  outDir: dist,
  tsconfig: `${source}/tsconfig.json`,
  format: ['esm'],
  fixedExtension: false,
  dts: {
    sourcemap: false,
    compilerOptions: {
      paths: { '#session-worker': [fileURLToPath(new URL('../../../packages/pptx/src/session/sessionWorker.node.ts', import.meta.url))] },
    },
  },
  sourcemap: false,
  clean: true,
  treeshake: true,
  minify: true,
  external,
  plugins: [
    packageBoundary(fileURLToPath(new URL(`${source}/`, import.meta.url))),
    nativeEnginePlugin('pptx'),
  ],
  outputOptions: { chunkFileNames: 'chunk-[hash].js' },
  onSuccess: async () => {
    await buildWorkerStubs('pptx', dist, { plugins: [nativeEngineEsbuildPlugin('pptx')], external: esbuildExternal });
    await rename(join(dist, 'pptxSessionWorker.node.js'), join(dist, 'pptxSessionWorker.node.mjs'));
    await writeFile(join(dist, 'package.json'), JSON.stringify({
      type: 'module',
      imports: {
        '#session-worker': { node: './sessionWorker.node.js', default: './sessionWorker.missing.js' },
      },
    }, null, 2) + '\n');
    await writeFile(join(dist, 'browser.js'), browser);
  },
});
