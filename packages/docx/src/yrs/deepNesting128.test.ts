import { beforeAll, test } from 'bun:test';
import { existsSync } from 'node:fs';
import { basename } from 'node:path';
import { fileURLToPath } from 'node:url';
import { checkPreflight, depths128, editAndReopen, refuseAndRecover, shapes } from './deepNestingSupport.mjs';

const modules = new Map([
  ['Edit', 'edit/docx_edit'],
  ['Parse', 'parse/docx_parse'],
  ['Preflight', 'preflight/docx_preflight'],
  ['Query', 'query/docx_query'],
]);
const generated = new URL('../wasm/generated-nesting-128/', import.meta.url);
const missing = [...modules.values()]
  .flatMap((path) => [`${path}.js`, `${path}_bg.wasm`])
  .filter((path) => !existsSync(new URL(path, generated)));
const required = process.env.BETTEROFFICE_REQUIRE_NESTING_128 === '1';
const runningNative = Reflect.get(globalThis, Symbol.for('betteroffice.testEngine')) === 'native';

if (missing.length || runningNative) {
  test.skipIf(!required)('has the depth-128 wasm artifacts in the wasm test run', () => {
    if (runningNative) throw new Error('The depth-128 wasm suite requires the wasm engine');
    throw new Error(`Missing depth-128 wasm artifacts: ${missing.join(', ')}`);
  });
} else {
  let yrs: typeof import('./index');
  let fontPreflight: typeof import('../wasm/preflight').fontPreflight;

  beforeAll(async () => {
    Bun.plugin({
      name: 'docx-nesting-128',
      setup(build) {
        build.onLoad({ filter: /[\\/]src[\\/]wasm[\\/](asset|engine)(Edit|Parse|Preflight|Query)\.ts$/ }, ({ path }) => {
          const name = basename(path, '.ts');
          const module = modules.get(name.replace(/^(asset|engine)/, ''))!;
          if (name.startsWith('asset')) {
            const url = JSON.stringify(new URL(`${module}_bg.wasm`, generated).href);
            return {
              contents: `export const shipsWasmAsset = true;
export function wasmAssetUrl() { return new URL(${url}); }`,
              loader: 'ts',
            };
          }
          const glue = JSON.stringify(fileURLToPath(new URL(`${module}.js`, generated)));
          return {
            contents: `export * from ${glue};
export { default } from ${glue};
export const engineKind = 'wasm';`,
            loader: 'ts',
          };
        });
      },
    });
    [yrs, { fontPreflight }] = await Promise.all([import('./index'), import('../wasm/preflight')]);
  });

  for (const shape of shapes) {
    for (const depth of depths128) {
      test(`opens, lays out, edits, saves and reopens ${shape} at depth ${depth}`,
        () => editAndReopen(yrs, shape, depth), 60_000);
    }
    test(`refuses ${shape} at depth 129 and recovers on the same session`,
      () => refuseAndRecover(yrs, shape, 128));
    test(`preflights ${shape} at depth 128 and refuses depth 129`,
      () => checkPreflight(fontPreflight, shape, 128));
  }
}
