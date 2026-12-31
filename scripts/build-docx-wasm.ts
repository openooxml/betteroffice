// Builds the docx wasm cores (container / edit / parse / preflight / query) and
// vendors the wasm-pack output into packages/docx/src/wasm/generated/. The glue
// .js and the *_bg.wasm binaries are gitignored and rebuilt on demand
// (predev/prebuild hooks) so the repo never carries multi-MB binaries.
import { buildWasmModules, type WasmModule } from './wasm.ts';

const MODULES: WasmModule[] = [
  {
    crate: 'ooxml-opc',
    name: 'ooxml_opc',
    generated: 'packages/docx/src/wasm/generated/opc',
    cargoArgs: ['--locked', '--features', 'wasm'],
  },
  {
    crate: 'docx-edit',
    name: 'docx_edit',
    generated: 'packages/docx/src/wasm/generated/edit',
    cargoArgs: ['--locked', '--features', 'wasm,tiff,metafile,heap-stats'],
  },
  {
    crate: 'docx-parse',
    name: 'docx_parse',
    generated: 'packages/docx/src/wasm/generated/parse',
    cargoArgs: ['--locked', '--features', 'wasm-layout,tiff,metafile'],
  },
  {
    crate: 'ooxml-font-preflight',
    name: 'docx_preflight',
    generated: 'packages/docx/src/wasm/generated/preflight',
    cargoArgs: ['--locked', '--no-default-features', '--features', 'wasm,docx'],
  },
  {
    crate: 'docx-layout',
    name: 'docx_query',
    generated: 'packages/docx/src/wasm/generated/query',
    cargoArgs: ['--locked', '--features', 'wasm-query'],
  },
];

// Beside the published engines: the editing one with the exports the parity tests compare with.
const PARITY: WasmModule = {
  crate: 'docx-edit',
  name: 'docx_edit',
  generated: 'packages/docx/src/wasm/generated-parity/edit',
  cargoArgs: ['--locked', '--features', 'wasm,tiff,metafile,heap-stats,parity'],
  variant: 'parity',
};

const nesting128 = process.argv.includes('--nesting-128');
if (nesting128) {
  process.env.BETTEROFFICE_DOCX_TEST_NESTING_DEPTH = '128';
  await buildWasmModules(MODULES.filter(({ name }) => name !== 'ooxml_opc').map((module) => ({
    ...module,
    generated: module.generated.replace('/generated/', '/generated-nesting-128/'),
    variant: 'nesting-128',
  })));
} else {
  const bound = process.env.BETTEROFFICE_DOCX_TEST_NESTING_DEPTH;
  if (bound !== undefined && bound !== '64') {
    throw new Error('Use --nesting-128 to build separate DOCX test artifacts');
  }
  await buildWasmModules(process.argv.includes('--parity') ? [...MODULES, PARITY] : MODULES);
}
