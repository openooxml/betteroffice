import { createRequire } from 'node:module';
import type { DisplayListDataEngine } from '../../../packages/docx/src/layout/render/rustDisplayList';
import type * as Wasm from '../../../packages/docx/src/wasm/generated/query/docx_query.js';

const binding = createRequire(import.meta.url)('../index.js') as { install_panic_hook(): void };
binding.install_panic_hook();

export const engineKind: 'wasm' | 'native' = 'native';

export const initSync = (() => ({ memory: undefined })) as unknown as typeof Wasm.initSync;

async function initNativeEngine(): Promise<{ memory: undefined }> {
  return { memory: undefined };
}

export default initNativeEngine as unknown as typeof Wasm.default;

export const displayListMessages = (): DisplayListDataEngine | null => null;

export const displayListJson = (): object | null => binding;
