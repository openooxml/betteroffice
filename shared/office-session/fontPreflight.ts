import { engineStartError } from './engineSupport';
import { readWasmSync } from './readWasmAsset';

export type PreflightWasmInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

export interface FontPreflightFace {
  family: string;
  bold: boolean;
  italic: boolean;
  scripts: string[];
}

export interface FontPreflight {
  faces: FontPreflightFace[];
  /** False when some font rules could not be resolved. */
  complete: boolean;
}

/** @internal */
export function createPreflightState(options: {
  assetUrl: () => URL;
  engineKind: 'wasm' | 'native';
  initAsync: (input: { module_or_path: PreflightWasmInput }) => Promise<unknown>;
}) {
  let ready = false;
  let pending: Promise<void> | undefined;
  let memory: WebAssembly.Memory | undefined;
  return {
    status(): 'idle' | 'loading' | 'ready' {
      return ready ? 'ready' : pending ? 'loading' : 'idle';
    },
    memory(): WebAssembly.Memory | undefined {
      return memory;
    },
    preload(input?: PreflightWasmInput): Promise<void> {
      if (ready) return Promise.resolve();
      if (options.engineKind === 'native') {
        ready = true;
        return Promise.resolve();
      }
      if (pending) return pending;
      const url = options.assetUrl();
      pending = Promise.resolve().then(() => options.initAsync({
        module_or_path: input ?? readWasmSync(url) ?? url,
      })).then((output) => {
        memory = (output as { memory?: WebAssembly.Memory }).memory;
        ready = true;
      }).catch((error: unknown) => {
        pending = undefined;
        const failure = engineStartError(error);
        throw failure instanceof Error ? failure : new Error(String(failure));
      });
      return pending;
    },
  };
}
