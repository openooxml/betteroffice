import { engines } from '#agents-engines';
import type { Engine, EngineModules } from './engine-loader';
import type { OfficeFormat } from './types';

const bound = new WeakMap<object, Engine<EngineModules[OfficeFormat]>>();

export function bindEngine<F extends OfficeFormat>(handle: object, engine: Engine<EngineModules[F]>) {
  bound.set(handle, engine);
}

export function boundEngine<F extends OfficeFormat>(handle: object, _format: F): Engine<EngineModules[F]> | undefined {
  return bound.get(handle) as Engine<EngineModules[F]> | undefined;
}

export async function engineFor<F extends OfficeFormat>(handle: object, format: F): Promise<Engine<EngineModules[F]>> {
  return boundEngine(handle, format) ?? engines.load(format);
}
