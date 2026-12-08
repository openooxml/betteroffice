import { DocumentToolError, type EngineChoice, type OfficeFormat } from './types';

export interface EngineModules {
  docx: {
    version: () => Promise<string>;
    yrs: typeof import('@betteroffice/docx/yrs');
    editor: typeof import('@betteroffice/docx/editor');
    layout: typeof import('@betteroffice/docx/layout');
    utils: typeof import('@betteroffice/docx/utils');
    render: typeof import('@betteroffice/docx/layout/render');
  };
  xlsx: typeof import('@betteroffice/xlsx');
  pptx: typeof import('@betteroffice/pptx');
}

type Importers = { [F in OfficeFormat]: () => Promise<EngineModules[F]> };
export interface Engine<T> { module: T; native: boolean }
type Loaded = Partial<{ [F in OfficeFormat]: Engine<EngineModules[F]> }>;
type Pending = Partial<{ [F in OfficeFormat]: Promise<Engine<EngineModules[F]>> }>;

export async function initializeEngine<T>(format: OfficeFormat, choice: EngineChoice, initialize: () => Promise<T>): Promise<T> {
  try { return await initialize(); }
  catch (error) {
    if (choice === 'auto' || error instanceof DocumentToolError && error.code === 'ENGINE_UNAVAILABLE') throw error;
    throw new DocumentToolError('ENGINE_UNAVAILABLE', `The ${choice} ${format} engine could not load: ${error instanceof Error ? error.message : String(error)}`);
  }
}

/** @internal */
export function createEngineLoader(native: Importers | undefined, wasm: Importers, warn: (warning: Error) => void) {
  const loaded: Record<EngineChoice, Loaded> = { auto: {}, native: {}, wasm: {} };
  const pending: Record<EngineChoice, Pending> = { auto: {}, native: {}, wasm: {} };
  let warned = false;
  const unavailable = (format: OfficeFormat, error: unknown) => {
    if (warned) return;
    warned = true;
    const reason = error instanceof Error ? error.message : String(error);
    warn(Object.assign(new Error(`The native ${format} engine could not load: ${reason} Formats whose native engine cannot load use WebAssembly, and their previews need @napi-rs/canvas installed.`), { code: 'BETTEROFFICE_AGENTS_NATIVE_UNAVAILABLE' }));
  };
  async function resolve<F extends OfficeFormat>(format: F, choice: EngineChoice): Promise<Engine<EngineModules[F]>> {
    if (choice === 'auto') {
      if (native) {
        try { return await loadModule(format, 'native'); }
        catch (error) { unavailable(format, error); }
      }
      return loadModule(format, 'wasm');
    }
    const importer = (choice === 'native' ? native : wasm)?.[format];
    if (!importer) throw new Error('No importer is available on this platform.');
    return { module: await importer() as EngineModules[F], native: choice === 'native' };
  }

  function loadModule<F extends OfficeFormat>(format: F, choice: EngineChoice): Promise<Engine<EngineModules[F]>> {
    const tasks = pending[choice] as Partial<Record<F, Promise<Engine<EngineModules[F]>>>>;
    return tasks[format] ??= resolve(format, choice).then(engine => {
      (loaded[choice] as Record<F, Engine<EngineModules[F]>>)[format] = engine;
      return engine;
    }, error => {
      delete tasks[format];
      throw error;
    });
  }

  function getIfLoaded<F extends OfficeFormat>(format: F, choice?: EngineChoice): Engine<EngineModules[F]> | undefined {
    return choice === undefined
      ? loaded.auto[format] ?? loaded.native[format] ?? loaded.wasm[format]
      : loaded[choice][format];
  }

  return {
    load<F extends OfficeFormat>(format: F, choice: EngineChoice = 'auto'): Promise<Engine<EngineModules[F]>> {
      return choice === 'auto' ? loadModule(format, choice) : initializeEngine(format, choice, () => loadModule(format, choice));
    },
    get<F extends OfficeFormat>(format: F, choice?: EngineChoice): Engine<EngineModules[F]> {
      const ready = getIfLoaded(format, choice);
      if (ready) return ready;
      throw new Error(`The ${format} engine has not loaded. Await open${format[0].toUpperCase()}${format.slice(1)} first.`);
    },
    getIfLoaded,
  };
}
