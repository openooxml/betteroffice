import type { Page } from 'playwright/test';

export const REFUSED = 'The file could not be written';

/** Runs before the engine is loaded: it fails to write the file while told to, with an error or a trap. */
function failSaves(refused: string) {
  let fails: 'refused' | 'trap' | null = null;
  new BroadcastChannel('saves-fail').onmessage = ({ data, target }) => {
    if (data === 'heard') return;
    fails = data;
    (target as BroadcastChannel).postMessage('heard');
  };
  const wrap = (instance: WebAssembly.Instance) => {
    for (const name of ['xlsxdocument_saveBytes', 'pptxrenderer_saveBytes', 'serialize_docx_s11']) {
      const write = instance.exports[name] as ((...args: unknown[]) => unknown) | undefined;
      if (write) Object.defineProperty(instance, 'exports', { value: { ...instance.exports,
        [name]: (...args: unknown[]) => {
          if (fails === 'refused') throw new Error(refused);
          if (fails === 'trap') throw new WebAssembly.RuntimeError('unreachable');
          return write(...args);
        } } });
    }
  };
  const engine = WebAssembly as unknown as Record<string, (...args: unknown[]) =>
    Promise<WebAssembly.Instance | WebAssembly.WebAssemblyInstantiatedSource>>;
  for (const name of ['instantiate', 'instantiateStreaming']) {
    const load = engine[name]!;
    engine[name] = async (...args) => {
      const result = await load.apply(WebAssembly, args);
      wrap('instance' in result ? result.instance : result);
      return result;
    };
  }
}

/** Prepares the engine of the page and of each of its workers for {@link savesFail}; call it before `goto`. */
export async function prepareFailingSaves(page: Page) {
  await page.addInitScript((before) => {
    const probe = window as unknown as { savesFailWorkers: number };
    probe.savesFailWorkers = 1;
    (0, eval)(before);
    const script = (source: string) => URL.createObjectURL(new Blob([source], { type: 'text/javascript' }));
    const patch = script(before);
    window.Worker = new Proxy(window.Worker, {
      construct(target, [url, options]) {
        probe.savesFailWorkers += 1;
        return Reflect.construct(target, [
          script(`import ${JSON.stringify(patch)}; import ${JSON.stringify(new URL(url, location.href).href)};`), options,
        ]);
      },
    });
  }, `(${failSaves})(${JSON.stringify(REFUSED)})`);
}

/** Makes every save from now on fail, or work again, in the page and in all its workers. */
export async function savesFail(page: Page, how: 'refused' | 'trap' | null) {
  await page.evaluate((how) => new Promise<void>((resolve) => {
    let left = (window as unknown as { savesFailWorkers: number }).savesFailWorkers;
    const channel = new BroadcastChannel('saves-fail');
    channel.onmessage = ({ data }) => { if (data === 'heard' && --left === 0) { channel.close(); resolve(); } };
    channel.postMessage(how);
  }), how);
}
