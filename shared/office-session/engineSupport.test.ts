import { afterEach, expect, spyOn, test } from 'bun:test';
import { ENGINE_LOAD_FAILED, markEngineLoadError, withEngineLoadReason } from './engineLoad';
import { browserTooOld, engineStartError } from './engineSupport';

let validate: ReturnType<typeof spyOn> | undefined;
afterEach(() => validate?.mockRestore());

async function compileError(): Promise<unknown> {
  return WebAssembly.compile(new Uint8Array([0, 97, 115, 109, 1, 0, 0, 0, 9])).then(() => undefined, (error) => error);
}

test('an engine a browser cannot compile names the browsers it needs', async () => {
  validate = spyOn(WebAssembly, 'validate').mockReturnValue(false);
  const cause = await compileError();
  const failure = engineStartError(cause) as Error;
  expect(failure.message).toContain('Safari 16.4, Chrome or Edge 101, Firefox 125 or newer');
  expect(failure.cause).toBe(cause);
  expect(withEngineLoadReason(markEngineLoadError(failure))).toMatchObject({ reason: ENGINE_LOAD_FAILED });
});

test('a damaged engine and a lost download keep their own error', async () => {
  const damaged = await compileError();
  expect(damaged).toBeInstanceOf(WebAssembly.CompileError);
  expect(engineStartError(damaged)).toBe(damaged);
  validate = spyOn(WebAssembly, 'validate').mockReturnValue(false);
  const lost = new TypeError('Load failed');
  expect(engineStartError(lost)).toBe(lost);
});

test('a browser is too old only where it compiles no engine', () => {
  expect(browserTooOld()).toBe(false);
  validate = spyOn(WebAssembly, 'validate').mockReturnValue(false);
  expect(browserTooOld()).toBe(true);
});
