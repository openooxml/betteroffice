const ENGINE_LOAD_ERROR = Symbol.for('betteroffice.engineLoadError');

/** The reply code that carries the mark out of a worker. */
export const ENGINE_LOAD_FAILED = 'engine-load-failed';

/** Marks a failure to load the engine, so that an editor does not blame the file. Hosts do not see the mark. */
export function markEngineLoadError<T>(error: T): T {
  if (error instanceof Error && Object.isExtensible(error)) {
    Object.defineProperty(error, ENGINE_LOAD_ERROR, { value: true });
  }
  return error;
}

function marked(error: unknown): boolean {
  return error instanceof Error && ENGINE_LOAD_ERROR in error;
}

/** Whether the engine could not be loaded, for the error itself or the one it wraps. */
export function isEngineLoadError(error: unknown): boolean {
  return marked(error) || (error instanceof Error && marked((error as { cause?: unknown }).cause));
}
