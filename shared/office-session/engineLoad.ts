const ENGINE_LOAD_ERROR = Symbol.for('betteroffice.engineLoadError');

/** The reply code that carries the mark out of a worker, and the `reason` a host reads. */
export const ENGINE_LOAD_FAILED = 'engine-load-failed';

/**
 * How long a worker may stay silent while it waits for its engine, which can take minutes on a slow line:
 * the largest engine is about 25 MB, so this is enough from about 0.7 Mbit/s.
 */
export const ENGINE_SILENCE_MS = 300_000;

/** Marks a failure to load the engine, so that an editor does not blame the file. Hosts read it as the `reason` of the error they get. */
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

/** `error` for the host, with the `reason` when the engine could not be loaded; one it already has stays. */
export function withEngineLoadReason<T extends Error>(error: T): T {
  return isEngineLoadError(error) && !('reason' in error) && Object.isExtensible(error)
    ? Object.assign(error, { reason: ENGINE_LOAD_FAILED }) : error;
}
