import { isEngineTrap } from './trap';

const SHARED_STATE_REFUSED = 'shared-state-refused';

/** Applies the shared state a file was opened with. A refusal is marked, so that an editor does not blame the file. */
export function applySharedState(apply: () => unknown): void {
  try {
    apply();
  } catch (error) {
    const refused = error instanceof Error && !(error instanceof RangeError) && !('code' in error) && !isEngineTrap(error);
    if (refused) Object.assign(error, { code: SHARED_STATE_REFUSED });
    throw error;
  }
}

/** Whether the file opened and only its shared state was refused, for the error itself or the one it wraps. */
export function isSharedStateRefusal(error: unknown): boolean {
  if (!(error instanceof Error)) return false;
  const { code, cause } = error as { code?: unknown; cause?: unknown };
  return code === SHARED_STATE_REFUSED || isSharedStateRefusal(cause);
}
