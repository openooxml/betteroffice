/**
 * Whether `error` is the engine's refusal of an operation inside a content control that locks its contents.
 * The engine refuses it before any mutation; callers still check that nothing was written.
 * @internal
 */
export function isLockedContentRefusal(error: unknown): boolean {
  return error instanceof Error && 'code' in error && error.code === 'locked-target';
}
