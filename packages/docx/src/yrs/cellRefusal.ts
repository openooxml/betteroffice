/**
 * Whether `error` is the engine's refusal of a write into a table cell whose story is missing.
 * The engine refuses it before any mutation; callers still check that nothing was written.
 * @internal
 */
export function isCellHasNoStoryRefusal(error: unknown): boolean {
  return error instanceof Error && 'code' in error && error.code === 'cell-has-no-story';
}

/**
 * The reason the engine gave for refusing to convert a table to text or text to a table, or `null` when `error` is not
 * that refusal. The engine refuses it before any mutation.
 * @internal
 */
export function tableConversionRefusal(error: unknown): string | null {
  return error instanceof Error && 'code' in error && error.code === 'table-conversion-refused' &&
    'reason' in error && typeof error.reason === 'string' ? error.reason : null;
}
