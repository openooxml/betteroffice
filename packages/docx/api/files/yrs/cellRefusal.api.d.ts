// @betteroffice/docx declaration yrs/cellRefusal.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
/**
 * Whether `error` is the engine's refusal of a write into a table cell whose story is missing.
 * The engine refuses it before any mutation; callers still check that nothing was written.
 * @internal
 */
export declare function isCellHasNoStoryRefusal(error: unknown): boolean;
/**
 * The reason the engine gave for refusing to convert a table to text or text to a table, or `null` when `error` is not
 * that refusal. The engine refuses it before any mutation.
 * @internal
 */
export declare function tableConversionRefusal(error: unknown): string | null;
