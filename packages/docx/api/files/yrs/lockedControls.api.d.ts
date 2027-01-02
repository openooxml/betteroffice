// @betteroffice/docx declaration yrs/lockedControls.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
/**
 * Whether `error` is the engine's refusal of an operation inside a content control that locks its contents.
 * The engine refuses it before any mutation; callers still check that nothing was written.
 * @internal
 */
export declare function isLockedContentRefusal(error: unknown): boolean;
