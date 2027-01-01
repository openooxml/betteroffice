// @betteroffice/docx declaration yrs/lockedControls.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { YrsSession } from './index';
/**
 * Whether `error` is the engine's refusal of an operation inside a content control that locks its contents.
 * The engine refuses it before any mutation; callers still check that nothing was written.
 * @internal
 */
export declare function isLockedContentRefusal(error: unknown): boolean;
/** Whether `story` lies in a block content control whose contents are locked. @internal */
export declare function storyInsideLockedBlockControl(session: Pick<YrsSession, 'hasStory' | 'storySegments'>, story: string): boolean;
