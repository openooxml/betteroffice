// @betteroffice/docx declaration yrs/lockedControls.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { YrsSession } from './index';
/** Whether `story` lies in a block content control whose contents are locked. @internal */
export declare function storyInsideLockedBlockControl(session: Pick<YrsSession, 'hasStory' | 'storySegments'>, story: string): boolean;
