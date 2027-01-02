// @betteroffice/docx declaration yrs/residentCommandLists.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { YrsAuthor, YrsSession, YrsStoryRange } from './index';
import { type ParagraphRun } from './paragraphRuns';
/** What one step of indent changes in the paragraphs of `range`, in runs, and for a suggestion in each by itself. @internal */
export declare function planResidentListChanges(engine: Pick<YrsSession, 'paragraphs' | 'storySegments'> & Partial<Pick<YrsSession, 'paragraphStyleNumbers'>>, range: YrsStoryRange, action: {
    direction: 'increase' | 'decrease';
    preserveNumbering?: boolean;
    suggesting?: YrsAuthor;
}): ParagraphRun[];
