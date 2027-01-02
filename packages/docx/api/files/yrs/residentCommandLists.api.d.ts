// @betteroffice/docx declaration yrs/residentCommandLists.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { YrsParagraphAttrs, YrsSession, YrsStoryRange } from './index';
/** What one step of indent changes in each paragraph of `range`. @internal */
export declare function planResidentListChanges(engine: Pick<YrsSession, 'paragraphs'> & Partial<Pick<YrsSession, 'paragraphStyleNumbers'>>, range: YrsStoryRange, action: {
    direction: 'increase' | 'decrease';
    preserveNumbering?: boolean;
}): Array<{
    range: YrsStoryRange;
    attrs: YrsParagraphAttrs;
}>;
