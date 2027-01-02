// @betteroffice/docx declaration yrs/tabStops.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { YrsSession, YrsStoryRange } from './index';
import { nativeTabStops } from './residentSections';
export type TabStops = ReturnType<typeof nativeTabStops>;
type Reader = Pick<YrsSession, 'paragraphs' | 'paragraphParts' | 'storySegments'>;
/** Neighbours that have the same tab stops: `tabs` as the editor names them, `stored` as they are written back. */
export interface TabStopRun {
    at: YrsStoryRange;
    tabs: TabStops;
    stored: TabStops;
}
/** The paragraphs of `ranges` in runs, none of which goes over a table or a control: what is in there has stops of its own. */
export declare function paragraphTabStops(engine: Reader, ranges: readonly YrsStoryRange[]): TabStopRun[];
/** The paragraphs of `ranges` that have a tab stop at `positionTwips`, each with the stops it keeps. @internal */
export declare function planTabStopRemoval(engine: Reader, ranges: readonly YrsStoryRange[], positionTwips: number): {
    at: YrsStoryRange;
    tabs: TabStops;
}[];
export {};
