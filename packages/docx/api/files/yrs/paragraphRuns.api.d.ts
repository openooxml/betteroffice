// @betteroffice/docx declaration yrs/paragraphRuns.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { YrsAuthor, YrsParagraphAttrs, YrsSession, YrsStoryRange, YrsStorySegment } from './index';
/** The paragraphs with a table or a control in front of their text. */
export declare function behindBlocks(segments: readonly YrsStorySegment[]): Set<string>;
/** Neighbouring paragraphs, `lines` by their ids, that get the same attributes. */
export interface ParagraphRun {
    range: YrsStoryRange;
    attrs: YrsParagraphAttrs;
    lines: string[];
}
/**
 * Paragraphs given one after the other, by their `index` in the story, go to `write` in runs, as each write walks the whole
 * story. No run goes over a table or a control.
 */
export declare function paragraphRuns(engine: Pick<YrsSession, 'storySegments'>, write: (run: ParagraphRun) => void): {
    add(story: string, index: number, paraId: string, attrs: YrsParagraphAttrs): void;
    flush(): void;
};
/** Writes a run, and line by line when somebody's paragraph has come between its lines since they were read. @internal */
export declare function writeParagraphRun(engine: Pick<YrsSession, 'paragraphs' | 'setParagraphAttrs'>, { range, attrs, lines }: ParagraphRun, suggesting?: YrsAuthor): void;
