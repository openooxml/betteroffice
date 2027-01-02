import type { YrsAuthor, YrsParagraphAttrs, YrsSession, YrsStoryRange, YrsStorySegment } from './index';

/** The paragraphs with a table or a control in front of their text. */
export function behindBlocks(segments: readonly YrsStorySegment[]): Set<string> {
  const behind = new Set<string>();
  let block = false;
  for (const segment of segments) {
    if (segment.kind === 'embed') block ||= segment.embedKind === 'table' || segment.embedKind === 'blockSdt';
    else if (segment.kind === 'pilcrow') {
      if (block) behind.add(segment.paraId);
      block = false;
    }
  }
  return behind;
}

/** Neighbouring paragraphs, `lines` by their ids, that get the same attributes. */
export interface ParagraphRun { range: YrsStoryRange; attrs: YrsParagraphAttrs; lines: string[] }

/**
 * Paragraphs given one after the other, by their `index` in the story, go to `write` in runs, as each write walks the whole
 * story. No run goes over a table or a control.
 */
export function paragraphRuns(engine: Pick<YrsSession, 'storySegments'>, write: (run: ParagraphRun) => void): {
  add(story: string, index: number, paraId: string, attrs: YrsParagraphAttrs): void;
  flush(): void;
} {
  const stories = new Map<string, Set<string>>();
  const isBehind = (story: string, paraId: string): boolean => {
    let behind = stories.get(story);
    if (!behind) stories.set(story, behind = behindBlocks(engine.storySegments(story)));
    return behind.has(paraId);
  };
  let open: ParagraphRun | undefined;
  let last = 0;
  const flush = () => {
    if (open) write(open);
    open = undefined;
  };
  return {
    add(story, index, paraId, attrs) {
      const at = { paraId, offset: 0 };
      if (open && open.range.story === story && last + 1 === index && (open.attrs === attrs || JSON.stringify(open.attrs) === JSON.stringify(attrs)) &&
        !isBehind(story, open.range.start.paraId) && !isBehind(story, paraId)) {
        open.range.end = at;
        open.lines.push(paraId);
      } else {
        flush();
        open = { range: { story, start: at, end: at }, attrs, lines: [paraId] };
      }
      last = index;
    },
    flush,
  };
}

/** Writes a run, and line by line when somebody's paragraph has come between its lines since they were read. @internal */
export function writeParagraphRun(engine: Pick<YrsSession, 'paragraphs' | 'setParagraphAttrs'>, { range, attrs, lines }: ParagraphRun, suggesting?: YrsAuthor): void {
  if (lines.length > 1) {
    const paragraphs = engine.paragraphs(range.story), first = paragraphs.findIndex(({ paraId }) => paraId === lines[0]);
    if (paragraphs[first + lines.length - 1]?.paraId !== lines.at(-1)) {
      for (const paraId of lines) engine.setParagraphAttrs({ story: range.story, start: { paraId, offset: 0 }, end: { paraId, offset: 0 } }, attrs, suggesting);
      return;
    }
  }
  engine.setParagraphAttrs(range, attrs, suggesting);
}
