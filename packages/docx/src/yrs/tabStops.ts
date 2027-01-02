import type { YrsSession, YrsStoryRange, YrsStorySegment } from './index';
import { nativeTabStops } from './residentSections';

export type TabStops = ReturnType<typeof nativeTabStops>;
type Reader = Pick<YrsSession, 'paragraphs' | 'paragraphParts' | 'storySegments'>;

/** Neighbours that have the same tab stops: `tabs` as the editor names them, `stored` as they are written back. */
export interface TabStopRun { at: YrsStoryRange; tabs: TabStops; stored: TabStops }

/** The paragraphs with a table or a control in front of their text. */
function behindBlocks(segments: readonly YrsStorySegment[]): Set<string> {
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

/** The paragraphs of `ranges` in runs, none of which goes over a table or a control: what is in there has stops of its own. */
export function paragraphTabStops(engine: Reader, ranges: readonly YrsStoryRange[]): TabStopRun[] {
  return ranges.flatMap(({ story, start: from, end: to }) => {
    const paragraphs = engine.paragraphs(story);
    const start = paragraphs.findIndex(({ paraId }) => paraId === from.paraId);
    const chosen = paragraphs.slice(start, paragraphs.findIndex(({ paraId }) => paraId === to.paraId) + 1);
    if (chosen.length === 0) return [];
    const { parts, locked } = engine.paragraphParts({ story, start: { paraId: chosen[0]!.paraId, offset: 0 }, end: { paraId: chosen.at(-1)!.paraId, offset: 0 } });
    const behind = parts.length === 1 && !locked ? undefined : behindBlocks(engine.storySegments(story));
    const runs: TabStopRun[] = [];
    let open: TabStopRun | undefined;
    for (const { paraId, properties } of chosen) {
      const at = { paraId, offset: 0 }, stored = (properties.tabs ?? []) as TabStops, cut = behind?.has(paraId);
      if (open && !cut && JSON.stringify(open.stored) === JSON.stringify(stored)) {
        open.at.end = at;
        continue;
      }
      const run = { at: { story, start: at, end: at }, tabs: nativeTabStops(stored), stored };
      runs.push(run);
      open = cut ? undefined : run;
    }
    return runs;
  });
}

/** The paragraphs of `ranges` that have a tab stop at `positionTwips`, each with the stops it keeps. @internal */
export function planTabStopRemoval(engine: Reader, ranges: readonly YrsStoryRange[], positionTwips: number): { at: YrsStoryRange; tabs: TabStops }[] {
  return paragraphTabStops(engine, ranges).flatMap(({ at, tabs, stored }) => {
    const kept = stored.filter((_, index) => tabs[index]!.position !== positionTwips);
    return kept.length < stored.length ? [{ at, tabs: kept }] : [];
  });
}
