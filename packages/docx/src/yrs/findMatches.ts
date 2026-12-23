import type { YrsLoc, YrsParagraphLength, YrsSession, YrsStoryRange, YrsStorySegment } from './index';
import { findAllMatches, type FindOptions } from '../utils/findReplace';

/** @internal */
export interface DocxFindDisplayMatch {
  paragraphIndex: number;
  contentIndex: number;
  startOffset: number;
  endOffset: number;
  text: string;
  displayFrom: number;
  displayTo: number;
  yrsRange: YrsStoryRange;
}

/** Maps successive text units in document order. */
function createOffsetCursor(segments: YrsStorySegment[]) {
  let next = 0;
  let paragraph = 0;
  let textEnd = 0;
  let embeds = 0;
  return (paragraphIndex: number, offset: number) => {
    while (paragraph < paragraphIndex || textEnd <= offset) {
      const segment = segments[next++];
      if (segment.kind === 'pilcrow') {
        paragraph += 1;
        textEnd = 0;
        embeds = 0;
      } else if (segment.kind === 'text') {
        textEnd += segment.text.length;
      } else {
        embeds += 1;
      }
    }
    return offset + embeds;
  };
}

/** @internal */
export function findBodyMatches(
  reader: Pick<YrsSession, 'paragraphs' | 'paragraphSpans' | 'storySegments'>,
  locToDisplayPosition: (loc: YrsLoc) => number | null,
  searchText: string,
  options: FindOptions
): DocxFindDisplayMatch[] {
  const matches: DocxFindDisplayMatch[] = [];
  const paragraphs = reader.paragraphs('body');
  let spans: YrsParagraphLength[] | undefined;
  let offsetAt: ReturnType<typeof createOffsetCursor> | undefined;
  for (let paragraphIndex = 0; paragraphIndex < paragraphs.length; paragraphIndex += 1) {
    const { paraId, text } = paragraphs[paragraphIndex];
    if (!text) continue;
    const found = findAllMatches(text, searchText, options);
    if (!found.length) continue;
    spans ??= reader.paragraphSpans('body');
    if (spans[paragraphIndex].length !== text.length) {
      offsetAt ??= createOffsetCursor(reader.storySegments('body'));
    }
    for (const match of found) {
      const start = { paraId, offset: offsetAt ? offsetAt(paragraphIndex, match.start) : match.start };
      const end = { paraId, offset: offsetAt ? offsetAt(paragraphIndex, match.end - 1) + 1 : match.end };
      const displayFrom = locToDisplayPosition({ story: 'body', ...start });
      const displayTo = locToDisplayPosition({ story: 'body', ...end });
      if (displayFrom == null || displayTo == null || displayFrom >= displayTo) continue;
      matches.push({
        paragraphIndex,
        contentIndex: 0,
        startOffset: match.start,
        endOffset: match.end,
        text: text.slice(match.start, match.end),
        displayFrom,
        displayTo,
        yrsRange: { story: 'body', start, end },
      });
    }
  }
  return matches;
}

