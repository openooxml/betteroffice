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
function createOffsetCursor(segments: YrsStorySegment[], paragraph = 0) {
  let next = 0;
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
  reader: Pick<YrsSession, 'paragraphs' | 'paragraphSpans' | 'storySegments'> &
    Partial<Pick<YrsSession, 'storyLength' | 'paragraphSegments'>>,
  locToDisplayPosition: (loc: YrsLoc) => number | null,
  searchText: string,
  options: FindOptions
): DocxFindDisplayMatch[] {
  const matches: DocxFindDisplayMatch[] = [];
  const paragraphs = reader.paragraphs('body');
  let spans: YrsParagraphLength[] | null | undefined;
  let uniqueIds: boolean | undefined;
  let storyOffsetAt: ReturnType<typeof createOffsetCursor> | undefined;
  for (let paragraphIndex = 0; paragraphIndex < paragraphs.length; paragraphIndex += 1) {
    const { paraId, text } = paragraphs[paragraphIndex];
    if (!text) continue;
    const found = findAllMatches(text, searchText, options);
    if (!found.length) continue;
    if (spans === undefined) {
      const plain = reader.storyLength && reader.storyLength('body') ===
        paragraphs.reduce((sum, entry) => sum + entry.text.length, paragraphs.length);
      spans = plain ? null : reader.paragraphSpans('body');
    }
    let paragraphOffsetAt;
    if (!storyOffsetAt && spans && spans[paragraphIndex].length !== text.length) {
      if (reader.storyLength && reader.paragraphSegments) {
        uniqueIds ??= new Set(paragraphs.map((entry) => entry.paraId)).size === paragraphs.length;
        const segments = uniqueIds && reader.paragraphSegments('body', paraId);
        if (segments) paragraphOffsetAt = createOffsetCursor(segments, paragraphIndex);
      }
      if (!paragraphOffsetAt) storyOffsetAt = createOffsetCursor(reader.storySegments('body'));
    }
    const offsetAt = paragraphOffsetAt ?? storyOffsetAt;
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

