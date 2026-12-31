import type { YrsStorySegment } from './index';

/** The page number a page reference in a link shows: one story unit that reads as text. @internal */
export function linkedPageNumber(segment: YrsStorySegment): string {
  return segment.kind === 'embed' && segment.payload.linkRuns !== undefined &&
    typeof segment.payload.displayText === 'string' ? segment.payload.displayText : '';
}
