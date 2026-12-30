import type { YrsLoc, YrsParagraphLength, YrsStorySegment } from './index';
import { tableAnchors, type TablePayload } from './storyPlainText';
import { isUnavailableTablePayload } from './yrsPositionProjection';

interface TableDeleteReader {
  paragraphSpans(story: string): readonly YrsParagraphLength[];
  paragraphSegments(story: string, indices: readonly number[]): YrsStorySegment[][];
}

/** @internal */
export function tableBoundaryDeleteTarget(
  reader: TableDeleteReader,
  at: YrsLoc,
  direction: 'backward' | 'forward'
): YrsLoc | null {
  const spans = reader.paragraphSpans(at.story);
  let index = spans.findIndex(span => span.paraId === at.paraId);
  if (index < 0) return null;
  let offset = at.offset;
  if (direction === 'forward' && offset === spans[index]!.length) {
    index += 1;
    offset = 0;
    if (index === spans.length) return null;
  }
  let start = 0;
  for (const segment of reader.paragraphSegments(at.story, [index])[0] ?? []) {
    const width = segment.kind === 'text' ? segment.text.length : 1;
    if (segment.kind === 'embed' && segment.embedKind === 'table' &&
      (direction === 'backward' ? offset === start + width || offset === start : offset === start)) {
      if (direction === 'forward' || isUnavailableTablePayload(segment.payload) || !Array.isArray(segment.payload.rows)) return at;
      const cell = tableAnchors(segment.payload as unknown as TablePayload).anchors.at(-1);
      const paragraph = cell && reader.paragraphSpans(cell.story).at(-1);
      return cell && paragraph
        ? { story: cell.story, paraId: paragraph.paraId, offset: paragraph.length }
        : at;
    }
    if (segment.kind === 'embed' && segment.embedKind === 'blockSdt' &&
      (direction === 'backward' ? offset === start + width || offset === start : at.paraId === spans[index]!.paraId && offset === start)) {
      if (direction === 'forward') return at;
      const story = segment.payload.story as string;
      const locked = segment.payload.lock === 'contentLocked' || segment.payload.lock === 'sdtContentLocked';
      const paragraph = locked ? undefined : reader.paragraphSpans(story).at(-1);
      return paragraph ? { story, paraId: paragraph.paraId, offset: paragraph.length } : at;
    }
    start += width;
    if (start > offset) break;
  }
  return null;
}
