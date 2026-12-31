import type { YrsStorySegment } from './index';
import type { DocxParagraphIdentitySnapshot } from './paragraphIdentity';

const LEADING_BLOCKS = new Set(['table', 'blockSdt']);
const WRAPPED = new Set(['math', 'sdt']);

/** Whether the save writes the drawing anew: it puts back a text box as the file has it. */
const isDrawn = ({ embedKind, payload }: { embedKind: string; payload: Record<string, unknown> }) =>
  embedKind === 'image' || (embedKind === 'shape' && !(typeof payload.shapeJson === 'string' && JSON.parse(payload.shapeJson).textBox === true));

/** Whether the source part of the body holds paragraphs outside the stories, as a text box does, before its last one. @internal */
export function holdsUnlistedParagraphs({ paragraphs }: DocxParagraphIdentitySnapshot): boolean {
  const part = paragraphs.find(({ session, source }) => session?.story === 'body' && source)?.source?.partUri;
  let first = Infinity;
  let last = -1;
  for (const { session, source } of paragraphs) {
    if (!source || source.partUri !== part) continue;
    if (session) last = Math.max(last, source.paragraphOrdinal);
    else first = Math.min(first, source.paragraphOrdinal);
  }
  return first < last;
}

/**
 * Whether the save has no place for the end of a section once the paragraph of `segments` that ends
 * it is split where its text from `start` to `to` was, in a body that
 * {@link holdsUnlistedParagraphs}: the split moves a picture or field to a new line, or leaves an
 * equation or content control in either part. A suggestion keeps that text, behind the split;
 * `placesPicture` tells of a picture in the new lines.
 * @internal
 */
export function splitMovesSectionEnd(
  segments: readonly YrsStorySegment[],
  start: number,
  to: number,
  suggesting: boolean,
  placesPicture = false
): boolean {
  const mark = segments[segments.length - 1];
  if (mark?.kind !== 'pilcrow' || !(mark.properties.sectPr ?? mark.properties._sectionProperties)) return false;
  const line = segments.slice(0, -1);
  const size = (segment: YrsStorySegment) => segment.kind === 'text' ? segment.text.length : 1;
  const first = line[0];
  const end = suggesting ? start : to;
  if (end >= line.reduce((length, segment) => length + size(segment), 0) ||
    (end === 0 && first?.kind === 'embed' && LEADING_BLOCKS.has(first.embedKind))) return false;
  if (placesPicture) return true;
  const tracked = suggesting || line.some(({ attributes }) => attributes.ins !== undefined || attributes.del !== undefined);
  let offset = 0;
  return line.some((segment) => {
    const at = offset;
    offset += size(segment);
    if (segment.kind !== 'embed' || (at >= start && at < end)) return false;
    if (WRAPPED.has(segment.embedKind) || (tracked && isDrawn(segment))) return true;
    return at >= end && (isDrawn(segment) || (segment.embedKind === 'field' && segment.payload.fieldKind === 'complex'));
  });
}
