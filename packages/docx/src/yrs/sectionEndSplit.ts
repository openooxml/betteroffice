import type { YrsLoc, YrsStorySegment } from './index';
import type { DocxParagraphIdentitySnapshot } from './paragraphIdentity';

const LEADING_BLOCKS = new Set(['table', 'blockSdt']);
const PLACED = new Set(['shape', 'image', 'math', 'sdt']);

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
 * Whether splitting the paragraph of `segments` at `at` moves a picture, field, equation or content
 * control out of the line that ends a section. With {@link holdsUnlistedParagraphs} the save has no
 * place for that section end. @internal
 */
export function splitMovesSectionEnd(at: YrsLoc, segments: readonly YrsStorySegment[]): boolean {
  const mark = segments[segments.length - 1];
  if (at.story !== 'body' || mark?.kind !== 'pilcrow' || !(mark.properties.sectPr ?? mark.properties._sectionProperties)) return false;
  const first = segments[0]!;
  if (at.offset === 0 && first.kind === 'embed' && LEADING_BLOCKS.has(first.embedKind)) return false;
  let offset = 0;
  return segments.some((segment) => {
    const moved = offset >= at.offset && segment.kind === 'embed' &&
      (PLACED.has(segment.embedKind) || (segment.embedKind === 'field' && segment.payload.fieldKind === 'complex'));
    offset += segment.kind === 'text' ? segment.text.length : 1;
    return moved;
  });
}
