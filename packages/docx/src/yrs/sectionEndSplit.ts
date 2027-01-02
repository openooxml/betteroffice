import type { YrsStorySegment } from './index';
import type { DocxParagraphIdentitySnapshot } from './paragraphIdentity';

const LEADING_BLOCKS = new Set(['table', 'blockSdt']);

/**
 * What the save has to place for an embed: something `wrapped` in either part of a split line, a
 * `drawing` or `field` that moves, or nothing. A text box counts as what it holds: one with words
 * alone is a `box`, which the save puts back as the file has it, like a group of shapes.
 */
function heldBy({ embedKind, payload }: YrsStorySegment & { kind: 'embed' }): 'wrapped' | 'drawing' | 'field' | 'box' | null {
  if (embedKind === 'math' || embedKind === 'sdt') return 'wrapped';
  if (embedKind === 'field') return payload.fieldKind === 'complex' ? 'field' : null;
  if (embedKind !== 'shape') return embedKind === 'image' ? 'drawing' : null;
  const shape = JSON.parse(String(payload.shapeJson ?? '{}')) as { textBox?: boolean; textBody?: unknown; children?: unknown };
  if (Array.isArray(shape.children)) return 'box';
  if (shape.textBox !== true) return 'drawing';
  const held = JSON.stringify(shape.textBody ?? null);
  if (/"type":"(?:inlineSdt|blockSdt|table|mathEquation)"/.test(held)) return 'wrapped';
  if (/"type":"(?:drawing|image|shape)"/.test(held)) return 'drawing';
  return held.includes('"type":"complexField"') ? 'field' : 'box';
}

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
 * Whether a split of the paragraph of `segments` at `at` leaves it whole behind a new line, as the
 * file has it, where one person has the document open. @internal
 */
export function splitsInFront(segments: readonly YrsStorySegment[], at: number): boolean {
  const mark = segments[segments.length - 1];
  return mark?.kind === 'pilcrow' && mark.properties.pageBreakBeforeRun !== true &&
    segments.slice(0, at).every((segment) => segment.kind === 'embed' && LEADING_BLOCKS.has(segment.embedKind));
}

/**
 * Whether the save has no place for the end of a section once the paragraph of `segments` that ends
 * it is split where its text from `start` to `to` was, in a body that
 * {@link holdsUnlistedParagraphs}: the split moves a picture or field to a new line, or leaves an
 * equation or content control in either part, or parts a text box from a picture or field in front
 * of it. A suggestion keeps the text, behind the split;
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
  let kept = false;
  return line.some((segment) => {
    const at = offset;
    offset += size(segment);
    if (segment.kind !== 'embed' || (at >= start && at < end)) return false;
    const held = heldBy(segment);
    if (held === 'wrapped' || (tracked && held === 'drawing')) return true;
    if (at < end) kept ||= held === 'drawing' || (held === 'field' && !suggesting);
    return at >= end && (held === 'drawing' || held === 'field' || (held === 'box' && kept));
  });
}
