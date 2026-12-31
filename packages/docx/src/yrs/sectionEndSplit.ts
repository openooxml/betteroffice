import type { YrsLoc } from './index';
import type { DocxWorkerCommandEngine } from './residentCommandProtocol';

const LEADING_BLOCKS = new Set(['table', 'blockSdt']);
const PLACED = new Set(['shape', 'image', 'math', 'sdt']);

/** Whether the source part of the body paragraph `paraId` holds paragraphs outside the stories, as a text box does, before its last one. */
function followsUnlistedParagraphs(engine: Pick<DocxWorkerCommandEngine, 'paragraphIdentities'>, paraId: string): boolean {
  const { paragraphs } = engine.paragraphIdentities();
  const part = paragraphs.find(({ session }) => session?.story === 'body' && session.paraId === paraId)?.source?.partUri;
  if (part === undefined) return false;
  let first = Infinity;
  let last = -1;
  for (const { session, source } of paragraphs) {
    if (source?.partUri !== part) continue;
    if (session) last = Math.max(last, source.paragraphOrdinal);
    else first = Math.min(first, source.paragraphOrdinal);
  }
  return first < last;
}

/**
 * Whether splitting the paragraph at `at` moves a picture, field, equation or content control out
 * of the line that ends a section, in a body with text boxes: the save has no place for that
 * section end. @internal
 */
export function splitMovesSectionEnd(
  engine: Pick<DocxWorkerCommandEngine, 'geometryReader' | 'paragraphSegments' | 'paragraphIdentities'>,
  at: YrsLoc
): boolean {
  if (at.story !== 'body') return false;
  const index = engine.geometryReader.paragraphSpans(at.story).findIndex((span) => span.paraId === at.paraId);
  const segments = index < 0 ? [] : engine.paragraphSegments(at.story, [index])[0] ?? [];
  const mark = segments[segments.length - 1];
  if (mark?.kind !== 'pilcrow' || !(mark.properties.sectPr ?? mark.properties._sectionProperties)) return false;
  const first = segments[0]!;
  if (at.offset === 0 && first.kind === 'embed' && LEADING_BLOCKS.has(first.embedKind)) return false;
  let offset = 0;
  return segments.some((segment) => {
    const moved = offset >= at.offset && segment.kind === 'embed' &&
      (PLACED.has(segment.embedKind) || (segment.embedKind === 'field' && segment.payload.fieldKind === 'complex'));
    offset += segment.kind === 'text' ? segment.text.length : 1;
    return moved;
  }) && followsUnlistedParagraphs(engine, at.paraId);
}
