import type { DocxClipboardFragment } from '@betteroffice/docx/yrs';
import { pictureFitsCollaborationFrame } from '../../../../../../shared/collaboration-limits';

export function oversizedPicture(src: unknown): boolean {
  return typeof src === 'string' && !pictureFitsCollaborationFrame(src.length);
}

export function hasOversizedPicture(fragment: DocxClipboardFragment): boolean {
  return fragment.paragraphs.some(p => p.inlines?.some(unit => 'image' in unit && oversizedPicture(unit.image.src)));
}
