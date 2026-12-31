import { isEngineTrap } from '../../../../shared/office-session/trap';
import type { ResidentEngineSession } from './residentEngineSession';

type SegmentReader = Pick<ResidentEngineSession, 'paragraphSegments'> & {
  positionSegments?: ResidentEngineSession['paragraphSegments'];
};

/** Paragraph segments without the data of their pictures. An older engine throws or answers with
 * something else than segments: then the full ones. */
export function positionSegments(engine: SegmentReader, story: string, indices: readonly number[]) {
  let read: ReturnType<SegmentReader['paragraphSegments']> | undefined;
  try {
    read = engine.positionSegments?.(story, indices);
  } catch (error) {
    if (isEngineTrap(error)) throw error;
  }
  return Array.isArray(read) ? read : engine.paragraphSegments(story, indices);
}
