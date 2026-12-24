import { expect, test } from 'bun:test';
import { MAX_COLLABORATION_FRAME_BYTES, PICTURE_FRAME_RESERVE_BYTES, pictureFitsCollaborationFrame } from './collaboration-limits';

test('a picture can fill the frame up to the reserve and no further', () => {
  const available = MAX_COLLABORATION_FRAME_BYTES - PICTURE_FRAME_RESERVE_BYTES;
  expect(pictureFitsCollaborationFrame(available)).toBe(true);
  expect(pictureFitsCollaborationFrame(available + 1)).toBe(false);
  expect(pictureFitsCollaborationFrame(MAX_COLLABORATION_FRAME_BYTES)).toBe(false);
});
