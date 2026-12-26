/**
 * Largest collaboration frame the relay accepts, broadcasts and retains.
 * Clients must not exceed it: the relay cannot replay what it cannot retain.
 */
export const MAX_COLLABORATION_FRAME_BYTES = 16 * 1024 * 1024;

export const MAX_AWARENESS_PAYLOAD_BYTES = 32 * 1024;

export const ROOM_FULL_REASON = "Room checkpoint limit reached";

export const PICTURE_FRAME_RESERVE_BYTES = 4 * 1024;

export function pictureFitsCollaborationFrame(bytes: number): boolean {
  return bytes <= MAX_COLLABORATION_FRAME_BYTES - PICTURE_FRAME_RESERVE_BYTES;
}
