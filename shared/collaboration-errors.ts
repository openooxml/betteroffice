import { ROOM_FULL_REASON } from './collaboration-limits';

export const DOCUMENT_TOO_LARGE = 'This document is too large to be edited together.';
export const CHANGE_TOO_LARGE = 'This change is too large to be shared. Your changes are no longer shared.';
export const INITIAL_SYNC_LIMIT = 'maxSyncBytes';
const ROOM_FULL_MESSAGE = 'This room is full. Your changes are no longer shared.';

export function roomFullError(): Error {
  return Object.assign(new Error(ROOM_FULL_MESSAGE), { cause: ROOM_FULL_REASON });
}

export function connectionRecovery(
  code: 'backpressure' | 'protocol' | 'replica' | 'transport',
  cause: unknown
): 'retry' | 'reload' {
  if (code === 'transport') {
    const reason = cause instanceof Error && 'cause' in cause ? cause.cause : cause;
    return reason === ROOM_FULL_REASON ? 'reload' : 'retry';
  }
  if (code === 'backpressure' && cause !== INITIAL_SYNC_LIMIT) return 'retry';
  return 'reload';
}

export class ProtocolError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'ProtocolError';
  }
}

export class FrameSizeError extends ProtocolError {
  constructor(limit: number) {
    super(`Frame exceeds ${limit} bytes`);
  }
}

export class OutgoingFrameError extends Error {
  constructor(context: string, readonly cause: FrameSizeError) {
    super(`${context}: ${cause.message}`);
  }
}

function errorMessage(cause: unknown): string {
  if (cause instanceof Error && cause.message) return cause.message;
  if (typeof cause === 'string' && cause) return cause;
  return 'Unknown error';
}

export function createErrorNormalizer<Code extends string, E extends Error>(
  CollaborationError: new (code: Code, message: string, cause?: unknown) => E
) {
  return (code: Code, context: string, cause: unknown, sizeMessage?: string): E => {
    if (cause instanceof CollaborationError) return cause;
    if (sizeMessage && cause instanceof FrameSizeError) {
      return new CollaborationError(code, sizeMessage, new OutgoingFrameError(context, cause));
    }
    if (code === 'transport' && cause instanceof Error && 'cause' in cause && cause.cause === ROOM_FULL_REASON) {
      return new CollaborationError(code, ROOM_FULL_MESSAGE, cause);
    }
    return new CollaborationError(code, `${context}: ${errorMessage(cause)}`, cause);
  };
}
