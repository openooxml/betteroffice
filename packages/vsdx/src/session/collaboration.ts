import { createAsyncCollaborationProvider } from '../collaboration/provider';
import type { CollaborationProviderOptions, CollaborationTransport } from '../collaboration/types';
import { readDiagramSessionMirror, type AsyncDiagramSession } from './client';

export function createDiagramCollaborationProvider(
  session: AsyncDiagramSession, transport: CollaborationTransport, options?: CollaborationProviderOptions,
) {
  return createAsyncCollaborationProvider(session, () => readDiagramSessionMirror(session) !== undefined, transport, options);
}
