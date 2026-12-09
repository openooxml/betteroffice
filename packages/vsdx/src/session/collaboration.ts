import { createAsyncCollaborationProvider } from '../collaboration/provider';
import type { CollaborationProviderOptions, CollaborationTransport } from '../collaboration/types';
import type { AsyncDiagramSession } from './protocol';

export function createDiagramCollaborationProvider(
  session: AsyncDiagramSession, transport: CollaborationTransport, options?: CollaborationProviderOptions,
) {
  return createAsyncCollaborationProvider(session, transport, options);
}
