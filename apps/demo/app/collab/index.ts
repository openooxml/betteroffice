export { CollaborationControls } from "./CollaborationControls";
export { createRoomTransport } from "@betteroffice/shared/editor-host/collaboration/createRoomTransport";
export {
  COLLAB_RELAY_ORIGIN,
  useCollabRoom,
  useDemoIdentity,
  useDemoRoom,
  useLeaveRoom,
} from "./useCollabRoom";
export type { DemoCollaborationUser } from "./useCollabRoom";
export type {
  CollaborationProvider,
  CollaborationProviderFactory,
  CollaborationReplica,
  CollaborationStatus,
  CollaborationTransport,
  CollaborationTransportEvent,
} from "@betteroffice/shared/editor-host/collaboration/types";
