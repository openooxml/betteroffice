/** @internal */
export {
  DEFAULT_EDITOR_TEXT_STYLE, effectiveStyleFromSelection,
  selectionFormattingFromStory, storyFormattingFromStory,
} from './textFormatting';
/** @internal */
export type { EffectiveTextStyle, SelectionTextFormatting } from './textFormatting';
/** @internal */
export { presentationMetadata, presentationStoryFormatting, presentationReplaceText } from './wasm/loader';
/** @internal */
export { browserFrameImages } from './render/browserFrameImages';
/** @internal */
export { prepareTextFamilies } from './render/textFamilies';
export { decodeBrowserPresentationImage } from './render/browserImage';
/** @experimental */
export { createPptxWorkerEditorSession } from './session/editorSession';
export { preparePresentationFontDecoder } from './session/fontWorker';
/** @experimental */
export type {
  PptxWorkerEditorOptions, PptxWorkerEditorRecovery, PptxWorkerEditorSession,
  PptxWorkerEditorStage, PptxWorkerEditorState,
} from './session/editorSession';
/** @experimental */
export type { PptxWorkerEditorAccess, PptxWorkerEditorInteractionAccess } from './session/editPeer';
/** @experimental */
export type {
  PptxWorkerEditorFrame, PptxWorkerEditorOperation, PptxWorkerEditorReply,
} from './session/replay';
/** @experimental */
export {
  PptxPeerHydrationError, PptxPeerNotReadyError, PptxWorkerEditorCollaborationError,
  PptxWorkerEditorDisposedError, PptxWorkerEditorFailedError,
} from './session/peerHydrationError';
/** @experimental */
export { openPresentationSession } from './session/client';
/** @experimental */
export type { OpenPresentationSessionOptions, PresentationSession } from './session/client';
/** @experimental */
export type {
  PresentationFrame,
  PresentationSessionEvents,
  PresentationSessionFont,
  PresentationSessionMethods,
  PresentationSessionOpenOptions,
  PresentationSessionState,
  PresentationSlideLayoutSummary,
  PresentationSlideSummary,
} from './session/methods';
/** @internal */
export { createPresentationCommandClient } from './session/commandClient';
/** @internal */
export { createPptxWorkerSession, PptxWorkerUnsupportedError } from './session/commandSession';
/** @internal */
export type { PptxWorkerSession, PptxWorkerSessionOptions } from './session/commandSession';
/** @internal */
export { presentationSharedInputs } from './session/commandSharedInput';
/** @internal */
export { CommandOutcomeUnknown, PptxResourceLimitError, PRESENTATION_COMMAND_ACCESS_METHODS, PRESENTATION_COMMAND_ADMISSION, PRESENTATION_COMMAND_METHODS, PRESENTATION_COMMAND_MUTATIONS } from './session/commandProtocol';
/** @internal */
export { prepareCommandOperation } from './session/commandOperations';
/** @internal */
export { frameAssetIds } from './session/frame';
/** @internal */
export { decodeCommandDisplayList, indexGeometry, indexHitGeometry, findLine, transformedRect,
  selectionGeometry, hitGeometry, navigateGeometry } from './session/commandGeometry';
/** @internal */
export type { CommandRect, CommandGeometryLine, CommandGeometryIndex, CommandHitGeometryIndex } from './session/commandGeometry';
/** @internal */
export type {
  PresentationCommandMutationMethods, PresentationCommandMutation,
  PresentationCommandAccessMethods, PresentationCommandAccessMethod, PresentationCommandAccessResult, PresentationCommandAck, PresentationCommandBasis, PresentationCommandClient,
  PresentationCommandEditState, PresentationCommandEnvelope, PresentationCommandEvents,
  PresentationCommandFailure, PresentationCommandFence, PresentationCommandFrame, PresentationCommandFrameTag,
  PresentationCommandMotion, PresentationCommandIdentity,
  PresentationCommandInput, PresentationCommandIntent, PresentationCommandKind,
  PresentationCommandMethods, PresentationCommandOpenOptions, PresentationCommandOpenResult,
  PresentationCommandOutcome, PresentationCommandPayloads, PresentationCommandReadResult,
  PresentationCommandRefusalReason, PresentationCommandSaveResult, PresentationCommandSelection,
  PresentationCommandSelected, PresentationCommandObjectSelection, PresentationCommandObjectTarget,
  PresentationCommandResizeHandle, PresentationCommandSelectionReference, PresentationCommandTextInput,
  PresentationCommandThumbnailRequest, PresentationCommandThumbnailResult, PresentationCommandToolbarContext,
} from './session/commandProtocol';

/** @internal */
export { presentationCollaborationPipes } from './session/commandCollaboration';
