/**
 * @betteroffice/docx-react
 *
 * Curated root entry for the documented React editor API.
 *
 * @packageDocumentation
 * @public
 */

import { version as packageVersion } from '../package.json';

export const VERSION: string = packageVersion;

export { preloadDocxEngine } from '@betteroffice/docx/yrs';
export type {
  DocxParagraphAnchor,
  DocxParagraphAnchorResult,
  DocxParagraphIdentitySnapshot,
} from '@betteroffice/docx/yrs';

// Main editor contract
export {
  DocxEditor,
  type DocxEditorProps,
  type DocxEditorBaseProps,
  type DocxAsyncEditorProps,
  type DocxLegacyEditorProps,
  type DocxInThreadEditorProps,
  type DocxErrorInfo,
  type DocxEditorRef,
  type DocxParagraphMatch,
  type DocxRevision,
  type DocxReviewComment,
  type DocxSelectionInfo,
  type DocxCommentInsertion,
  type DocxDocumentChange,
  type DocxEditorCollaborationOptions,
  type EditorMode,
} from './components/DocxEditor';
export { DocxAsyncOnlyError, DocxReplicaNotReadyError } from './components/DocxEditor/hooks/useDocxEditorRefApi';
export { DocxWorkerError, type DocxWorkerErrorStage } from './components/DocxEditor/internals/docxWorkerError';
export { DocxWorkerEditorChunkLoadError } from './components/DocxEditor/peerless/PeerlessDocxEditorLoader';
export { DocxEditorNotReadyError, PeerlessSyncApiError as DocxSyncApiError } from './components/DocxEditor/peerless/contracts';
export type {
  TrackedChangeAuthorKind,
  TrackedChangeAuthorAppearance,
  TrackedChangeAuthor,
  TrackedChangeCardRenderProps,
  TrackedChangesOptions,
} from './components/sidebar/trackedChanges';

// Keyboard shortcuts a host can remap or disable
export type {
  DocxShortcutId,
  DocxShortcuts,
  DocxShortcutVariantId,
} from './commands/shortcuts';
export type { ShortcutChord } from '../../../shared/keyboard/chords';
export type { AutosaveInfo, AutosavePolicy, AutosaveState } from '../../../shared/autosave/autosave';
export type { ResolvedShortcuts, ShortcutBinding, ShortcutIssue } from '../../../shared/keyboard/resolve';

// Commands: one authority for built-in and host chrome
export { DocxCommandProvider, type DocxCommandProviderProps } from './commands/DocxCommandProvider';
export { DocxCommandAdmissionError, type DocxCommandAdmissionCode } from './commands/createDocxCommandStore';
export {
  useDocxCommands,
  useDocxCommandState,
  useDocxCommand,
  type DocxBoundCommand,
  type DocxBoundPluginCommand,
} from './commands/hooks';
export type {
  CommandReason,
  CommandState,
  JsonValue,
  DocxCommandArgs,
  DocxCommandDescriptor,
  DocxCommandDisabledCode,
  DocxCommandFailureCode,
  DocxCommandId,
  DocxCommandOption,
  DocxCommandOptionPreview,
  DocxCommandResult,
  DocxCommandShortcut,
  DocxCommandState,
  DocxCommandStatus,
  DocxCommandStore,
  DocxCommandValues,
  DocxImageTransform,
  DocxSelectCommandId,
  DocxTableAction,
  DocxTableFloating,
  DocxTableValue,
  DocxTextColor,
} from './commands/types';

// Composable chrome
export {
  EditorToolbar,
  type EditorToolbarProps,
  type TitleBarProps,
  type LogoProps,
  type DocumentNameProps,
  type TitleBarRightProps,
  type ToolbarProps,
  type ToolbarReviewControlsProps,
  type InsertMenuProps,
} from './components/EditorToolbar';
export {
  ToolbarButton,
  ToolbarGroup,
  ToolbarSeparator,
  type ToolbarButtonProps,
  type ToolbarGroupProps,
} from './components/toolbar/ToolbarPrimitives';
export { ToolbarOverflow, type ToolbarOverflowProps } from './components/toolbar/ToolbarOverflow';
export {
  ToolbarCommand,
  ToolbarCommandButton,
  ToolbarCommandSelect,
  type ToolbarCommandArgs,
  type ToolbarCommandButtonProps,
  type ToolbarCommandProps,
  type ToolbarCommandSelectProps,
} from './components/toolbar/ToolbarCommand';

// Plugins: host-owned extensions with granted access to the editor
export { defineDocxPlugin } from './plugins/defineDocxPlugin';
export { DocxPluginToolbar } from './plugins/DocxPluginToolbar';
export {
  createDocxSelectionPlacement,
  useDocxSelectionPlacement,
  type DocxSelectionPlacement,
  type DocxSelectionPlacementRequest,
  type DocxSelectionPlacer,
} from './plugins/selectionPlacement';
export {
  placeFloating,
  type FloatingPlacement,
  type FloatingPlacementInput,
  type FloatingPlacementOptions,
  type FloatingRect,
  type FloatingSide,
  type FloatingSize,
} from '../../../shared/plugin-host/floatingPlacement';
export type {
  DocxEditorPluginProps,
  DocxAnchorGeometryResult,
  DocxAnchorRect,
  DocxGeometryTarget,
  DocxPlugin,
  DocxPluginCommand,
  DocxPluginCommandClient,
  DocxPluginContext,
  DocxPluginDefinition,
  DocxPluginEditClient,
  DocxPluginError,
  DocxPluginErrorPhase,
  DocxPluginEvent,
  DocxPluginFocusChangeEvent,
  DocxPluginLocaleChangeEvent,
  DocxPluginSelectionSettleEvent,
  DocxPluginFailureCode,
  DocxPluginGeometry,
  DocxPluginGrant,
  DocxPluginLayout,
  DocxPluginNavigation,
  DocxPluginNavigationFailureCode,
  DocxPluginPageRect,
  DocxPluginPanel,
  DocxPluginPointPosition,
  DocxPluginReadClient,
  DocxPluginRect,
  DocxPluginRefusal,
  DocxPluginSelection,
  DocxPluginSidebarItem,
  DocxPluginSnapshot,
  DocxPluginViewportChangeEvent,
  DocxReservation,
  DocxReservationAnchor,
  DocxReservationParagraph,
  DocxReservationSet,
  MaybePromise,
  PluginCleanupReason,
  PluginGrant,
  PluginLoadReason,
} from './plugins/types';
export type {
  DocxPluginCommandDescriptor,
  DocxPluginCommandId,
  DocxPluginCommandResult,
  DocxPluginCommandState,
} from './commands/types';
export type { DocxPointPosition, SelectionState } from './components/DocxEditor/types';
export type {
  DocxSearchOptions,
  DocxSearchState,
} from './components/DocxEditor/hooks/useHostSearch';
export type {
  DocxMemoryBudget,
  DocxMemoryPressure,
  DocxMemoryPressureLevel,
  DocxMemoryStats,
} from './components/DocxEditor/memoryStats';
export type {
  RenderedDomContext,
  PositionCoordinates,
  PointPosition,
} from '@betteroffice/docx/plugin-api';

export type { BundledFontProvider } from '@betteroffice/docx/layout';
export {
  configureDefaultFonts,
  type BundledFontModule,
  type DefaultFontOptions,
} from '@betteroffice/docx/layout';

// i18n contract — runtime only. Locale string types (LocaleStrings,
// Translations, PartialLocaleStrings, TranslationKey) live in
// `@betteroffice/docx-i18n`; import them from there.
export { LocaleProvider, useTranslation, type LocaleProviderProps } from './i18n';

// Host-proposal types — re-exported so hosts don't need to import
// `@betteroffice/docx/yrs` directly for `proposeChanges`/`setProposalStates`/`withdrawProposals`/
// `getProposals`.
export type {
  DocxOccurrence,
  DocxProposalFailure,
  DocxProposalInput,
  DocxProposalRecord,
  DocxProposalRequest,
  DocxProposalResult,
  DocxProposalSnapshot,
  DocxProposalState,
  DocxProposalStateRequest,
  DocxProposalWithdrawRequest,
} from '@betteroffice/docx/yrs';

export type { DocxParagraphText, DocxParagraphList } from '@betteroffice/docx/yrs';
