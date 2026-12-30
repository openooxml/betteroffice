/**
 * `@betteroffice/xlsx-react` — the React chrome for the xlsx editor. Framework
 * glue only; all compute lives in `@betteroffice/xlsx`.
 */

export { XlsxEditor, XlsxSaveRefusedError } from './XlsxEditor';
export type {
  XlsxEditorProps,
  XlsxDocumentChange,
  XlsxInThreadEditorProps,
  XlsxLegacyEditorProps,
  XlsxEditorApi,
  XlsxPointPosition,
  XlsxEditorCollaborationOptions,
  XlsxPosition,
  XlsxStructuralOp,
  XlsxWorkerViewerApi,
  XlsxWorkerViewerProps,
} from './XlsxEditor.types';
/** @experimental */
export type { XlsxAsyncEditorProps, XlsxWorkerEditorProps } from './XlsxEditor.types';
export type { FontFaceRequest } from '../../../shared/fontFaceRequest';
export type { AutosaveInfo, AutosavePolicy, AutosaveState } from '../../../shared/autosave/autosave';
/** @experimental */
export { XlsxAsyncApiSyncAccessError } from './worker/workerEditorErrors';
export type { XlsxAsyncEditorApi, XlsxProposalRequest, XlsxProposalResult } from './worker/createAsyncEditorApi';
/** @experimental */
export type { XlsxWorkerEditorApi } from './worker/createWorkerEditorApi';
/** @experimental */
export { XlsxPeerNotReadyError, XlsxWorkerEditorCollaborationError } from './worker/workerEditorErrors';
/** @experimental */
export { XlsxWorkerSessionFailedError } from './worker/workerEditorErrors';
export { XlsxWorkerEditorChunkLoadError } from './worker/XlsxWorkerEditor';
export { EditorToolbar } from './components/EditorToolbar';
export {
  Toolbar,
  XlsxToolbar,
  type ToolbarProps,
  type ToolbarMode,
  type SelectionFormatting,
  type SelectionShape,
  type FormattingAction,
  type NumberFormat,
  type BorderPreset,
  type BorderStyle,
  type HorizontalAlignment,
  type VerticalAlignment,
  type TextWrapping,
  type MergeAction,
} from './components/Toolbar';
export {
  EditorToolbarContext,
  useEditorToolbar,
  type EditorToolbarProps,
} from './components/EditorToolbarContext';
export {
  ToolbarButton,
  ToolbarDropdown,
  ToolbarGroup,
  ToolbarMenuItem,
  ToolbarMenuSeparator,
  ToolbarSeparator,
  type ToolbarButtonProps,
  type ToolbarDropdownProps,
  type ToolbarMenuItemProps,
} from './components/ui/ToolbarPrimitives';
export { LocaleProvider, useTranslation, type LocaleProviderProps } from './i18n';

export {
  XlsxCommandAdmissionError,
  type XlsxCommandAdmissionCode,
} from './commands/createXlsxCommandStore';
export {
  XlsxCommandProvider,
  type XlsxCommandProviderProps,
} from './commands/XlsxCommandProvider';
// Keyboard shortcuts a host can remap or disable
export type {
  XlsxShortcutId,
  XlsxShortcuts,
} from './commands/shortcuts';
export type { ShortcutChord } from '../../../shared/keyboard/chords';
export type { ResolvedShortcuts, ShortcutBinding, ShortcutIssue } from '../../../shared/keyboard/resolve';
export {
  useXlsxCommands,
  useXlsxCommandState,
  useXlsxCommand,
  type XlsxBoundCommand,
  type XlsxBoundPluginCommand,
} from './commands/hooks';
export type {
  CommandReason,
  CommandState,
  JsonValue,
  XlsxCommandArgs,
  XlsxCommandDescriptor,
  XlsxCommandDisabledCode,
  XlsxCommandFailureCode,
  XlsxCommandId,
  XlsxCommandOption,
  XlsxCommandResult,
  XlsxCommandShortcut,
  XlsxCommandState,
  XlsxCommandStatus,
  XlsxCommandStore,
  XlsxCommandValues,
  XlsxNumberFormatValue,
  XlsxPluginCommandDescriptor,
  XlsxPluginCommandId,
  XlsxPluginCommandResult,
  XlsxPluginCommandState,
  XlsxSelectCommandId,
} from './commands/types';
export {
  ToolbarCommand,
  ToolbarCommandButton,
  ToolbarCommandSelect,
  type ToolbarCommandArgs,
  type ToolbarCommandButtonProps,
  type ToolbarCommandProps,
  type ToolbarCommandSelectProps,
} from './components/toolbar/ToolbarCommand';
export { ToolbarOverflow, type ToolbarOverflowProps } from './components/toolbar/ToolbarOverflow';
export type { FormulaBarProps } from './components/toolbar/FormulaBar';

export { defineXlsxPlugin } from './plugins/defineXlsxPlugin';
export { XlsxPluginToolbar } from './plugins/XlsxPluginToolbar';
export type {
  MaybePromise,
  PluginCleanupReason,
  PluginGrant,
  PluginLoadReason,
  XlsxEditorPluginProps,
  XlsxPlugin,
  XlsxPluginCellCommit,
  XlsxPluginCellPosition,
  XlsxPluginCellRef,
  XlsxPluginCommitDecision,
  XlsxPluginCommand,
  XlsxPluginCommandClient,
  XlsxPluginContext,
  XlsxPluginDefinition,
  XlsxPluginEditClient,
  XlsxPluginEditGateContext,
  XlsxPluginError,
  XlsxPluginErrorPhase,
  XlsxPluginEvent,
  XlsxPluginFocusChangeEvent,
  XlsxPluginLocaleChangeEvent,
  XlsxPluginSelectionSettleEvent,
  XlsxPluginFailureCode,
  XlsxPluginGeometry,
  XlsxGeometryTarget,
  XlsxAnchorGeometryResult,
  XlsxPluginGrant,
  XlsxPluginLayout,
  XlsxPluginNavigation,
  XlsxPluginNavigationFailureCode,
  XlsxPluginNavigationOptions,
  XlsxPluginNavigationResult,
  XlsxPluginPanel,
  XlsxPluginReadClient,
  XlsxPluginRect,
  XlsxPluginRefusal,
  XlsxPluginRowDecoration,
  XlsxPluginRowDecorations,
  XlsxPluginSelection,
  XlsxPluginSnapshot,
} from './plugins/types';

export type {
  XlsxHeaderFooterText,
  XlsxHeaderFooterPair,
  XlsxSheetHeaderFooter,
  XlsxSheetVisibility,
} from '@betteroffice/xlsx';
