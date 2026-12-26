export type { BundledFontFace } from '@betteroffice/fonts';
export type { PptxBundledFont } from './bundledFonts';
export type { FontFaceRequest } from '@betteroffice/shared/fontFaceRequest';
export type { AutosaveInfo, AutosavePolicy, AutosaveState } from '@betteroffice/shared/autosave/autosave';
export { PptxEditor, PptxWorkerEditorChunkLoadError } from './PptxEditor';
export type { PptxAsyncEditorApi, PptxAsyncEditorAccess } from './worker/createPeerlessEditorApi';
export type { PptxWorkerEditorApi } from './worker/createWorkerEditorApi';
export type { PptxWorkerEditorProps } from './worker/PptxWorkerEditor';
export type {
  PptxEditorApi,
  PptxAsyncEditorProps,
  PptxDocumentChange,
  PptxAsyncCollaborationOptions,
  PptxEditorCollaborationOptions,
  PptxEditorProps,
  PptxLegacyEditorProps,
  PptxWorkerViewerApi,
  PptxWorkerViewerProps,
  PptxLink,
  PptxPointPosition,
  PptxTextSelection,
  PptxTextSelectionTarget,
} from './PptxEditor';
export {
  EditorToolbar,
  type EditorToolbarCommandProps,
} from './components/EditorToolbar';
export {
  Toolbar,
  PptxToolbar,
  SHAPE_PRESETS,
  type CommandToolbarProps,
  type ToolbarProps,
  type SelectionFormatting,
  type FormattingAction,
  type ShapeFormatting,
  type ShapeFormattingAction,
  type SlideLayoutOption,
  type PptxEditorTool,
  type PptxShapePreset,
  type PptxZoom,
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

export { PptxCommandProvider, type PptxCommandProviderProps } from './commands/PptxCommandProvider';
export { PptxCommandAdmissionError, type PptxCommandAdmissionCode } from './commands/createPptxCommandStore';
export { PptxCommandRefusedError } from './commands/PptxCommandRefusedError';
// Keyboard shortcuts a host can remap or disable
export type {
  PptxShortcutId,
  PptxShortcuts,
} from './commands/shortcuts';
export type { ShortcutChord } from '@betteroffice/shared/keyboard/chords';
export type { ResolvedShortcuts, ShortcutBinding, ShortcutIssue } from '@betteroffice/shared/keyboard/resolve';
export {
  usePptxCommands,
  usePptxCommandState,
  usePptxCommand,
  type PptxBoundCommand,
  type PptxBoundPluginCommand,
} from './commands/hooks';
export type {
  CommandReason,
  CommandState,
  JsonValue,
  PptxCommandArgs,
  PptxCommandDescriptor,
  PptxCommandDisabledCode,
  PptxCommandFailureCode,
  PptxCommandId,
  PptxCommandOption,
  PptxCommandResult,
  PptxCommandShortcut,
  PptxCommandState,
  PptxCommandStatus,
  PptxCommandStore,
  PptxCommandValues,
  PptxPluginCommandDescriptor,
  PptxPluginCommandId,
  PptxPluginCommandResult,
  PptxPluginCommandState,
  PptxSelectCommandId,
  PptxZOrderMove,
} from './commands/types';
export {
  ToolbarCommand,
  ToolbarCommandButton,
  ToolbarCommandSelect,
  type ToolbarCommandArgs,
  type ToolbarCommandButtonProps,
  type ToolbarCommandProps,
  type ToolbarCommandSelectProps,
  type PptxControlCommandId,
} from './components/toolbar/ToolbarCommand';
export { ToolbarOverflow, type ToolbarOverflowProps } from './components/toolbar/ToolbarOverflow';

export { definePptxPlugin } from './plugins/definePptxPlugin';
export { PptxPluginToolbar } from './plugins/PptxPluginToolbar';
export type {
  MaybePromise,
  PluginCleanupReason,
  PluginGrant,
  PluginLoadReason,
  PptxAnchorGeometryResult,
  PptxEditorPluginProps,
  PptxGeometryTarget,
  PptxPlugin,
  PptxPluginCommand,
  PptxPluginCommandClient,
  PptxPluginContext,
  PptxPluginDefinition,
  PptxPluginEditClient,
  PptxPluginError,
  PptxPluginErrorPhase,
  PptxPluginEvent,
  PptxPluginFocusChangeEvent,
  PptxPluginLocaleChangeEvent,
  PptxPluginFailureCode,
  PptxPluginGeometry,
  PptxPluginGrant,
  PptxPluginLayout,
  PptxPluginNavigation,
  PptxPluginNavigationFailureCode,
  PptxPluginNavigationOptions,
  PptxPluginNavigationResult,
  PptxPluginPanel,
  PptxPluginPointPosition,
  PptxPluginReadClient,
  PptxPluginRect,
  PptxPluginRefusal,
  PptxPluginSelection,
  PptxPluginSnapshot,
  PptxPluginViewportChangeEvent,
} from './plugins/types';

export type { PptxExportList, SlideLayoutSnapshot, HeaderFooterSettings, SlideHeaderFooterText, SlideDateText, SlideHeaderFooter } from '@betteroffice/pptx';
