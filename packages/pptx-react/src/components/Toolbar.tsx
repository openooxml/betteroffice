import { Fragment, useContext } from 'react';
import type { CSSProperties, ReactNode } from 'react';
import type { TranslationKey } from '@betteroffice/pptx-i18n';
import { PptxCommandContext } from '../commands/PptxCommandProvider';
import { useTranslation } from '../i18n';
import { PptxPluginToolbar } from '../plugins/PptxPluginToolbar';
import type { PptxCommandId } from '../commands/types';
import { EditorToolbarContext, HiddenToolbarCommandsContext, ToolbarModeContext } from './EditorToolbarContext';
import { useLegacyToolbarStore } from './toolbar/legacyCommands';
import { ShapeToolMenu, ToolbarCommand, ToolbarCommandButton, type ToolbarCommandProps } from './toolbar/ToolbarCommand';
import { LegacyToolbarContent, ToolbarRail } from './toolbar/ToolbarOverflow';
import type {
  FormattingAction,
  PptxEditorTool,
  PptxZoom,
  SelectionFormatting,
  ShapeFormatting,
  ShapeFormattingAction,
  SlideLayoutOption,
} from './toolbarTypes';
import { ToolbarGroup, ToolbarSeparator } from './ui/ToolbarPrimitives';

export {
  SHAPE_PRESETS,
  type FormattingAction,
  type PptxEditorTool,
  type PptxShapePreset,
  type PptxZoom,
  type SelectionFormatting,
  type ShapeFormatting,
  type ShapeFormattingAction,
  type ShapeZOrder,
  type SlideLayoutOption,
} from './toolbarTypes';

/**
 * Props of the legacy toolbar, which shows the state it is given and reports
 * actions through callbacks. Prefer `mode="commands"`, which binds controls to
 * the editor's command store.
 */
export interface ToolbarProps {
  /** `legacy` (the default outside a command-mode `EditorToolbar`) binds controls to these props. */
  mode?: 'legacy';
  currentFormatting?: SelectionFormatting;
  textSelectionActive?: boolean;
  onFormat?: (action: FormattingAction) => void;
  currentShapeFormatting?: ShapeFormatting;
  shapeSelectionActive?: boolean;
  /** Enables the arrange (z-order) menu for any selected object. */
  shapeArrangeActive?: boolean;
  onShapeFormat?: (action: ShapeFormattingAction) => void;
  onInsertSlide?: (layoutPartPath?: string | null) => void;
  onInsertImage?: () => void;
  slideLayouts?: readonly SlideLayoutOption[];
  currentLayoutPartPath?: string | null;
  onSave?: () => void;
  onExportPng?: () => void;
  onUndo?: () => void;
  onRedo?: () => void;
  canUndo?: boolean;
  canRedo?: boolean;
  zoom?: PptxZoom;
  onZoomChange?: (zoom: PptxZoom) => void;
  activeTool?: PptxEditorTool;
  onToolChange?: (tool: PptxEditorTool) => void;
  fontFamilies?: readonly string[];
  fontSizes?: readonly number[];
  disabled?: boolean;
  className?: string;
  style?: CSSProperties;
  /** Host controls appended after the default ones. */
  children?: ReactNode;
}

type LegacyStateKey = Exclude<keyof ToolbarProps, 'mode' | 'className' | 'style' | 'children'>;

/**
 * Props of a toolbar bound to the nearest editor's commands.
 * @experimental
 */
export type CommandToolbarProps = {
  /** Binds every control to the command store of the nearest editor or `PptxCommandProvider`. */
  mode: 'commands';
  /** The complete arrangement; omit to render the default controls. */
  children?: ReactNode;
  className?: string;
  style?: CSSProperties;
} & { [K in LegacyStateKey]?: never };

const LEGACY_STATE_KEYS: readonly LegacyStateKey[] = [
  'currentFormatting',
  'textSelectionActive',
  'onFormat',
  'currentShapeFormatting',
  'shapeSelectionActive',
  'shapeArrangeActive',
  'onShapeFormat',
  'onInsertSlide',
  'onInsertImage',
  'slideLayouts',
  'currentLayoutPartPath',
  'onSave',
  'onExportPng',
  'onUndo',
  'onRedo',
  'canUndo',
  'canRedo',
  'zoom',
  'onZoomChange',
  'activeTool',
  'onToolChange',
  'fontFamilies',
  'fontSizes',
  'disabled',
];

/** Throws when command-mode chrome is also given legacy state or callbacks. */
export function rejectLegacyState(props: object, component: string): void {
  const conflicting = LEGACY_STATE_KEYS.filter(
    (key) => (props as Record<string, unknown>)[key] !== undefined
  );
  if (conflicting.length > 0) {
    throw new Error(
      `${component} in command mode reads state from the editor's commands; remove ${conflicting.join(
        ', '
      )} or use mode="legacy".`
    );
  }
}

type DefaultCommandId = {
  [K in PptxCommandId]: {} extends Omit<ToolbarCommandProps<K>, 'id'> ? K : never;
}[PptxCommandId];
type DefaultControl = DefaultCommandId | readonly [PptxCommandId, ReactNode];
type DefaultGroup = readonly [
  id: Extract<TranslationKey, `toolbar.groups.${string}`>,
  ...controls: DefaultControl[],
];
type DefaultSection = readonly [DefaultGroup, ...DefaultGroup[]];

/** The default arrangement of built-in controls, less any the editor hides. */
function DefaultToolbarItems() {
  const { t } = useTranslation();
  const hidden = useContext(HiddenToolbarCommandsContext);
  const sections: readonly DefaultSection[] = [
    [['toolbar.groups.history', 'undo', 'redo']],
    [
      ['toolbar.groups.file', 'save', 'exportPng'],
      ['toolbar.groups.slides', 'insertSlide'],
    ],
    [['toolbar.groups.zoom', 'zoom']],
    [['toolbar.groups.tools',
      ['tool', <ToolbarCommandButton key="select" id="tool" args={{ value: 'select' }} />],
      ['tool', <ToolbarCommandButton key="textBox" id="tool" args={{ value: 'textBox' }} />],
      'insertImage',
      ['tool', <ShapeToolMenu key="shape" />],
    ]],
    [['toolbar.groups.font',
      'fontFamily',
      ['fontSizeStep', <ToolbarCommandButton key="decrease" id="fontSizeStep" args={{ direction: 'decrease' }} />],
      'fontSize',
      ['fontSizeStep', <ToolbarCommandButton key="increase" id="fontSizeStep" args={{ direction: 'increase' }} />],
    ]],
    [['toolbar.groups.text', 'bold', 'italic', 'underline', 'strikethrough', 'textColor']],
    [['toolbar.groups.alignment', 'alignment']],
    [['toolbar.groups.shape', 'shapeFill', 'shapeStrokeColor', 'shapeStrokeWidth', 'shapeAdjustment', 'zOrder']],
  ];
  const visible = sections.flatMap((section) => {
    const groups = section.flatMap(([id, ...controls]) => {
      const items = controls.flatMap<ReactNode>((control) => {
        const command = typeof control === 'string' ? control : control[0];
        if (hidden.has(command)) return [];
        return [typeof control === 'string' ? <ToolbarCommand key={control} id={control} /> : control[1]];
      });
      return items.length ? [<ToolbarGroup key={id} label={t(id)}>{items}</ToolbarGroup>] : [];
    });
    return groups.length ? [{ id: section[0][0], groups }] : [];
  });
  return (
    <>
      {visible.map(({ id: sectionId, groups }, index) => (
        <Fragment key={sectionId}>
          {index > 0 && <ToolbarSeparator />}
          {groups}
        </Fragment>
      ))}
      <PptxPluginToolbar />
    </>
  );
}

function stripUndefined<T extends object>(value: T): Partial<T> {
  const result: Partial<T> = {};
  for (const key of Object.keys(value) as Array<keyof T>) {
    if (value[key] !== undefined) result[key] = value[key];
  }
  return result;
}

function LegacyToolbar(explicitProps: ToolbarProps) {
  const context = useContext(EditorToolbarContext);
  const props = context ? { ...context, ...stripUndefined(explicitProps) } : explicitProps;
  const store = useLegacyToolbarStore(props);
  return (
    <PptxCommandContext.Provider value={store}>
      <ToolbarRail className={props.className} style={props.style} testId="pptx-formatting-toolbar">
        <DefaultToolbarItems />
        {props.children ? <LegacyToolbarContent>{props.children}</LegacyToolbarContent> : null}
      </ToolbarRail>
    </PptxCommandContext.Provider>
  );
}

function CommandToolbar(props: CommandToolbarProps) {
  rejectLegacyState(props, 'Toolbar');
  return (
    <ToolbarRail className={props.className} style={props.style} testId="pptx-formatting-toolbar">
      {props.children ?? <DefaultToolbarItems />}
    </ToolbarRail>
  );
}

/**
 * The formatting rail, with overflow into an accessible "More" menu. In
 * command mode (explicit, or inherited from `EditorToolbar mode="commands"`)
 * children replace the default controls; in legacy mode they follow them.
 */
export function Toolbar(props: ToolbarProps | CommandToolbarProps) {
  const inherited = useContext(ToolbarModeContext);
  const mode = props.mode ?? inherited ?? 'legacy';
  return mode === 'commands' ? (
    <CommandToolbar {...(props as CommandToolbarProps)} mode="commands" />
  ) : (
    <LegacyToolbar {...(props as ToolbarProps)} />
  );
}

export { Toolbar as PptxToolbar };
