import type { TranslationKey } from '@betteroffice/docx-i18n';
import type { ImageLayoutTarget } from '@betteroffice/docx/docx';
import type { ParagraphAlignment } from '@betteroffice/docx/types/document';
import type { DocxEditRefusal, DocxShapeChange, ShapeDraft } from '@betteroffice/docx/yrs';
import type {
  CommandReason,
  CommandState,
} from '../../../../shared/host-contracts/commands';
import type { PluginCommandResult } from '../../../../shared/host-contracts/plugins';
import type { EditorMode } from '../components/DocxEditor/internals/editing-modes';

export type {
  CommandReason,
  CommandState,
  JsonValue,
} from '../../../../shared/host-contracts/commands';

/**
 * Table operations available from the table toolbar and menus.
 * @experimental
 */
export type DocxTableAction =
  | 'addRowAbove'
  | 'addRowBelow'
  | 'addColumnLeft'
  | 'addColumnRight'
  | 'deleteRow'
  | 'deleteColumn'
  | 'mergeCells'
  | 'splitCell'
  | 'deleteTable'
  | 'selectTable'
  | 'selectRow'
  | 'selectColumn'
  | 'borderAll'
  | 'borderOutside'
  | 'borderInside'
  | 'borderNone'
  | 'borderTop'
  | 'borderBottom'
  | 'borderLeft'
  | 'borderRight'
  /** Draws or removes the line from the top left to the bottom right corner. */
  | 'borderDiagonalDown'
  /** Draws or removes the line from the bottom left to the top right corner. */
  | 'borderDiagonalUp'
  | { type: 'cellFillColor'; color: string | null }
  | { type: 'borderColor'; color: string }
  | { type: 'borderWidth'; size: number }
  | {
      type: 'cellBorder';
      side: 'top' | 'bottom' | 'left' | 'right' | 'all';
      style: string;
      size: number;
      color: string;
    }
  | { type: 'cellVerticalAlign'; align: 'top' | 'center' | 'bottom' }
  | {
      type: 'cellMargins';
      /** In twips; a side left out keeps its margin. */
      margins: { top?: number; bottom?: number; left?: number; right?: number };
    }
  | { type: 'cellTextDirection'; direction: 'btLr' | 'tbRl' | null }
  | { type: 'toggleNoWrap' }
  | { type: 'rowHeight'; height: number | null; rule?: 'auto' | 'atLeast' | 'exact' }
  | { type: 'rowCantSplit'; cantSplit: boolean }
  | { type: 'distributeRows' }
  | { type: 'toggleHeaderRow' }
  /** Width in twips of the selected columns. */
  | { type: 'columnWidth'; width: number }
  | { type: 'distributeColumns' }
  | { type: 'autoFitContents' }
  | {
      type: 'tableProperties';
      props: {
        width?: number | null;
        widthType?: string | null;
        justification?: 'left' | 'center' | 'right' | null;
        /** Whole twips from the left margin; negative to the left of it. */
        indent?: number | null;
        /** The whole position of a table that text wraps around; `null` puts the table back in line. */
        floating?: DocxTableFloating | null;
        /** Title and description for screen readers. */
        caption?: string | null;
        description?: string | null;
      };
    }
  | { type: 'openTableProperties' }
  /** Orders rows by one to three zero-based columns; without `type` the values decide it. `header` keeps the first of the rows in place. */
  | {
      type: 'sortTable';
      keys: { column: number; direction: 'ascending' | 'descending'; type?: 'text' | 'number' | 'date' }[];
      header: boolean;
      rows: 'all' | 'selected';
    }
  | { type: 'openTableSort' }
  | { type: 'applyTableStyle'; styleId: string };

/**
 * A direct text color: RGB hex, or a theme color optionally lightened
 * (`themeTint`) or darkened (`themeShade`) by a hex byte; `'auto'` clears it
 * to Word's automatic color.
 * @experimental
 */
export type DocxTextColor =
  | { rgb: string }
  | { themeColor: string; themeTint?: string; themeShade?: string }
  | 'auto';

/**
 * Image rotation and mirroring.
 * @experimental
 */
export type DocxImageTransform = 'rotateCW' | 'rotateCCW' | 'flipH' | 'flipV';

/**
 * Position of a table that text wraps around, in whole twips, as `w:tblpPr` names it. Each axis
 * has an offset from its anchor or a named place (`tblpXSpec`, `tblpYSpec`).
 * @experimental
 */
export type DocxTableFloating = {
  /** `text` when left out. */
  horzAnchor?: 'text' | 'margin' | 'page';
  /** `margin` when left out. */
  vertAnchor?: 'text' | 'margin' | 'page';
  tblpX?: number;
  tblpXSpec?: 'left' | 'center' | 'right' | 'inside' | 'outside';
  tblpY?: number;
  tblpYSpec?: 'inline' | 'top' | 'center' | 'bottom' | 'inside' | 'outside';
  topFromText?: number;
  rightFromText?: number;
  bottomFromText?: number;
  leftFromText?: number;
};

/**
 * Formatting of the table cell at the selection.
 * @experimental
 */
export type DocxTableValue = {
  /** RGB hex without `#`. */
  borderColor: string | null;
  /** RGB hex without `#`. */
  fillColor: string | null;
  justification: string | null;
  /** Distance in twips of the table from the left margin; negative to the left of it. */
  tableIndent?: number;
  /** Position of the table when text wraps around it; `null` when it does not. */
  tableFloating?: DocxTableFloating | null;
  /** Title and description of the table for screen readers. */
  tableCaption?: string;
  tableDescription?: string;
  /** Zero-based column of the cell at the selection. */
  columnIndex?: number;
  columnCount?: number;
  selectedRowCount?: number;
  /** Whether the table formats its first row as a header. */
  headerRow?: boolean;
  /** Height in twips of the selected rows; `auto` follows their content. Left out when it differs among them. */
  rowHeight?: 'auto' | { atLeast: number } | { exact: number };
  /** Whether the selected rows stay on one page. Left out when it differs among them. */
  rowCantSplit?: boolean;
  /** Width in twips of the selected columns. Left out when it differs among them. */
  columnWidth?: number;
  /** Margins in twips of the cell at the selection; a side left out follows the table style. */
  cellMargins?: { top?: number; right?: number; bottom?: number; left?: number };
  /** Whether the text of the cell at the selection stays on one line. */
  cellNoWrap?: boolean;
  /** Set only when the cell at the selection has its own vertical alignment. */
  cellVerticalAlign?: 'top' | 'center' | 'bottom';
  /** The diagonals the cell holding the caret draws, when the editor can change them. */
  cellDiagonals?: { down: boolean; up: boolean };
  /** How the text of the cell runs, as the file names it. Left out when it runs as usual. */
  cellTextDirection?: string;
};

/**
 * Arguments of every DOCX editor command, keyed by command id.
 * @experimental
 */
export interface DocxCommandArgs {
  undo: null;
  redo: null;
  bold: null;
  italic: null;
  underline: null;
  strikethrough: null;
  superscript: null;
  subscript: null;
  clearFormatting: null;
  paragraphStyle: { styleId: string };
  fontFamily: { family: string };
  /** Size in points. */
  fontSize: { points: number };
  textColor: { color: DocxTextColor };
  /** A Word highlight name or RGB hex; `'none'` removes the highlight. */
  highlightColor: { color: string };
  alignment: { value: ParagraphAlignment };
  /** Auto line spacing in twips; 240 is single spacing. */
  lineSpacing: { value: number };
  /** Paragraph spacing in twips. */
  paragraphSpacing: { before?: number; after?: number };
  paragraphSpacingDialog: null;
  bulletList: null;
  numberedList: null;
  indent: null;
  outdent: null;
  setLtr: null;
  setRtl: null;
  insertLink: null;
  insertImage: null;
  /** Puts a shape in place of the selection, in the text or floating. */
  insertShape: ShapeDraft;
  /** Changes the selected shape, or the one with a drawing `id`; what is left out stays. */
  setShape: DocxShapeChange & { id?: string };
  /**
   * Puts an equation in place of the selection: inline from `m:oMath`, as a display equation from `m:oMathPara`.
   * Word shows a display equation on a line of its own when its paragraph holds nothing else, the editor in the line.
   * Only valid Office Math is accepted.
   */
  insertEquation: { omml: string };
  insertTable: { rows: number; columns: number };
  insertPageBreak: null;
  /** Adds an empty footnote after the selection and puts the caret in it. */
  insertFootnote: null;
  /** Removes the footnote the caret is in, or whose number the caret touches. */
  deleteFootnote: null;
  insertSectionBreakNextPage: null;
  insertSectionBreakContinuous: null;
  insertTOC: null;
  imageWrap: { wrap: ImageLayoutTarget };
  imageTransform: { action: DocxImageTransform };
  imageProperties: null;
  tableAction: DocxTableAction;
  pageSetup: null;
  watermark: null;
  editingMode: { mode: EditorMode };
  /** `null` resolves the tracked change at the selection. */
  reviewAccept: { revisionId: string } | null;
  /** `null` resolves the tracked change at the selection. */
  reviewReject: { revisionId: string } | null;
  reviewPrevious: null;
  reviewNext: null;
  commentsSidebar: null;
  tableGridlines: null;
  open: null;
  save: null;
  print: null;
  find: null;
  replace: null;
  reportIssue: null;
  /** 1 is 100%. */
  zoom: { scale: number };
  cut: null;
  copy: null;
  paste: null;
  pasteAsPlainText: null;
  selectAll: null;
}

/** @experimental */
export type DocxCommandId = keyof DocxCommandArgs;

/**
 * Commands presented as a choice between options.
 * @experimental
 */
export type DocxSelectCommandId =
  | 'paragraphStyle'
  | 'fontFamily'
  | 'fontSize'
  | 'alignment'
  | 'lineSpacing'
  | 'imageWrap'
  | 'editingMode'
  | 'zoom';

/**
 * Current values reported in {@link DocxCommandState.value}, keyed by command id.
 * @experimental
 */
export interface DocxCommandValues {
  undo: null;
  redo: null;
  bold: null;
  italic: null;
  underline: null;
  strikethrough: null;
  superscript: null;
  subscript: null;
  clearFormatting: null;
  paragraphStyle: string;
  fontFamily: string | null;
  /** Points; `null` when mixed or unknown. */
  fontSize: number | null;
  /** RGB hex without `#`, or a theme color name. */
  textColor: string | null;
  highlightColor: string | null;
  alignment: ParagraphAlignment | null;
  lineSpacing: number | null;
  paragraphSpacing: { before: number; after: number };
  paragraphSpacingDialog: null;
  bulletList: null;
  numberedList: null;
  indent: null;
  outdent: null;
  setLtr: null;
  setRtl: null;
  insertLink: null;
  insertImage: null;
  insertShape: null;
  setShape: null;
  insertEquation: null;
  insertTable: null;
  insertPageBreak: null;
  insertFootnote: null;
  deleteFootnote: null;
  insertSectionBreakNextPage: null;
  insertSectionBreakContinuous: null;
  insertTOC: null;
  imageWrap: ImageLayoutTarget | null;
  imageTransform: null;
  imageProperties: null;
  tableAction: DocxTableValue | null;
  pageSetup: null;
  watermark: null;
  editingMode: EditorMode;
  reviewAccept: null;
  reviewReject: null;
  reviewPrevious: null;
  reviewNext: null;
  commentsSidebar: null;
  tableGridlines: null;
  open: null;
  save: null;
  print: null;
  find: null;
  replace: null;
  reportIssue: null;
  zoom: number;
  cut: null;
  copy: null;
  paste: null;
  pasteAsPlainText: null;
  selectAll: null;
}

/**
 * Why a command is unavailable.
 * @experimental
 */
export type DocxCommandDisabledCode =
  | 'editor-unavailable'
  | 'document-loading'
  | 'no-document'
  | 'read-only'
  | 'viewing-mode'
  | 'suggesting-unsupported'
  | 'selection-required'
  | 'unsupported-selection'
  | 'unsupported-story'
  | 'cannot-outdent'
  | 'nothing-to-undo'
  | 'nothing-to-redo'
  | 'image-required'
  | 'table-required'
  | 'multiple-cells-required'
  | 'cannot-split-cell'
  | 'last-row'
  | 'last-column'
  | 'revision-required'
  | 'revision-not-found'
  | 'no-revisions'
  | 'controlled-mode'
  | 'controlled-sidebar'
  | 'host-disabled'
  | 'unsupported-command'
  | 'invalid-arguments'
  | 'permission-denied'
  | 'unsupported-policy'
  | 'plugin-unavailable';

/**
 * Why an executed command did not complete.
 * @experimental
 */
export type DocxCommandFailureCode =
  | DocxCommandDisabledCode
  | 'input-failed'
  | 'document-replaced'
  | 'target-changed'
  | 'command-failed'
  | 'aborted';

/**
 * Presentation hints for an option preview.
 * @experimental
 */
export type DocxCommandOptionPreview = {
  /** CSS `font-family` value. */
  fontFamily?: string;
  /** Points. */
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  /** RGB hex without `#`. */
  color?: string;
  /** Grouping key, such as a font category or `document`. */
  group?: string;
};

/**
 * One choice of a selector command.
 * @experimental
 */
export interface DocxCommandOption<K extends DocxCommandId = DocxCommandId> {
  args: DocxCommandArgs[K];
  label: string;
  preview?: DocxCommandOptionPreview;
}

/**
 * Serializable state of one DOCX command, optionally for specific arguments.
 * @experimental
 */
export type DocxCommandState<K extends DocxCommandId = DocxCommandId> = CommandState<
  DocxCommandValues[K],
  DocxCommandDisabledCode
> & {
  /** Choices a selector presents, in display order. */
  options?: readonly DocxCommandOption<K>[];
};

/**
 * A keyboard binding; `Mod` is Cmd on macOS and Ctrl elsewhere.
 * @experimental
 */
export interface DocxCommandShortcut<K extends DocxCommandId = DocxCommandId> {
  chord: string;
  args: DocxCommandArgs[K];
  /** This binding exists only on the specified platform. */
  platform?: 'mac' | 'other';
}

/**
 * Static, serializable description of a command.
 * @experimental
 */
export interface DocxCommandDescriptor<K extends DocxCommandId = DocxCommandId> {
  id: K;
  labelKey: TranslationKey;
  mutatesDocument: boolean;
  shortcuts: readonly DocxCommandShortcut<K>[];
}

/** @experimental */
export type DocxCommandStatus = 'executed' | 'noop' | 'opened' | 'requested';

/**
 * Outcome of {@link DocxCommandStore.execute}: `executed` changed something,
 * `noop` was valid but changed nothing, `opened` showed a dialog or picker,
 * and `requested` handed the change to the host.
 * @experimental
 */
export type DocxCommandResult =
  | { ok: true; status: DocxCommandStatus }
  | { ok: false; failure: CommandReason<DocxCommandFailureCode> };

/**
 * A command a plugin contributes, registered as `plugin:<pluginId>/<localId>`.
 * @experimental
 */
export type DocxPluginCommandId = `plugin:${string}/${string}`;

/**
 * Static description of a contributed command.
 * @experimental
 */
export interface DocxPluginCommandDescriptor {
  id: DocxPluginCommandId;
  label: string;
  mutatesDocument: boolean;
  shortcuts: readonly { chord: string; args: null }[];
}

/**
 * State of a contributed command; the plugin chooses its own disabled codes.
 * @experimental
 */
export type DocxPluginCommandState = CommandState;

/**
 * Outcome of a contributed command: a plugin-defined failure, or a refused edit batch as-is.
 *
 * @experimental The plugin API may change in minor releases.
 */
export type DocxPluginCommandResult = PluginCommandResult<DocxCommandStatus, DocxEditRefusal>;

/**
 * The command authority of one editor, shared by built-in and host chrome.
 * @experimental
 */
export interface DocxCommandStore {
  getDescriptor<K extends DocxCommandId>(id: K): DocxCommandDescriptor<K>;
  /** Null while no active plugin contributes `id`. */
  getDescriptor(id: DocxPluginCommandId): DocxPluginCommandDescriptor | null;
  /** Snapshots are stable until the state changes; pass `args` to evaluate one option. */
  getState<K extends DocxCommandId>(id: K, args?: DocxCommandArgs[K]): DocxCommandState<K>;
  getState(id: DocxPluginCommandId, args?: null): DocxPluginCommandState;
  subscribe(listener: () => void): () => void;
  /** Runs after input accepted before the call; availability is checked again first. */
  execute<K extends DocxCommandId>(id: K, args: DocxCommandArgs[K]): Promise<DocxCommandResult>;
  /** Runs a contributed command with its plugin's own clients, outside the input queue. */
  execute(id: DocxPluginCommandId, args: null): Promise<DocxPluginCommandResult>;
}
