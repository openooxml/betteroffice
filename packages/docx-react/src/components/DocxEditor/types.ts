import type {
  ColorValue,
  ParagraphFormatting,
  TextFormatting,
} from '@betteroffice/docx/types/document';
import type {
  CollaborationPresence,
  CollaborationReplica,
  CollaborationUser,
} from '@betteroffice/docx/collaboration';
import type { PointPosition } from '@betteroffice/docx/plugin-api';
import type { DocxTextRange } from '@betteroffice/docx/yrs';
import type { DocxTableValue } from '../../commands/types';

/**
 * The text under a client point in the rendered layout of `version`. `position`, `pageIndex`
 * and `region` locate the hit in that layout. `target` is the collapsed accepted-view range at
 * the point, keyed by session paragraph keys: an edit batch step can use it as its `target`
 * (`insertText` at `'start'` inserts at the point) with `expectVersion: version`.
 */
export interface DocxPointPosition extends PointPosition {
  version: string;
  target: { kind: 'range' } & DocxTextRange;
}

export interface DocxEditorCollaborationOptions {
  clientId?: number;
  user?: CollaborationUser;
  /** Shared Yrs state used instead of importing the source DOCX. */
  initialUpdate?: Uint8Array;
  onReplica?: (replica: CollaborationReplica | null) => void;
  presence?: CollaborationPresence;
}

/**
 * Framework-neutral selection state published by the Yrs-backed editor.
 * In a viewer session formatting is empty and paragraph indices are -1; read the selection with the editor ref's `readSelectionInfo`.
 */
export interface SelectionState {
  hasSelection: boolean;
  isMultiParagraph: boolean;
  textFormatting: TextFormatting;
  paragraphFormatting: ParagraphFormatting;
  styleId: string | null;
  startParagraphIndex: number;
  endParagraphIndex: number;
}

/** Yrs-derived table context consumed by the toolbar. */
export interface TableContextInfo {
  isInTable: boolean;
  table?: { attrs?: { justification?: string } };
  rowIndex?: number;
  columnIndex?: number;
  rowCount?: number;
  columnCount?: number;
  hasMultiCellSelection?: boolean;
  canSplitCell?: boolean;
  headerRows?: number;
  selectedRows?: { first: number; last: number };
  rowSpan?: number;
  columnSpan?: number;
  tableIndent?: number;
  tableCaption?: string;
  tableDescription?: string;
  headerRow?: boolean;
  cells?: { anchor: { row: number }; head: { row: number } };
  rowHeight?: DocxTableValue['rowHeight'];
  rowCantSplit?: boolean;
  columnWidth?: number;
  cellBorderColor?: ColorValue;
  cellBackgroundColor?: string;
  cellMargins?: DocxTableValue['cellMargins'];
  cellNoWrap?: boolean;
  cellVerticalAlign?: DocxTableValue['cellVerticalAlign'];
  cellTextDirection?: string;
  cellDiagonals?: { down: boolean; up: boolean };
  tableStyleId?: string | null;
  tableLook?: DocxTableValue['tableLook'];
  tableStyles?: DocxTableValue['tableStyles'];
  /** Whether the document is edited with others, where a change of the table style could lose a row they add. */
  sharedTableStyle?: boolean;
}
