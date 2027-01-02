import type {
  DocxClipboardSlice,
  DocxShapeChange,
  DocxTableLook,
  ShapeDraft,
  TablePayload,
  TablePayloadRow,
  YrsCellBorders,
  YrsCellLoc,
  YrsContentControlValue,
  YrsImageGeometry,
  YrsLoc,
  YrsParagraphAttrs,
  YrsSession,
  YrsStoryRange,
  YrsTableLoc,
  YrsTableRange,
} from '@betteroffice/docx/yrs';
import { leadingHeaderRows, readClipboardSlice, selectedTableRows, storyOffsetForLoc, storyPlainText, tableAnchors, tableLookFlags, tablePlainText } from '@betteroffice/docx/yrs';
import { computeSplitDialogDefaults, pixelsToEmu } from '@betteroffice/docx/utils';
import type { ImageLayoutTarget, SetImageWrapTypeOptions } from '@betteroffice/docx/docx';
import type { TableLook } from '@betteroffice/docx/types/document';
import type { TableContextInfo } from './types';

/** Non-toolbar writes that become yrs-authoritative with `?yrsInput=1`. */
export type YrsEditorCommand =
  | { type: 'imageGeometry'; pmPos: number; patch: Readonly<Record<string, unknown>> }
  | {
      type: 'imageWrap';
      pmPos: number;
      target: ImageLayoutTarget;
      options?: SetImageWrapTypeOptions;
    }
  | {
      type: 'imageTransform';
      pmPos: number;
      action: 'rotateCW' | 'rotateCCW' | 'flipH' | 'flipV';
    }
  | { type: 'insertImage'; image: Readonly<Record<string, unknown>> }
  | { type: 'insertShape'; shape: ShapeDraft }
  | { type: 'setShape'; id?: string; change: DocxShapeChange }
  | { type: 'insertEquation'; omml: string }
  | {
      type: 'contentControlValue';
      pmPos: number;
      embedId?: string;
      value: YrsContentControlValue;
    }
  | { type: 'insertPageBreak' }
  | {
      type: 'insertSectionBreak';
      breakType: 'nextPage' | 'continuous' | 'oddPage' | 'evenPage';
    }
  | { type: 'paragraphAttrs'; attrs: YrsParagraphAttrs }
  | { type: 'removeTabStop'; positionTwips: number }
  | {
      type: 'setHyperlink';
      href: string;
      tooltip?: string;
      displayText?: string;
      editExisting?: boolean;
      matchHref?: string;
    }
  | { type: 'removeHyperlink'; href?: string }
  | { type: 'insertTable'; rows: number; columns: number }
  | { type: 'tableInsertRow'; side: 'above' | 'below'; at?: YrsCellLoc }
  | { type: 'tableInsertColumn'; side: 'left' | 'right'; at?: YrsCellLoc }
  | { type: 'tableDeleteRow' }
  | { type: 'tableDeleteColumn' }
  | { type: 'tableDelete' }
  | { type: 'tableMergeCells' }
  | { type: 'tableSplitCell'; rows?: number; columns?: number }
  | { type: 'tableCellShading'; color: string | null }
  | { type: 'tableCellTextDirection'; direction: 'btLr' | 'tbRl' | null }
  | {
      type: 'tableProperties';
      properties: {
        width?: number | null;
        widthType?: string | null;
        justification?: 'left' | 'center' | 'right' | null;
        indent?: number | null;
        caption?: string | null;
        description?: string | null;
        styleId?: string | null;
        look?: Partial<DocxTableLook>;
      };
    }
  | { type: 'tableToggleHeaderRow' }
  | { type: 'tableSetBorders'; borders: YrsCellBorders }
  | {
      type: 'tableColumnWidths';
      pmStart: number;
      widths: ReadonlyArray<{ column: number; widthTwips: number }>;
    }
  | { type: 'tableRowHeight'; pmStart: number; row: number; paintedTwips: number; deltaTwips: number }
  | { type: 'tableSelect'; target: 'table' | 'row' | 'column' };

export interface YrsTableTarget {
  focused: YrsCellLoc;
  range: YrsTableRange;
}

export interface YrsHyperlinkHit {
  href: string;
  tooltip?: string;
  text: string;
  range: YrsStoryRange;
}

/** A format of one's own ends what holds back the next delete where a colleague took out the selected text. */
export function endEmptiedSelection(session: Pick<YrsSession, 'selection' | 'setSelection'>): void {
  const now = session.selection();
  if (now?.emptied) session.setSelection(now.head);
}

export function yrsStoryOffsetForLoc(session: YrsSession, loc: YrsLoc): number {
  return storyOffsetForLoc(session, loc);
}

export function yrsLocForStoryOffset(
  session: YrsSession,
  story: string,
  offset: number
): YrsLoc | null {
  const paragraphs = session.paragraphs(story);
  for (const paragraph of paragraphs) {
    const span = session.locateParagraph(story, paragraph.paraId);
    if (offset <= span.end) {
      return {
        story,
        paraId: paragraph.paraId,
        offset: Math.min(Math.max(0, offset - span.start), span.end - span.start),
      };
    }
  }
  return null;
}

/** Current sticky selection normalized into document order. */
export function currentYrsSelectionRange(session: YrsSession): YrsStoryRange | null {
  const selection = session.selection();
  if (!selection || selection.anchor.story !== selection.head.story) return null;
  const anchorOffset = yrsStoryOffsetForLoc(session, selection.anchor);
  const headOffset = yrsStoryOffsetForLoc(session, selection.head);
  const [start, end] =
    anchorOffset <= headOffset
      ? [selection.anchor, selection.head]
      : [selection.head, selection.anchor];
  return {
    story: start.story,
    start: { paraId: start.paraId, offset: start.offset },
    end: { paraId: end.paraId, offset: end.offset },
  };
}

/** The page number a page reference in a link shows: one story unit that reads as text. */
export function linkedPageNumber(segment: ReturnType<YrsSession['storySegments']>[number]): string {
  return segment.kind === 'embed' && segment.payload.linkRuns !== undefined &&
    typeof segment.payload.displayText === 'string' ? segment.payload.displayText : '';
}

interface FlatStorySegment {
  start: number;
  end: number;
  text: string;
  attributes: Record<string, unknown>;
}

function flatStorySegments(session: YrsSession, story: string): FlatStorySegment[] {
  const result: FlatStorySegment[] = [];
  let offset = 0;
  for (const segment of session.storySegments(story)) {
    const length = segment.kind === 'text' ? segment.text.length : 1;
    result.push({
      start: offset,
      end: offset + length,
      text: segment.kind === 'text' ? segment.text : segment.kind === 'pilcrow' ? '\n' : linkedPageNumber(segment),
      attributes: segment.attributes,
    });
    offset += length;
  }
  return result;
}

function objectValue(value: unknown): Record<string, unknown> | null {
  return value != null && typeof value === 'object' && !Array.isArray(value)
    ? (value as Record<string, unknown>)
    : null;
}

function hyperlinkAttrs(segment: FlatStorySegment): Record<string, unknown> | null {
  return objectValue(segment.attributes.hyperlink);
}

function sameHyperlink(segment: FlatStorySegment, href: string): boolean {
  return String(hyperlinkAttrs(segment)?.href ?? '') === href;
}

/** Resolve the hyperlink under the current Yrs caret/selection. */
export function yrsHyperlinkAtSelection(
  session: YrsSession,
  matchHref?: string
): YrsHyperlinkHit | null {
  const selection = session.selection();
  if (!selection) return null;
  const story = selection.head.story;
  const offset = yrsStoryOffsetForLoc(session, selection.head);
  const segments = flatStorySegments(session, story);
  let index = segments.findIndex((segment) => {
    const link = hyperlinkAttrs(segment);
    if (!link || (matchHref && String(link.href ?? '') !== matchHref)) return false;
    return offset > segment.start && offset < segment.end;
  });
  if (index < 0) {
    index = segments.findIndex((segment) => {
      const link = hyperlinkAttrs(segment);
      if (!link || (matchHref && String(link.href ?? '') !== matchHref)) return false;
      return offset === segment.start || offset === segment.end;
    });
  }
  if (index < 0) return null;
  const attrs = hyperlinkAttrs(segments[index]);
  const href = String(attrs?.href ?? '');
  if (!href) return null;
  let first = index;
  let last = index;
  while (first > 0 && segments[first - 1].end === segments[first].start && sameHyperlink(segments[first - 1], href)) first -= 1;
  while (last + 1 < segments.length && segments[last].end === segments[last + 1].start && sameHyperlink(segments[last + 1], href)) last += 1;
  const start = yrsLocForStoryOffset(session, story, segments[first].start);
  const end = yrsLocForStoryOffset(session, story, segments[last].end);
  if (!start || !end) return null;
  return {
    href,
    ...(typeof attrs?.tooltip === 'string' ? { tooltip: attrs.tooltip } : {}),
    text: segments.slice(first, last + 1).map((segment) => segment.text).join(''),
    range: {
      story,
      start: { paraId: start.paraId, offset: start.offset },
      end: { paraId: end.paraId, offset: end.offset },
    },
  };
}

/** Whether a link that is to show `displayText` shows it already with a page number that a replacement would turn into text. */
export function keepsLinkedPageNumber(session: YrsSession, link: YrsHyperlinkHit, displayText: string): boolean {
  const { story, start, end } = link.range;
  if (displayText.trim() !== link.text.trim() || start.paraId !== end.paraId) return false;
  let offset = 0;
  return (session.paragraphSegments(story, start.paraId) ?? []).some((segment) => {
    const at = offset;
    offset += segment.kind === 'text' ? segment.text.length : 1;
    return at >= start.offset && at < end.offset && linkedPageNumber(segment) !== '';
  });
}

/** Plain text covered by the current Yrs selection. */
export function yrsSelectedText(session: YrsSession): string {
  const range = currentYrsSelectionRange(session);
  if (!range) return '';
  const start = yrsStoryOffsetForLoc(session, { story: range.story, ...range.start });
  const end = yrsStoryOffsetForLoc(session, { story: range.story, ...range.end });
  if (start === end) return '';
  return flatStorySegments(session, range.story)
    .map((segment) => {
      const from = Math.max(start, segment.start);
      const to = Math.min(end, segment.end);
      if (from >= to) return '';
      return segment.end - segment.start === 1 ? segment.text : segment.text.slice(from - segment.start, to - segment.start);
    })
    .join('');
}

/**
 * The current selection as plain text for the clipboard: tabs and line breaks
 * as characters, tables and a multi-cell selection as tab-separated rows.
 */
export function yrsSelectionPlainText(session: YrsSession): string {
  const table = currentYrsTableTarget(session);
  if (table && !sameCell(table.range.anchor, table.range.head)) {
    const payload = tablePayload(session, table.range.anchor);
    return payload ? tablePlainText(session, payload, table.range).join('\n') : '';
  }
  const range = currentYrsSelectionRange(session);
  if (!range) return '';
  const start = yrsStoryOffsetForLoc(session, { story: range.story, ...range.start });
  const end = yrsStoryOffsetForLoc(session, { story: range.story, ...range.end });
  return start === end ? '' : storyPlainText(session, range.story, start, end);
}

/** The current selection as a clipboard slice: plain text always, plus a fragment unless it exceeds the fragment limits. */
export function yrsClipboardSlice(session: YrsSession, themeColors?: Readonly<Record<string, string>>): DocxClipboardSlice {
  const table = currentYrsTableTarget(session);
  if (table && !sameCell(table.range.anchor, table.range.head)) {
    return readClipboardSlice(session, { cells: table.range });
  }
  const range = currentYrsSelectionRange(session);
  if (!range) return { text: '', fragment: null };
  const from = yrsStoryOffsetForLoc(session, { story: range.story, ...range.start });
  const to = yrsStoryOffsetForLoc(session, { story: range.story, ...range.end });
  return readClipboardSlice(session, { story: range.story, from, to }, themeColors);
}

function tablePayload(session: YrsSession, table: YrsTableLoc): TablePayload | null {
  const payload = session.tablePayload(table.story, table.tableIndex);
  if (!payload) return null;
  const rows = payload.rows;
  if (!Array.isArray(rows)) return null;
  return {
    tblPr:
      payload.tblPr && typeof payload.tblPr === 'object'
        ? (payload.tblPr as Record<string, unknown>)
        : undefined,
    grid: Array.isArray(payload.grid) ? payload.grid : undefined,
    rows: rows as TablePayloadRow[],
  };
}

/** Current table properties for the properties dialog. */
export function currentYrsTableProperties(
  session: YrsSession
): Record<string, unknown> | undefined {
  const resolved = resolveYrsTableTarget(session);
  return resolved ? resolved.payload()?.tblPr : undefined;
}

function sameTable(a: YrsTableLoc, b: YrsTableLoc): boolean {
  return a.story === b.story && a.tableIndex === b.tableIndex;
}

function sameCell(a: YrsCellLoc, b: YrsCellLoc): boolean {
  return sameTable(a, b) && a.row === b.row && a.column === b.column;
}

function storyContains(parent: string, story: string): boolean {
  return story === parent || story.startsWith(`${parent}:`);
}

/** Resolve the innermost table-cell identity encoded in a yrs story id. */
export function yrsCellLocFromStory(story: string): YrsCellLoc | null {
  const matches = Array.from(story.matchAll(/:t(\d+):r(\d+)c(\d+)(?:~\d+)?(?=:|$)/g));
  const match = matches[matches.length - 1];
  if (!match || match.index == null) return null;
  const tableIndex = Number(match[1]);
  const row = Number(match[2]);
  const column = Number(match[3]);
  if (![tableIndex, row, column].every(Number.isSafeInteger)) return null;
  return { story: story.slice(0, match.index), tableIndex, row, column };
}

/** Resolve a current grid cell back to its stable independent story id. */
export function yrsCellStory(session: YrsSession, at: YrsCellLoc): string | null {
  const payload = tablePayload(session, at);
  return payload ? cellStoryIn(payload, at) : null;
}

function cellStoryIn(payload: TablePayload, at: YrsCellLoc): string | null {
  const { anchors } = tableAnchors(payload);
  return (
    anchors.find(
      (anchor) =>
        anchor.row <= at.row &&
        at.row < anchor.row + anchor.rowspan &&
        anchor.column <= at.column &&
        at.column < anchor.column + anchor.colspan
    )?.story ?? null
  );
}

/**
 * Resolve the table target owned by the current yrs text/cell selections.
 * The cell selection is sticky by stable story identity, so it remains correct
 * after preceding row/column edits even though authored story ids do not rename.
 */
export function currentYrsTableTarget(session: YrsSession): YrsTableTarget | null {
  return resolveYrsTableTarget(session)?.target ?? null;
}

/** The selected cells, null without any and when their table is gone. */
export function selectedYrsCells(session: YrsSession): YrsTableRange | null {
  try {
    return session.cellSelection();
  } catch {
    return null;
  }
}

/** Turns the text of the selected cells; `false` outside a table and in a control that locks its contents. */
export function setYrsCellTextDirection(session: YrsSession, direction: 'btLr' | 'tbRl' | null): boolean {
  const target = currentYrsTableTarget(session);
  if (!target || session.contentLocked(target.focused.story)) return false;
  session.setCellTextFormat(target.range, { textDirection: direction });
  return true;
}

/** The table target, with its table's payload read at most once. */
function resolveYrsTableTarget(
  session: YrsSession
): { target: YrsTableTarget; payload: () => TablePayload | null } | null {
  const selection = session.selection();
  if (!selection || !yrsCellLocFromStory(selection.head.story)) return null;

  let selected: YrsTableRange | null;
  try {
    selected = session.cellSelection();
  } catch {
    // Undo/remote deletion can invalidate the ephemeral cell selection before
    // the hidden input repairs its caret to a surviving body paragraph.
    return null;
  }
  if (selected && sameTable(selected.anchor, selected.head)) {
    const payload = tablePayload(session, selected.anchor);
    const anchorStory = payload ? cellStoryIn(payload, selected.anchor) : null;
    const headStory = payload ? cellStoryIn(payload, selected.head) : null;
    const focused =
      anchorStory && storyContains(anchorStory, selection.head.story)
        ? selected.anchor
        : headStory && storyContains(headStory, selection.head.story)
          ? selected.head
          : selected.anchor;
    const range =
      sameCell(focused, selected.anchor) || sameCell(focused, selected.head)
        ? selected
        : { anchor: focused, head: focused };
    return { target: { focused, range }, payload: () => payload };
  }

  // Compatibility fallback for programmatic selections that predate the
  // pointer adapter's cell-selection publication.
  const focused = yrsCellLocFromStory(selection.head.story);
  if (!focused) return null;
  let payload: TablePayload | null | undefined;
  return {
    target: { focused, range: { anchor: focused, head: focused } },
    payload: () => (payload === undefined ? (payload = tablePayload(session, focused)) : payload),
  };
}

/** Stable story ids of the anchor and head cells of the table selection. */
export function yrsTableSelectionStories(session: YrsSession): [string, string] | null {
  const resolved = resolveYrsTableTarget(session);
  const payload = resolved?.payload();
  if (!resolved || !payload) return null;
  const anchor = cellStoryIn(payload, resolved.target.range.anchor);
  const head = cellStoryIn(payload, resolved.target.range.head);
  return anchor && head ? [anchor, head] : null;
}

function cellBorderColor(tcPr: Record<string, unknown> | undefined): TableContextInfo['cellBorderColor'] {
  const borders = tcPr?.borders;
  if (!borders || typeof borders !== 'object') return undefined;
  for (const value of Object.values(borders)) {
    if (!value || typeof value !== 'object') continue;
    const color = (value as { color?: unknown }).color;
    if (typeof color === 'string') return { rgb: color.replace(/^#/, '') };
    if (color && typeof color === 'object') {
      return color as NonNullable<TableContextInfo['cellBorderColor']>;
    }
  }
  return undefined;
}

/** The header row count that turns repeating on or off for the selected rows. */
export function toggledHeaderRows(context: Pick<TableContextInfo, 'rowIndex' | 'headerRows' | 'selectedRows'>): number {
  const row = context.rowIndex ?? 0;
  const { first, last } = context.selectedRows ?? { first: row, last: row };
  return last < (context.headerRows ?? 0) ? first : last + 1;
}

/** Build the toolbar/context-menu table state from the authoritative yrs payload. */
export function currentYrsTableContext(session: YrsSession): TableContextInfo | null {
  const resolved = resolveYrsTableTarget(session);
  if (!resolved) return null;
  const { target } = resolved;
  const payload = resolved.payload();
  if (!payload) return null;
  const { anchors, columns } = tableAnchors(payload);
  const focusedAnchor = anchors.find(
    (anchor) =>
      anchor.row <= target.focused.row &&
      target.focused.row < anchor.row + anchor.rowspan &&
      anchor.column <= target.focused.column &&
      target.focused.column < anchor.column + anchor.colspan
  );
  const focusedCell = focusedAnchor
    ? payload.rows
        .flatMap((row) => row.cells ?? [])
        .find((cell) => cell.story === focusedAnchor.story)
    : undefined;
  const justification = payload.tblPr?.justification;
  const backgroundColor = focusedCell?.tcPr?.backgroundColor;
  const textDirection = focusedCell?.tcPr?.textDirection;
  const { styleId, look } = payload.tblPr ?? {};
  return {
    isInTable: true,
    tableStyleId: typeof styleId === 'string' ? styleId : null,
    ...(look ? { tableLook: tableLookFlags(look as TableLook) } : {}),
    table:
      typeof justification === 'string'
        ? { attrs: { justification } }
        : undefined,
    rowIndex: target.focused.row,
    columnIndex: target.focused.column,
    rowCount: payload.rows.length,
    columnCount: columns,
    hasMultiCellSelection:
      target.range.anchor.row !== target.range.head.row ||
      target.range.anchor.column !== target.range.head.column,
    canSplitCell: true,
    headerRows: leadingHeaderRows(payload),
    selectedRows: selectedTableRows(anchors, target.range),
    cellBorderColor: cellBorderColor(focusedCell?.tcPr),
    cellBackgroundColor:
      typeof backgroundColor === 'string' && backgroundColor !== 'auto'
        ? backgroundColor.replace(/^#/, '')
        : undefined,
    cellTextDirection: typeof textDirection === 'string' ? textDirection : undefined,
  };
}

/** Resolve the live cell's minimum and suggested split-dialog dimensions. */
export function currentYrsSplitCellConfig(session: YrsSession): {
  initialRows: number;
  initialCols: number;
  minRows: number;
  minCols: number;
} | null {
  const resolved = resolveYrsTableTarget(session);
  if (!resolved) return null;
  const { target } = resolved;
  const payload = resolved.payload();
  if (!payload) return null;
  const anchor = tableAnchors(payload).anchors.find(
    (candidate) =>
      candidate.row <= target.focused.row &&
      target.focused.row < candidate.row + candidate.rowspan &&
      candidate.column <= target.focused.column &&
      target.focused.column < candidate.column + candidate.colspan
  );
  return anchor ? computeSplitDialogDefaults(anchor.rowspan, anchor.colspan) : null;
}

/** Build the row/column/table range used by selection commands. */
export function yrsTableSelectionRange(
  session: YrsSession,
  focused: YrsCellLoc,
  target: 'table' | 'row' | 'column'
): YrsTableRange | null {
  const payload = tablePayload(session, focused);
  if (!payload || payload.rows.length === 0) return null;
  const { columns } = tableAnchors(payload);
  if (columns === 0) return null;
  const endRow = payload.rows.length - 1;
  const endColumn = columns - 1;
  if (target === 'row') {
    return {
      anchor: { ...focused, column: 0 },
      head: { ...focused, column: endColumn },
    };
  }
  if (target === 'column') {
    return {
      anchor: { ...focused, row: 0 },
      head: { ...focused, row: endRow },
    };
  }
  return {
    anchor: { ...focused, row: 0, column: 0 },
    head: { ...focused, row: endRow, column: endColumn },
  };
}

/** Move the sticky text caret into a currently resolved table cell. */
export function setYrsSelectionInCell(session: YrsSession, at: YrsCellLoc): boolean {
  const story = yrsCellStory(session, at);
  if (!story) return false;
  const paragraph = session.paragraphs(story)[0];
  if (!paragraph) return false;
  session.setSelection({ story, paraId: paragraph.paraId, offset: 0 });
  return true;
}

/** Pick a surviving parent-story paragraph near a table before deleting it. */
export function yrsSelectionNearTable(session: YrsSession, table: YrsTableLoc) {
  const segments = session.storySegments(table.story);
  let tableIndex = 0;
  let targetIndex = -1;
  for (let index = 0; index < segments.length; index += 1) {
    const segment = segments[index];
    if (segment.kind !== 'embed' || segment.embedKind !== 'table') continue;
    if (tableIndex === table.tableIndex) {
      targetIndex = index;
      break;
    }
    tableIndex += 1;
  }
  if (targetIndex < 0) return null;
  const following = segments.slice(targetIndex + 1).find((segment) => segment.kind === 'pilcrow');
  const preceding = segments
    .slice(0, targetIndex)
    .reverse()
    .find((segment) => segment.kind === 'pilcrow');
  const paragraph = following ?? preceding;
  return paragraph?.kind === 'pilcrow'
    ? { story: table.story, paraId: paragraph.paraId, offset: 0 }
    : null;
}

/**
 * Run native history without leaving the live caret inside a cell story that
 * the structural transaction may delete. A surviving cell selection is
 * restored after the transaction; otherwise the caret stays beside the table.
 */
export interface YrsHistoryActionResult {
  changed: boolean;
  /** Every story the undo or redo changed, sorted; empty when nothing changed. */
  stories: string[];
}

export function performYrsHistoryAction(
  session: YrsSession,
  redo: boolean
): YrsHistoryActionResult {
  const before = session.selection();
  const cell = before ? yrsCellLocFromStory(before.head.story) : null;
  const nearby = cell ? yrsSelectionNearTable(session, cell) : null;
  if (nearby) session.setSelection(nearby);

  const changed = redo ? session.redo() : session.undo();
  const stories = changed ? session.historyStories() : [];
  if (!changed || !before || !nearby) return { changed, stories };

  const restoredCell = yrsCellLocFromStory(before.head.story);
  const cellIsLive =
    !restoredCell || yrsCellStory(session, restoredCell) === before.head.story;
  if (!cellIsLive) return { changed, stories };
  try {
    const paragraphs = session.paragraphs(before.head.story);
    const paraIds = new Set(paragraphs.map((paragraph) => paragraph.paraId));
    if (paraIds.has(before.anchor.paraId) && paraIds.has(before.head.paraId)) {
      session.setSelection(before.anchor, before.head);
    }
  } catch {
    // The structural history operation removed the selected story.
  }
  return { changed, stories };
}

function authoredId(value: unknown): string | null {
  if (typeof value === 'string') return value.length > 0 ? value : null;
  if (typeof value === 'number' && Number.isFinite(value)) return String(value);
  return null;
}

export interface YrsProjectedEmbedNode {
  kind: string;
  attrs: Record<string, unknown>;
}

/** Resolve the same stable payload keys accepted by the Rust embed-id helper. */
export function yrsEmbedIdForProjectedNode(node: YrsProjectedEmbedNode): string | null {
  const explicit = authoredId(node.attrs.embedId);
  if (explicit) return explicit;
  if (node.kind === 'image') return authoredId(node.attrs.rId);
  if (node.kind === 'sdt' || node.kind === 'blockSdt') {
    return authoredId(node.attrs.id);
  }
  return authoredId(node.attrs.id) ?? authoredId(node.attrs.rId);
}

function finiteNumber(value: unknown): number | null {
  return typeof value === 'number' && Number.isFinite(value) ? value : null;
}

function nullableEmu(value: unknown): number | null {
  const number = finiteNumber(value);
  return number == null ? null : pixelsToEmu(number);
}

function nullableString(value: unknown): string | null {
  return typeof value === 'string' && value.length > 0 ? value : null;
}

function normalizedPatch(patch: Readonly<Record<string, unknown>>): Record<string, unknown | null> {
  return Object.fromEntries(
    Object.entries(patch).map(([key, value]) => [key, value === undefined ? null : value])
  );
}

/** Translates projected image attributes into typed geometry. */
export function yrsImageGeometryForProjectedNode(
  node: YrsProjectedEmbedNode,
  patch: Readonly<Record<string, unknown>>
): YrsImageGeometry | null {
  if (node.kind !== 'image') return null;
  const next = { ...node.attrs, ...patch } as Record<string, unknown>;
  const width = finiteNumber(next.width) ?? 0;
  const height = finiteNumber(next.height) ?? 0;
  const wrap = next.wrapType;
  const position =
    next.position !== null && typeof next.position === 'object'
      ? (next.position as {
          horizontal?: { posOffset?: unknown; relativeTo?: unknown };
          vertical?: { posOffset?: unknown; relativeTo?: unknown };
        })
      : undefined;

  return {
    widthEmu: pixelsToEmu(width),
    heightEmu: pixelsToEmu(height),
    ...(wrap === 'inline' ||
    wrap === 'square' ||
    wrap === 'tight' ||
    wrap === 'through' ||
    wrap === 'topAndBottom' ||
    wrap === 'behind' ||
    wrap === 'inFront'
      ? { wrap }
      : {}),
    hOffsetEmu: finiteNumber(position?.horizontal?.posOffset),
    vOffsetEmu: finiteNumber(position?.vertical?.posOffset),
    distTopEmu: nullableEmu(next.distTop),
    distBottomEmu: nullableEmu(next.distBottom),
    distLeftEmu: nullableEmu(next.distLeft),
    distRightEmu: nullableEmu(next.distRight),
    relativeFromHorizontal: nullableString(position?.horizontal?.relativeTo),
    relativeFromVertical: nullableString(position?.vertical?.relativeTo),
    other: normalizedPatch(patch),
  };
}

/** Resolve a rotate/flip toolbar action against current projected image attrs. */
export function yrsImageTransformForProjectedNode(
  node: YrsProjectedEmbedNode,
  action: Extract<YrsEditorCommand, { type: 'imageTransform' }>['action']
): string | null {
  if (node.kind !== 'image') return null;
  const current = typeof node.attrs.transform === 'string' ? node.attrs.transform : '';
  const rotateMatch = current.match(/rotate\((-?\d+(?:\.\d+)?)deg\)/);
  let rotation = rotateMatch ? Number.parseFloat(rotateMatch[1]) : 0;
  let flipH = /scaleX\(-1\)/.test(current);
  let flipV = /scaleY\(-1\)/.test(current);
  if (action === 'rotateCW') rotation = (rotation + 90) % 360;
  else if (action === 'rotateCCW') rotation = (rotation - 90 + 360) % 360;
  else if (action === 'flipH') flipH = !flipH;
  else flipV = !flipV;

  const parts: string[] = [];
  if (rotation !== 0) parts.push(`rotate(${rotation}deg)`);
  if (flipH) parts.push('scaleX(-1)');
  if (flipV) parts.push('scaleY(-1)');
  return parts.length > 0 ? parts.join(' ') : null;
}
