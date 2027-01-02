import type { YrsHyperlinkAttrs, YrsLoc, YrsSelectionContext, YrsTableLoc } from './index';
import { readCommandSelection } from './residentCommandAnchors';
import { lastStartingRow, wholeCellRange } from './residentCommandTables';
import { positionSegments } from './residentPositionSegments';
import { cellSelectionContainsCaret } from './cellSelectionFormatting';
import { readCellSelection, resolveLiveCell, selectedCellRanges } from './residentCommandTableSelection';
import { leadingHeaderRows, selectedTableRows, tableAnchors, type TablePayload } from './storyPlainText';
import type { CellMargins } from '../types/formatting';
import type {
  DocxCellMargins,
  DocxCommandSelection,
  DocxCommandTableContext,
  DocxEditState,
  DocxRowHeight,
  DocxStoredMarks,
  DocxWorkerCommandEngine,
  DocxWorkerCommandState,
} from './residentCommandProtocol';

export function withStoredMarks(context: YrsSelectionContext, stored: DocxStoredMarks | null): YrsSelectionContext {
  if (!stored) return context;
  const base = stored.clear ? {
    ...context, bold: false as const, italic: false as const, underline: false as const,
    strike: false as const, superscript: false as const, subscript: false as const,
    fontFamily: null, fontSize: null, color: null, highlight: null,
  } : context;
  const delta = stored.delta;
  const script = delta.other ?? {};
  return {
    ...base,
    bold: delta.bold === undefined ? base.bold : delta.bold === true,
    italic: delta.italic === undefined ? base.italic : delta.italic === true,
    underline: delta.underline === undefined ? base.underline : delta.underline !== false && delta.underline !== null,
    strike: delta.strike === undefined ? base.strike : delta.strike !== false && delta.strike !== null,
    superscript: script.superscript === undefined ? base.superscript : script.superscript === true,
    subscript: script.subscript === undefined ? base.subscript : script.subscript === true,
    fontFamily: delta.fontFamily === undefined ? base.fontFamily : delta.fontFamily?.ascii ?? delta.fontFamily?.hAnsi ?? null,
    fontSize: delta.fontSize === undefined ? base.fontSize : delta.fontSize == null ? null : Math.round(delta.fontSize * 2),
    color: delta.color === undefined ? base.color : delta.color?.rgb ?? delta.color?.themeColor ?? null,
    highlight: delta.highlight === undefined ? base.highlight : delta.highlight,
  };
}

/** @internal The hyperlink at a caret, read from its paragraph alone. */
export function hyperlinkAt(
  engine: Pick<DocxWorkerCommandEngine, 'paragraphUnit' | 'paragraphSegments'>, story: string, paraId: string, offset: number
): YrsHyperlinkAttrs | null {
  const index = engine.paragraphUnit(story, paraId);
  if (index < 0) return null;
  let start = 0;
  let boundary: YrsHyperlinkAttrs | null = null;
  for (const segment of positionSegments(engine, story, [index])[0] ?? []) {
    const end = start + (segment.kind === 'text' ? segment.text.length : 1);
    const link = segment.attributes.hyperlink as YrsHyperlinkAttrs | undefined;
    if (link && typeof link.href === 'string' && link.href) {
      const attrs = {
        href: link.href,
        ...(typeof link.tooltip === 'string' ? { tooltip: link.tooltip } : {}),
        ...(typeof link.rId === 'string' ? { rId: link.rId } : {}),
      };
      if (offset > start && offset < end) return attrs;
      if (!boundary && (offset === start || offset === end)) boundary = attrs;
    }
    start = end;
  }
  return boundary;
}

/** The tracked change a decision on the selection means: one that holds all of it, before one that only touches its focus. */
function revisionAt(engine: DocxWorkerCommandEngine, state: DocxWorkerCommandState, { anchor, focus }: DocxCommandSelection): string | undefined {
  let touched = engine.revisionIdsAt(focus);
  if (!touched.length) return undefined;
  const proposed = new Set(state.proposals?.snapshot().proposals.flatMap((proposal) => proposal.revisionIds));
  touched = touched.filter((revisionId) => !proposed.has(revisionId));
  if (touched.length < 2 || samePlace(anchor, focus)) return touched[0];
  // The ends alone do not say it: one change can stand in several ranges with other text between them.
  const { geometryReader } = engine;
  const place = ({ paraId, offset }: Pick<YrsLoc, 'paraId' | 'offset'>) => geometryReader.locateParagraph(focus.story, paraId).start + offset;
  if (anchor.story !== focus.story) return touched[0];
  const [from, to] = [place(anchor), place(focus)].sort((first, second) => first - second) as [number, number];
  const whole = geometryReader.listRevisions().filter(({ revisionId, story }) => story === focus.story && touched.includes(revisionId))
    .map(({ revisionId, range }) => ({ revisionId, start: place(range.start), end: place(range.end) })).filter(({ start, end }) => start <= from && to <= end);
  return (whole.find(({ start, end }) => start === from && end === to) ?? whole[0])?.revisionId ?? touched[0];
}

const samePlace = (first: YrsLoc, second: YrsLoc) =>
  first.story === second.story && first.paraId === second.paraId && first.offset === second.offset;

function object(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === 'object' && !Array.isArray(value) &&
    (Object.getPrototypeOf(value) === Object.prototype || Object.getPrototypeOf(value) === null);
}

function validTablePayload(value: unknown): value is TablePayload {
  return object(value) &&
    (value.tblPr === undefined || object(value.tblPr)) &&
    (value.grid === undefined || Array.isArray(value.grid)) &&
    Array.isArray(value.rows) && value.rows.every((row: unknown) => object(row) &&
      Array.isArray(row.cells) && row.cells.every((cell: unknown) => object(cell) &&
        typeof cell.story === 'string' && (cell.tcPr === undefined || object(cell.tcPr))));
}

/** What all `values` are, or nothing when they differ. */
function common<T>(values: readonly T[]): T | undefined {
  const first = JSON.stringify(values[0]);
  return values.every((value) => JSON.stringify(value) === first) ? values[0] : undefined;
}

function rowHeight(row: TablePayload['rows'][number]): DocxRowHeight {
  const { height, heightRule } = row.trPr ?? {};
  return typeof height !== 'number' || !(height > 0) ? 'auto' : heightRule === 'exact' ? { exact: height } : { atLeast: height };
}

/** Whether all of `rows`, the first being row `top` of the table, stay on one page. */
function rowsCantSplit(engine: DocxWorkerCommandEngine, table: YrsTableLoc, rows: TablePayload['rows'], top: number): boolean | undefined {
  const own = rows.map((row) => (row.trPr?._originalFormatting as { cantSplit?: unknown } | null | undefined)?.cantSplit);
  const styled = own.every((value) => typeof value === 'boolean') ? [] : engine.styleCantSplit(table, top, top + rows.length - 1);
  return common(own.map((value, row) => typeof value === 'boolean' ? value : styled[row]));
}

function tableContext(engine: DocxWorkerCommandEngine, story: string): DocxCommandTableContext | null {
  const focused = resolveLiveCell(engine, story);
  if (!focused || ![focused.tableIndex, focused.row, focused.column].every(Number.isSafeInteger)) return null;
  const selected = readCellSelection(engine);
  const sameTable = !!selected && selected.anchor.story === focused.story &&
    selected.anchor.tableIndex === focused.tableIndex &&
    selected.head.story === focused.story && selected.head.tableIndex === focused.tableIndex &&
    cellSelectionContainsCaret(engine, selected, story);
  const head = sameTable && selected ? selected.head : focused;
  const payload = engine.tablePayload(focused.story, focused.tableIndex);
  if (!validTablePayload(payload)) return null;
  const { anchors, columns } = tableAnchors(payload);
  const cell = anchors.find((entry) => entry.row <= head.row && head.row < entry.row + entry.rowspan &&
    entry.column <= head.column && head.column < entry.column + entry.colspan);
  if (!cell) return null;
  const focusedCell = anchors.find((entry) => entry.row <= focused.row && focused.row < entry.row + entry.rowspan &&
    entry.column <= focused.column && focused.column < entry.column + entry.colspan);
  if (!focusedCell) return null;
  const properties = payload.rows.flatMap((row) => row.cells ?? []).find((entry) => entry.story === focusedCell.story)?.tcPr;
  const borders = properties?.borders;
  let cellBorderColor: DocxCommandTableContext['cellBorderColor'];
  if (borders && typeof borders === 'object') {
    for (const border of Object.values(borders)) {
      const color = border && typeof border === 'object' ? (border as { color?: unknown }).color : undefined;
      if (typeof color === 'string') { cellBorderColor = { rgb: color.replace(/^#/, '') }; break; }
      if (color && typeof color === 'object') {
        cellBorderColor = color as NonNullable<typeof cellBorderColor>;
        break;
      }
    }
  }
  const table = payload.tblPr;
  const original = table?._originalFormatting as Record<string, unknown> | null | undefined;
  const own = (key: string) => table?.[key] ?? original?.[key];
  const indent = own('indent') as { value?: unknown; type?: unknown } | null | undefined;
  const rowFormatting = (row: number) =>
    payload.rows[row]?.trPr?._originalFormatting as { cellMargins?: CellMargins; cellSpacing?: unknown } | null | undefined;
  const spacing = (rowFormatting(head.row)?.cellSpacing ?? own('cellSpacing')) as { value?: unknown; type?: unknown } | null | undefined;
  const text = (key: string) => {
    const value = own(key);
    return typeof value === 'string' ? value : '';
  };
  const sized = wholeCellRange(anchors, sameTable && selected ? selected : { anchor: head, head });
  const { anchor: first, head: last } = sized;
  const rows = payload.rows.slice(first.row, lastStartingRow(anchors, sized) + 1);
  const height = common(rows.map(rowHeight));
  const cantSplit = rowsCantSplit(engine, focused, rows, first.row);
  const columnWidth = common(payload.grid?.slice(first.column, last.column + 1) ?? []);
  const headerRows = leadingHeaderRows(payload);
  const draws = (side: 'tl2br' | 'tr2bl') => {
    const style = (borders as Record<string, { style?: unknown } | null | undefined> | null | undefined)?.[side]?.style;
    return typeof style === 'string' && style !== 'none' && style !== 'nil';
  };
  const rowMargins = rowFormatting(focusedCell.row)?.cellMargins;
  const bidi = payload.tblPr?.bidi === true;
  const ownMargins = properties?.margins as Partial<DocxCellMargins> | null | undefined;
  const inherited = payload.tblPr?.cellMargins as Partial<DocxCellMargins> | null | undefined;
  const cellMargins: Partial<DocxCellMargins> = {};
  for (const [side, logical] of [['top'], ['right', bidi ? 'start' : 'end'], ['bottom'], ['left', bidi ? 'end' : 'start']] as const) {
    const value = [ownMargins?.[side], (rowMargins?.[side] ?? (logical && rowMargins?.[logical]))?.value, inherited?.[side]]
      .find((entry) => typeof entry === 'number' && entry >= 0);
    if (value !== undefined) cellMargins[side] = value;
  }
  const ownNoWrap = (properties?._originalFormatting as { noWrap?: unknown } | null | undefined)?.noWrap;
  const verticalAlign = properties?.verticalAlign;
  const multiCell = !!(sameTable && selected && (selected.anchor.row !== selected.head.row ||
    selected.anchor.column !== selected.head.column));
  return {
    story: focused.story, tableIndex: focused.tableIndex, rowIndex: head.row, columnIndex: head.column,
    rowCount: payload.rows.length, columnCount: columns,
    hasMultiCellSelection: multiCell,
    ...(multiCell && selected ? { cells: { anchor: { ...selected.anchor }, head: { ...selected.head } } } : {}),
    canSplitCell: true,
    headerRow: engine.tableHasHeaderRow({ story: focused.story, tableIndex: focused.tableIndex }),
    ...(headerRows ? { headerRows } : {}),
    selectedRows: selectedTableRows(anchors, sameTable && selected ? selected : { anchor: focused, head: focused }),
    rowSpan: focusedCell.rowspan, columnSpan: focusedCell.colspan,
    ...(typeof payload.tblPr?.justification === 'string' ? { justification: payload.tblPr.justification } : {}),
    tableIndent: indent?.type === 'dxa' && typeof indent.value === 'number' ? indent.value : 0,
    tableCellSpacing: !spacing ? engine.styleCellSpacing({ story: focused.story, tableIndex: focused.tableIndex })
      : spacing.type === 'dxa' && typeof spacing.value === 'number' ? spacing.value : 0,
    tableCaption: text('caption'), tableDescription: text('description'),
    ...(height === undefined ? {} : { rowHeight: height }),
    ...(cantSplit === undefined ? {} : { rowCantSplit: cantSplit }),
    ...(typeof columnWidth === 'number' && columnWidth > 0 ? { columnWidth } : {}),
    ...(cellBorderColor ? { cellBorderColor } : {}),
    ...(typeof properties?.backgroundColor === 'string'
      ? { cellBackgroundColor: properties.backgroundColor.replace(/^#/, '') } : {}),
    cellMargins,
    cellNoWrap: properties?.noWrap === true || (ownNoWrap !== false && engine.styleNoWrap(focused)),
    ...(verticalAlign === 'top' || verticalAlign === 'center' || verticalAlign === 'bottom' ? { cellVerticalAlign: verticalAlign } : {}),
    ...(typeof properties?.textDirection === 'string' ? { cellTextDirection: properties.textDirection } : {}),
    cellDiagonals: { down: draws('tl2br'), up: draws('tr2bl') },
  };
}

/** The part of a selection's context that says how its text looks. */
function runMarks({ bold, italic, underline, strike, superscript, subscript, fontFamily, fontSize, color, highlight }: YrsSelectionContext) {
  return { bold, italic, underline, strike, superscript, subscript, fontFamily, fontSize, color, highlight };
}

export function projectDocxEditState(
  engine: DocxWorkerCommandEngine,
  state: DocxWorkerCommandState,
  resolved = state.selection ? readCommandSelection(engine, state) : null,
  context?: YrsSelectionContext
): DocxEditState {
  const result: DocxEditState = {
    ...(state.activePart !== undefined ? { activePart: state.activePart } : {}),
    documentVersion: engine.proposalEngine?.version(), readOnly: state.readOnly, toolbar: null, effectiveFormatting: null, storedMarks: null,
    canUndo: engine.canUndo?.() ?? false, canRedo: engine.canRedo?.() ?? false,
    hyperlink: null, tableContext: null,
    ...(state.proposals ? { review: { version: engine.proposalEngine.version(), previewVersion: state.proposals.snapshot().previewVersion } } : {}),
  };
  if (!resolved?.ok) return result;
  const { range, selection } = resolved;
  const collapsed = range.start.paraId === range.end.paraId && range.start.offset === range.end.offset;
  const stored = collapsed && state.storedMarks?.story === range.story && state.storedMarks.paraId === range.start.paraId
    ? state.storedMarks : null;
  const read = context ?? engine.selectionContext(range);
  // Formatting over locked text reaches the open controls in it, so the buttons show theirs.
  const open = context || !engine.contentLocked(range.story) ? undefined
    : (collapsed ? selectedCellRanges(engine, selection.focus) ?? [] : [range]).flatMap((chosen) => engine.openParts(chosen))[0];
  const toolbar = withStoredMarks(open ? { ...read, ...runMarks(engine.selectionContext(open)) } : read, stored);
  const defaults = toolbar.paragraphProperties.defaultTextFormatting as
    { fontSize?: number | { size?: number }; fontFamily?: Partial<Record<'ascii' | 'hAnsi' | 'asciiTheme' | 'hAnsiTheme', string | null>> | null } | undefined;
  const defaultSize = typeof defaults?.fontSize === 'number' ? defaults.fontSize : defaults?.fontSize?.size;
  const fontSize = toolbar.fontSize ?? (typeof defaultSize === 'number' && Number.isFinite(defaultSize) ? defaultSize : null);
  // Text of several fonts reads as null too, so only a caret takes the font of its paragraph. A
  // theme font goes before the one named beside it, and its name is not known here.
  const own = defaults?.fontFamily;
  const fontFamily = toolbar.fontFamily ?? (collapsed && !own?.asciiTheme && !own?.hAnsiTheme ? own?.ascii ?? own?.hAnsi ?? null : null);
  result.toolbar = toolbar;
  result.storedMarks = stored ? structuredClone(stored) : null;
  result.effectiveFormatting = {
    bold: toolbar.bold, italic: toolbar.italic, underline: toolbar.underline, strike: toolbar.strike,
    superscript: toolbar.superscript, subscript: toolbar.subscript, fontFamily,
    fontSizePt: fontSize == null ? null : fontSize / 2, color: toolbar.color, highlight: toolbar.highlight,
    styleId: toolbar.styleId, alignment: toolbar.alignment,
  };
  result.hyperlink = hyperlinkAt(engine, selection.focus.story, selection.focus.paraId, selection.focus.offset);
  result.tableContext = tableContext(engine, selection.focus.story);
  const revision = revisionAt(engine, state, selection);
  if (revision !== undefined) result.currentRevisionId = revision;
  return result;
}
