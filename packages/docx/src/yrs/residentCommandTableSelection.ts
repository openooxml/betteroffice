import { isEngineTrap } from '@betteroffice/shared/office-session/trap';
import type { YrsCellLoc, YrsLoc, YrsStoryRange, YrsTableRange } from './index';
import { cellSelectionContainsCaret, cellSelectionRanges } from './cellSelectionFormatting';
import type { DocxCommandSelection, DocxWorkerCommandEngine } from './residentCommandProtocol';
import { cellsInRange, tableAnchors, type TablePayload } from './storyPlainText';
import { createYrsPositionProjection, isUnavailableTablePayload, type YrsLocProjection } from './yrsPositionProjection';

export type TableSelectionTarget = 'table' | 'row' | 'column';

export function rootOf(story: string): string {
  return story === 'body' || story.startsWith('body:') ? 'body' : story.split(':').slice(0, 2).join(':');
}

export function readCellSelection(engine: Pick<DocxWorkerCommandEngine, 'cellSelection'>): YrsTableRange | null {
  try {
    return engine.cellSelection();
  } catch (error) {
    if (isEngineTrap(error)) throw error;
    return null;
  }
}

type ProjectedCellTable = { story: string; tableIndex: number; cells: { story: string; row: number; column: number }[] };

type ProjectedCells = { projection: YrsLocProjection | null; tables: ProjectedCellTable[] | null };

/** A position projection of `root`, and its tables as it lays them out: only what cell location reads. */
function projectedCells(engine: DocxWorkerCommandEngine, root: string): ProjectedCells {
  const projection = createYrsPositionProjection(engine.geometryReader, root);
  if (!projection) return { projection: null, tables: null };
  return { projection, tables: projection.allTables().map((table) => ({
    story: table.story,
    tableIndex: table.tableIndex,
    cells: table.cells.map((cell) => ({ story: cell.story, row: cell.row, column: cell.gridColumn })),
  })) };
}

function cellIn(tables: readonly ProjectedCellTable[] | null, story: string): YrsCellLoc | null {
  if (!tables) return null;
  let best: YrsCellLoc | null = null;
  for (const table of tables) {
    const cell = table.cells.find((candidate) => candidate.story === story || story.startsWith(`${candidate.story}:`));
    if (!cell) continue;
    if (!best || table.story.length > best.story.length) {
      best = { story: table.story, tableIndex: table.tableIndex, row: cell.row, column: cell.column };
    }
  }
  return best;
}

function isCellOf(tables: readonly ProjectedCellTable[] | null, story: string): boolean {
  return !!tables?.some((table) => table.cells.some((cell) => cell.story === story));
}

/**
 * Whether the layout shows `story`: its first paragraph has a position in a projection of `root`.
 * A `projection` made under the current structure key answers yes for what a fresh one would: the
 * stories it reaches and their paragraphs change only with that key. A no is checked on a fresh one.
 */
function laidOut(
  engine: Pick<DocxWorkerCommandEngine, 'geometryReader'>, root: string, story: string, projection?: YrsLocProjection | null
): boolean {
  const at = firstParagraphStart(engine, story);
  if (!at) return false;
  if (projection?.positionForLoc(at) != null) return true;
  cacheCounts.shownProjected++;
  return createYrsPositionProjection(engine.geometryReader, root)?.positionForLoc(at) != null;
}

function firstParagraphStart(engine: Pick<DocxWorkerCommandEngine, 'geometryReader'>, story: string): YrsLoc | null {
  const paragraph = engine.geometryReader.hasStory(story) ? engine.geometryReader.paragraphSpans(story)[0] : undefined;
  return paragraph ? { story, paraId: paragraph.paraId, offset: 0 } : null;
}

/**
 * Whether `story` may resolve to a cell of `tables`, an ancestor one included: it is itself a cell there, or the layout shows it.
 * `projection` is a projection of `root` made under the current structure key, when there is one.
 */
export function shownStory(
  engine: Pick<DocxWorkerCommandEngine, 'geometryReader'>, root: string, tables: readonly ProjectedCellTable[] | null, story: string,
  projection?: YrsLocProjection | null
): boolean {
  return isCellOf(tables, story) || laidOut(engine, root, story, projection);
}

const projectedTables = new WeakMap<object, Map<string, { key: string } & ProjectedCells>>();
let shadowCheck = false;
const cacheCounts = { built: 0, reused: 0, uncached: 0, shownProjected: 0 };

/** @internal Every resolveLiveCell call also builds a fresh projection and throws when the answers differ. */
export function setCellLocationShadowCheck(enabled: boolean): void {
  shadowCheck = enabled;
}

/**
 * @internal How often resolveLiveCell rebuilt, reused or could not cache the projected tables, and
 * how often a fresh projection was made to tell whether the layout shows a story.
 */
export function cellLocationCacheCounts(): { built: number; reused: number; uncached: number; shownProjected: number } {
  return { ...cacheCounts };
}

/**
 * The innermost table cell holding `story`, as the position projection of its root finds it. The
 * projection and its tables are kept per engine and root until the engine's structure key changes:
 * a key that changes with every embed, table row/cell/story change, story creation or removal, and
 * with the document instance, but not with text deleted inside one paragraph. Engines without a
 * key project on every call. A story that is not itself a laid-out cell resolves to an outer cell
 * only while the layout shows it.
 */
export function resolveLiveCell(engine: DocxWorkerCommandEngine, story: string): YrsCellLoc | null {
  const root = rootOf(story);
  if (story === root) return null;
  const key = typeof engine.cellStructureKey === 'function' ? engine.cellStructureKey() : null;
  let projected: ProjectedCells;
  if (key === null) {
    cacheCounts.uncached++;
    projected = projectedCells(engine, root);
  } else {
    let roots = projectedTables.get(engine);
    if (!roots) projectedTables.set(engine, roots = new Map());
    const cached = roots.get(root);
    if (cached?.key === key) {
      cacheCounts.reused++;
      projected = cached;
    } else {
      cacheCounts.built++;
      projected = projectedCells(engine, root);
      roots.set(root, { key, ...projected });
    }
  }
  const { tables } = projected;
  const located = cellIn(tables, story);
  const shown = !!located && shownStory(engine, root, tables, story, projected.projection);
  if (shadowCheck && key !== null) {
    const fresh = projectedCells(engine, root);
    const freshLocated = cellIn(fresh.tables, story);
    const start = firstParagraphStart(engine, story);
    const freshShown = !!freshLocated && (isCellOf(fresh.tables, story) || (!!start && fresh.projection?.positionForLoc(start) != null));
    if (JSON.stringify([freshLocated, freshShown]) !== JSON.stringify([located, shown])) {
      throw new Error(`cell location cache differs for ${story}: ${JSON.stringify([located, shown])} != ${JSON.stringify([freshLocated, freshShown])}`);
    }
  }
  return shown ? located : null;
}

function validPayload(value: unknown): value is TablePayload {
  return !!value && typeof value === 'object' && !isUnavailableTablePayload(value) &&
    Array.isArray((value as TablePayload).rows);
}

function anchorsOf(engine: DocxWorkerCommandEngine, story: string, tableIndex: number) {
  if (typeof engine.tablePayload !== 'function') return null;
  const payload = engine.tablePayload(story, tableIndex);
  if (!validPayload(payload) || payload.rows.length === 0) return null;
  const { anchors, columns } = tableAnchors(payload);
  if (columns === 0) return null;
  return { payload, anchors, columns };
}

interface CellSpan { row: number; column: number; rowspan: number; colspan: number }

/**
 * Two cells whose range covers rows `top`..`bottom` and columns `left`..`right`. The engine keeps only where the two
 * cells start, so a merged corner cell can stand for too few or too many lines: the pair taken reaches no cell outside
 * the wanted lines and misses as few inside them as possible. Cells the engine adds for a merged cell count as reached.
 * The range always holds the cell at `at`, where the caret is: a command drops a range without the caret.
 */
function cornerCells(
  anchors: readonly CellSpan[], at: YrsCellLoc, top: number, bottom: number, left: number, right: number
): YrsTableRange | null {
  const meets = (cell: CellSpan, r0: number, r1: number, c0: number, c1: number) =>
    cell.row <= r1 && cell.row + cell.rowspan > r0 && cell.column <= c1 && cell.column + cell.colspan > c0;
  const wanted = anchors.filter((cell) => meets(cell, top, bottom, left, right));
  const inside = wanted.filter((cell) => cell.row >= top && cell.row + cell.rowspan <= bottom + 1 &&
    cell.column >= left && cell.column + cell.colspan <= right + 1);
  const own = anchors.find((cell) => meets(cell, at.row, at.row, at.column, at.column));
  if (!own) return null;
  const corners = new Set<CellSpan>();
  for (const cells of [wanted, inside]) {
    if (!cells.length) continue;
    for (const down of [1, -1]) {
      for (const across of [1, -1]) {
        const rows = (a: CellSpan, b: CellSpan) => down * (a.row - b.row);
        const columns = (a: CellSpan, b: CellSpan) => across * (a.column - b.column);
        corners.add(cells.reduce((best, cell) => (rows(cell, best) || columns(cell, best)) < 0 ? cell : best));
        corners.add(cells.reduce((best, cell) => (columns(cell, best) || rows(cell, best)) < 0 ? cell : best));
      }
    }
  }
  corners.add(own);
  const outside = (cell: CellSpan) => !meets(cell, top, bottom, left, right);
  let found: YrsTableRange | null = null;
  let most = 0;
  let spread = 0;
  for (const first of corners) {
    for (const last of corners) {
      if (last.row < first.row) continue;
      const covered = anchors.filter((cell) => meets(cell, first.row, last.row,
        Math.min(first.column, last.column), Math.max(first.column, last.column)));
      if (covered.some(outside)) continue;
      const range = { anchor: { ...at, row: first.row, column: first.column }, head: { ...at, row: last.row, column: last.column } };
      const grown = cellsInRange(anchors, range);
      if (!grown.includes(own)) continue;
      const reached = grown.some(outside) ? covered.length : grown.length;
      if (reached < most || (reached === most && covered.length <= spread)) continue;
      found = range;
      most = reached;
      spread = covered.length;
    }
  }
  return found;
}

/** The cells `target` covers from the cell `focused` to `reached`, a cell of the same table. */
export function tableRangeFor(
  engine: DocxWorkerCommandEngine, focused: YrsCellLoc, target: TableSelectionTarget, reached: YrsCellLoc
): YrsTableRange | null {
  if (reached.story !== focused.story || reached.tableIndex !== focused.tableIndex) return null;
  const resolved = anchorsOf(engine, focused.story, focused.tableIndex);
  if (!resolved) return null;
  const { payload, anchors, columns } = resolved;
  if (![focused, reached].every((at) => anchors.some((entry) => entry.row <= at.row && at.row < entry.row + entry.rowspan &&
    entry.column <= at.column && at.column < entry.column + entry.colspan))) return null;
  const [top, bottom] = target === 'row' ? [Math.min(focused.row, reached.row), Math.max(focused.row, reached.row)] : [0, payload.rows.length - 1];
  const [left, right] = target === 'column' ? [Math.min(focused.column, reached.column), Math.max(focused.column, reached.column)] : [0, columns - 1];
  return cornerCells(anchors, focused, top, bottom, left, right);
}

/** The first caret of a cell: its first block, entering a block control that comes before any paragraph. */
export function cellStart(engine: Pick<DocxWorkerCommandEngine, 'geometryReader'>, story: string): YrsLoc | null {
  for (const segment of engine.geometryReader.storySegments(story)) {
    if (segment.kind === 'pilcrow') break;
    if (segment.kind === 'embed' && segment.embedKind === 'blockSdt' && typeof segment.payload.story === 'string') {
      const inner = cellStart(engine, segment.payload.story);
      if (inner) return inner;
    }
  }
  const first = engine.geometryReader.paragraphSpans(story)[0];
  return first ? { story, paraId: first.paraId, offset: 0 } : null;
}

/** The selected range of two or more cells in the table holding the caret at `focus`. */
export function multiCellRange(engine: DocxWorkerCommandEngine, focus: YrsLoc): YrsTableRange | null {
  const active = readCellSelection(engine);
  if (!active || (active.anchor.row === active.head.row && active.anchor.column === active.head.column)) return null;
  const caret = resolveLiveCell(engine, focus.story);
  if (!caret || active.anchor.story !== caret.story || active.anchor.tableIndex !== caret.tableIndex ||
    active.head.story !== caret.story || active.head.tableIndex !== caret.tableIndex) return null;
  return active;
}

/** The whole text of each cell the multi-cell range at `focus` covers, an empty one only with `empty`, or null without a range. */
export function selectedCellRanges(engine: DocxWorkerCommandEngine, focus: YrsLoc, empty = false): YrsStoryRange[] | null {
  const active = readCellSelection(engine);
  if (!active || !cellSelectionContainsCaret(engine, active, focus.story) || !resolveLiveCell(engine, focus.story)) return null;
  return cellSelectionRanges({
    tablePayload: (story, index) => engine.tablePayload(story, index),
    paragraphSpans: (story) => engine.geometryReader.paragraphSpans(story),
  }, active, empty);
}

export function cellSelectionHeadPosition(engine: DocxWorkerCommandEngine, focus: YrsLoc): YrsLoc | null {
  const active = multiCellRange(engine, focus);
  if (!active) return null;
  const resolved = anchorsOf(engine, active.head.story, active.head.tableIndex);
  const head = resolved?.anchors.find((entry) => entry.row <= active.head.row && active.head.row < entry.row + entry.rowspan &&
    entry.column <= active.head.column && active.head.column < entry.column + entry.colspan);
  return head ? cellStart(engine, head.story) : null;
}

export function cellsForCaret(engine: DocxWorkerCommandEngine, story: string): YrsTableRange | null {
  const cell = resolveLiveCell(engine, story);
  return cell ? { anchor: cell, head: { ...cell } } : null;
}

interface CommonTable {
  story: string;
  tableIndex: number;
  anchor: { row: number; column: number; story: string };
  head: { row: number; column: number; story: string };
}

function commonTableFor(engine: DocxWorkerCommandEngine, first: string, second: string): CommonTable | null {
  if (first === second || rootOf(first) !== rootOf(second)) return null;
  const root = rootOf(first);
  const projection = createYrsPositionProjection(engine.geometryReader, root);
  if (!projection) return null;
  const tables = projection.allTables();
  if (!shownStory(engine, root, tables, first) || !shownStory(engine, root, tables, second)) return null;
  let best: { story: string; tableIndex: number } | null = null;
  for (const table of tables) {
    const holds = (story: string) => table.cells.some((cell) => cell.story === story || story.startsWith(`${cell.story}:`));
    if (!holds(first) || !holds(second)) continue;
    if (!best || table.story.length > best.story.length) best = { story: table.story, tableIndex: table.tableIndex };
  }
  if (!best) return null;
  const resolved = anchorsOf(engine, best.story, best.tableIndex);
  if (!resolved) return null;
  const map = (story: string) => resolved.anchors.find((entry) => entry.story === story) ??
    resolved.anchors.find((entry) => story.startsWith(`${entry.story}:`));
  const anchor = map(first);
  const head = map(second);
  if (!anchor || !head || anchor.story === head.story) return null;
  return {
    ...best,
    anchor: { row: anchor.row, column: anchor.column, story: anchor.story },
    head: { row: head.row, column: head.column, story: head.story },
  };
}

export interface PointerCellRange {
  cells: YrsTableRange;
  textAnchor: YrsLoc;
}

export function resolvePointerCellRange(
  engine: DocxWorkerCommandEngine, anchorAt: YrsLoc, hitAt: YrsLoc
): PointerCellRange | null {
  const common = commonTableFor(engine, anchorAt.story, hitAt.story);
  if (!common) return null;
  const active = readCellSelection(engine);
  const sameTable = !!active && active.anchor.story === common.story && active.anchor.tableIndex === common.tableIndex &&
    active.head.story === common.story && active.head.tableIndex === common.tableIndex;
  const anchor: YrsCellLoc = sameTable && active
    ? active.anchor
    : { story: common.story, tableIndex: common.tableIndex, row: common.anchor.row, column: common.anchor.column };
  const resolved = anchorsOf(engine, common.story, common.tableIndex);
  const covering = resolved?.anchors.find((entry) => entry.row <= anchor.row && anchor.row < entry.row + entry.rowspan &&
    entry.column <= anchor.column && anchor.column < entry.column + entry.colspan);
  const coveringStory = covering?.story ?? common.anchor.story;
  const textAnchor = anchorAt.story === coveringStory ? anchorAt : (cellStart(engine, coveringStory) ?? anchorAt);
  return {
    cells: {
      anchor,
      head: { story: common.story, tableIndex: common.tableIndex, row: common.head.row, column: common.head.column },
    },
    textAnchor,
  };
}

export function shiftArrowCellDelta(
  unit: string, direction: string
): { dRow: number; dCol: number } | null {
  if ((unit === 'character' || unit === 'word') && (direction === 'backward' || direction === 'forward')) {
    return { dRow: 0, dCol: direction === 'forward' ? 1 : -1 };
  }
  if ((unit === 'line' || unit === 'paragraph') && (direction === 'up' || direction === 'down')) {
    return { dRow: direction === 'down' ? 1 : -1, dCol: 0 };
  }
  return null;
}

export interface ShiftArrowCellRange {
  selection: DocxCommandSelection;
  cells: YrsTableRange;
  goalX?: number;
}

export function resolveShiftArrowCellRange(
  engine: DocxWorkerCommandEngine,
  base: DocxCommandSelection,
  moved: YrsLoc,
  unit: string,
  direction: string,
  goalX?: number
): ShiftArrowCellRange | null {
  if (unit === 'page') {
    let pointer = resolvePointerCellRange(engine, base.anchor, moved);
    if (!pointer && base.anchor.story !== moved.story) {
      const cell = resolveLiveCell(engine, moved.story);
      const resolved = cell && base.anchor.story === cell.story ? anchorsOf(engine, cell.story, cell.tableIndex) : null;
      const edge = direction === 'down' ? resolved?.anchors[0] : resolved?.anchors.at(-1);
      const at = edge ? cellStart(engine, edge.story) : null;
      if (cell && edge && at) {
        pointer = {
          textAnchor: at,
          cells: {
            anchor: { story: cell.story, tableIndex: cell.tableIndex, row: edge.row, column: edge.column },
            head: cell,
          },
        };
      }
    }
    return pointer ? {
      selection: { anchor: pointer.textAnchor, focus: pointer.textAnchor }, cells: pointer.cells, goalX,
    } : null;
  }
  const delta = shiftArrowCellDelta(unit, direction);
  const caret = delta ? resolveLiveCell(engine, base.focus.story) : null;
  if (!delta || !caret) return null;
  const active = readCellSelection(engine);
  const sameTable = !!active && active.anchor.story === caret.story && active.anchor.tableIndex === caret.tableIndex &&
    active.head.story === caret.story && active.head.tableIndex === caret.tableIndex;
  const multi = !!sameTable && !!active &&
    (active.anchor.row !== active.head.row || active.anchor.column !== active.head.column);
  const leftCell = moved.story !== base.focus.story;
  const stuck = !leftCell && moved.paraId === base.focus.paraId && moved.offset === base.focus.offset;
  if (!multi && !leftCell && !stuck) return null;
  const resolved = anchorsOf(engine, caret.story, caret.tableIndex);
  if (!resolved) return null;
  const anchor: YrsCellLoc = multi && active
    ? active.anchor
    : { story: caret.story, tableIndex: caret.tableIndex, row: caret.row, column: caret.column };
  const start: YrsCellLoc = multi && active ? active.head : anchor;
  const head: YrsCellLoc = {
    ...start,
    row: Math.max(0, Math.min(resolved.payload.rows.length - 1, start.row + delta.dRow)),
    column: Math.max(0, Math.min(resolved.columns - 1, start.column + delta.dCol)),
  };
  const covering = resolved.anchors.find((entry) => entry.row <= anchor.row && anchor.row < entry.row + entry.rowspan &&
    entry.column <= anchor.column && anchor.column < entry.column + entry.colspan);
  const coveringStory = covering?.story;
  const at = coveringStory && base.anchor.story === coveringStory
    ? base.anchor
    : (coveringStory ? cellStart(engine, coveringStory) : null);
  if (!at) return null;
  const selection = { anchor: at, focus: at };
  return { selection, cells: { anchor, head }, ...(direction === 'up' || direction === 'down' ? { goalX } : {}) };
}
