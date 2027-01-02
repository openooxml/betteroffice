import type { YrsCellLoc, YrsLoc, YrsStickyPosition, YrsStorySegment, YrsTableRange } from './index';
import type { ResidentEngineSession } from './residentEngineSession';
import { positionSegments } from './residentPositionSegments';
import type { DocxCommandSelection } from './residentCommandProtocol';
import type { RetainedFrame } from '../layout/render/frameDelta';
import { cellsInRange } from './storyPlainText';
import { createYrsPositionProjection, type YrsProjectedTable } from './yrsPositionProjection';
import type { DisplayListHitRegion, DisplayListRect } from '../layout/render/displayListQueries';
import { deriveDisplayListSelectedCellRects, type DisplayListSelectedCellSpec, type DisplayListTableRegion } from '../layout/render/displayListTables';
import { findImagePrimitiveByDocPos } from '../layout/render/displayListImages';
import { rootOf } from './residentCommandTableSelection';
import type { DisplayList, DisplayPrimitive } from '../layout/render/displayList';
import { cellStart } from './residentCommandTableSelection';

export interface ResidentObjectRect {
  pageId: string;
  pageIndex: number;
  x: number;
  y: number;
  width: number;
  height: number;
  /** Table cells only: this box is a header row's copy on a continuation page. */
  repeatedHeader?: boolean;
}

export interface ResidentObjectGeometry {
  handle: string;
  kind: 'text' | 'cell' | 'image';
  story: string;
  rects: ResidentObjectRect[];
  /** Images only: anchored to the page rather than flowing with the text. */
  floating?: boolean;
  /** Floating images only: painted behind the text, so text over them takes the pointer. */
  behindText?: boolean;
  /** Images only: the picture's aspect ratio is locked. */
  noChangeAspect?: boolean;
  rotation?: number;
  /** Images only: the worker selection covers exactly this picture's embed. */
  selected?: boolean;
  /** Image paint order within the page. */
  paintOrder?: number;
  /** Image anchored inside a cell or text box. */
  nested?: boolean;
  /** Cells only: where the cell sits in its table's grid. */
  cell?: ResidentCellPlacement;
}

export interface ResidentCellPlacement {
  /** Identifies the table within the document: its story and index there. */
  table: string;
  row: number;
  column: number;
  rowspan: number;
  colspan: number;
  /** Grid columns of the whole table. */
  columns: number;
  /** Whether the cell's boxes are its real edges rather than an estimate from its content. */
  exact: boolean;
}

export function residentCellPlacement(
  table: { story: string; tableIndex: number; cells: ReadonlyArray<{ column: number; colspan: number }> },
  cell: { row: number; column: number; rowspan: number; colspan: number },
  exact: boolean
): ResidentCellPlacement {
  return { table: `${table.story}#${table.tableIndex}`, row: cell.row, column: cell.column, rowspan: cell.rowspan,
    colspan: cell.colspan, columns: Math.max(0, ...table.cells.map(entry => entry.column + entry.colspan)),
    exact };
}

/** The text column of the page a box stands in, counted from 0, of a table that goes on in the next one there. */
const placeOf = (box: object): { place?: number } => {
  const { place } = box as { place?: number };
  return place === undefined ? {} : { place };
};

/** Which way the columns of a table run and which side of it moves with its width, where the engine says so. */
const directionOf = (table: object) => {
  const { rightToLeft, growsLeft } = table as { rightToLeft?: boolean; growsLeft?: boolean };
  return { ...(rightToLeft ? { rightToLeft } : {}), ...(growsLeft ? { growsLeft } : {}) };
};

/** The engine names the grid column beside the published one in a table with a row that skips columns. */
type GridCell = { column: number; gridColumn?: number };

/** The column a cell is drawn in: `column` counts from the first cell of its row, also where the row skips columns. */
const gridColumn = (cell: GridCell): number => cell.gridColumn ?? cell.column;

export function isFloatingImagePayload(payload: Record<string, unknown>): boolean {
  const wrap = payload.wrapType ?? payload.wrap;
  return payload.displayMode === 'float' || (typeof wrap === 'string' && wrap !== 'inline') || payload.position != null;
}

/** Whether layout positions the picture by its anchor; other wraps (Top and Bottom, for one) flow with the text and ignore the offsets. */
export function isAnchoredImagePayload(payload: Record<string, unknown>): boolean {
  const wrap = payload.wrapType ?? payload.wrap;
  return payload.displayMode === 'float' || ['square', 'tight', 'through', 'behind', 'inFront'].includes(wrap as string);
}

/** Whether `selection` covers exactly the one embed at `at`. */
export function embedSelected(selection: DocxCommandSelection | null, at: YrsLoc): boolean {
  if (!selection) return false;
  const { anchor, focus } = selection;
  return anchor.story === at.story && focus.story === at.story && anchor.paraId === at.paraId && focus.paraId === at.paraId &&
    Math.min(anchor.offset, focus.offset) === at.offset && Math.max(anchor.offset, focus.offset) === at.offset + 1;
}

/** Whether `selection` covers exactly one picture, the only selection frame geometry marks on an object. */
export function selectsImage(engine: ResidentEngineSession, selection: DocxCommandSelection | null): boolean {
  if (!selection) return false;
  const { anchor, focus } = selection;
  if (anchor.story !== focus.story || anchor.paraId !== focus.paraId || Math.abs(anchor.offset - focus.offset) !== 1 ||
    !engine.geometryReader.hasStory(anchor.story)) return false;
  return imageAt(engine, { story: anchor.story, paraId: anchor.paraId, offset: Math.min(anchor.offset, focus.offset) });
}

function imageAt(engine: ResidentEngineSession, at: YrsLoc): boolean {
  let offset = 0;
  const index = engine.geometryReader.paragraphSpans(at.story).findIndex(span => span.paraId === at.paraId);
  if (index < 0) return false;
  const found = positionSegments(engine, at.story, [index])[0]?.find(segment => {
    const start = offset;
    offset += segment.kind === 'text' ? segment.text.length : 1;
    return start === at.offset;
  });
  return found?.kind === 'embed' && found.embedKind === 'image';
}

export function imagePlacement(payload: Record<string, unknown>): Pick<ResidentObjectGeometry, 'floating' | 'behindText' | 'noChangeAspect' | 'rotation'> {
  const rotation = typeof payload.transform === 'string' ? Number(payload.transform.match(/rotate\(([-\d.]+)deg\)/)?.[1] ?? 0) : 0;
  const properties = { ...(payload.noChangeAspect === true ? { noChangeAspect: true } : {}), ...(rotation ? { rotation } : {}) };
  if (!isFloatingImagePayload(payload)) return { floating: false, ...properties };
  const position = payload.position as { behindDoc?: unknown } | null | undefined;
  return { floating: true, behindText: (payload.wrapType ?? payload.wrap) === 'behind' || position?.behindDoc === true, ...properties };
}

export interface ResidentFrameGeometry {
  version: string;
  frameEpoch: number;
  layoutRevision: number;
  selection: ResidentObjectRect[];
  objects: ResidentObjectGeometry[];
  unbuiltPages: number[];
}

interface ObjectTarget {
  kind: ResidentObjectGeometry['kind'];
  position: YrsStickyPosition;
  paraId: string;
  story: string;
}

function identity(position: YrsStickyPosition): string {
  return JSON.stringify([position.story, Array.from(position.encoded)]);
}

/** The handle of an object says where it is, so a worker that takes over from a lost one reads the handles that one gave out. */
export function objectHandle(engine: ResidentEngineSession, kind: ObjectTarget['kind'], at: YrsLoc, identityAt = at): string {
  const { story, encoded } = engine.encodeStickyPosition(identityAt);
  return JSON.stringify([kind, at.story, kind === 'text' ? at.paraId : '', story, ...encoded]);
}

function handleTarget(handle: string): ObjectTarget | null {
  let parts: unknown;
  try { parts = JSON.parse(handle); } catch { return null; }
  if (!Array.isArray(parts) || parts.length < 5) return null;
  const [kind, story, paraId, at, ...encoded] = parts as unknown[];
  if ((kind !== 'text' && kind !== 'cell' && kind !== 'image') || typeof story !== 'string' || typeof paraId !== 'string' || typeof at !== 'string' ||
    !encoded.every(byte => Number.isInteger(byte) && Number(byte) >= 0 && Number(byte) < 256)) return null;
  return { kind, story, paraId, position: { story: at, encoded: Uint8Array.from(encoded as number[]) } };
}

const projections = new WeakMap<ResidentEngineSession, { version: string; roots: Map<string, ReturnType<typeof createYrsPositionProjection>> }>();

/** The projection of `root`, kept until the document changes: every step of a drag over cells reads it several times. */
function projectionOf(engine: ResidentEngineSession, root: string): ReturnType<typeof createYrsPositionProjection> {
  const version = engine.proposalEngine.version();
  let kept = projections.get(engine);
  if (kept?.version !== version) projections.set(engine, kept = { version, roots: new Map() });
  let projection = kept.roots.get(root);
  if (projection === undefined) kept.roots.set(root, projection = createYrsPositionProjection(engine.geometryReader, root));
  return projection;
}

/** Where `table` stands: in the paragraph behind it, or without one at the start of its first cell with text, as the engine has it. */
function tablePlace(engine: ResidentEngineSession, projection: NonNullable<ReturnType<typeof createYrsPositionProjection>>, table: YrsProjectedTable): YrsLoc | null {
  const behind = projection.blockBoundaryAt(table.start);
  if (behind) return behind;
  for (const { story } of table.cells) {
    const first = engine.geometryReader.hasStory(story) ? engine.geometryReader.paragraphSpans(story)[0] : undefined;
    if (first) return { story, paraId: first.paraId, offset: 0 };
  }
  return null;
}

function resolveCell(engine: ResidentEngineSession, story: string): { at: YrsLoc; cell: YrsCellLoc } | null {
  const root = rootOf(story);
  const projection = projectionOf(engine, root);
  if (!projection) return null;
  for (const table of projection.allTables()) {
    const cell = table.cells.find(candidate => candidate.story === story);
    if (!cell) continue;
    const at = tablePlace(engine, projection, table);
    return at ? { at, cell: { story: table.story, tableIndex: table.tableIndex, row: cell.row, column: cell.column } } : null;
  }
  return null;
}

export function resolveResidentObject(engine: ResidentEngineSession, handle: string): (YrsLoc & { kind: ObjectTarget['kind']; cell?: YrsCellLoc }) | null {
  const target = handleTarget(handle);
  if (!target) return null;
  if (!engine.geometryReader.hasStory(target.story) || !engine.geometryReader.hasStory(target.position.story)) return null;
  if (target.kind !== 'image') {
    if (target.kind === 'cell') {
      const start = cellStart(engine, target.story);
      const cell = resolveCell(engine, target.story);
      if (!start || !cell || identity(engine.encodeStickyPosition(cell.at)) !== identity(target.position)) return null;
      return { ...start, kind: target.kind, cell: cell.cell };
    }
    const paragraph = engine.geometryReader.paragraphSpans(target.story).find(span => span.paraId === target.paraId);
    if (!paragraph) return null;
    const at = { story: target.story, paraId: paragraph.paraId, offset: paragraph.length };
    if (identity(engine.encodeStickyPosition(at)) !== identity(target.position)) return null;
    return { story: target.story, paraId: paragraph.paraId, offset: 0, kind: target.kind };
  }
  const at = engine.resolveStickyPosition(target.position);
  if (!at || !engine.geometryReader.hasStory(at.story)) return null;
  if (identity(engine.encodeStickyPosition(at)) !== identity(target.position)) return null;
  if (target.kind === 'image' && !imageAt(engine, at)) return null;
  return { ...at, kind: target.kind };
}

type ResidentParagraphGeometry = ReturnType<ResidentEngineSession['storyGeometry']>['paragraphs'][number];

/** Display position of story offset `offset` in `paragraph`, past the content of its inline controls. */
function displayPosition(paragraph: ResidentParagraphGeometry, offset: number): number {
  let position = paragraph.from + Math.max(0, offset - paragraph.leading);
  for (const control of paragraph.controls ?? []) if (control.offset < offset) position += control.to - control.from - 1;
  return position;
}

function builtStoryRanges(frame: RetainedFrame): Map<string, Array<[number, number]>> {
  const roots = new Map<string, Array<[number, number]>>();
  const add = (root: string, primitives: readonly DisplayPrimitive[], span?: [number, number]) => {
    let from = span?.[0] ?? Infinity;
    let to = span?.[1] ?? -Infinity;
    for (const primitive of primitives) {
      from = Math.min(from, primitive.fragmentDocStart ?? primitive.docStart ?? Infinity);
      to = Math.max(to, primitive.fragmentDocEnd ?? primitive.docEnd ?? primitive.docStart ?? -Infinity);
    }
    if (!Number.isFinite(from) || !Number.isFinite(to)) return;
    const ranges = roots.get(root) ?? [];
    ranges.push([from, to]);
    roots.set(root, ranges);
  };
  for (const page of frame.displayList.pages) {
    if (page.unbuilt) continue;
    add('body', page.primitives, page.positionSpan);
    for (const region of [page.header, page.footer]) if (region) add(`hf:${region.rId}`, region.primitives);
    for (const area of page.noteAreas ?? []) {
      const kind = area.kind ?? 'footnote';
      const notes = new Map<string, DisplayPrimitive[]>();
      for (const primitive of area.primitives ?? []) {
        const id = primitive.groupId?.match(/^(footnote|endnote)-(\d+)$/)?.[2];
        if (id === undefined) continue;
        const primitives = notes.get(id) ?? [];
        primitives.push(primitive);
        notes.set(id, primitives);
      }
      for (const [id, primitives] of notes) add(`${kind === 'footnote' ? 'fn' : 'en'}:${id}`, primitives);
    }
  }
  return roots;
}

/** Where the tables of `root` are drawn; the primitives of a note stand in for those of its page. */
function drawnTables(frame: RetainedFrame, root: string): { list: DisplayList; regions: DisplayListTableRegion[] } {
  const [prefix, id] = root.split(':');
  if (prefix === 'hf') return { list: frame.displayList, regions: [{ kind: 'header', rId: id }, { kind: 'footer', rId: id }] };
  if (prefix !== 'fn' && prefix !== 'en') return { list: frame.displayList, regions: [{ kind: 'body' }] };
  const noteKind = prefix === 'fn' ? 'footnote' : 'endnote';
  return { list: { ...frame.displayList,
    pages: frame.displayList.pages.map(page => ({ ...page,
      primitives: (page.noteAreas ?? []).filter(area => (area.kind ?? 'footnote') === noteKind)
        .flatMap(area => (area.primitives ?? []).filter(primitive => primitive.groupId === `${noteKind}-${id}`)),
    })),
  }, regions: [{ kind: 'body' }] };
}

/** Page-local boxes of a multi-cell range; null when no multi-cell range is active. */
export function readResidentCellSelectionRects(
  engine: ResidentEngineSession, frame: RetainedFrame, range: YrsTableRange | null
): DisplayListRect[] | null {
  if (!range || range.anchor.story !== range.head.story || range.anchor.tableIndex !== range.head.tableIndex ||
    (range.anchor.row === range.head.row && range.anchor.column === range.head.column)) return null;
  const root = rootOf(range.anchor.story);
  if (!engine.geometryReader.hasStory(root)) return [];
  const table = projectionOf(engine, root)?.allTables()
    .find((entry) => entry.story === range.anchor.story && entry.tableIndex === range.anchor.tableIndex);
  if (root !== 'body' && table?.cells.some((cell) => cell.gridColumn !== cell.column)) return [];
  const cells = (table?.cells ?? []).map((cell) => ({ ...cell, column: cell.gridColumn }));
  const covering = (at: YrsCellLoc) => cells.find((cell) => cell.row <= at.row && at.row < cell.row + cell.rowspan &&
    cell.column <= at.column && at.column < cell.column + cell.colspan);
  const anchorCell = covering(range.anchor);
  const headCell = covering(range.head);
  if (!anchorCell || !headCell) return [];
  const { list, regions } = drawnTables(frame, root);
  const ranges: Array<[number, number]> = [];
  for (const page of list.pages) {
    if (page.unbuilt) continue;
    let from = Infinity;
    let to = -Infinity;
    for (const { kind, rId } of regions) {
      const band = kind === 'header' || kind === 'footer' ? page[kind] : undefined;
      for (const primitive of rId === undefined ? page.primitives : band?.rId === rId ? band.primitives : []) {
        from = Math.min(from, primitive.fragmentDocStart ?? primitive.docStart ?? Infinity);
        to = Math.max(to, primitive.fragmentDocEnd ?? primitive.docEnd ?? primitive.docStart ?? -Infinity);
      }
    }
    if (Number.isFinite(from) && Number.isFinite(to)) ranges.push([from, to]);
  }
  if (!ranges.length) return [];
  const projected = engine.storyGeometry(root, ranges);
  const display = projected.tables.find((entry) =>
    entry.cells.some((cell) => cell.story === anchorCell.story) &&
    entry.cells.some((cell) => cell.story === headCell.story));
  if (!display) return [];
  const drawn = new Map(display.cells.map((cell) => [cell.story, gridColumn(cell)]));
  const specs: DisplayListSelectedCellSpec[] = cellsInRange(cells, range)
    .map((cell) => ({
      tableKey: String(display.from), row: cell.row, col: drawn.get(cell.story) ?? cell.column, rowSpan: cell.rowspan, colSpan: cell.colspan,
    }));
  const tableKeyOf = (position: number | undefined) => position === undefined ? null
    : projected.tables.find((entry) => entry.from <= position && position < entry.to)?.from.toString() ?? null;
  return regions.flatMap((region) => deriveDisplayListSelectedCellRects(list, specs, tableKeyOf, region))
    .filter((box) => frame.pages[box.pageIndex] && !frame.pages[box.pageIndex]!.page.unbuilt)
    .map((box) => ({ pageIndex: box.pageIndex, x: box.x, y: box.y, width: box.w, height: box.h }));
}

export function residentImagePaintOrders(frame: RetainedFrame): Map<DisplayPrimitive, number> {
  const orders = new Map<DisplayPrimitive, number>();
  for (const page of frame.displayList.pages) {
    const watermarkCount = Math.min(page.watermarkPrimitiveCount ?? 0, page.primitives.length);
    let order = 0;
    const add = (primitive: DisplayPrimitive) => { if (primitive.kind === 'image') orders.set(primitive, order++); };
    page.primitives.slice(0, watermarkCount).forEach(add);
    for (const region of [page.header, page.footer]) region?.primitives.forEach(add);
    page.primitives.slice(watermarkCount).forEach(add);
  }
  return orders;
}

export async function readResidentFrameGeometry(
  engine: ResidentEngineSession, frame: RetainedFrame, selection: DocxCommandSelection | null, layoutRevision: number
): Promise<ResidentFrameGeometry> {
  const objects: ResidentObjectGeometry[] = [];
  const paintOrders = residentImagePaintOrders(frame);
  let selected: ResidentObjectRect[] = [];
  const selectionRoot = selection && selection.anchor.story === selection.focus.story
    ? rootOf(selection.anchor.story) : null;
  const located = (rects: DisplayListRect[]): ResidentObjectRect[] => rects
    .filter(rect => frame.pages[rect.pageIndex] && !frame.pages[rect.pageIndex]!.page.unbuilt)
    .map(rect => ({ ...rect, pageId: frame.pages[rect.pageIndex]!.pageId.toString() }));
  for (const [root, ranges] of [...builtStoryRanges(frame)].sort(([a], [b]) => a < b ? -1 : a > b ? 1 : 0)) {
    if (!engine.geometryReader.hasStory(root)) continue;
    const projected = engine.storyGeometry(root, ranges, selectionRoot === root && selection
      ? [selection.anchor, selection.focus] : undefined);
    const [prefix, id] = root.split(':');
    const spans: Array<[number, number]> = projected.paragraphs.map(paragraph => [paragraph.from, paragraph.to]);
    const range = projected.selection && projected.selection[0] !== projected.selection[1]
      ? [Math.min(...projected.selection), Math.max(...projected.selection)] as [number, number] : null;
    if (range) spans.push(range);
    const regions: Array<[DisplayListHitRegion, string]> = root === 'body' ? [['body', '']]
      : prefix === 'hf' ? [['header', id!], ['footer', id!]] : [[prefix === 'fn' ? 'footnote' : 'endnote', String(Number(id))]];
    const answered = regions.map(([region, part]) => engine.storyRangeRects(region, part, spans));
    const rects = (index: number) => located(answered.flatMap(batch => batch[index] ?? []));
    if (range) selected = rects(spans.length - 1);
    const tables = projected.tables;
    const cells = tables.flatMap(table => table.cells.map(cell => ({
      tableKey: String(table.from), row: cell.row, col: gridColumn(cell),
      rowSpan: cell.rowspan, colSpan: cell.colspan,
    })));
    const tableKeyOf = (position: number | undefined) => position === undefined ? null
      : tables.find(table => table.from <= position && position < table.to)?.from.toString() ?? null;
    const { list, regions: tableRegions } = drawnTables(frame, root);
    const cellGeometry = new Map<string, ResidentObjectRect[]>();
    const estimated = new Set<string>();
    for (const region of tableRegions) for (const box of deriveDisplayListSelectedCellRects(list, cells, tableKeyOf, region)) {
      const key = `${box.tableKey}:${box.row}:${box.col}`;
      if (!box.exact) estimated.add(key);
      const bounds = cellGeometry.get(key) ?? [];
      bounds.push({ pageId: frame.pages[box.pageIndex]!.pageId.toString(), pageIndex: box.pageIndex,
        x: box.x, y: box.y, width: box.w, height: box.h, ...(box.repeatedHeader ? { repeatedHeader: true } : {}), ...placeOf(box) });
      cellGeometry.set(key, bounds);
    }
    const gridColumns = new Map(tables.map((table) => [table, Math.max(0, ...table.cells.map(cell => gridColumn(cell) + cell.colspan))]));
    for (const table of tables) for (const cell of table.cells) {
      const key = `${table.from}:${cell.row}:${gridColumn(cell)}`;
      const boxes = cellGeometry.get(key) ?? [];
      if (boxes.length) objects.push({ kind: 'cell', story: cell.story,
        handle: objectHandle(engine, 'cell', { story: cell.story, paraId: cell.paraId, offset: 0 }, table.at), rects: boxes,
        cell: Object.assign(residentCellPlacement(table, cell, !estimated.has(key)),
          (cell as GridCell).gridColumn === undefined ? {} : { grid: { column: gridColumn(cell), columns: gridColumns.get(table)! } },
          directionOf(table)) });
    }
    const imageStarts: number[] = [];
    if (root === 'body' || prefix === 'hf') for (const page of frame.displayList.pages) {
      const bands = root === 'body' ? [page.primitives]
        : [page.header, page.footer].flatMap(band => band && band.rId === id ? [band.primitives] : []);
      for (const primitive of bands.flat()) if (primitive.kind === 'image' && primitive.docStart !== undefined) imageStarts.push(primitive.docStart);
    }
    const byStory = new Map<string, ResidentParagraphGeometry[]>();
    for (const paragraph of projected.paragraphs) {
      if (!imageStarts.some(start => start >= paragraph.from && start <= paragraph.to)) continue;
      const group = byStory.get(paragraph.story);
      if (group) group.push(paragraph);
      else byStory.set(paragraph.story, [paragraph]);
    }
    const segments = new Map<ResidentParagraphGeometry, YrsStorySegment[]>();
    for (const [story, paragraphs] of byStory) {
      const read = positionSegments(engine, story, paragraphs.map(paragraph => paragraph.index));
      paragraphs.forEach((paragraph, index) => segments.set(paragraph, read[index] ?? []));
    }
    for (const [index, paragraph] of projected.paragraphs.entries()) {
      const { story, paraId } = paragraph;
      let offset = 0;
      for (const segment of segments.get(paragraph) ?? []) {
        const at = { story, paraId, offset };
        offset += segment.kind === 'text' ? segment.text.length : 1;
        if (segment.kind !== 'embed' || segment.embedKind !== 'image') continue;
        const position = displayPosition(paragraph, at.offset);
        const image = root === 'body' || prefix === 'hf'
          ? findImagePrimitiveByDocPos(frame.displayList, position, prefix === 'hf' ? 'header' : 'body', id)
            ?? (prefix === 'hf' ? findImagePrimitiveByDocPos(frame.displayList, position, 'footer', id) : null) : null;
        if (image) objects.push({ kind: 'image', story, handle: objectHandle(engine, 'image', at),
          rects: [{ pageIndex: image.pageIndex, x: image.primitive.x, y: image.primitive.y, width: image.primitive.w,
            height: image.primitive.h, pageId: frame.pages[image.pageIndex]!.pageId.toString() }],
          ...imagePlacement(segment.payload), ...(embedSelected(selection, at) ? { selected: true } : {}), paintOrder: paintOrders.get(image.primitive), ...(story !== root ? { nested: true } : {}) });
      }
      const boxes = rects(index);
      if (boxes.length) objects.push({ kind: 'text', story,
        handle: objectHandle(engine, 'text', { story, paraId, offset: 0 }, { story, paraId, offset: paragraph.length }), rects: boxes });
    }
  }
  return { version: engine.proposalEngine.version(), frameEpoch: frame.frameEpoch, layoutRevision,
    selection: selected, objects, unbuiltPages: frame.pages.filter(page => page.page.unbuilt).map(page => page.pageIndex) };
}
