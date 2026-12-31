import type { PeerlessFrameGeometry } from './viewStore';

/** Layout px left of a table that select its rows, when the table does not start at the page's text edge. */
const ROW_ZONE_PX = 24;
/** Screen px above and below a table's top border that select its columns; zoomed out, no more layout px than that. */
const COLUMN_ZONE_ABOVE_PX = 6;
const COLUMN_ZONE_BELOW_PX = 3;
/** Layout px a table may sit from the page's text edge and still own the whole page margin beside it. */
const TEXT_EDGE_PX = 16;

type TableObject = NonNullable<PeerlessFrameGeometry['objects']>['objects'][number];
type Box = Pick<TableObject['rects'][number], 'x' | 'y' | 'width' | 'height' | 'repeatedHeader'>;
/** Where a drag began, on its page. */
type Press = { pageIndex: number; x: number; y: number };

/** @internal The cells one table paints on one page, in page-local layout px. */
export interface TableSelectFragment {
  table: string;
  pageIndex: number;
  left: number;
  top: number;
  right: number;
  bottom: number;
  /** The box of the cell a nested table sits in. */
  host?: Box;
  depth: number;
  cells: { handle: string; box: Box }[];
}

/** @internal A row or column the pointer names, by one of its cells. */
export interface TableSelectTarget {
  target: 'row' | 'column';
  table: string;
  cell: string;
  /** The page of a repeated header row the press named. */
  repeatedOn?: number;
}

/** @internal The body tables on `pageIndices`, innermost first. Empty while the geometry belongs to another frame. */
export function tableSelectFragments(geometry: PeerlessFrameGeometry | null | undefined, pageIndices: ReadonlySet<number>): TableSelectFragment[] {
  const objects = geometry?.objects;
  if (!objects || objects.version !== geometry.documentVersion || objects.frameEpoch !== geometry.frameEpoch ||
    objects.layoutRevision !== geometry.layoutRevision) return [];
  const fragments = new Map<string, TableSelectFragment>();
  const cells = objects.objects.filter(({ kind, cell, story }) => kind === 'cell' && cell?.exact && story.startsWith('body:'));
  const byStory = new Map(cells.map((object) => [object.story, object]));
  for (const { cell, handle, rects } of cells) {
    const { table } = cell!;
    const hostStory = table.slice(0, table.lastIndexOf('#'));
    for (const box of rects) {
      if (!pageIndices.has(box.pageIndex) || !(box.width > 0) || !(box.height > 0)) continue;
      const key = `${table}@${box.pageIndex}:${(box as { place?: number }).place ?? 0}`;
      const seen = fragments.get(key);
      if (seen) {
        seen.left = Math.min(seen.left, box.x);
        seen.top = Math.min(seen.top, box.y);
        seen.right = Math.max(seen.right, box.x + box.width);
        seen.bottom = Math.max(seen.bottom, box.y + box.height);
        seen.cells.push({ handle, box });
        continue;
      }
      const hosts = byStory.get(hostStory)?.rects.filter(({ pageIndex }) => pageIndex === box.pageIndex);
      const host = hosts?.find(({ x, width }) => box.x >= x && box.x < x + width) ?? hosts?.[0];
      fragments.set(key, { table, pageIndex: box.pageIndex, left: box.x, top: box.y, right: box.x + box.width, bottom: box.y + box.height,
        ...(host ? { host } : {}), depth: hostStory.split(':').length, cells: [{ handle, box }] });
    }
  }
  return [...fragments.values()].sort((a, b) => b.depth - a.depth);
}

/** The cell of `fragment` nearest `at` along `axis`; the smallest one there, so a merged cell does not hide the lines it covers. */
function cellAlong({ cells }: Pick<TableSelectFragment, 'cells'>, axis: 'x' | 'y', at: number): TableSelectFragment['cells'][number] {
  const size = axis === 'x' ? 'width' : 'height';
  let best = cells[0]!;
  let bestGap = Infinity;
  for (const cell of cells) {
    const start = cell.box[axis];
    const gap = Math.max(start - at, at - start - cell.box[size], 0);
    if (gap < bestGap || (gap === bestGap && cell.box[size] < best.box[size])) {
      best = cell;
      bestGap = gap;
    }
  }
  return best;
}

const contains = ({ left, top, right, bottom }: TableSelectFragment, x: number, y: number) => x >= left && x < right && y >= top && y < bottom;

/**
 * @internal The row or column selected by a press at page-local `x`, `y`: beside a table for its rows, along its
 * top border for its columns. `pixel` is one screen px in layout px, `textLeft` the left edge of the page's text,
 * `lineAt` the caret of the text nearest to the point when that text's line is level with it. A line centred below the
 * border is the table's own first one, whose caret may reach a little above the border; its letters keep their clicks.
 */
export function tableSelectAt(fragments: readonly TableSelectFragment[], pageIndex: number, x: number, y: number,
  pixel: number, textLeft: number | undefined, lineAt: () => { x: number; y: number; height: number } | null = () => null): TableSelectTarget | null {
  const onPage = fragments.filter((fragment) => fragment.pageIndex === pageIndex);
  const zone = Math.min(pixel, 1);
  for (const fragment of onPage) {
    const { table, left, right, top, bottom, host, depth } = fragment;
    // Only the table around a nested one, of a lower depth, may lie under its zones.
    if (onPage.some((other) => other !== fragment && other.depth >= depth && contains(other, x, y))) continue;
    if (x >= left && x <= right && y >= Math.max(top - COLUMN_ZONE_ABOVE_PX * zone, host?.y ?? 0) && y <= top + COLUMN_ZONE_BELOW_PX * zone) {
      const line = lineAt();
      const onText = !!line && (y > top ? Math.abs(x - line.x) <= line.height / 2 : line.y + line.height / 2 < top);
      if (!onText) return { target: 'column', table, cell: cellAlong(fragment, 'x', x).handle };
    }
    const edge = host ? host.x : textLeft !== undefined && left <= textLeft + TEXT_EDGE_PX ? 0 : left - ROW_ZONE_PX;
    if (x < left && x >= edge && y >= top && y <= bottom) {
      const line = lineAt();
      // Text beside a floating table keeps its clicks: over a letter the caret is at most half a letter to the left.
      if (!line || line.x >= left || x - line.x > line.height / 2) {
        const { handle, box } = cellAlong(fragment, 'y', y);
        return { target: 'row', table, cell: handle, ...(box.repeatedHeader ? { repeatedOn: pageIndex } : {}) };
      }
    }
  }
  return null;
}

/**
 * The part of `table` on `pageIndex`, or on the page nearest to it that has one. Of the parts in several text columns of
 * that page it is the one where the drag began, on another page the nearest; the zone that selects its rows counts as its own.
 */
function nearestFragment(fragments: readonly TableSelectFragment[], table: string, pageIndex: number, x: number, y: number, began?: Press): TableSelectFragment | undefined {
  const own = fragments.filter((fragment) => fragment.table === table);
  const page = own.reduce((best, fragment) => Math.abs(fragment.pageIndex - pageIndex) < Math.abs(best - pageIndex) ? fragment.pageIndex : best, own[0]?.pageIndex ?? 0);
  const at = began?.pageIndex === page ? began : { pageIndex, x, y };
  const away = ({ left, top, right, bottom }: TableSelectFragment) => Math.hypot(Math.max(left - ROW_ZONE_PX - at.x, at.x - right, 0),
    at.pageIndex === page ? Math.max(top - at.y, at.y - bottom, 0) : 0);
  return own.filter((fragment) => fragment.pageIndex === page).reduce<TableSelectFragment | undefined>((best, fragment) => best && away(best) <= away(fragment) ? best : fragment, undefined);
}

/** `y` on the page of `fragment`: its end or its start for a point on a page after or before it. */
const yBeside = (fragment: TableSelectFragment, pageIndex: number, y: number) =>
  pageIndex === fragment.pageIndex ? y : pageIndex > fragment.pageIndex ? fragment.bottom : fragment.top;

/** @internal The cell a row or column drag that began in `from` reaches at page-local `x`, `y`, or null when its table is on no page. */
export function tableSelectHead(fragments: readonly TableSelectFragment[], from: TableSelectTarget, pageIndex: number, x: number, y: number, began?: Press): string | null {
  const fragment = nearestFragment(fragments, from.table, pageIndex, x, y, began);
  if (!fragment) return null;
  if (from.target === 'column') return cellAlong(fragment, 'x', x).handle;
  // A header row repeated on a later page is the first row: a drag across it must not turn back there, one that began in it may stay.
  const own = from.repeatedOn === fragment.pageIndex ? [] : fragment.cells.filter(({ box }) => !box.repeatedHeader);
  return cellAlong(own.length ? { cells: own } : fragment, 'y', yBeside(fragment, pageIndex, y)).handle;
}

/** @internal The outermost table painted at page-local `x`, `y`. */
export function tableAt(fragments: readonly TableSelectFragment[], pageIndex: number, x: number, y: number): string | null {
  return fragments.filter((fragment) => fragment.pageIndex === pageIndex && contains(fragment, x, y)).at(-1)?.table ?? null;
}

/** @internal A page-local point moved inside `table`, so a drag that began in it and left it, or its page, still reaches its edge cells. */
export function clampToTable(fragments: readonly TableSelectFragment[], table: string, pageIndex: number, x: number, y: number, began?: Press): { pageIndex: number; x: number; y: number } {
  const fragment = fragments.find((part) => part.table === table && part.pageIndex === pageIndex && contains(part, x, y)) ??
    nearestFragment(fragments, table, pageIndex, x, y, began);
  if (!fragment) return { pageIndex, x, y };
  return { pageIndex: fragment.pageIndex, x: Math.min(Math.max(x, fragment.left + 1), fragment.right - 1),
    y: Math.min(Math.max(yBeside(fragment, pageIndex, y), fragment.top + 1), fragment.bottom - 1) };
}
