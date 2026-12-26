import type { YrsSession, YrsTableRange } from './index';
import { expandedTableRange, tableAnchors, type TablePayload } from './storyPlainText';

/** The widest column Word accepts, 22 inches. */
export const MAX_COLUMN_TWIPS = 31_680;

/** @internal The width in twips of the grid column at `column`, when the table has one. */
export function gridColumnWidth(payload: TablePayload, column: number): number | undefined {
  const width = payload.grid?.[column];
  return typeof width === 'number' && width > 0 ? width : undefined;
}

/**
 * @internal Gives every column of `range`, grown to whole merged cells, exactly `widthTwips` and
 * fixes the table's layout, so content no longer widens a column.
 */
export function setExactColumnWidth(
  session: Pick<YrsSession, 'setColumnWidth' | 'setTableProperties' | 'tablePayload'>,
  range: YrsTableRange,
  widthTwips: number
): void {
  const { story, tableIndex, row } = range.anchor;
  const payload = session.tablePayload(story, tableIndex) as TablePayload | null;
  const { left, right } = expandedTableRange(payload ? tableAnchors(payload).anchors : [], range);
  for (let column = left; column < right; column++) {
    session.setColumnWidth({ story, tableIndex, row, column }, widthTwips);
  }
  const grid = (session.tablePayload(story, tableIndex) as TablePayload | null)?.grid ?? [];
  const total = grid.reduce<number>((sum, width) => sum + (typeof width === 'number' ? width : 0), 0);
  session.setTableProperties(
    { story, tableIndex },
    { tableLayout: 'fixed', width: Math.round(total), widthType: 'dxa' }
  );
}
