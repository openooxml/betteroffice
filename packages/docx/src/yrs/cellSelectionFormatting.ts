import type { YrsAuthor, YrsFormatReceipt, YrsInlineFormatDelta, YrsSession, YrsStoryRange, YrsTableRange } from './index';
import { cellsInRange, tableAnchors, type TablePayload } from './storyPlainText';

/** A run mark the selection context reports as on, off or mixed. @internal */
export type YrsToggledMark = 'bold' | 'italic' | 'underline' | 'strike' | 'superscript' | 'subscript';

function selectedCells(reader: Pick<YrsSession, 'tablePayload'>, cells: YrsTableRange) {
  const payload = reader.tablePayload(cells.anchor.story, cells.anchor.tableIndex);
  if (!payload || !Array.isArray(payload.rows)) return [];
  return cellsInRange(tableAnchors(payload as unknown as TablePayload).anchors, cells);
}

/** Whether the caret belongs to a cell covered by a multi-cell selection. @internal */
export function cellSelectionContainsCaret(
  reader: Pick<YrsSession, 'tablePayload'>,
  cells: YrsTableRange,
  caretStory: string
): boolean {
  const { anchor, head } = cells;
  if (anchor.story !== head.story || anchor.tableIndex !== head.tableIndex ||
    (anchor.row === head.row && anchor.column === head.column)) return false;
  return selectedCells(reader, cells).some(({ story }) =>
    !!story && (caretStory === story || caretStory.startsWith(`${story}:`)));
}

/** The whole text of each cell that `cells` covers, in reading order; an empty one only with `empty`. @internal */
export function cellSelectionRanges(
  reader: Pick<YrsSession, 'tablePayload' | 'paragraphSpans'>,
  cells: YrsTableRange,
  empty = false
): YrsStoryRange[] {
  return selectedCells(reader, cells).flatMap((cell) => {
    if (!cell.story) return [];
    const spans = reader.paragraphSpans(cell.story);
    const first = spans[0];
    const last = spans[spans.length - 1];
    if (!first || !last || (!empty && spans.every(({ length }) => length === 0))) return [];
    return [{ story: cell.story, start: { paraId: first.paraId, offset: 0 }, end: { paraId: last.paraId, offset: last.length } }];
  });
}

/**
 * Sets the same mark direction in every range, using the direct cell text to choose it.
 * @internal
 */
export function toggleAcross(
  session: Pick<YrsSession, 'paragraphs' | 'selectionContext' | 'formatRange'>,
  ranges: readonly YrsStoryRange[],
  mark: YrsToggledMark,
  suggesting?: YrsAuthor
): YrsFormatReceipt[] {
  const carried = ranges.map((range) => session.selectionContext(range)[mark] === true);
  const off = carried.some(Boolean) && ranges.every((range, index) =>
    carried[index] || session.paragraphs(range.story).every((paragraph) => paragraph.text === ''));
  let delta: YrsInlineFormatDelta = { [mark]: !off };
  if (mark === 'superscript' || mark === 'subscript') {
    const counterpart = mark === 'superscript' ? 'subscript' : 'superscript';
    delta = { other: off ? { [mark]: null } : { [mark]: true, [counterpart]: null } };
  }
  return ranges.map((range) => session.formatRange(range, delta, suggesting));
}
