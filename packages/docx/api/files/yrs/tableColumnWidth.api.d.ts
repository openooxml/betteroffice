// @betteroffice/docx declaration yrs/tableColumnWidth.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { YrsSession, YrsTableRange } from './index';
import { type TablePayload } from './storyPlainText';
/** The widest column Word accepts, 22 inches. */
export declare const MAX_COLUMN_TWIPS = 31680;
/** @internal The width in twips of the grid column at `column`, when the table has one. */
export declare function gridColumnWidth(payload: TablePayload, column: number): number | undefined;
/**
 * @internal Gives every column of `range`, grown to whole merged cells, exactly `widthTwips` and
 * fixes the table's layout, so content no longer widens a column.
 */
export declare function setExactColumnWidth(session: Pick<YrsSession, 'setColumnWidth' | 'setTableProperties' | 'tablePayload'>, range: YrsTableRange, widthTwips: number): void;
