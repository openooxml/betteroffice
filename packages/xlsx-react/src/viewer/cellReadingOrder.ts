import type { DisplayList, Rect, TextCmd } from '@betteroffice/xlsx';
import { hasRightToLeft } from '../../../../shared/office-session/xlsxTextRuns';

/** A character that Unicode counts as strong from right to left (classes R and AL); marks, digits and neutral signs are none. */
const LETTER = /^(?![\p{Mn}\u0600-\u0607\u0609\u060a\u060c\u060e\u060f\u0660-\u066c\u06dd\u06de\u06e9\u06f0-\u06f9\u07f6-\u07f9\u0890\u0891\u08e2\ufb29\ufd3e-\ufd4f\ufdcf\ufdfd-\ufdff\u{1091f}\u{10b39}-\u{10b3f}\u{10d30}-\u{10d39}\u{10d6e}\u{10e60}-\u{10e7e}\u{1eef0}\u{1eef1}])[\u0590-\u08ff\u200f\ufb1d-\ufdff\ufe70-\ufefc\u{10800}-\u{10fff}\u{1e800}-\u{1efff}]/u;

const beginsRightToLeft = (text: string) => LETTER.test(text.trimStart());
const ownSide = (text: string) => LETTER.test(text.replace(/^[\s\p{N}]+/u, '')) ? 'right' : 'left';

/** A height inside the row of a text: that of its clip, as a baseline may lie in the row below. */
const rowOf = ({ clip, y }: TextCmd) => clip ? clip.y + clip.h / 2 : y;

/** The text a display list paints for the cell in `bounds`. */
export function paintedText(list: DisplayList | null | undefined, bounds: Rect | null): TextCmd | undefined {
  if (!list || !bounds) return undefined;
  return list.commands.find((command): command is TextCmd => command.op === 'text' && !command.ghost && !command.chart &&
    command.x >= bounds.x && command.x < bounds.x + bounds.w && rowOf(command) >= bounds.y && rowOf(command) < bounds.y + bounds.h);
}

/** Whether `text` reads from right to left in the cell that shows `painted`. Follows `reads_right_to_left` in the engine. */
export function readsRightToLeft(text: string, painted?: TextCmd): boolean {
  const order = painted?.readingOrder;
  return order ? order === 'rtl' && hasRightToLeft(text) : beginsRightToLeft(text);
}

/** `painted` with another text typed into its `cell`, on the side and in the order the new text takes there. */
export function retyped(painted: TextCmd, text: string, cell: Rect): TextCmd {
  // A number layout and runs index the painted text, never the typed input.
  const next = { ...painted, text, rtl: readsRightToLeft(text, painted), numberFormat: undefined, runs: undefined };
  const before = ownSide(painted.text);
  const after = ownSide(text);
  const turned = painted.stacked || (painted.rotationDeg !== undefined && painted.rotationDeg !== null);
  if (painted.explicitAlign || turned || (painted.align ?? 'left') !== before || before === after) return next;
  return { ...next, align: after, x: 2 * cell.x + cell.w - painted.x };
}
