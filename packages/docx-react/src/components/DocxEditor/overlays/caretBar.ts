import type { CaretPosition } from '@betteroffice/docx/layout';

/** A caret position; one across turned text carries its length as `width`. */
export type CaretBox = CaretPosition & { width?: number };

/** The `x` that up and down keep: the middle of a painted caret that lies across turned text. */
export function caretGoalX({ x, width, height }: { x: number; width: number; height: number }): number {
  return width > Math.max(height, 1) ? x + width / 2 : x;
}

/** The painted size of a caret, upright or across turned text. */
export function caretBar(
  caret: { height: number; width?: number },
  thickness: number
): { width: number; height: number } {
  return caret.width
    ? { width: caret.width, height: thickness }
    : { width: thickness, height: caret.height };
}
