import type { DisplayListRect } from './displayListQueries';

/**
 * The caret at one edge of a text box that a range query returned. The engine marks a box of
 * turned text with its quarter turn as `rotationDeg`. The caret there lies across the line: `width`
 * is its length and `height` only a short upright stand-in, as in the engine's own caret.
 */
export function caretAtEdge(
  rect: DisplayListRect & { rotationDeg?: number },
  edge: 'start' | 'end'
): DisplayListRect {
  const { pageIndex, x, y, width, height, rotationDeg } = rect;
  if (!rotationDeg) return { pageIndex, x: edge === 'start' ? x : x + width, y, width: 0, height };
  // A line turned to the left starts at the bottom of its box.
  const atBottom = rotationDeg < 0 === (edge === 'start');
  return { pageIndex, x, y: atBottom ? y + height : y, width, height: width / 2 };
}
