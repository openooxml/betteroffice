import type { TextPiece } from '@betteroffice/shared/office-session/xlsxTextRuns';
import { wrapSpans } from './wrap';

export { hasRightToLeft, joinedText, piecePlaces, runPieces, type PaintedTextRun, type TextPiece } from '@betteroffice/shared/office-session/xlsxTextRuns';

/**
 * The pieces of each line a wrapped command paints, split where its lines break; `measure` gives the width of the
 * pieces of a line as they are painted there. Follows `wrap_piece_lines` in the Rust display list.
 */
export function wrapRunLines(
  text: string,
  pieces: TextPiece[],
  width: number,
  measure: (line: TextPiece[]) => number,
): TextPiece[][] {
  const within = (start: number, end: number): TextPiece[] => {
    let first = 0;
    for (let past = pieces.length; first < past; ) {
      const middle = (first + past) >> 1;
      if (pieces[middle]!.end <= start) first = middle + 1;
      else past = middle;
    }
    const line: TextPiece[] = [];
    for (let index = first; index < pieces.length && pieces[index]!.start < end; index++) {
      const piece = pieces[index]!;
      const from = Math.max(piece.start, start);
      const to = Math.min(piece.end, end);
      if (from < to) line.push({ ...piece, text: text.slice(from, to), start: from, end: to });
    }
    return line;
  };
  const spans = wrapSpans(text, width, (start, end) => measure(within(start, end)));
  return spans.map(([start, end]) => within(start, end));
}
