import type { TextCmd, TextRun } from '../../packages/xlsx/src/display-list/types';

/** A text run as a painter may carry it, with the CSS family list a PNG export resolved for it. */
export type PaintedTextRun = TextRun & { cssFontFamily?: string };

/**
 * A span of a text command's text, `[start, end)` in UTF-16 code units, with the command it paints as: the command's
 * own font with the run's properties over it.
 */
export interface TextPiece {
  text: string;
  start: number;
  end: number;
  cmd: TextCmd & { cssFontFamily?: string };
  baseline?: TextRun['baseline'];
  bidiLevel?: number;
}

const RIGHT_TO_LEFT = /[֐-ࣿיִ-﷿ﹰ-ﻼ‏‫‮⁧\u{10800}-\u{10fff}\u{1e800}-\u{1efff}]/u;

/** A letter or digit against the direction of its piece: only a control in the text (U+202D, U+202E) turns one so. */
const FROM_LEFT = /(?![\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc\u{10800}-\u{10fff}\u{1e800}-\u{1efff}])[\p{L}\p{Nd}]/u;
const FROM_RIGHT = /(?=[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc\u{10800}-\u{10fff}\u{1e800}-\u{1efff}])\p{L}/u;

/** An Arabic letter that joins with the next one, and one that joins with the letter before it, past any marks. */
const JOINS_NEXT = /[\u0620\u0626\u0628\u062a-\u062e\u0633-\u0647\u0649\u064a\u066e\u066f\u0678-\u0687\u069a-\u06bf\u06c1\u06c2\u06cc\u06ce\u06d0\u06d1\u06fa-\u06fc\u06ff\u0750-\u0758\u075c-\u076a\u076d-\u0770\u0772\u0775-\u0777\u077a-\u077f\u08a0-\u08a9\u08af\u08b0\u08b3\u08b4\u08b6-\u08b8\u08ba-\u08c7]\p{Mn}*$/u;
const JOINS_PREVIOUS = /^\p{Mn}*[\u0620\u0622-\u064a\u066e\u066f\u0671-\u0673\u0675-\u06d3\u06d5\u06ee\u06ef\u06fa-\u06fc\u06ff\u0750-\u077f\u08a0-\u08ac\u08ae-\u08c7]/u;

/**
 * What is drawn for `piece` on its `line` of `text` where its first or last letter joins with one of another piece: a
 * zero width joiner stands for the letter behind it, and `before` is the one in front of it, drawn along out of sight.
 * A joiner cannot stand for that one too: where a text begins with it, browsers take it from another font and nothing joins.
 */
export function joinedText(text: string, line: readonly TextPiece[], piece: TextPiece): { text: string; before: string } {
  if (piece.bidiLevel === undefined) return { text: piece.text, before: '' };
  const rtl = piece.bidiLevel % 2 === 1;
  if ((rtl ? FROM_LEFT : FROM_RIGHT).test(piece.text)) {
    return { text: `${rtl ? '\u202e' : '\u202d'}${piece.text}\u202c`, before: '' };
  }
  if (!rtl) return { text: piece.text, before: '' };
  // Without a right-to-left letter Firefox does not mirror a bracket: a mark that is not seen stands for one.
  if (!hasRightToLeft(piece.text)) return { text: `${piece.text}\u200f`, before: '' };
  const from = Math.max(line[0]!.start, piece.start - 8);
  const to = Math.min(line[line.length - 1]!.end, piece.end + 8);
  const before = JOINS_PREVIOUS.test(piece.text) ? JOINS_NEXT.exec(text.slice(from, piece.start)) : null;
  const after = JOINS_NEXT.test(piece.text) && JOINS_PREVIOUS.test(text.slice(piece.end, to));
  return { text: after ? `${piece.text}\u200d` : piece.text, before: before ? `${before[0]}\u200d` : '' };
}

export function textWithNumberFormatParts({ text, numberFormat }: TextCmd): string {
  return (text ?? '') + (numberFormat?.parts.map(({ character }) => character).join('') ?? '');
}

/** Whether `text` holds a right-to-left letter or a control that opens right-to-left text. */
export function hasRightToLeft(text: string): boolean {
  return RIGHT_TO_LEFT.test(text);
}

/** `offset` clamped into `text`, moved back to the start of a surrogate pair it would split. */
function boundary(text: string, offset: number): number {
  const at = Math.max(0, Math.min(text.length, Math.floor(offset)));
  const low = text.charCodeAt(at);
  const high = text.charCodeAt(at - 1);
  return at > 0 && at < text.length && low >= 0xdc00 && low <= 0xdfff && high >= 0xd800 && high <= 0xdbff ? at - 1 : at;
}

function underlineKind(underline: boolean, style: TextRun['underlineStyle']): TextCmd['underlineStyle'] {
  return underline && style !== undefined && style !== 'single' ? style : undefined;
}

function styled(cmd: TextCmd & { cssFontFamily?: string }, run?: PaintedTextRun): TextPiece['cmd'] {
  const underline = run?.underline ?? cmd.underline === true;
  const cssFontFamily = run?.cssFontFamily ?? (run?.fontFamily === undefined ? cmd.cssFontFamily : undefined);
  return {
    ...cmd,
    runs: undefined,
    fontFamily: run?.fontFamily ?? cmd.fontFamily,
    cssFontFamily,
    fontSize: run?.fontSize ?? cmd.fontSize,
    bold: run?.bold ?? cmd.bold === true,
    italic: run?.italic ?? cmd.italic === true,
    underline,
    underlineStyle: underlineKind(underline, run?.underlineStyle ?? cmd.underlineStyle),
    strike: run?.strike ?? cmd.strike === true,
    color: run?.color ?? cmd.color,
  };
}

function sameStyle(a: TextPiece, b: TextPiece): boolean {
  return a.cmd.fontFamily === b.cmd.fontFamily && a.cmd.cssFontFamily === b.cmd.cssFontFamily
    && a.cmd.fontSize === b.cmd.fontSize && a.cmd.bold === b.cmd.bold && a.cmd.italic === b.cmd.italic
    && a.cmd.underline === b.cmd.underline && a.cmd.underlineStyle === b.cmd.underlineStyle
    && a.cmd.strike === b.cmd.strike && a.cmd.color === b.cmd.color && a.baseline === b.baseline;
}

/**
 * The pieces a painter draws for a text command on one baseline, or on each line `wrapRunLines` breaks them into, in
 * the order of its text, each where `piecePlaces` puts it, or `undefined` when it paints the command as one plain run:
 * no runs, runs that all carry the command's own font, and the cases the pieces do not cover yet (rotated, stacked,
 * number-formatted or highlighted text, and right-to-left text whose runs carry no level). Neighbouring pieces in the
 * same font and direction join into one. Follows `run_pieces` in the Rust display list.
 */
export function runPieces(cmd: TextCmd & { cssFontFamily?: string }): TextPiece[] | undefined {
  const runs = cmd.runs as PaintedTextRun[] | undefined;
  if (!runs?.length || cmd.stacked || (cmd.rotationDeg !== undefined && cmd.rotationDeg !== null)
    || cmd.numberFormat || cmd.highlight || cmd.dashedUnderline
    || (hasRightToLeft(cmd.text) && runs.every((run) => run.bidiLevel === undefined))) return undefined;
  const base: TextPiece = { text: '', start: 0, end: 0, cmd: styled(cmd) };
  const pieces: TextPiece[] = [];
  const push = (from: number, to: number, style: TextPiece) => {
    if (to <= from) return;
    const text = cmd.text.slice(from, to);
    const last = pieces[pieces.length - 1];
    if (last && sameStyle(last, style) && last.bidiLevel === style.bidiLevel) {
      last.text += text;
      last.cmd.text = last.text;
      last.end = to;
    } else {
      pieces.push({ ...style, cmd: { ...style.cmd, text }, text, start: from, end: to });
    }
  };
  let cursor = 0;
  for (const run of runs) {
    const start = Math.max(boundary(cmd.text, run.start), cursor);
    const end = boundary(cmd.text, run.end);
    if (end <= start) continue;
    push(cursor, start, base);
    push(start, end, { text: '', start: 0, end: 0, cmd: styled(cmd, run), baseline: run.baseline, bidiLevel: run.bidiLevel });
    cursor = end;
  }
  push(cursor, cmd.text.length, base);
  return pieces.every((piece) => sameStyle(piece, base)) ? undefined : pieces;
}

/**
 * Where each of the pieces of one line begins on a line that begins at `left`: next to each other in the order they are
 * seen, which their levels give (UAX #9, rule L2). Follows `piece_places` in the Rust display list.
 */
export function piecePlaces(pieces: readonly TextPiece[], widths: readonly number[], left: number): number[] {
  const order = pieces.map((_, index) => index);
  for (let level = Math.max(0, ...pieces.map((piece) => piece.bidiLevel ?? 0)); level > 0; level--) {
    const inside = (at: number) => at < order.length && (pieces[order[at]!]!.bidiLevel ?? 0) >= level;
    for (let from = 0; from < order.length; from++) {
      let to = from;
      while (inside(to)) to++;
      if (to > from) order.splice(from, to - from, ...order.slice(from, to).reverse());
      from = to;
    }
  }
  const places: number[] = [];
  for (const index of order) {
    places[index] = left;
    left += widths[index]!;
  }
  return places;
}
