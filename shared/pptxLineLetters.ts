interface LetterRun {
  text: string;
  start: number;
  end: number;
  x: number;
  width: number;
  glyphs: readonly { cluster: number; x: number }[];
}

interface LetterLine {
  runs: readonly LetterRun[];
  caretStops: readonly { position: number; x: number }[];
}

/** A cluster between its two edges. */
export interface LineLetter {
  start: number;
  end: number;
  left: number;
  right: number;
  rtl: boolean;
}

/** A letter or sign that is written from right to left. Arabic-Indic digits and number signs are not: they read from left to right. */
export const RIGHT_TO_LEFT = /(?![\u0600-\u0605\u0660-\u0669\u066b\u066c\u06dd\u06f0-\u06f9\u0890\u0891\u08e2\u{10d30}-\u{10d39}\u{10e60}-\u{10e7e}])[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc\u{10800}-\u{10fff}\u{1e800}-\u{1efff}]/u;

function readsRightToLeft({ start, end, glyphs, text }: LetterRun, caretStops: LetterLine['caretStops']): boolean {
  let first = glyphs[0];
  let last = first;
  for (const glyph of glyphs) {
    if (glyph.cluster < first!.cluster) first = glyph;
    if (glyph.cluster > last!.cluster) last = glyph;
  }
  if (first && last && first.cluster !== last.cluster) return last.x < first.x;
  if (/[\p{L}\p{N}]/u.test(text)) return RIGHT_TO_LEFT.test(text);
  const at = (position: number) => caretStops.find((stop) => stop.position === position)?.x ?? 0;
  return at(end) < at(start);
}

/**
 * The clusters of a line that mixes writing directions, where a stretch of text has no single left
 * and right edge; null for any other line. The layout engine reads a line the same way.
 */
export function mixedLetters(line: LetterLine): LineLetter[] | null {
  const { caretStops } = line;
  const steps = (follow: (step: number) => boolean) => caretStops.every((stop, at) => at === 0 || follow(stop.x - caretStops[at - 1]!.x));
  // Where the direction changes two caret places fall together or back.
  if (steps((step) => step > 0)) return null;
  const { runs } = line;
  if (steps((step) => step >= 0)) {
    if (!runs.some(({ text }) => RIGHT_TO_LEFT.test(text))) return null;
  } else if (steps((step) => step <= 0) && runs.every((run) => run.start >= run.end || readsRightToLeft(run, caretStops))) return null;
  return lineLetters(line);
}

/** The clusters of a line, in the order of the text. */
export function lineLetters({ runs, caretStops }: LetterLine): LineLetter[] {
  const letters: LineLetter[] = [];
  for (const run of runs) {
    if (run.start >= run.end) continue;
    const rtl = readsRightToLeft(run, caretStops);
    const right = run.x + run.width;
    let from = { position: run.start, x: rtl ? right : run.x };
    const inner = caretStops.filter(({ position }) => position > run.start && position < run.end);
    for (const to of [...inner, { position: run.end, x: rtl ? run.x : right }]) {
      letters.push({ start: from.position, end: to.position, left: Math.min(from.x, to.x), right: Math.max(from.x, to.x), rtl });
      from = to;
    }
  }
  return letters;
}

/** The stretches the letters from `start` to `end` cover; the one that holds the last letter comes last. */
export function letterSpans(letters: readonly LineLetter[], start: number, end: number): { left: number; right: number }[] {
  const spans: { left: number; right: number; end: number }[] = [];
  for (const { left, right, end: letterEnd } of letters.filter((letter) => letter.start < end && letter.end > start).sort((a, b) => a.left - b.left)) {
    const last = spans[spans.length - 1];
    if (last && left - last.right < 0.5) Object.assign(last, { right: Math.max(last.right, right), end: Math.max(last.end, letterEnd) });
    else spans.push({ left, right, end: letterEnd });
  }
  return spans.sort((a, b) => a.end - b.end);
}

/** Where the letter starts that a hit in a line of two writing directions is on. */
export const letterUnder = new WeakMap<object, number>();

/** The text position a point of a line means, before or behind the letter it is on, by its half; and where that letter starts. */
export function letterPosition(letters: readonly LineLetter[], x: number): { position: number; behind: boolean; letter: number } | null {
  const away = ({ left, right }: LineLetter) => Math.max(left - x, x - right, 0);
  const letter = letters.reduce<LineLetter | null>((best, candidate) => (best && away(best) <= away(candidate) ? best : candidate), null);
  if (!letter) return null;
  const behind = x < (letter.left + letter.right) / 2 === letter.rtl;
  return { position: behind ? letter.end : letter.start, behind, letter: letter.start };
}

/** Where the caret stands at the end of a letter it belongs to; null where the line's own caret places say it. */
export function caretAfterLetter(letters: readonly LineLetter[] | null | undefined, position: number, affinity: 'upstream' | 'downstream'): number | null {
  const letter = affinity === 'upstream' ? letters?.find(({ end }) => end === position) : undefined;
  return letter ? (letter.rtl ? letter.left : letter.right) : null;
}

/** Whether the caret stays at the letter just written beside `text`, which is written from right to left somewhere. */
export function staysAtLetter(written: string, text: string): boolean {
  return /\S$/.test(written) && RIGHT_TO_LEFT.test(written + text);
}
