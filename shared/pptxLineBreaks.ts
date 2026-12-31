/** Offsets of the line breaks inside paragraphs, in a text whose paragraphs are one offset apart. */
export function lineBreakOffsets(paragraphs: readonly { runs: readonly { text: string }[] }[]): Set<number> {
  const offsets = new Set<number>();
  let start = 0;
  for (const { runs } of paragraphs) {
    const text = runs.map((run) => run.text).join('');
    for (let at = text.indexOf('\n'); at >= 0; at = text.indexOf('\n', at + 1)) offsets.add(start + at);
    start += text.length + 1;
  }
  return offsets;
}

/** The offset behind a line and the break that ends it. The break lies between two lines, except in a text whose slide
 *  number is shown with another length than the text holds: there it is still part of its line. */
export function offsetPastLine(line: { end: number }, next: { start: number } | undefined, breaks: ReadonlySet<number>): number {
  return line.end + Number(breaks.has(line.end) && next?.start === line.end + 1);
}
