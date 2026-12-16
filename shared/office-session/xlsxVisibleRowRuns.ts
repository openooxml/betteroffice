type RowRun = { start: number; end: number };
type FilterArea = { a1: string; headerRows: number; totalsRows?: number };

export function xlsxVisibleRowRuns(
  { top, bottom }: { top: number; bottom: number },
  isRowHidden: (row: number) => boolean,
  areas: readonly FilterArea[],
  spans?: readonly [number, number][],
): RowRun[] {
  const bodies: RowRun[] = [];
  for (const { a1, headerRows, totalsRows = 0 } of areas) {
    const match = /^\$?[A-Z]+\$?([1-9]\d*)(?::\$?[A-Z]+\$?([1-9]\d*))?$/i.exec(a1);
    if (!match) continue;
    const start = Math.max(top, Number(match[1]) - 1 + headerRows);
    const end = Math.min(bottom, Number(match[2] ?? match[1]) - 1 - totalsRows);
    if (start <= end) bodies.push({ start, end });
  }
  bodies.sort((a, b) => a.start - b.start);
  const runs: RowRun[] = [];
  let next = top;
  const skip = (start: number, end: number) => {
    if (next < start) runs.push({ start: next, end: start - 1 });
    next = end + 1;
  };
  let index = 0;
  for (const body of bodies) {
    const start = Math.max(next, body.start);
    if (start > body.end) continue;
    if (spans) {
      while (index < spans.length) {
        const [first, last] = spans[index]!;
        if (first > body.end) break;
        if (last >= start) skip(Math.max(first, start), Math.min(last, body.end));
        if (last > body.end) break;
        index++;
      }
    } else {
      for (let row = start; row <= body.end; row++) {
        if (isRowHidden(row)) skip(row, row);
      }
    }
  }
  if (next <= bottom) runs.push({ start: next, end: bottom });
  return runs;
}

export function xlsxClearEdits(
  { top, bottom, left, right }: { top: number; bottom: number; left: number; right: number },
  runs: readonly RowRun[] = [{ start: top, end: bottom }],
  limit = Infinity,
) {
  const edits: { row: number; col: number; input: string }[] = [];
  for (const run of runs) {
    const first = Math.max(top, run.start);
    const last = Math.min(bottom, run.end);
    if (edits.length + (last - first + 1) * (right - left + 1) > limit) return null;
    for (let row = first; row <= last; row++) {
      for (let col = left; col <= right; col++) edits.push({ row, col, input: '' });
    }
  }
  return edits;
}
