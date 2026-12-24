export interface ParagraphScroll {
  block?: 'start' | 'center' | 'nearest';
  offset?: number;
}

/** The caller's alignment as a copy, or undefined for the editor's default placement. */
export function paragraphScroll({ block, offset }: ParagraphScroll): ParagraphScroll | undefined {
  return block === undefined && offset === undefined ? undefined : { block, offset };
}

export function paragraphDelta(top: number, height: number, viewport: number, options: ParagraphScroll): number {
  const offset = typeof options.offset === 'number' && Number.isFinite(options.offset) ? Math.max(0, options.offset) : 0;
  if (options.block === 'center') return top - offset - (viewport - offset - height) / 2;
  if (options.block === 'nearest') {
    const start = top - offset;
    const end = top + height - viewport;
    if (start > 0 && end > 0) return Math.min(start, end);
    if (start < 0 && end < 0) return Math.max(start, end);
    return 0;
  }
  return top - offset;
}
