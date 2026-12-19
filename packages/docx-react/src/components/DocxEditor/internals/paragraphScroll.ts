export interface ParagraphScroll {
  block?: 'start' | 'center' | 'nearest';
  offset?: number;
}

export function paragraphDelta(top: number, height: number, viewport: number, options: ParagraphScroll): number {
  const offset = typeof options.offset === 'number' && Number.isFinite(options.offset) ? Math.max(0, options.offset) : 0;
  if (options.block === 'center') return top - offset - (viewport - offset - height) / 2;
  if (options.block === 'nearest' && top >= offset) return Math.max(0, top + height - viewport);
  return top - offset;
}
