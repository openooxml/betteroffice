/** The slide a show goes to from `index`, one way or the other, past hidden ones: `index` itself where none is left. */
export function nextShownSlide(index: number, way: 1 | -1, slideCount: number, hidden: readonly boolean[] = []): number {
  for (let next = index + way; next >= 0 && next < slideCount; next += way) if (!hidden[next]) return next;
  return index;
}
