let changes = 0;
let mark = '';
let drawn = false;

/**
 * Ends the font lists of a worker with a new name no font has, once its faces changed after a text was drawn. In a worker,
 * Chromium keeps what a font list meant the first time, even when it found no face. Other browsers look again by themselves.
 */
export function fontsChanged(userAgent = globalThis.navigator?.userAgent ?? ''): void {
  if (!drawn || !/Chrom(?:e|ium)\//.test(userAgent)) return;
  drawn = false;
  mark = `, "betteroffice-no-font-${++changes}"`;
}

/** The end of the font list for a text that is drawn now; empty on the page and until the faces of a worker changed. */
export function fontMark(): string {
  drawn = true;
  return mark;
}
