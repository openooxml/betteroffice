import { exactFields, FORMATS, isImageToken } from './numbered-data.mjs';

/** @typedef {{mode: 'none' | 'all' | 'allow-list', allow: Partial<Record<import('./numbered-data.mjs').NumberedFormat, string[]>>, max_width_px: number | null}} LargeImagesScope */

export const isLargeImageWidth = (value) => value === null || (Number.isSafeInteger(value) && value >= 1);

/** @returns {LargeImagesScope} */
export function validateLargeImagesScope(value) {
  if (!exactFields(value, ['mode', 'allow', 'max_width_px']) ||
      !['none', 'all', 'allow-list'].includes(value.mode) ||
      !isLargeImageWidth(value.max_width_px) ||
      !value.allow || Object.getPrototypeOf(value.allow) !== Object.prototype ||
      !exactFields(value.allow, Object.keys(value.allow)) ||
      !Object.entries(value.allow).every(([format, tokens]) =>
        FORMATS.includes(format) && Array.isArray(tokens) &&
        tokens.every(isImageToken) && new Set(tokens).size === tokens.length))
    throw new Error('Invalid large-images scope');
  return value;
}

/** @param {import('./numbered-data.mjs').CompactNumbered} numbered
 * @param {LargeImagesScope} scope */
export function filterLargeImages(numbered, scope) {
  const { images, ...numbers } = numbered;
  if (!images || scope.mode === 'none') return numbers;
  if (scope.mode === 'all') return numbered;
  /** @type {NonNullable<typeof images>} */
  const filtered = {};
  for (const format of FORMATS) {
    const tokens = new Set(scope.allow[format]);
    const entries = Object.entries(images[format] ?? {}).filter(([, { token }]) => tokens.has(token));
    if (entries.length) filtered[format] = Object.fromEntries(entries);
  }
  return Object.keys(filtered).length ? { ...numbers, images: filtered } : numbers;
}
