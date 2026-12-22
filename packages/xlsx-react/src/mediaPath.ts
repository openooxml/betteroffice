export function hasLoneSurrogate(path: string): boolean {
  return /[\uD800-\uDFFF]/u.test(path);
}
