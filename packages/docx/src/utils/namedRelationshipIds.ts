/** The relationship ids a part names, in any of its elements. */
export function namedRelationshipIds(xml = ''): string[] {
  return Array.from(xml.matchAll(/["'](rId\d+)["']/g), ([, id]) => id);
}
