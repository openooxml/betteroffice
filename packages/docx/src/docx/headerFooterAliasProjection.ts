import type { HeaderFooter } from '../types/document';
import { withoutWatermarkPaint } from './layoutWatermarks';

const aliases = new WeakMap<HeaderFooter, string>();

/** @internal */
export function markHeaderFooterAlias(entry: HeaderFooter, canonicalRId: string): void {
  aliases.set(entry, canonicalRId);
}

/** @internal */
export function headerFooterAliasOf(entry: HeaderFooter): string | undefined {
  return aliases.get(entry);
}

/** @internal */
export function isWrittenByCanonical(
  entry: HeaderFooter,
  entries: ReadonlyMap<string, HeaderFooter>
): boolean {
  const canonicalRId = headerFooterAliasOf(entry);
  return canonicalRId !== undefined && entries.has(canonicalRId);
}

export function headerFooterSaveEntries(
  entries: Map<string, HeaderFooter> | undefined
): Array<[string, HeaderFooter]> {
  if (!entries) return [];
  return [...entries]
    .filter(([, part]) => !isWrittenByCanonical(part, entries))
    .map(([id, part]) => [id, withoutWatermarkPaint(part)]);
}
