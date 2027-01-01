import type { SheetInfo } from '@betteroffice/xlsx';

type SheetCatalog = Pick<SheetInfo, 'sheetIds' | 'sheetNames'>;
/** The sheets of a workbook, each with a key it keeps when it is renamed or moved. */
export type SheetList = SheetCatalog & { keys: number[]; nextKey: number };

const same = (before: readonly string[], after: readonly string[]) =>
  before.length === after.length && before.every((text, at) => text === after[at]);
const ascending = (places: readonly number[]) => places.every((place, at) => at === 0 || place > places[at - 1]);

/** The place each sheet had before, if one sheet was added, removed, moved or renamed; otherwise -1. */
function placesBefore(before: readonly string[], names: readonly string[]): number[] {
  const places = names.map((name) => before.indexOf(name));
  const kept = places.filter((place) => place >= 0);
  const added = names.length - kept.length, removed = before.length - kept.length;
  if (added + removed === 1 && ascending(kept)) return places;
  if (added + removed === 0 && places.some((_, moved) => ascending(places.filter((_place, at) => at !== moved)))) return places;
  if (added === 1 && removed === 1 && places.every((place, at) => place < 0 || place === at)) return names.map((_, at) => at);
  return names.map(() => -1);
}

/**
 * The list after `before`. Sheets of a shared workbook have ids of their own; the ids of any other
 * one only count its sheets, so each change of the list has to be followed.
 */
export function followSheets(before: SheetList | null, { sheetIds, sheetNames }: SheetCatalog, shared: boolean): SheetList {
  if (before && same(before.sheetIds, sheetIds) && same(before.sheetNames, sheetNames)) return before;
  let nextKey = before?.nextKey ?? 0;
  const places = shared ? sheetIds.map((id) => before?.sheetIds.indexOf(id) ?? -1) : placesBefore(before?.sheetNames ?? [], sheetNames);
  const keys = places.map((place) => before?.keys[place] ?? nextKey++);
  return { sheetIds, sheetNames, keys, nextKey };
}
