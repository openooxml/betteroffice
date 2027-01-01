import { readFileSync } from 'node:fs';
import { unzipSync } from 'fflate';

export interface PartComparison {
  partsTotal: number;
  partsIdentical: number;
  partsChanged: string[];
  partsAdded: string[];
  partsRemoved: string[];
}

export type ElementCounts = Record<string, number>;

const decoder = new TextDecoder();

export const installed = (name: string, file: string): Uint8Array =>
  new Uint8Array(readFileSync(new URL(`../../node_modules/@betteroffice/${name}/${file}`, import.meta.url)));

export const engineVersion = (name: string): string =>
  JSON.parse(decoder.decode(installed(name, 'package.json'))).version;

export function countElements(bytes: Uint8Array | undefined): ElementCounts {
  const counts: ElementCounts = {};
  if (!bytes) return counts;
  for (const [, name] of decoder.decode(bytes).matchAll(/<([A-Za-z_][\w:.-]*)/g)) {
    counts[name] = (counts[name] ?? 0) + 1;
  }
  return counts;
}

export function partText(file: Uint8Array, part: string): string {
  const bytes = unzipSync(file)[part];
  return bytes ? decoder.decode(bytes) : '';
}

const same = (a: Uint8Array, b: Uint8Array): boolean => Buffer.compare(a, b) === 0;

export function compareParts(before: Uint8Array, after: Uint8Array): PartComparison {
  const [old, next] = [unzipSync(before), unzipSync(after)];
  const names = Object.keys(old);
  const kept = names.filter((name) => next[name]);
  const changed = kept.filter((name) => !same(old[name], next[name]));
  return {
    partsTotal: names.length,
    partsIdentical: kept.length - changed.length,
    partsChanged: changed,
    partsAdded: Object.keys(next).filter((name) => !old[name]),
    partsRemoved: names.filter((name) => !next[name]),
  };
}

export function elementChanges(
  before: Uint8Array,
  after: Uint8Array,
  parts: string[],
): Record<string, Record<string, [before: number, after: number]>> {
  const [old, next] = [unzipSync(before), unzipSync(after)];
  const result: Record<string, Record<string, [number, number]>> = {};
  for (const part of parts) {
    const [was, is] = [countElements(old[part]), countElements(next[part])];
    const names = [...new Set([...Object.keys(was), ...Object.keys(is)])].sort();
    const changed = names.filter((name) => (was[name] ?? 0) !== (is[name] ?? 0));
    if (changed.length) {
      result[part] = Object.fromEntries(changed.map((name) => [name, [was[name] ?? 0, is[name] ?? 0]]));
    }
  }
  return result;
}

interface PartDifference {
  bytesBefore: number;
  bytesAfter: number;
  before?: string;
  after?: string;
  note?: string;
}

const MODIFIED = /(<dcterms:modified[^>]*>)[^<]*/;

export function textDifferences(
  before: Uint8Array,
  after: Uint8Array,
  parts: string[],
): Record<string, PartDifference> {
  const [old, next] = [unzipSync(before), unzipSync(after)];
  return Object.fromEntries(
    parts.map((part) => {
      const [was, is] = [decoder.decode(old[part]), decoder.decode(next[part])];
      const sizes = { bytesBefore: old[part].length, bytesAfter: next[part].length };
      if (part === 'docProps/core.xml' && was.replace(MODIFIED, '$1') === is.replace(MODIFIED, '$1')) {
        return [part, { ...sizes, note: 'Only the last-modified date: the engine sets it to the time of saving' }];
      }
      const limit = Math.min(was.length, is.length);
      let start = 0;
      while (start < limit && was[start] === is[start]) start += 1;
      let end = 0;
      while (end < limit - start && was[was.length - 1 - end] === is[is.length - 1 - end]) end += 1;
      const [from, to] = [was.slice(start, was.length - end), is.slice(start, is.length - end)];
      return [part, Math.max(from.length, to.length) <= 300 ? { ...sizes, before: from, after: to } : sizes];
    }),
  );
}
