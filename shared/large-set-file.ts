import { readFileSync } from 'node:fs';
import { parseLargeSet } from './large-set';

export function readLargeSetFile(path: string): string {
  try {
    const summary = parseLargeSet(JSON.parse(readFileSync(path, 'utf8')));
    return summary ? JSON.stringify(summary) : '';
  } catch {
    return '';
  }
}
