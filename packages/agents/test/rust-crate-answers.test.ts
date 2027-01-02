import { expect, test } from 'bun:test';
import { readFileSync, writeFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { DocumentToolError, openDocument } from '../src';

const root = resolve(import.meta.dir, '../../..');

interface Call { method: string; with: unknown[]; answer?: unknown }

/** What each opened document names anew. Of a cursor, the
 * size of a file and the report on its structure the file only says that there is one. */
const own = {
  docx: ['version', 'match', 'ref', 'refs', 'anchor', 'firstParagraph', 'lastParagraph'],
  xlsx: ['version', 'cell'],
  pptx: ['version', 'match'],
};

/** Puts what an earlier call answered at `/1/matches/0/ref` in the place of `{ "$": "/1/matches/0/ref" }`. */
function filled(value: unknown, answers: unknown[]): unknown {
  if (Array.isArray(value)) return value.map(one => filled(one, answers));
  if (!value || typeof value !== 'object') return value;
  if ('$' in value) return String(value.$).split('/').slice(1).reduce((held: any, key) => held[key], answers);
  return Object.fromEntries(Object.entries(value).map(([key, one]) => [key, filled(one, answers)]));
}

const files = [
  ['docx', 'docx'], ['docx', 'docx-table'], ['docx', 'docx-comments'], ['xlsx', 'xlsx'], ['xlsx', 'xlsx-table'], ['xlsx', 'xlsx-no-results'],
  ['pptx', 'pptx'], ['pptx', 'pptx-comments'],
] as const;

for (const [format, name] of files) {
  // crates/betteroffice-agents/tests/npm_answers.rs asks the crate the same.
  test(`the answers that the Rust crate is held to are those of this package: ${name}`, async () => {
    const path = resolve(root, `crates/betteroffice-agents/tests/npm/${name}.json`);
    const held: { file: string; calls: Call[] } = JSON.parse(readFileSync(path, 'utf8'));
    const document: any = await openDocument(readFileSync(resolve(root, held.file)));
    const answers: unknown[] = [];
    try {
      for (const { method, with: given } of held.calls) {
        try { answers.push(await document[method](...given.map(one => filled(one, answers))) ?? null); }
        catch (error) {
          if (!(error instanceof DocumentToolError)) throw error;
          answers.push({ refused: error.code, details: error.details });
        }
      }
    } finally { document.close(); }
    const names = new Map<unknown, string>();
    const calls = held.calls.map((call, index) => {
      const given = JSON.stringify(call.with);
      // Each name becomes its number in the order of appearance, as in '…3'. One that the call gave
      // stays, and a text that begins with '…' gets one more.
      const told = (value: unknown, key = '', within = {}): unknown => {
        if (Array.isArray(value)) return value.map(one => told(one, key));
        if (key === 'structure' && value) return '…';
        if (value && typeof value === 'object') return Object.fromEntries(Object.entries(value).map(([key, one]) => [key, told(one, key, value)]));
        if (value == null || key === 'nextCursor' || key === 'bytes') return value && '…';
        // The ID of a comment made here; one of the file ends with its ID there.
        const made = typeof value === 'string' && /^comment:\d+:\d+$/u.test(value);
        const named = made || own[format].includes(key) || key === 'id' && 'status' in within;
        if (!named || typeof value === 'string' && given.includes(JSON.stringify(value))) {
          return typeof value === 'string' && value.startsWith('…') ? `…${value}` : value;
        }
        if (!names.has(value)) names.set(value, `…${names.size + 1}`);
        return names.get(value);
      };
      return { ...call, answer: told(JSON.parse(JSON.stringify(answers[index]))) };
    });
    if (process.env.UPDATE_ANSWERS) writeFileSync(path, `${JSON.stringify({ ...held, calls }, null, 2)}\n`);
    else expect(calls).toEqual(held.calls as typeof calls);
  });
}
