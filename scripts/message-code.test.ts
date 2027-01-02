import { expect, test } from 'bun:test';
import { mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { runInNewContext } from 'node:vm';
import { pooledReader, pooledWriter } from 'hyperfly/pooled';
import type { MessageNode } from '../shared/messageRefusal';
import { messageCode, messageCodeFiles, type MessageSchema, type WriterOptions } from './message-code';

const fingerprint = '0123456789abcdef0123456789abcdef';
const directory = mkdtempSync(join(tmpdir(), 'message-code-'));
let made = 0;
type Code = Record<string, (value: unknown, strict?: boolean, items?: number, letters?: number) => unknown>;

async function written(ir: MessageNode, options: WriterOptions = {}) {
  const schema: MessageSchema = { ir, fingerprint };
  const path = join(directory, `${++made}.mjs`);
  await Bun.write(path, messageCode({ it: schema }, { it: { ...schema, options } }));
  const { readIt, writeIt } = await import(path) as Code;
  return { read: readIt!, write: writeIt! as (value: unknown, strict?: boolean, items?: number, letters?: number) => Uint8Array, library: { read: pooledReader(schema as never), write: pooledWriter(schema as never).write } };
}

test.each(Object.entries(await messageCodeFiles()))('%s is what its descriptions give', async (path, text) => {
  const stands = await Bun.file(new URL(`../${path}`, import.meta.url)).text();
  if (stands !== text) throw new Error(`${path} is not what its descriptions give: run bun scripts/message-code.ts`);
});

const TEXT: MessageNode = { kind: 'string' };
const TREE: MessageNode = { kind: 'defs', root: { kind: 'ref', name: 'Tree' }, defs: [{ name: 'Tree', type: { kind: 'struct', fields: [
  { name: 'shapeId', type: TEXT },
  { name: 'form', type: { kind: 'union', tag: 'kind', variants: [
    { name: 'none', type: { kind: 'struct', fields: [] } },
    { name: 'line', type: { kind: 'struct', fields: [{ name: 'points', type: { kind: 'array', element: { kind: 'float64' } } }] } },
  ] }, optional: true },
  { name: 'level', type: { kind: 'int', min: -2, max: 300 } },
  { name: 'title', type: TEXT, optional: true, nullable: true },
  { name: 'more', type: { kind: 'array', element: { kind: 'ref', name: 'Tree' } }, optional: true },
  { name: 'last one', type: { kind: 'oneOf', variants: [TEXT, { kind: 'bool' }, { kind: 'bytes' }, { kind: 'map', value: { kind: 'nullable', inner: { kind: 'int' } } }] } },
] } }] };
const tree = { shapeId: 'slide:0:256/shape:2', form: { kind: 'line', points: [0.5, -3, 1e300] }, level: -2, title: null,
  more: [{ shapeId: 'slide:0:256/shape:2', level: 300, title: 'שלום 🙂', 'last one': { a: null, 'ב': -5 } }, { shapeId: '', form: { kind: 'none' }, level: 0, 'last one': true }], 'last one': new Uint8Array([1, 2]) };

test('a value goes through the written code as through the library, with its fields in their order', async () => {
  const { read, write, library } = await written(TREE);
  const message = write(tree);
  expect(message).toEqual(library.write(tree));
  expect(JSON.stringify(read(message))).toBe(JSON.stringify(library.read(message)));
  expect(Object.keys(read(message) as object)).toEqual(Object.keys(tree));
});

test('no message that the library refuses is read, and none is read otherwise', async () => {
  const { read, write, library } = await written(TREE);
  const message = write(tree);
  const outcome = (reader: (message: Uint8Array) => unknown, given: Uint8Array) => {
    try { return JSON.stringify(reader(given)); } catch { return 'refused'; }
  };
  let refused = 0;
  const compare = (given: Uint8Array) => {
    const one = outcome(read, given);
    if (one === 'refused') refused += 1;
    expect(one).toBe(outcome(library.read, given));
  };
  for (let size = 0; size < message.length; size += 1) compare(message.slice(0, size));
  compare(new Uint8Array([...message, 0]));
  for (let at = 0; at < message.length; at += 1) for (let bit = 0; bit < 8; bit += 1) {
    const bent = message.slice();
    bent[at]! ^= 1 << bit;
    compare(bent);
  }
  expect(refused).toBeGreaterThan(message.length * 4);
});

test.each([
  ['another type', { level: '1' }], ['a number above its limit', { level: 301 }], ['a number below it', { level: -3 }], ['half a number', { level: 0.5 }],
  ['half a letter', { title: '\ud83d' }], ['no number', { form: { kind: 'line', points: [Number.NaN] } }], ['a form without a name', { form: { kind: 'x' } }],
  ['a missing field', { shapeId: undefined }], ['null where there is none', { shapeId: null }], ['a list that is none', { more: { length: 0 } }], ['a date', { 'last one': new Date(0) }],
])('%s is refused, as the library refuses it', async (_, change) => {
  const { write, library } = await written(TREE);
  expect(() => write({ ...tree, ...change })).toThrow('does not fit');
  expect(() => library.write({ ...tree, ...change })).toThrow();
  expect(write(tree)).toEqual(library.write(tree));
});

test('strict, a field that is not named does not fit, and one given as undefined is not given', async () => {
  const { write, library } = await written(TREE, { strict: true });
  const known = library.write(tree);
  expect(write({ ...tree, other: undefined, 'last one': tree['last one'] }, true)).toEqual(known);
  expect(write({ ...tree, other: 1 })).toEqual(known);
  expect(() => write({ ...tree, other: 1 }, true)).toThrow('does not fit');
  expect(() => write({ ...tree, form: { ...tree.form, other: 1 } }, true)).toThrow('does not fit');
});

test('more than a message may hold is told from what does not fit', async () => {
  const { write } = await written(TREE);
  const points = (count: number) => ({ ...tree, more: [], form: { kind: 'line', points: new Array(count).fill(1) } });
  expect(write(points(100), false, 100).length).toBeGreaterThan(800);
  let failure: unknown;
  try { write(points(101), false, 100); } catch (error) { failure = error; }
  expect(failure).toMatchObject({ large: true, message: 'This value is more than a message may hold' });
  const text = 'a'.repeat(2 ** 20);
  const names = (count: number) => Array.from({ length: count }, () => text);
  const list = await written({ kind: 'array', element: TEXT });
  expect(list.write(names(512)).length).toBeLessThan(2 ** 21);
  expect(() => list.write(names(513))).toThrow('more than a message may hold');
  expect(list.write(names(513), false, 513, Number.POSITIVE_INFINITY).length).toBeLessThan(2 ** 21);
  expect(() => list.write(['ab', 'ab'], false, 2, 3)).toThrow('more than a message may hold');
  expect(list.write(['ab', 'ab'], false, 2, 4)).toEqual(list.library.write(['ab', 'ab']));
});

test('NaN is null where null is allowed and the writer is told so', async () => {
  const ir: MessageNode = { kind: 'struct', fields: [{ name: 'x', type: { kind: 'float64' }, nullable: true }, { name: 'y', type: { kind: 'array', element: { kind: 'nullable', inner: { kind: 'float64' } } } }] };
  const { read, write } = await written(ir, { nonFiniteAsNull: true });
  expect(read(write({ x: Number.NaN, y: [1, Number.POSITIVE_INFINITY, null] }))).toEqual({ x: null, y: [1, null, null] });
  expect(() => (write as (value: unknown) => unknown)({ x: '1', y: [] })).toThrow('does not fit');
});

test('a getter may write a message of its own, and its failure goes through as it is', async () => {
  const { write, library } = await written(TREE);
  const inner = { ...tree, shapeId: 'inner' };
  let meanwhile: Uint8Array | undefined;
  expect(write({ ...tree, get title() { meanwhile = write(inner); return null; } })).toEqual(library.write(tree));
  expect(meanwhile).toEqual(library.write(inner));
  const failure = new Error('of the getter');
  expect(() => write({ ...tree, get title() { throw failure; } })).toThrow(failure);
  expect(write(tree)).toEqual(library.write(tree));
});

test('an object that has its own JSON form does not fit', async () => {
  const { write } = await written(TREE);
  expect(() => write({ ...tree, toJSON: () => ({}) })).toThrow('does not fit');
  expect(() => write({ ...tree, more: Object.assign([], { toJSON: () => [] }) })).toThrow('does not fit');
});

test.each<[string, MessageNode]>([
  ['a list of structs without fields', { kind: 'array', element: { kind: 'struct', fields: [{ name: 'a', type: { kind: 'struct', fields: [] } }] } }],
  ['a list of one such struct', { kind: 'array', length: 1, element: { kind: 'struct', fields: [] } }],
  ['a field that every object has', { kind: 'struct', fields: [{ name: 'toString', type: TEXT }] }],
  ['any JSON', { kind: 'json' }],
  ['a whole number of more than all exact ones', { kind: 'int', min: -1, max: Number.MAX_SAFE_INTEGER }],
])('%s is not written out', (_, ir) => {
  expect(() => messageCode({ it: { ir, fingerprint } })).toThrow('not written out');
  expect(() => messageCode({}, { it: { ir, fingerprint } })).toThrow('not written out');
});

test.each([4095, 4096, 200_000])('a text of %i letters is written as the library writes it, in the room it takes', async (size) => {
  const { read, write, library } = await written(TEXT);
  const Plain = globalThis.Uint8Array;
  const rooms: number[] = [];
  for (const letter of ['a', 'ש']) {
    const text = letter.repeat(size);
    const expected = library.write(text);
    globalThis.Uint8Array = class extends Plain {
      constructor(...given: unknown[]) {
        super(...given as []);
        if (typeof given[0] === 'number') rooms.push(given[0] / expected.length);
      }
    } as unknown as typeof Uint8Array;
    try { expect([...write(text)]).toEqual([...expected]); } finally { globalThis.Uint8Array = Plain; }
    expect(read(expected)).toBe(text);
  }
  if (size > 4096) expect(Math.max(...rooms)).toBe(1);
});

test('a map may have any name once, __proto__ too', async () => {
  const { read, write, library } = await written({ kind: 'map', value: { kind: 'int' } });
  const map = JSON.parse('{"adj":1,"__proto__":2,"constructor":3,"toString":4}') as object;
  const message = write(map);
  expect(message).toEqual(library.write(map));
  expect(JSON.stringify(read(message))).toBe('{"adj":1,"__proto__":2,"constructor":3,"toString":4}');
  expect(Object.getPrototypeOf(read(message))).toBe(Object.prototype);
});

test('a message whose own bytes read another one meanwhile is read as it is', async () => {
  const { read, write } = await written(TREE);
  const inner = write({ ...tree, shapeId: 'inner' });
  let meanwhile: unknown;
  class Message extends Uint8Array {
    override slice(start?: number, end?: number) { meanwhile = read(inner); return super.slice(start, end); }
  }
  expect(read(new Message(write(tree)))).toEqual(read(write(tree)));
  expect(meanwhile).toMatchObject({ shapeId: 'inner' });
});

test('whole numbers are written and read up to their limits', async () => {
  for (const [min, max] of [[3, undefined], [-5, Number.MAX_SAFE_INTEGER - 5], [0, 255], [undefined, undefined]] as [number | undefined, number | undefined][]) {
    const { read, write, library } = await written({ kind: 'int', ...(min === undefined ? {} : { min }), ...(max === undefined ? {} : { max }) });
    const from = min ?? Number.MIN_SAFE_INTEGER;
    const to = max ?? Number.MAX_SAFE_INTEGER;
    for (const value of [from, from + 1, from + 127, from + 128, to - 1, to]) {
      expect(write(value)).toEqual(library.write(value));
      expect(read(write(value))).toBe(value);
    }
    for (const value of [from - 1, to + 1, 0.5]) expect(() => write(value)).toThrow('does not fit');
  }
});

test('a name that a map holds twice is refused', async () => {
  const { read, write, library } = await written({ kind: 'map', value: { kind: 'bool' } });
  const message = write({ a: true, b: false });
  // The second name, `b`, becomes another `a`: a reference to the first text, and the text block ends before it.
  const twice = new Uint8Array([...message.slice(0, 20), 2, 1, 1, 0, 97, 1, 0, 0, 0]);
  expect(() => read(twice)).toThrow('is damaged');
  expect(() => library.read(twice)).toThrow();
});

test('objects and bytes of another frame fit, and bytes that were handed away do not', async () => {
  const { write, library } = await written(TREE);
  const other = runInNewContext("({ shapeId: 'other', level: 1, more: [], 'last one': new Uint8Array([1, 2]) })") as object;
  expect(other instanceof Object).toBe(false);
  expect(write(other)).toEqual(library.write({ shapeId: 'other', level: 1, more: [], 'last one': new Uint8Array([1, 2]) }));
  expect(write({ ...tree, 'last one': Buffer.from([1, 2]) })).toEqual(library.write(tree));
  const bytes = new Uint8Array([1, 2]);
  structuredClone(bytes.buffer, { transfer: [bytes.buffer] });
  expect(() => write({ ...tree, 'last one': bytes })).toThrow('does not fit');
  expect(() => write({ ...tree, 'last one': new Uint16Array(2) })).toThrow('does not fit');
  expect(() => write(Object.create({ ...tree }) as object)).toThrow('does not fit');
  const wide = Object.defineProperty(new Uint16Array([257]), Symbol.toStringTag, { value: 'Uint8Array' });
  expect(() => write({ ...tree, 'last one': wide })).toThrow('does not fit');
  class Root {}
  const rootless = Object.assign(Object.create(null) as object, { ...tree, isPrototypeOf: 1, constructor: Object });
  const named = Object.assign(Object.create(null) as object, { ...tree, constructor: Root });
  for (const parent of [rootless, named]) expect(() => write(Object.create(parent) as object)).toThrow('does not fit');
});
