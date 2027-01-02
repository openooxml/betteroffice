import { expect, test } from 'bun:test';
import { messageRefusal, type MessageNode } from './messageRefusal';

const text: MessageNode = { kind: 'string' };
const node: MessageNode = {
  kind: 'union',
  tag: 'edit',
  variants: [{
    name: 'cells',
    type: {
      kind: 'struct',
      fields: [
        { name: 'row', type: { kind: 'int', min: 0, max: 4294967295 } },
        { name: 'size', type: { kind: 'float64' }, optional: true, nullable: true },
        { name: 'bold', type: { kind: 'bool' }, optional: true },
        { name: 'side', type: { kind: 'enum', members: ['left', 'right'] }, optional: true },
        { name: 'days', type: { kind: 'array', element: text, length: 2 }, optional: true },
        { name: 'cells', type: { kind: 'array', element: { kind: 'struct', fields: [{ name: 'input', type: text }] } }, optional: true },
      ],
    },
  }],
};
const refusal = (fields: object, strict = false) => messageRefusal(node, { edit: 'cells', row: 1, ...fields }, { strict });

test('says nothing of a value that fits', () => {
  expect(refusal({ size: null, bold: true, side: 'left', days: ['a', 'b'], cells: [{ input: 'é🙂' }], other: undefined }, true)).toBeUndefined();
  expect(refusal({ other: 1 })).toBeUndefined();
});

test.each([
  [{ row: undefined }, 'row is missing'],
  [{ row: 1.5 }, 'row must be a whole number from 0 to 4294967295'],
  [{ row: 4294967296 }, 'row must be a whole number from 0 to 4294967295'],
  [{ row: '1' }, 'row must be a whole number from 0 to 4294967295'],
  [{ size: '1' }, 'size must be a number'],
  [{ size: Number.NaN }, 'size must be a number'],
  [{ bold: null }, 'bold must be true or false'],
  [{ side: 'middle' }, 'side must be one of left, right'],
  [{ days: 'ab' }, 'days must be a list'],
  [{ days: ['a'] }, 'days must be a list of 2'],
  [{ cells: [{ input: 'a' }, null] }, 'cells.1 must be an object'],
  [{ cells: [{ input: 'a' }, { input: 5 }] }, 'cells.1.input must be text'],
  [{ cells: [{ input: 'a\ud800' }] }, 'cells.0.input holds half of a character'],
  [{ edit: 'other' }, 'edit must be one of cells'],
])('names the field of %j', (fields, words) => {
  expect(refusal(fields)).toBe(words);
});

test('names what is there and wrong before what is missing, in the order of the value', () => {
  expect(refusal({ row: undefined, side: 'middle', bold: null })).toBe('side must be one of left, right');
});

test('names an unknown field where none is allowed', () => {
  expect(refusal({ other: 1 }, true)).toBe('other is not a known field');
  expect(refusal({ cells: [{ input: 'a', other: 1 }] }, true)).toBe('cells.0.other is not a known field');
});

test('follows definitions that hold themselves', () => {
  const tree: MessageNode = {
    kind: 'defs',
    defs: [{
      name: 'block',
      type: {
        kind: 'struct',
        fields: [
          { name: 'text', type: text },
          { name: 'blocks', type: { kind: 'array', element: { kind: 'ref', name: 'block' } }, optional: true },
        ],
      },
    }],
    root: { kind: 'array', element: { kind: 'ref', name: 'block' } },
  };
  expect(messageRefusal(tree, [{ text: 'a', blocks: [{ text: 'b', blocks: [] }] }])).toBeUndefined();
  expect(messageRefusal(tree, [{ text: 'a', blocks: [{ text: 'b', blocks: [{}] }] }])).toBe('0.blocks.0.blocks.0.text is missing');
});

test('looks at every entry of a map, whatever its name', () => {
  const sizes: MessageNode = { kind: 'map', value: { kind: 'float64' } };
  expect(messageRefusal(sizes, { a: 1, other: 2, none: undefined }, { strict: true })).toBeUndefined();
  expect(messageRefusal(sizes, { a: 1, other: '2' })).toBe('other must be a number');
  expect(messageRefusal(sizes, { 'a\ud800': 1 })).toBe('a name in the value holds half of a character');
  expect(messageRefusal(sizes, [1])).toBe('the value must be an object');
});

test('takes null for "not given" only where a writer does', () => {
  expect(messageRefusal(node, { edit: 'cells', row: 1, bold: null }, { nullAsAbsent: true })).toBeUndefined();
  expect(messageRefusal(node, { edit: 'cells', row: null }, { nullAsAbsent: true })).toBe('row must be a whole number from 0 to 4294967295');
});
