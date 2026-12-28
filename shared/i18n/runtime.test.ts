import { expect, test } from 'bun:test';
import { createT, deepMerge } from './runtime';

const base = {
  toolbar: { bold: 'Bold', save: 'Save' },
  count: '{n} items',
  plural: '{count, plural, =0 {none} one {# item} other {# items}}',
};

test('deepMerge falls back to the base for null leaves', () => {
  const merged = deepMerge(base, { toolbar: { bold: 'Fett', save: null } });
  expect(merged).toEqual({ ...base, toolbar: { bold: 'Fett', save: 'Save' } });
});

test('deepMerge returns the base when there is no override', () => {
  expect(deepMerge(base, undefined)).toBe(base);
});

test('createT interpolates vars and returns the key when missing', () => {
  const t = createT<keyof typeof base | 'missing'>(base, 'en');
  expect(t('count', { n: 3 })).toBe('3 items');
  expect(t('missing')).toBe('missing');
});

test('createT resolves exact, one and other plural branches', () => {
  const t = createT<keyof typeof base>(base, 'en');
  expect(t('plural', { count: 0 })).toBe('none');
  expect(t('plural', { count: 1 })).toBe('1 item');
  expect(t('plural', { count: 5 })).toBe('5 items');
});
