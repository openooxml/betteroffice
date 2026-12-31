import { expect, test } from 'bun:test';
import { trackedChangeRevisionId } from './trackedChangeCardId';

test('tracked change card ids keep a negative revision id', () => {
  expect(trackedChangeRevisionId('tc-7-0')).toBe('7');
  expect(trackedChangeRevisionId('tc--3-0')).toBe('-3');
  expect(trackedChangeRevisionId('tc--3-12')).toBe('-3');
});
