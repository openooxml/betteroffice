import { expect, test } from 'bun:test';
import { markCopiedGridChange, withSessionRevisionIds } from './sessionRevisionIds';

test('a copied grid change gets a distinct numeric id across XML integer spellings', () => {
  for (const id of ['1', '+1', ' 1 ', '\t+001\n']) {
    const gridChange = `<w:tblGridChange w:id="${id}"><w:tblGrid/></w:tblGridChange>`;
    const original = { gridChange };
    const copy = { gridChange };
    markCopiedGridChange(copy);
    withSessionRevisionIds([original, copy], () => {
      expect(original.gridChange).toBe(gridChange);
      expect(copy.gridChange).toBe('<w:tblGridChange w:id="2"><w:tblGrid/></w:tblGridChange>');
    });
    expect(copy.gridChange).toBe(gridChange);
  }
});

test('revision id wraparound skips signed ids in other raw XML', () => {
  const change = { gridChange: '<w:tblGridChange w:id="2147483647"><w:tblGrid/></w:tblGridChange>' };
  const row = { propertyExceptions: "<w:tblPrEx><w:tblPrExChange w:id=' +01 '/></w:tblPrEx>" };
  markCopiedGridChange(change);
  const written = withSessionRevisionIds([change, row], () => change.gridChange);
  expect(written).toBe('<w:tblGridChange w:id="2"><w:tblGrid/></w:tblGridChange>');
});
