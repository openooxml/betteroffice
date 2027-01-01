import { expect, it } from 'bun:test';
import type { PictureRegion } from '@betteroffice/xlsx';
import { objectAtPoint } from './sheetObjects';

const picture = (id: string, order: number, corners?: PictureRegion['corners']): PictureRegion => {
  const rect = { x: 100, y: 100, w: 100, h: 100 };
  return { id, label: '', rect, clip: rect, movable: true, resizable: false, order, ...(corners && { corners }) };
};

it('finds a turned picture within its corners and what lies under it beside them', () => {
  const below = picture('below', 0);
  const turned = picture('turned', 1, [[150, 100], [200, 150], [150, 200], [100, 150]]);
  const at = (x: number, y: number) => objectAtPoint({ charts: [], pictures: [below, turned] }, x, y)?.id;
  expect([at(150, 150), at(150, 105), at(195, 150)]).toEqual(['turned', 'turned', 'turned']);
  expect([at(105, 105), at(195, 105), at(195, 195), at(105, 195)]).toEqual(['below', 'below', 'below', 'below']);
  expect(at(95, 150)).toBeUndefined();
});
