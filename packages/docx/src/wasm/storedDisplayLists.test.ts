import { beforeAll, expect, test } from 'bun:test';
import type { DisplayList } from '../layout/render/displayList';
import type { DisplayListPagesUpdate } from '../layout/render/displayListQueries';
import * as layout from './layout';

const page = {
  pageIndex: 0,
  width: 100,
  height: 100,
  primitives: [{
    kind: 'text', text: 'abcd', x: 10, baselineY: 20, width: 40,
    font: '10px serif', color: '#000', docStart: 1, docEnd: 5,
  }],
};
const listed = (extra: object = {}): string => JSON.stringify({ pages: [page], ...extra });
const rectsOf = (handle: number): unknown => JSON.parse(layout.rangeRectsByHandle(handle, 1, 3));

let rects: unknown;
beforeAll(async () => {
  await layout.preloadDisplayListQueryWasm();
  const handle = layout.openDisplayList(listed());
  rects = rectsOf(handle);
  layout.closeDisplayList(handle);
  expect(rects).toHaveLength(1);
}, 30_000);

test('an update may leave out the pages it does not replace', () => {
  const handle = layout.openDisplayList(listed());
  try {
    layout.updateDisplayList(handle, '{"total":1,"reuse":[[0,0]]}');
    expect(rectsOf(handle)).toEqual(rects);
  } finally {
    layout.closeDisplayList(handle);
  }
});

test('a drawing may nest its groups as deep as the document reader allows', () => {
  let drawingScene: object = { type: 'group', children: [] };
  for (let depth = 1; depth < 32; depth++) drawingScene = { type: 'group', children: [drawingScene] };
  const shape = { kind: 'shape', x: 50, y: 50, w: 20, h: 20, geometryPath: [], drawingScene: { version: 1, root: drawingScene } };
  const handle = layout.openDisplayList(JSON.stringify({ pages: [{ ...page, primitives: [...page.primitives, shape] }] }));
  try {
    expect(rectsOf(handle)).toEqual(rects);
  } finally {
    layout.closeDisplayList(handle);
  }
});

test('one update carries every page of a very long document', () => {
  const [shown] = page.primitives;
  const items = new Array(2 ** 24 + 1).fill(0);
  const drawing = { kind: 'shape', x: 50, y: 50, w: 20, h: 20, geometryPath: [], drawingScene: { version: 1, items } };
  const text = { ...shown!, text: 'x'.repeat(2 ** 20), docStart: 10, docEnd: 11 };
  const pages = [{ ...page, primitives: [...page.primitives, drawing, ...new Array(65).fill(text)] }];
  const handle = layout.openDisplayList.data({ pages } as unknown as DisplayList);
  try {
    expect(rectsOf(handle)).toEqual(rects);
  } finally {
    layout.closeDisplayList(handle);
  }
}, 60_000);

test('properties a display list does not have are not read', () => {
  const extended = listed({ keep: true, total: 7, reuse: [[0, 3]], shift: [[0, 0, []]] });
  const handle = layout.openDisplayList(extended);
  try {
    expect(rectsOf(handle)).toEqual(rects);
  } finally {
    layout.closeDisplayList(handle);
  }
  expect(JSON.parse(layout.rangeRectsJson(extended, 1, 3))).toEqual(rects);
});

test('questions over a serialized list leave every open handle open and none of their own', () => {
  const handles = Array.from({ length: 8 }, () => layout.openDisplayList(listed()));
  try {
    expect(JSON.parse(layout.rangeRectsJson(listed(), 1, 3))).toEqual(rects);
    expect(JSON.parse(layout.rangeRectsOnPagesJson(listed(), 1, 3, 0, 0))).toEqual(rects);
    expect(JSON.parse(layout.rangeRectsRegionJson(listed(), 'body', '', 1, 3))).toEqual(rects);
    expect(JSON.parse(layout.hitTestRegionsJson(listed(), 0, 15, 15))).toMatchObject({ region: 'body', target: 'text' });
    layout.verticalMoveJson(listed(), 2, 'down', 20);
    for (const handle of handles) expect(rectsOf(handle)).toEqual(rects);
    // Handles count up, so these are the ones the five questions could have used.
    for (let own = 1; own <= 5; own++) expect(() => rectsOf(handles.at(-1)! + own)).toThrow(/unknown display-list handle/);
  } finally {
    handles.forEach((handle) => layout.closeDisplayList(handle));
  }
});

const broken = { total: 1, keep: true, replace: [[0, { ...page, width: 'wide' }]] };
for (const [name, send] of [
  ['text that is not JSON', (handle: number) => layout.updateDisplayList(handle, '{')],
  ['text with null for a list', (handle: number) => layout.updateDisplayList(handle, '{"total":1,"keep":true,"replace":null}')],
  ['text with a page that cannot be read', (handle: number) => layout.updateDisplayList(handle, JSON.stringify(broken))],
  ['data with a page that cannot be read', (handle: number) =>
    layout.updateDisplayList.data(handle, broken as unknown as DisplayListPagesUpdate)],
] as const) {
  test(`an update of ${name} closes its handle`, () => {
    const handle = layout.openDisplayList(listed());
    try {
      expect(() => send(handle)).toThrow();
      expect(() => rectsOf(handle)).toThrow(/unknown display-list handle/);
    } finally {
      layout.closeDisplayList(handle);
    }
  });
}
