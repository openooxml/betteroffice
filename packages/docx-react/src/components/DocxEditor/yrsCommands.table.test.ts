import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import { createYrsSession, type YrsSession } from '@betteroffice/docx/yrs';
import { makeDocx } from '../../../../docx/src/yrs/__fixtures__/structureKeptDocx';
import {
  currentYrsSplitCellConfig,
  currentYrsTableContext,
  currentYrsTableProperties,
  setYrsCellTextDirection,
  toggledHeaderRows,
  yrsCellLocFromStory,
  yrsCellStory,
  yrsTableSelectionStories,
} from './yrsCommands';

const textDirection = (session: YrsSession, story: string, cell = 0) =>
  (session.tablePayload(story, 0) as unknown as { rows: Array<{ cells: Array<{ tcPr?: { textDirection?: string } }> }> })
    .rows[0]!.cells[cell]!.tcPr?.textDirection;

const sessions: YrsSession[] = [];

beforeAll(() =>
  preloadEditWasm(
    new Uint8Array(
      readFileSync(
        resolve(import.meta.dir, '../../../../docx/src/wasm/generated/edit/docx_edit_bg.wasm')
      )
    )
  ),
  30_000
);
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

test('table state reads its own table, not the whole story', async () => {
  const session = await createYrsSession();
  sessions.push(session);
  const { paraId } = session.createStory('body', 'before');
  session.insertTable({ story: 'body', paraId, offset: 0 }, 1, 1);
  const { table } = session.insertTable({ story: 'body', paraId, offset: 6 }, 2, 3);
  expect(table.tableIndex).toBe(1);
  const border = (rgb: string) => ({ style: 'single', size: 4, color: { rgb } });
  const corner = { ...table, row: 0, column: 0 };
  session.setCellBorders(
    { anchor: corner, head: corner },
    { bottom: border('111111'), left: border('222222'), right: border('333333'), top: border('444444') }
  );

  const payloads = session
    .storySegments('body')
    .flatMap((segment) =>
      segment.kind === 'embed' && segment.embedKind === 'table' ? [segment.payload] : []
    );
  expect(payloads).toHaveLength(2);
  // Key order too: the table context reports the first border color it finds.
  payloads.forEach((payload, index) =>
    expect(JSON.stringify(session.tablePayload('body', index))).toBe(JSON.stringify(payload))
  );
  for (const index of [2, 2 ** 32, 2 ** 32 + 1, -1, 0.5]) {
    expect(session.tablePayload('body', index)).toBeNull();
    expect(() => session.tablePayload('missing', index)).toThrow();
  }

  const cell = { ...table, row: 1, column: 2 };
  const story = yrsCellStory(session, cell)!;
  session.setSelection({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 });
  session.setCellSelection({ anchor: { ...cell, column: 1 }, head: cell });

  const storySegments = session.storySegments;
  let wholeStoryReads = 0;
  session.storySegments = (read) => {
    wholeStoryReads += 1;
    return storySegments(read);
  };
  expect(currentYrsTableContext(session)).toMatchObject({
    isInTable: true,
    rowIndex: 1,
    columnIndex: 2,
    rowCount: 2,
    columnCount: 3,
    hasMultiCellSelection: true,
  });
  expect(currentYrsTableProperties(session)).toEqual(
    payloads[1]!.tblPr as Record<string, unknown>
  );
  expect(currentYrsSplitCellConfig(session)).not.toBeNull();
  expect(yrsTableSelectionStories(session)).toEqual([
    yrsCellStory(session, { ...cell, column: 1 })!,
    story,
  ]);
  expect(wholeStoryReads).toBe(0);
});

test('the header row toggle covers every row of a merged cell, whichever column holds it', async () => {
  const session = await createYrsSession();
  sessions.push(session);
  const { paraId } = session.createStory('body', 'before');
  const { table } = session.insertTable({ story: 'body', paraId, offset: 0 }, 5, 3);
  const at = (row: number, column: number) => ({ ...table, row, column });
  session.mergeCells({ anchor: at(0, 0), head: at(1, 0) });
  session.mergeCells({ anchor: at(1, 1), head: at(2, 1) });
  const select = (anchor: ReturnType<typeof at>, head = anchor) => {
    const story = yrsCellStory(session, head)!;
    session.setSelection({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 });
    session.setCellSelection({ anchor, head });
    return currentYrsTableContext(session)!;
  };
  // The merged cells of the first two columns hold rows one to three together.
  for (const column of [0, 1, 2]) expect(toggledHeaderRows(select(at(0, column)))).toBe(3);
  expect(toggledHeaderRows(select(at(3, 2)))).toBe(4);
  expect(select(at(0, 1), at(0, 2)).selectedRows).toEqual({ first: 0, last: 2 });
  expect(select(at(0, 0), at(0, 1)).selectedRows).toEqual({ first: 0, last: 2 });
  expect(select(at(2, 2)).selectedRows).toEqual({ first: 0, last: 2 });
  expect(select(at(2, 2), at(4, 2)).selectedRows).toEqual({ first: 0, last: 4 });
  session.setTableHeaderRows(table, 4);
  for (const count of [2 ** 32, 6, -1, 0.5, NaN]) expect(() => session.setTableHeaderRows(table, count)).toThrow();
  for (const [row, column] of [[0, 0], [1, 2], [2, 2]] as const) expect(toggledHeaderRows(select(at(row, column)))).toBe(0);
  expect(toggledHeaderRows(select(at(3, 0)))).toBe(3);
});

test('cell text turns up and down and back, but not in a control that locks its contents', async () => {
  const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell('A')}${cell('B')}</w:tr></w:tbl>`;
  const after = '<w:p><w:r><w:t>After</w:t></w:r></w:p>';
  const held = (lock: string) =>
    `<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="${lock}"/></w:sdtPr><w:sdtContent>${table}</w:sdtContent></w:sdt>`;
  for (const [name, body, turns] of [
    ['a table of its own', table, true],
    ['sdtLocked', held('sdtLocked'), true],
    ['contentLocked', held('contentLocked'), false],
    ['sdtContentLocked', held('sdtContentLocked'), false],
  ] as const) {
    const session = await createYrsSession();
    sessions.push(session);
    session.seedFromDocx(new Uint8Array(makeDocx(body + after)));
    const story = session.storyIds().find((id) => session.paragraphs(id)[0]?.text === 'B')!;
    session.setSelection({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 });
    const holder = yrsCellLocFromStory(story)!.story;
    const before = session.encodeStateVector();
    for (const direction of ['btLr', 'tbRl', null] as const) {
      expect(setYrsCellTextDirection(session, direction), name).toBe(turns);
      expect(textDirection(session, holder, 1) ?? null, name).toBe(turns ? direction : null);
      expect(textDirection(session, holder, 0), name).toBeUndefined();
    }
    if (!turns) expect(session.encodeStateVector(), name).toEqual(before);
  }
});

test('cell locations read the cells an edit created', () => {
  expect(yrsCellLocFromStory('body:t0:r1c2~51')).toEqual({ story: 'body', tableIndex: 0, row: 1, column: 2 });
  expect(yrsCellLocFromStory('body:t0:r0c0~51:t1:r1c2~52')).toEqual({
    story: 'body:t0:r0c0~51',
    tableIndex: 1,
    row: 1,
    column: 2,
  });
  expect(yrsCellLocFromStory('body:t0:r1c2')).toEqual({ story: 'body', tableIndex: 0, row: 1, column: 2 });
});
