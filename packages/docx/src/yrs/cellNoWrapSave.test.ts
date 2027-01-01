import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import type { Document } from '../types/document';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { parseDocx } from '../docx/parser';
import { readTableFragment } from './clipboardFragment';
import { documentToYrs } from './documentToYrs';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { yrsToDocument } from './yrsToDocument';

beforeAll(async () => {
  const wasm = (path: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated', path)));
  await preloadEditWasm(wasm('edit/docx_edit_bg.wasm'));
  await preloadOpcWasm(wasm('opc/ooxml_opc_bg.wasm'));
}, 30_000);

const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const row = (text: string, properties = '') =>
  `<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${properties}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc></w:tr>`;

function fixture(rows: string, columns = 1, around = (table: string) => table): Uint8Array {
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
    ['_rels/.rels', `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" ` +
      'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'],
    ['word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
      `${around(`<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(columns)}</w:tblGrid>${rows}</w:tbl>`)}<w:p/><w:sectPr/></w:body></w:document>`],
  ].map(([path, xml]) => [path!, toBytes(xml!)]))));
}

const range = (at: number, tableIndex = 0) => {
  const loc = { story: 'body', tableIndex, row: at, column: 0 };
  return { anchor: loc, head: loc };
};
const noWraps = (document: Document) => document.package.document.content.flatMap((block) =>
  block.type === 'table' ? [block.rows.map(({ cells }) => cells[0]!.formatting?.noWrap ?? null)] : []);
const noWrap = (document: Document) => noWraps(document)[0];

test('a no-wrap that a cell turns off stays with it over saves that build on each other', async () => {
  const session = await createYrsSession({ clientId: 81001 });
  try {
    session.openDocx(fixture(row('A') + row('B') + row('C', '<w:noWrap w:val="0"/>')), true);
    let saved = yrsToDocument(session, session.materializeDocx()!);
    expect(noWrap(saved)).toEqual([null, null, false]);
    session.deleteRow(range(0));
    saved = yrsToDocument(session, saved);
    expect(noWrap(saved)).toEqual([null, false]);
    for (const verticalAlign of ['center', 'bottom']) {
      session.setCellTextFormat(range(0), { verticalAlign });
      saved = yrsToDocument(session, saved);
      expect(noWrap(saved)).toEqual([null, false]);
    }
    for (const [patch, expected] of [[{ noWrap: true }, true], [{ noWrap: false, verticalAlign: 'top' }, false]] as const) {
      session.setCellTextFormat(range(1), patch);
      saved = yrsToDocument(session, saved);
      expect(noWrap(saved)).toEqual([null, expected]);
    }
  } finally {
    session.destroy();
  }
});

test('a cleared no-wrap leaves the file, and undo brings it back', async () => {
  const session = await createYrsSession({ clientId: 81007 });
  try {
    session.openDocx(fixture(row('A', '<w:noWrap w:val="0"/>') + row('B')), true);
    const base = session.materializeDocx()!;
    session.setCellTextFormat(range(0), { noWrap: null, verticalAlign: 'center' });
    expect(noWrap(yrsToDocument(session, base))).toEqual([null, null]);
    expect(session.undo()).toBe(true);
    expect(noWrap(yrsToDocument(session, base))).toEqual([false, null]);
  } finally {
    session.destroy();
  }
});

test('a copied row does not take the no-wrap of a cell in the document it is pasted into', async () => {
  const [from, into] = [await createYrsSession({ clientId: 81008 }), await createYrsSession({ clientId: 81009 })];
  try {
    from.openDocx(fixture(row('A')), true);
    from.insertRow(range(0).anchor, 'below');
    into.openDocx(fixture(row('B', '<w:noWrap w:val="0"/>')), true);
    const fragment = readTableFragment(from, { story: 'body', tableIndex: 0 }, { top: 1, bottom: 1, left: 0, right: 0 });
    into.insertTableFragment({ story: 'body', paraId: into.paragraphs('body').at(-1)!.paraId, offset: 0 }, fragment);
    let saved = yrsToDocument(into, into.materializeDocx()!);
    expect(noWraps(saved).flat().sort()).toEqual([false, null]);
    into.setCellTextFormat(range(0), { verticalAlign: 'center' });
    into.setCellTextFormat(range(0, 1), { verticalAlign: 'center' });
    saved = yrsToDocument(into, saved);
    expect(noWraps(saved).flat().sort()).toEqual([false, null]);
  } finally {
    from.destroy();
    into.destroy();
  }
});

test('a table keeps the settings of its own source when others were deleted and got new rows', async () => {
  const between = '</w:tbl><w:p/><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>';
  const session = await createYrsSession({ clientId: 81003 });
  try {
    session.openDocx(fixture([row('A'), row('B1') + row('B2'), row('C1') + row('C2', '<w:tcBorders><w:bottom w:val="single" w:sz="8" w:color="FF0000"/></w:tcBorders><w:noWrap w:val="0"/>')].join(between)), true);
    session.deleteTable({ story: 'body', tableIndex: 0 });
    session.insertRow(range(0, 1).anchor, 'above');
    let saved = yrsToDocument(session, session.materializeDocx()!);
    expect(noWraps(saved)).toEqual([[null, null], [null, null, false]]);
    for (const verticalAlign of ['center', 'bottom']) {
      session.setCellTextFormat(range(0), { verticalAlign });
      saved = yrsToDocument(session, saved);
      expect(noWraps(saved)).toEqual([[null, null], [null, null, false]]);
      expect(saved.package.document.content.flatMap((block) => block.type === 'table'
        ? block.rows.map(({ cells }) => cells[0]!.formatting?.borders?.bottom?.color?.rgb ?? null) : [])).toEqual([null, null, null, null, 'FF0000']);
    }
  } finally {
    session.destroy();
  }
});

test('a table keeps its own source in front of a new one with an added row', async () => {
  const between = '</w:tbl><w:p/><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>';
  const session = await createYrsSession({ clientId: 81010 });
  try {
    session.openDocx(fixture([row('A'), row('B1') + row('B2', '<w:noWrap w:val="0"/>')].join(between)), true);
    session.deleteTable({ story: 'body', tableIndex: 0 });
    session.insertTable({ story: 'body', paraId: session.paragraphs('body').at(-1)!.paraId, offset: 1 }, 1, 1);
    session.insertRow(range(0, 1).anchor, 'above');
    let saved = yrsToDocument(session, session.materializeDocx()!);
    expect(noWraps(saved)).toEqual([[null, false], [null, null]]);
    for (const verticalAlign of ['center', 'bottom']) {
      session.setCellTextFormat(range(0), { verticalAlign });
      saved = yrsToDocument(session, saved);
      expect(noWraps(saved)).toEqual([[null, false], [null, null]]);
    }
  } finally {
    session.destroy();
  }
});

/** Copies rows `first` to `last` of the first table and pastes them as a table of their own into the last paragraph. */
function copyRows(session: YrsSession, first: number, last: number, right = 0): void {
  const fragment = readTableFragment(session, { story: 'body', tableIndex: 0 }, { top: first, bottom: last, left: 0, right });
  session.insertTableFragment({ story: 'body', paraId: session.paragraphs('body').at(-1)!.paraId, offset: 0 }, fragment);
}

test('a table keeps its own source beside a copy of one of its rows, or of the whole table', async () => {
  const merged = '<w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p/></w:tc><w:tc><w:tcPr/><w:p/></w:tc></w:tr>' +
    '<w:tr><w:tc><w:tcPr><w:vMerge/><w:shd w:val="clear" w:color="auto" w:fill="00FF00"/><w:noWrap w:val="0"/></w:tcPr><w:p/></w:tc><w:tc><w:tcPr><w:noWrap w:val="0"/></w:tcPr><w:p/></w:tc></w:tr>';
  for (const whole of [false, true]) {
    const session = await createYrsSession({ clientId: 81004 });
    try {
      session.openDocx(fixture(merged, 2, (table) => `${table}<w:p/>`), true);
      session.insertRow(range(1).anchor, 'below');
      copyRows(session, whole ? 0 : 2, 2, 1);
      let saved = yrsToDocument(session, session.materializeDocx()!);
      for (const width of [2100, 2200]) {
        session.setColumnWidth(range(0).anchor, width);
        saved = yrsToDocument(session, saved);
        const [own] = saved.package.document.content.filter((block) => block.type === 'table');
        const [lower, right] = own!.rows[1]!.cells.map(({ formatting }) => formatting);
        expect([lower?.shading?.fill?.rgb, right?.noWrap]).toEqual(['00FF00', false]);
      }
    } finally {
      session.destroy();
    }
  }
});

test('a table left with added rows keeps its shading behind a new table with an added row', async () => {
  const session = await createYrsSession({ clientId: 81006 });
  try {
    session.openDocx(fixture(row('A', '<w:shd w:val="clear" w:color="auto" w:fill="00FF00"/>'), 1, (table) => `<w:p/>${table}`), true);
    session.insertRow(range(0).anchor, 'below');
    session.deleteRow(range(0));
    session.insertTable({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 0 }, 1, 1);
    session.insertRow(range(0).anchor, 'above');
    let saved = yrsToDocument(session, session.materializeDocx()!);
    for (const width of [2100, 2200]) {
      session.setColumnWidth(range(0, 1).anchor, width);
      saved = yrsToDocument(session, saved);
      const fills = saved.package.document.content.flatMap((block) => block.type === 'table'
        ? [block.rows.map(({ cells }) => cells[0]!.formatting?.shading?.fill?.rgb ?? null)] : []);
      expect(fills).toEqual([[null, null], ['00FF00']]);
    }
  } finally {
    session.destroy();
  }
});

test('a bookmark around a table stays there when one of its rows is pasted elsewhere', async () => {
  const session = await createYrsSession({ clientId: 81005 });
  try {
    const around = fixture(row('A'), 1, (table) => `<w:bookmarkStart w:id="3" w:name="Around"/>${table}<w:bookmarkEnd w:id="3"/><w:p><w:r><w:t>After</w:t></w:r></w:p>`);
    session.openDocx(around, true);
    session.insertRow(range(0).anchor, 'below');
    copyRows(session, 1, 1);
    const xml = new TextDecoder().decode(unzipContainer((await saveYrsDocx(session)).bytes)['word/document.xml']);
    const places = ['<w:bookmarkStart', '<w:tbl>', '</w:tbl>', '<w:bookmarkEnd', 'After', '<w:tbl>'].reduce<number[]>((found, mark) =>
      [...found, xml.indexOf(mark, (found.at(-1) ?? -1) + 1)], []);
    expect(places.every((place) => place >= 0), xml).toBe(true);
  } finally {
    session.destroy();
  }
});

test('what a session seeded in TypeScript stores does not say that a cell turns no-wrap off', async () => {
  const off = '<w:noWrap w:val="0"/>';
  const change = (properties: string) => '<w:tcPrChange w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z">' +
    `<w:tcPr>${properties}</w:tcPr></w:tcPrChange>`;
  const box = (table: string) => '</w:tbl><w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml">' +
    `<v:shape id="Box" style="width:216pt;height:108pt"><v:textbox><w:txbxContent>${table}<w:p/></w:txbxContent></v:textbox></v:shape>` +
    '</w:pict></w:r></w:p><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>';
  const stored = async (properties: string) => {
    const rows = row('A', properties) + row('B', change(properties));
    const inner = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
    const session = await createYrsSession({ clientId: 81002 });
    try {
      documentToYrs(session, await parseDocx(fixture(rows + box(inner) + row('C')).slice().buffer as ArrayBuffer, { preloadFonts: false }));
      // A drawing keeps its source XML beside what is read of it.
      return JSON.stringify(session.storySegments('body'), (key, entry: unknown) => key === 'xml' ? undefined : entry);
    } finally {
      session.destroy();
    }
  };
  const segments = await stored(off);
  expect(segments).toContain('tableCell');
  expect(segments).toBe(await stored(''));
  expect(segments).not.toBe(await stored('<w:noWrap/>'));
});
