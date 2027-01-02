import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { makeDocx, SMART_TAG } from './__fixtures__/structureKeptDocx';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const open: YrsSession[] = [];
beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);
afterEach(() => { open.splice(0).forEach((session) => session.destroy()); });

const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const paragraph = (content: string) => `<w:p>${content}</w:p>`;
const row = (...cells: string[]) => `<w:tr>${cells.map((cell) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${paragraph(run(cell))}</w:tc>`).join('')}</w:tr>`;
const TABLE = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${row('a', 'b')}${row('c', 'd')}</w:tbl>`;
const NOTE = `<w:comment w:id="1" w:author="Ada">${paragraph(run('Note'))}</w:comment>`;
const KEPT = paragraph(SMART_TAG);
const PAGE = '<w:r><w:br w:type="page"/></w:r>';
const COLUMN = '<w:r><w:br w:type="column"/></w:r>';
const deleted = (content: string) => `<w:del w:id="90" w:author="Ada" w:date="2026-01-01T00:00:00Z">${content}</w:del>`;
const LINES: Record<string, string> = {
  'a bookmark, a line break and a page break': `<w:bookmarkStart w:id="4" w:name="top"/>${run('ABC')}<w:bookmarkEnd w:id="4"/><w:r><w:br/></w:r>${run('DEF')}${PAGE}`,
  'a comment that ends in a deletion, and a page break': `${run('aa')}<w:commentRangeStart w:id="1"/>${run('bb')}${deleted('<w:r><w:delText>c</w:delText></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>')}${run('ee')}${PAGE}`,
  'a comment that ends in a deletion, and a column break': `${run('aa')}<w:commentRangeStart w:id="1"/>${run('bb')}${deleted('<w:r><w:delText>c</w:delText></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>')}${run('ee')}${COLUMN}`,
};
const at = { story: 'body', tableIndex: 0, row: 0, column: 0 };
const COMMANDS: Record<string, (session: YrsSession) => void> = {
  'a new column': (session) => { session.insertColumn(at, 'right'); },
  'a deleted table': (session) => { session.deleteTable(at); },
  'a cell merged with the one below': (session) => { session.mergeCells({ anchor: at, head: { ...at, row: 1 } }); },
};

type Edit = (session: YrsSession) => void | Promise<void>;
const saved = (line: string, ...edits: Edit[]) => savedBeside(TABLE, line, ...edits);
const savedBeside = (table: string, line: string, ...edits: Edit[]) =>
  savedBody(paragraph(run('First')) + paragraph(line) + paragraph(run('Next')) + KEPT + table + paragraph(run('Last')), ...edits);
async function savedBody(body: string, ...edits: Edit[]): Promise<string> {
  const session = await createYrsSession();
  open.push(session);
  session.seedFromDocx(makeDocx(body, NOTE, ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'));
  for (const edit of edits) await edit(session);
  const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
  return new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
}
const breaks = (xml: string) => (xml.match(/<w:br [^>]*w:type="(?:page|column)"[^>]*>/g) ?? []).length;
const type = (line: number) => (session: YrsSession) => {
  const { paraId } = (session.paragraphs('body') as Array<{ paraId: string }>)[line]!;
  session.insertText({ story: 'body', paraId, offset: 1 }, 'x');
};

const place = (session: YrsSession, [line, offset]: [number, number]) => ({
  story: 'body', paraId: (session.paragraphs('body') as Array<{ paraId: string }>)[line]!.paraId, offset,
});
const lineEnd = (session: YrsSession, line: number) =>
  (session.paragraphSpans('body') as Array<{ length: number }>)[line]!.length;
const remove = (start: [number, number], end: [number, number]) => (session: YrsSession) => {
  session.deleteRange({ story: 'body', start: place(session, start), end: place(session, end) });
};

const merged = (properties: string, text: string) => `<w:tc><w:tcPr>${properties}</w:tcPr>${paragraph(run(text))}</w:tc>`;
const wide = TABLE.replace('<w:tr>', `<w:tr>${merged('<w:gridSpan w:val="2"/>', 'wide')}</w:tr><w:tr>`);
const high = TABLE.replace('</w:tblGrid>', `</w:tblGrid><w:tr>${merged('<w:vMerge w:val="restart"/>', 'high')}${merged('', 'x')}</w:tr><w:tr>${merged('<w:vMerge/>', '')}${merged('', 'y')}</w:tr>`);

for (const [name, line] of Object.entries(LINES)) {
  test(`a shaded cell in a table with a wide cell keeps the break of a line with ${name} once`, async () => {
    const shade = (session: YrsSession) => {
      const cell = { ...at, row: 1 };
      session.setCellShading({ anchor: cell, head: cell }, 'FFCC00');
    };
    for (const typed of [[0], [1], [1, 2]]) expect(breaks(await savedBeside(wide, line, ...typed.map(type), shade)), `${typed}`).toBe(1);
  });
}

test('a shaded cell in a table with a wide cell leaves no formatting of another line out', async () => {
  // The model moves this reference behind the end of its comment, into the line before.
  const reference = '<w:r><w:commentReference w:id="1"/></w:r>';
  const line = `<w:commentRangeStart w:id="1"/>${run('AB')}<w:commentRangeEnd w:id="1"/>${run('CD')}</w:p><w:p>${run('EF')}${reference}`;
  const cell = { ...at, row: 1 };
  const xml = await savedBeside(wide, line, (session) => {
    session.formatRange({ story: 'body', start: place(session, [2, 0]), end: place(session, [2, lineEnd(session, 2)]) }, { bold: true });
    session.setCellShading({ anchor: cell, head: cell }, 'FFCC00');
  });
  expect(xml.match(/<w:commentReference/g)).toHaveLength(1);
  expect(xml).toMatch(/<w:b ?\/>.*<w:t[^>]*>EF</);
});

test('a row of a table with a high cell comes and goes beside lines in a cell that only a splice of rows keeps', async () => {
  const end = '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>';
  const lines = [`<w:commentRangeStart w:id="1"/>${run('One')}`, run('Mid') + PAGE, deleted(`<w:r><w:delText>Three</w:delText></w:r>${end}`), run('Other')];
  const holder = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${lines.map(paragraph).join('')}</w:tc></w:tr></w:tbl>`;
  const cell = { ...at, tableIndex: 1, row: 2 };
  for (const edit of [
    (session: YrsSession) => { session.insertRow(cell, 'below'); },
    (session: YrsSession) => { session.deleteRow({ anchor: cell, head: cell }); },
  ]) {
    const xml = await savedBeside(holder + paragraph(run('Plain')) + high, run('ABC'), (session) => {
      const { story } = (session.tablePayload('body', 0) as { rows: Array<{ cells: Array<{ story: string }> }> }).rows[0]!.cells[0]!;
      const { paraId } = (session.paragraphs(story) as Array<{ paraId: string }>)[0]!;
      session.insertText({ story, paraId, offset: 1 }, 'x');
    }, edit);
    expect(xml).toContain(paragraph(lines[1]!));
  }
});

test('a row of a table with a high cell comes and goes without the rest, also behind a suggested page break', async () => {
  // The whole write puts this break behind the table.
  const ahead = paragraph(`${run('AB')}<w:ins w:id="91" w:author="Ada" w:date="2026-01-01T00:00:00Z">${PAGE}</w:ins>`);
  const cell = { ...at, row: 2 };
  for (const edit of [
    (session: YrsSession) => { session.insertRow(cell, 'below'); },
    (session: YrsSession) => { session.deleteRow({ anchor: cell, head: cell }); },
  ]) expect(await savedBeside(ahead + high, run('ABC'), edit)).toContain(`${ahead}<w:tbl>`);
});

for (const [command, edit] of Object.entries(COMMANDS)) {
  for (const [name, line] of Object.entries(LINES)) {
    test(`${command} beside typing keeps the break of a line with ${name} once`, async () => {
      for (const typed of [[0], [1], [1, 2]]) expect(breaks(await saved(line, ...typed.map(type), edit)), `${typed}`).toBe(1);
    });
  }

  test(`${command} beside a page break that was deleted, or moved by joining two lines, leaves the break where it belongs`, async () => {
    // The model holds a break in front of the next paragraph.
    expect(breaks(await saved(run('AB') + PAGE, remove([2, 0], [2, 1]), edit))).toBe(0);
    const joined = LINES['a comment that ends in a deletion, and a page break']!;
    expect(breaks(await saved(joined, (session) => { remove([1, lineEnd(session, 1)], [2, 0])(session); }, edit))).toBe(1);
  });

  test(`${command} beside a deleted line leaves its smart tag to no other text`, async () => {
    expect(await saved(SMART_TAG + run('Gone'), remove([1, 0], [2, 0]), edit)).not.toContain('<w:t>Next</w:t></w:r></w:smartTag>');
  });

  test(`${command} leaves a page break between two words where it is`, async () => {
    const words = run('AB') + PAGE + run('CD');
    for (const typed of [[], [0]]) expect(await saved(words, ...typed.map(type), edit)).toContain(words);
    expect(breaks(await saved(words, remove([2, 0], [2, 1]), edit))).toBe(0);
  });

  test(`${command} takes one page break away and puts another in`, async () => {
    const put = (session: YrsSession) => { session.insertPageBreak(place(session, [1, 2])); };
    const xml = await saved(`${run('AB')}${PAGE}</w:p><w:p>${run('CD')}${PAGE}`, remove([3, 0], [3, 1]), put, edit);
    expect(breaks(xml)).toBe(2);
    expect(xml.lastIndexOf('w:type="page"')).toBeLessThan(xml.indexOf('>CD<'));
  });

  test(`${command} keeps the right one of two page breaks between the same words`, async () => {
    const words = run('AB') + PAGE + run('CD');
    for (const [gone, lines] of [[2, 2], [3, 1]] as const) {
      const xml = await saved(`${words}</w:p><w:p>${words}`, remove([gone, 0], [gone, 1]), edit);
      expect(breaks(xml)).toBe(1);
      const before = xml.slice(0, xml.indexOf('w:type="page"')).replace(/<[^>]*>/g, '');
      expect(before.match(/A/g)).toHaveLength(lines);
    }
  });

  test(`${command} leaves the other paragraphs as they were beside a page break and typing`, async () => {
    for (const line of [run('ABC'), run('ABC') + PAGE]) for (const typed of [[], [0]]) expect(await saved(line, ...typed.map(type), edit)).toContain(KEPT);
  });
}

const SYMBOL = '<w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>';
const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006';
const SHAPE = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const BOX = `<w:r><w:drawing xmlns:wp="${DRAWING}/wordprocessingDrawing" xmlns:a="${DRAWING}/main" xmlns:wps="${SHAPE}"><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="2" name="B"/><a:graphic><a:graphicData uri="${SHAPE}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${paragraph(run('Box'))}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const cellStory = (session: YrsSession, line: number, cell: number) =>
  (session.tablePayload('body', 0) as { rows: Array<{ cells: Array<{ story: string }> }> }).rows[line]!.cells[cell]!.story;
const joinInCell = (session: YrsSession, story: string, offset: number) => {
  const [first, second] = session.paragraphs(story) as Array<{ paraId: string }>;
  session.deleteRange({ story, start: { paraId: first!.paraId, offset }, end: { paraId: second!.paraId, offset: 0 } });
};

for (const [command, edit] of Object.entries(COMMANDS)) {
  test(`${command} leaves the second of two page breaks behind the symbol between them`, async () => {
    const xml = await saved(`${run('AB')}${PAGE}</w:p><w:p>${SYMBOL}${PAGE}`, remove([2, 0], [2, 1]), edit);
    expect(breaks(xml)).toBe(1);
    expect(xml.indexOf('w:type="page"')).toBeGreaterThan(xml.indexOf('<w:sym '));
  });

  test(`${command} beside a deleted line of a cell leaves its smart tag to no other text`, async () => {
    const table = TABLE.replace(paragraph(run('a')), `${paragraph(SMART_TAG)}${paragraph(run('TOKYO'))}`);
    const xml = await savedBeside(table, run('ABC'), (session) => joinInCell(session, cellStory(session, 0, 0), 0), edit);
    expect(xml).not.toContain('<w:t>TOKYO</w:t></w:r></w:smartTag>');
  });
}

test('a shaded cell of a table in a content control brings no deleted page break back', async () => {
  const table = `<w:sdt><w:sdtPr><w:id w:val="77"/></w:sdtPr><w:sdtContent>${TABLE}${paragraph(run('In'))}</w:sdtContent></w:sdt>`;
  const shade = (session: YrsSession) => {
    const story = session.storyIds().find((id) => id !== 'body' && session.paragraphs(id).some(({ text }) => text === 'In'))!;
    const cell = { ...at, story };
    session.setCellShading({ anchor: cell, head: cell }, 'FFCC00');
  };
  expect(breaks(await savedBeside(table, run('AB') + PAGE, remove([2, 0], [2, 1]), shade))).toBe(0);
});

test('a shaded cell of a table with a text box leaves the markup of a line made bold', async () => {
  const custom = `<w:customXml w:uri="urn:x" w:element="place">${run('Hello')}</w:customXml>`;
  const xml = await savedBeside(TABLE.replace(run('b'), BOX), custom, (session) => {
    session.formatRange({ story: 'body', start: place(session, [1, 0]), end: place(session, [1, 5]) }, { bold: true });
    session.setCellShading({ anchor: at, head: at }, 'FFCC00');
  });
  expect(xml).toContain('<w:customXml ');
});

test('a row behind one whose cell lost its last line brings no deleted page break back', async () => {
  const table = high.replace(run('d'), `${run('five')}</w:p><w:p>${run('six')}`);
  const xml = await savedBeside(table, LINES['a bookmark, a line break and a page break']!, remove([2, 0], [2, 1]), (session) => {
    const story = cellStory(session, 3, 1);
    const [first, second] = session.paragraphs(story) as Array<{ paraId: string }>;
    session.deleteRange({ story, start: { paraId: first!.paraId, offset: 4 }, end: { paraId: second!.paraId, offset: 3 } });
    session.insertRow({ ...at, row: 3 }, 'below');
  });
  expect(breaks(xml)).toBe(0);
});

test('two cells merged downwards and then their lines leave the smart tag of the first to no other text', async () => {
  const table = TABLE.replace(run('a'), SMART_TAG).replace(run('c'), run('TOKYO'));
  const xml = await savedBeside(table, run('ABC'), COMMANDS['a cell merged with the one below']!, (session) => joinInCell(session, cellStory(session, 0, 0), 0));
  expect(xml).toContain('>TOKYO<');
  expect(xml).not.toContain('<w:t>TOKYO</w:t></w:r></w:smartTag>');
});

test('a new row behind a suggested page break leaves a row in a content control elsewhere as it was', async () => {
  const ahead = paragraph(`${run('AB')}<w:ins w:id="91" w:author="Ada" w:date="2026-01-01T00:00:00Z">${PAGE}</w:ins>`);
  const control = `<w:sdt><w:sdtPr><w:id w:val="78"/></w:sdtPr><w:sdtContent>${row('e', 'f')}</w:sdtContent></w:sdt>`;
  const template = TABLE.replace(row('a', 'b'), control);
  const xml = await savedBeside(`${ahead}${TABLE}${paragraph(run('Plain'))}${template}`, run('ABC'), (session) => { session.insertRow(at, 'below'); });
  expect(xml).toContain(`${ahead}<w:tbl>`);
  expect(xml).toContain(control);
});

const beforeLastBreak = (xml: string) => xml.slice(0, xml.lastIndexOf('<w:br w:type="page"')).replace(/<[^>]*>/g, '');
for (const command of ['a deleted table', 'a new column'] as const) {
  test(`${command} beside two lines joined over a page break leaves the other break behind them`, async () => {
    const lines = `${run('A')}<w:r><w:br/></w:r>${run('B')}${PAGE}${run('C')}</w:p><w:p>${run('D')}${PAGE}`;
    const xml = await saved(lines, (session) => { remove([1, lineEnd(session, 1)], [2, 1])(session); }, COMMANDS[command]!);
    expect(breaks(xml)).toBe(1);
    expect(beforeLastBreak(xml)).toMatch(/BCD$/);
    // As many as before, with a new one elsewhere.
    const put = await saved(lines, (session) => {
      remove([1, lineEnd(session, 1)], [2, 1])(session);
      session.insertPageBreak(place(session, [0, 2]));
    }, COMMANDS[command]!);
    expect(breaks(put)).toBe(2);
    expect(beforeLastBreak(put)).toMatch(/BCD$/);
  });
}

test('an equation line gone from a merged cell of a table with a text box brings no deleted page break back', async () => {
  const equation = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>';
  const table = TABLE.replace(run('b'), equation).replace(run('c'), BOX);
  const xml = await savedBeside(table, run('AB') + PAGE, remove([2, 0], [2, 1]), (session) => {
    session.mergeCells({ anchor: at, head: { ...at, column: 1 } });
    const story = cellStory(session, 0, 0);
    const [first, second] = session.paragraphs(story) as Array<{ paraId: string }>;
    session.deleteRange({ story, start: { paraId: first!.paraId, offset: 1 }, end: { paraId: second!.paraId, offset: 1 } });
  });
  expect(breaks(xml)).toBe(0);
});

test('a row that merges cover whole keeps its own markup when a row comes and a cell is shaded in the same save', async () => {
  const cells = (properties: string, content: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${properties}</w:tcPr><w:p>${content}</w:p></w:tc>`.repeat(2);
  // The model does not hold the table width a row sets for itself.
  const covered = `<w:tr><w:tblPrEx><w:tblW w:w="9" w:type="dxa"/></w:tblPrEx>${cells('<w:vMerge/>', '')}</w:tr>`;
  const table = TABLE.replace(row('a', 'b'), `<w:tr>${cells('<w:vMerge w:val="restart"/>', run('high'))}</w:tr>${covered}`);
  const shaded = { ...at, row: 3 };
  const xml = await savedBeside(table, run('ABC'), (session) => { session.insertRow(at, 'above'); }, (session) => {
    session.setCellShading({ anchor: shaded, head: shaded }, 'FFCC00');
  });
  expect(xml).toContain('w:fill="FFCC00"');
  expect(xml).toContain(covered);
});

test('a row that merges come to cover whole leaves behind what its lower cells hid', async () => {
  const hiding = high.replace(merged('<w:vMerge/>', ''), merged('<w:vMerge/>', 'hidden'));
  const right = { ...at, column: 1 };
  const kept = await savedBeside(hiding, run('ABC'), (session) => { session.insertColumn(right, 'right'); });
  expect(kept).toContain('hidden');
  const xml = await savedBeside(hiding, run('ABC'), (session) => { session.deleteColumn({ anchor: right, head: right }); });
  expect(xml).not.toContain('hidden');
  expect(xml).toContain('<w:vMerge');
  const reopened = await createYrsSession();
  open.push(reopened);
  reopened.seedFromDocx(makeDocx(/<w:body>(.*?)<w:sectPr/s.exec(xml)![1]!, NOTE));
  const { rows } = reopened.tablePayload('body', 0) as { rows: Array<{ cells: unknown[] }> };
  expect(rows.map(({ cells }) => cells.length)).toEqual([1, 0, 1, 1]);
});

/** A row with a width of its own, which the model does not hold, and the id Word gives it. */
const looks = (width: number, id: string, ...cells: string[]) =>
  `<w:tr${id && ` w14:paraId="${id}"`}><w:tblPrEx><w:tblW w:w="${width}" w:type="dxa"/></w:tblPrEx>${cells.join('')}</w:tr>`;
const looked = (rows: string) => TABLE.replace(/<w:tr>.*<\/w:tr>/s, rows);
const widths = (xml: string) => [...xml.matchAll(/<w:tr[ >].*?<\/w:tr>/gs)].map(([row]) => Number(/<w:tblPrEx><w:tblW w:w="(\d+)"/.exec(row)?.[1] ?? 0));
const cell = (row: number, column = 0) => ({ ...at, row, column });
const shade = (row: number, column = 0) => (session: YrsSession) => {
  session.setCellShading({ anchor: cell(row, column), head: cell(row, column) }, 'FFCC00');
};
const RESTART = '<w:vMerge w:val="restart"/>';
const lower = '<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>';

for (const [kind, id] of [['with ids', (row: number) => `0000000${row}`], ['without ids', () => '']] as const) {
  test(`a row put in the place of a deleted one takes nothing of it, ${kind}`, async () => {
    const rows = looks(111, id(1), merged('', 'a'), merged('', 'b')) + looks(222, id(2), merged('', 'c'), merged('', 'd'));
    const xml = await savedBeside(looked(rows), run('ABC'), (session) => {
      session.deleteRow({ anchor: at, head: at });
      session.insertRow(at, 'above');
    }, shade(1));
    expect(xml).toContain('w:fill="FFCC00"');
    expect(widths(xml)).toEqual([0, 222]);
  });

  test(`the rows left of a merge keep their own markup when its first row goes, ${kind}`, async () => {
    const rows = looks(111, id(1), merged(RESTART, 'high'), merged('', 'b')) + looks(222, id(2), lower, merged('', 'd')) + looks(333, id(3), merged('', 'e'), merged('', 'f'));
    const first = cell(0, 1);
    const xml = await savedBeside(looked(rows), run('ABC'), (session) => { session.deleteRow({ anchor: first, head: first }); }, shade(1));
    expect(widths(xml)).toEqual([222, 333]);
  });

  test(`a row under merges that start apart keeps its own markup when the first row goes, ${kind}`, async () => {
    const rows = looks(111, id(1), merged(RESTART, 'high'), merged('', 'b')) + looks(222, id(2), lower, merged(RESTART, 'low')) + looks(333, id(3), lower, lower) + looks(444, id(4), merged('', 'e'), merged('', 'f'));
    const top = cell(0, 1);
    const xml = await savedBeside(looked(rows), run('ABC'), (session) => { session.deleteRow({ anchor: top, head: top }); }, shade(2));
    expect(widths(xml)).toEqual([222, 333, 444]);
  });

  test(`a row covered whole keeps its own markup when a row above it goes, ${kind}`, async () => {
    const rows = looks(111, id(1), merged('', 'a'), merged('', 'b')) + looks(222, id(2), merged(RESTART, 'high'), merged(RESTART, 'tall')) + looks(333, id(3), lower, lower) + looks(444, id(4), merged('', 'e'), merged('', 'f'));
    const xml = await savedBeside(looked(rows), run('ABC'), (session) => { session.deleteRow({ anchor: at, head: at }); }, shade(2));
    expect(xml).toContain('w:fill="FFCC00"');
    expect(widths(xml)).toEqual([222, 333, 444]);
  });
}

const EDITABLE = '<w:permStart w:id="9" w:edGrp="everyone"/><w:r><w:br/></w:r><w:r><w:t>World</w:t></w:r><w:permEnd w:id="9"/>';
const joinLines = (row: number, column = 0) => (session: YrsSession) => {
  const { rows } = session.tablePayload('body', 0) as { rows: Array<{ cells: Array<{ story: string }> }> };
  const { story } = rows[row]!.cells[column]!;
  const [first, second] = session.paragraphs(story) as Array<{ paraId: string; text: string }>;
  session.deleteRange({ story, start: { paraId: first!.paraId, offset: first!.text.length }, end: { paraId: second!.paraId, offset: 0 } });
};
const editable = (xml: string) => /<w:permStart [^>]*w:id="9".*?World.*?<w:permEnd w:id="9"\/>/s.test(xml);

test('a line joined into the one before it stays editable, in a merged cell and beside a new row', async () => {
  const two = TABLE.replace(row('a', 'b'), `<w:tr><w:tc><w:tcPr/>${paragraph(run('Hello'))}</w:tc><w:tc><w:tcPr/>${paragraph(EDITABLE)}</w:tc></w:tr>`);
  const beside = await savedBeside(two, run('ABC'), (session) => { session.mergeCells({ anchor: at, head: cell(0, 1) }); }, joinLines(0));
  expect(editable(beside)).toBe(true);
  const own = high.replace(row('a', 'b'), `<w:tr><w:tc><w:tcPr/>${paragraph(run('Hello'))}${paragraph(EDITABLE)}</w:tc>${merged('', 'b')}</w:tr>`);
  const joined = await savedBeside(own, run('ABC'), joinLines(2), (session) => { session.insertRow(cell(2), 'below'); });
  expect(editable(joined)).toBe(true);
});

test('a passage that may be edited goes with the column it stands in', async () => {
  const two = TABLE.replace(row('a', 'b'), `<w:tr><w:tc><w:tcPr/>${paragraph(run('Hello'))}</w:tc><w:tc><w:tcPr/>${paragraph(EDITABLE)}</w:tc></w:tr>`);
  const xml = await savedBeside(two, run('ABC'), (session) => { session.deleteColumn({ anchor: cell(0, 1), head: cell(0, 1) }); });
  expect(xml).not.toContain('w:permStart');
});

test('centring a table whose merges have no second cell leaves its rows and a suggested link beside it as they were', async () => {
  const rows = [['a', 'b'], ['c', 'd']].map((texts) => `<w:tr>${texts.map((text) => merged(RESTART, text)).join('')}</w:tr>`).join('');
  const link = `<w:ins w:id="91" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:hyperlink w:anchor="top">${run('link')}</w:hyperlink></w:ins>`;
  const xml = await savedBeside(looked(rows), link, (session) => {
    session.setTableProperties({ story: 'body', tableIndex: 0 }, { justification: 'center' });
  });
  expect(xml).toContain('<w:jc w:val="center"/>');
  expect(xml).toContain(rows);
  expect(xml).toContain(link);
});

const inBetween: Edit = async (session) => { await saveYrsDocx(session, { updateModifiedDate: false }); };
const centre: Edit = (session) => { session.setTableProperties({ story: 'body', tableIndex: 0 }, { justification: 'center' }); };

test('a row counts as unchanged by what the file held at opening, not by the last save', async () => {
  const [first, second] = [['a', 'b'], ['c', 'd']].map((texts) => `<w:tr>${texts.map((text) => merged(RESTART, text)).join('')}</w:tr>`);
  const xml = await savedBeside(looked(first! + second!), run('ABC'), shade(0), inBetween, centre);
  expect(xml).toContain('w:fill="FFCC00"');
  expect(xml).not.toContain(first!);
  expect(xml).toContain(second!);
});

test('an unchanged row keeps the markup of the file where another row goes above it', async () => {
  const [first, second] = [['a', 'b'], ['c', 'd']].map((texts) => `<w:tr>${texts.map((text) => merged(RESTART, text)).join('')}</w:tr>`);
  const xml = await savedBeside(looked(first! + second!), run('ABC'), (session) => { session.deleteRow({ anchor: at, head: at }); }, centre);
  expect(xml).toContain('<w:jc w:val="center"/>');
  expect(xml).toContain(second!);
  expect(xml).not.toContain('<w:t>a</w:t>');
});

test('a cell merged downwards passes a new shading on to a row that is otherwise unchanged', async () => {
  const xml = await savedBeside(high, run('ABC'), shade(0));
  expect(xml.match(/w:fill="FFCC00"/g)).toHaveLength(2);
});

const START = '<w:permStart w:id="9" w:edGrp="everyone"/>';
const END = '<w:permEnd w:id="9"/>';
/** The words somebody may edit in a protected document: those between the ends of a permission. */
const mayEdit = (xml: string) => [...(/<w:permStart [^>]*w:id="9"[^>]*>(.*?)<w:permEnd w:id="9"\/>/s.exec(xml)?.[1] ?? '').matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((match) => match[1]).join('');
const cellOf = (content: string) => `<w:tc><w:tcPr/>${paragraph(content)}</w:tc>`;
const tableOf = (...rows: string[]) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.map((cells) => `<w:tr>${cells}</w:tr>`).join('')}</w:tbl>`;

for (const [where, last, behind] of [['behind the table', run('d'), run('Out') + END], ['in the next cell', run('d') + END, run('Out')]] as const) {
  test(`a passage from a cell to a place ${where} takes no other cell when its cell is merged upwards`, async () => {
    const table = tableOf(cellOf(run('a')) + cellOf(run('b')), cellOf(START + run('c')) + cellOf(last));
    const xml = await savedBeside(table + paragraph(behind), run('ABC'), COMMANDS['a cell merged with the one below']!);
    expect(xml).toContain('<w:t>b</w:t>');
    // Its ends would hold another cell now, so nobody may edit anything.
    expect(mayEdit(xml)).toBe('');
  });
}

const mergeBeside: Edit = (session) => { session.mergeCells({ anchor: at, head: { ...at, column: 1 } }); };
const join = (line: number): Edit => (session) => {
  const { rows } = session.tablePayload('body', 0) as { rows: Array<{ cells: Array<{ story: string }> }> };
  const { story } = rows[0]!.cells[0]!;
  session.mergeParagraphs(story, (session.paragraphs(story) as Array<{ paraId: string }>)[line]!.paraId);
};
const joinFirst = join(0);
const typeBeside: Edit = (session) => {
  const { rows } = session.tablePayload('body', 0) as { rows: Array<{ cells: Array<{ story: string }> }> };
  const { story } = rows[0]!.cells[0]!;
  const [line] = session.paragraphs(story) as Array<{ paraId: string; text: string }>;
  session.insertText({ story, paraId: line!.paraId, offset: line!.text.indexOf('Hello') + 2 }, 'x');
};
const undo: Edit = (session) => { expect(session.undo()).toBeTruthy(); };
/** The text of each cell, its lines apart. */
const texts = (xml: string) => [...xml.matchAll(/<w:tc>(.*?)<\/w:tc>/gs)].map(([, cell]) =>
  [...cell!.matchAll(/<w:p[ >].*?<\/w:p>/gs)].map(([line]) => [...line.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((match) => match[1]).join('')).join('|'));
for (const [first, second] of [['World', 'Hello'], ['Hello', 'World']] as const) {
  const cells = [first, second].map((text) => (text === 'World' ? START + run(text) + END : run(text)));
  const typed = `${first}${second}`.replace('Hello', 'Hexllo');
  // In a line that no longer reads as it did it goes, as everywhere when the document is written whole.
  for (const [what, edits, words, saved] of [
    ['a letter is typed elsewhere', [type(0)], 'World', [first, second]],
    ['it is merged', [mergeBeside], 'World', [`${first}|${second}`]],
    ['it is merged and its line joined', [mergeBeside, joinFirst], '', [first + second]],
    ['it is merged, its line joined and a letter typed beside', [mergeBeside, joinFirst, typeBeside], '', [typed]],
    ['it is merged, saved and its line joined', [mergeBeside, inBetween, joinFirst], '', [first + second]],
    ['its merge is undone', [mergeBeside, undo], 'World', [first, second]],
    ['its merge and its joined line are undone', [mergeBeside, joinFirst, undo, undo], 'World', [first, second]],
  ] as const) {
    test(`a passage in the cell of "${first}" beside "${second}" is never more than its own words when ${what}`, async () => {
      const xml = await savedBeside(tableOf(cells.map(cellOf).join('')), run('ABC'), ...edits);
      expect(texts(xml)).toEqual([...saved]);
      expect(mayEdit(xml)).toBe(words);
    });
  }
  test(`a passage in the line of "${first}" above "${second}" is never more than its own words beside a new column`, async () => {
    const lines = cells.map(paragraph).join('');
    const table = tableOf(`<w:tc><w:tcPr/>${lines}</w:tc>${cellOf(run('b'))}`);
    const column: Edit = (session) => { session.insertColumn({ ...at, column: 1 }, 'right'); };
    const apart = await savedBeside(table, run('ABC'), column);
    expect(texts(apart)).toEqual([`${first}|${second}`, 'b', '']);
    expect(mayEdit(apart)).toBe('World');
    const joined = await savedBeside(table, run('ABC'), joinFirst, typeBeside, column);
    expect(texts(joined)).toEqual([typed, 'b', '']);
    expect(mayEdit(joined)).toBe('');
  });
}

const LINE_BREAK = '<w:r><w:br/></w:r>';
test('a passage goes with its column where the same words stand locked in a merged cell', async () => {
  const table = tableOf(
    [run('Locked'), LINE_BREAK + run('OK'), START + LINE_BREAK + run('OK') + END].map(cellOf).join(''), ['x', 'y', 'z'].map((text) => cellOf(run(text))).join(''),
  ).replace('<w:gridCol w:w="2000"/>', '<w:gridCol w:w="2000"/><w:gridCol w:w="2000"/>');
  const last = { ...at, row: 1, column: 2 };
  const xml = await savedBeside(table, run('ABC'), mergeBeside, joinFirst, (session) => { session.deleteColumn({ anchor: last, head: last }); });
  expect(texts(xml)).toEqual(['LockedOK', 'x', 'y']);
  expect(mayEdit(xml)).toBe('');
  expect(xml).toContain(KEPT);
});

test('a passage in the second line of a cell stays when the cell is merged and the line joined to the one before', async () => {
  const lines = paragraph(run('First')) + paragraph(START + LINE_BREAK + run('World') + END);
  const xml = await savedBeside(tableOf(`${cellOf(run('Hello'))}<w:tc><w:tcPr/>${lines}</w:tc>`), run('ABC'), mergeBeside, join(1));
  expect(texts(xml)).toEqual(['Hello|FirstWorld']);
  expect(mayEdit(xml)).toBe('World');
});

test('a passage stays when its cell is merged, its line joined and a letter of it deleted', async () => {
  const xml = await savedBeside(tableOf(cellOf(run('Hello')) + cellOf(START + LINE_BREAK + run('World') + END)), run('ABC'), mergeBeside, joinFirst, (session) => {
    const { rows } = session.tablePayload('body', 0) as { rows: Array<{ cells: Array<{ story: string }> }> };
    const { story } = rows[0]!.cells[0]!;
    const [line] = session.paragraphs(story) as Array<{ paraId: string; text: string }>;
    // The line break has a place in the line, but no letter in its text.
    const letter = (offset: number) => ({ paraId: line!.paraId, offset: line!.text.indexOf('World') + 1 + offset });
    session.deleteRange({ story, start: letter(3), end: letter(4) });
  });
  expect(texts(xml)).toEqual(['HelloWord']);
  expect(mayEdit(xml)).toBe('Word');
});

test('a passage goes with its column, also when the same word is typed between the cells merged over it', async () => {
  const table = tableOf(cellOf(run('A')) + cellOf(START + run('B') + END) + cellOf(run('C'))).replace('<w:gridCol w:w="2000"/>', '<w:gridCol w:w="2000"/><w:gridCol w:w="2000"/>');
  const xml = await savedBeside(table, run('ABC'), (session) => {
    const middle = { ...at, column: 1 };
    session.deleteColumn({ anchor: middle, head: middle });
    session.mergeCells({ anchor: at, head: middle });
    const { rows } = session.tablePayload('body', 0) as { rows: Array<{ cells: Array<{ story: string }> }> };
    const { story } = rows[0]!.cells[0]!;
    const [line] = session.paragraphs(story) as Array<{ paraId: string }>;
    session.splitParagraph({ story, paraId: line!.paraId, offset: 1 });
    const [, typed] = session.paragraphs(story) as Array<{ paraId: string }>;
    session.insertText({ story, paraId: typed!.paraId, offset: 0 }, 'B');
  });
  expect([...xml.matchAll(/<w:t>([ABC])<\/w:t>/g)].map((match) => match[1])).toEqual(['A', 'B', 'C']);
  expect(mayEdit(xml)).toBe('');
});

test('a passage goes when its cell is merged, its line joined and a letter beside it deleted', async () => {
  const table = tableOf(cellOf(run('Hello')) + cellOf(START + run('World') + END + run('!')));
  const xml = await savedBeside(table, run('ABC'), (session) => {
    session.mergeCells({ anchor: at, head: { ...at, column: 1 } });
    const { rows } = session.tablePayload('body', 0) as { rows: Array<{ cells: Array<{ story: string }> }> };
    const { story } = rows[0]!.cells[0]!;
    const lines = session.paragraphs(story) as Array<{ paraId: string; text: string }>;
    const place = (line: number, offset: number) => ({ paraId: lines[line]!.paraId, offset });
    session.deleteRange({ story, start: place(1, 5), end: place(1, 6) });
    session.deleteRange({ story, start: place(0, 5), end: place(1, 0) });
  });
  expect(texts(xml)).toEqual(['HelloWorld']);
  expect(mayEdit(xml)).toBe('');
});

test('a row that comes or goes under merged cells touches no other row', async () => {
  const line = (side: string, value: string) => `<w:tcBorders><w:${side} w:val="${value}" w:sz="12" w:space="0" w:color="000000"/></w:tcBorders>`;
  const rows = `<w:tr>${merged(RESTART + line('top', 'single'), 'high')}${merged('', 'x')}</w:tr><w:tr>${merged(`<w:vMerge/>${line('bottom', 'double')}<w:tcFitText/>`, '')}${merged('', 'y')}</w:tr>`;
  const last = { ...at, row: 2 };
  for (const [edit, count] of [
    [(session: YrsSession) => { session.insertRow(last, 'below'); }, 4], [(session: YrsSession) => { session.deleteRow({ anchor: last, head: last }); }, 2],
  ] as const) {
    const xml = await savedBeside(looked(rows + row('c', 'd')), run('ABC'), edit);
    expect(xml.match(/<w:tr[ >]/g)).toHaveLength(count);
    expect(xml).toContain(rows);
  }
  const under = await savedBeside(looked(rows), run('ABC'), (session) => { session.insertRow({ ...at, row: 1, column: 1 }, 'below'); });
  expect(under.match(/<w:tr[ >]/g)).toHaveLength(3);
  expect(under).toContain(rows);
});

test('a new grid goes in front of a first row in a content control', async () => {
  const controlled = `<w:sdt><w:sdtPr><w:alias w:val="x"/></w:sdtPr><w:sdtContent>${row('a', 'b')}</w:sdtContent></w:sdt>`;
  const xml = await savedBeside(`<w:tbl><w:tblPr/>${controlled}${row('c', 'd')}</w:tbl>`, run('ABC'), COMMANDS['a new column']!);
  expect(xml).toMatch(/<w:tblGrid>.*<w:sdt>.*<w:t>a<\/w:t>/);
  expect(xml.match(/<w:tblGrid>/g)).toHaveLength(1);
});

for (const [where, column] of [['first', 0], ['middle', 1], ['last', 2]] as const) {
  test(`no locked letter may be edited when a cell of the ${where} column is merged into the one above and the lines are joined`, async () => {
    const letters = [...'ABCDEF'];
    for (const [first, start] of letters.entries()) {
      for (const [reach, end] of letters.slice(first).entries()) {
        const free = letters.slice(first, first + reach + 1);
        const cells = letters.map((letter) => cellOf(`${letter === start ? START : ''}${run(letter)}${letter === end ? END : ''}`));
        const table = tableOf(cells.slice(0, 3).join(''), cells.slice(3).join('')).replace('<w:gridCol w:w="2000"/>', '<w:gridCol w:w="2000"/>'.repeat(2));
        const xml = await savedBeside(table, run('ABC'), (session) => {
          session.mergeCells({ anchor: { ...at, column }, head: { ...at, row: 1, column } });
        }, joinLines(0, column));
        expect(texts(xml)[column], `${start} to ${end}`).toBe(letters[column]! + letters[column + 3]!);
        expect([...mayEdit(xml)].filter((letter) => !free.includes(letter)), `${start} to ${end}`).toEqual([]);
      }
    }
  });
}

test('no locked letter may be edited when cells beside each other are merged and joined in front of the end of a passage', async () => {
  const letters = [...'ABCDEF'];
  const cells = letters.map((letter) => `<w:tc><w:tcPr/>${letter === 'A' ? START : ''}${paragraph(run(letter))}${letter === 'D' ? END : ''}</w:tc>`);
  const table = tableOf(cells.slice(0, 3).join(''), cells.slice(3).join('')).replace('<w:gridCol w:w="2000"/>', '<w:gridCol w:w="2000"/>'.repeat(2));
  const under = { ...at, row: 1 };
  const xml = await savedBeside(table, run('ABC'), (session) => { session.mergeCells({ anchor: under, head: { ...under, column: 1 } }); }, joinLines(1));
  expect(texts(xml)).toEqual(['A', 'B', 'C', 'DE', 'F']);
  expect(mayEdit(xml)).not.toMatch(/[EF]/);
});

test('a passage of one column opens no other cell when a column comes in front of it', async () => {
  const start = START.replace('/>', ' w:colFirst="1" w:colLast="1"/>');
  const table = tableOf(cellOf(start + run('a')) + cellOf(run('b')), cellOf(run('c')) + cellOf(run('d') + END));
  const front = await savedBeside(table, run('ABC'), (session) => { session.insertColumn(at, 'left'); });
  expect(texts(front)).toEqual(['', 'a', 'b', '', 'c', 'd']);
  expect(front).not.toContain('w:permStart');
  const behind = await savedBeside(table, run('ABC'), (session) => { session.insertColumn({ ...at, column: 1 }, 'right'); });
  expect(texts(behind)).toEqual(['a', 'b', '', 'c', 'd', '']);
  expect(behind).toContain(start);
});

test('a passage of one column takes in no cell that is merged into it, nor its text', async () => {
  const start = START.replace('/>', ' w:colFirst="0" w:colLast="0"/>');
  const table = tableOf(cellOf(start + run('free')) + cellOf(run('Locked')), cellOf(run('more') + END) + cellOf(run('x')));
  for (const [edits, first] of [[[], 'free|Locked'], [[joinLines(0)], 'freeLocked']] as const) {
    const xml = await savedBeside(table, run('ABC'), mergeBeside, ...edits);
    expect(texts(xml)).toEqual([first, 'more', 'x']);
    expect(xml).not.toContain('w:permStart');
  }
});

test('a passage elsewhere stays, also with a letter typed into it, when one beside the lines of merged cells goes', async () => {
  const [start, end] = [START, END].map((marker) => marker.replace('"9"', '"8"'));
  const table = tableOf(`<w:tc><w:tcPr/>${paragraph(start + run('a'))}${end}</w:tc>${cellOf(run('b'))}`);
  for (const [edits, words] of [[[], 'ABC'], [[type(1)], 'AxBC']] as const) {
    const xml = await savedBeside(table, START + run('ABC') + END, ...edits, mergeBeside);
    expect(texts(xml)).toEqual(['a|b']);
    expect(mayEdit(xml)).toBe(words);
    expect(xml.match(/w:id="8"/g) ?? []).not.toHaveLength(2);
  }
});

test('a passage stays in a line that is written anew beside a shaded cell', async () => {
  const xml = await savedBeside(TABLE, START + run('free') + END + run('Locked'), (session) => {
    session.replaceRange({ story: 'body', start: place(session, [1, 0]), end: place(session, [1, lineEnd(session, 1)]) }, 'xy');
  }, shade(0));
  expect(xml).not.toContain('Locked');
  expect(mayEdit(xml)).toBe('xy');
});

test('a new line in a cell leaves the rest of the cell as it was when another cell is shaded', async () => {
  const table = tableOf(cellOf(run('a')) + cellOf(run('b')), `<w:tc><w:tcPr/>${START}${paragraph(run('Hello'))}</w:tc>${cellOf(run('d') + END)}`);
  const xml = await savedBeside(table, run('ABC'), (session) => {
    const { rows } = session.tablePayload('body', 0) as { rows: Array<{ cells: Array<{ story: string }> }> };
    const { story } = rows[1]!.cells[0]!;
    const [line] = session.paragraphs(story) as Array<{ paraId: string }>;
    session.splitParagraph({ story, paraId: line!.paraId, offset: 3 });
  }, shade(0));
  expect(texts(xml)).toEqual(['a', 'b', 'Hel|lo', 'd']);
  expect(mayEdit(xml)).toBe('Hellod');
  expect(xml).toContain(KEPT);
  expect(xml).toContain('w:fill="FFCC00"');
});

test('a passage with a letter typed into it stays when a row comes into an inner table or the first row of a merge goes', async () => {
  const inner = tableOf(`<w:tc><w:tcPr/>${tableOf(cellOf(run('a')) + cellOf(run('b')))}<w:p/></w:tc>${cellOf(run('c'))}`);
  const line = START + run('ABC') + END;
  const added = await savedBeside(inner, line, type(1), (session) => {
    const story = session.storyIds().find((id) => (session.paragraphs(id) as Array<{ text: string }>).some(({ text }) => text === 'a'))!;
    const [, outer, index] = /^(.*):t(\d+):r\d+c\d+$/.exec(story)!;
    session.insertRow({ story: outer!, tableIndex: Number(index), row: 0, column: 0 }, 'below');
  });
  expect(mayEdit(added)).toBe('AxBC');
  expect(added.match(/<w:tr[ >]/g)).toHaveLength(3);
  const gone = await savedBeside(high, line, type(1), (session) => { session.deleteRow({ anchor: cell(0), head: cell(0) }); });
  expect(mayEdit(gone)).toBe('AxBC');
  expect(gone).not.toContain('>x<');
});

const twoRows: Edit = (session) => { session.insertRow(at, 'below'); session.insertRow(at, 'below'); session.mergeCells({ anchor: cell(1), head: cell(2) }); };
const ROWS: Record<string, [table: string, edit: Edit]> = {
  'two new rows are merged with each other': ['a', twoRows],
  'a row comes and the table is centred': ['a', (session) => { session.insertRow(at, 'below'); session.setTableProperties(at, { justification: 'center' }); }],
  'two new rows merged with each other take the place of two that were': ['b', (session) => { session.deleteRow({ anchor: cell(1), head: cell(2) }); twoRows(session); }],
};
for (const [what, [form, edit]] of Object.entries(ROWS)) {
  test(`the locked words in front of a passage stay locked when ${what}`, async () => {
    const rows = [cellOf(run('a')), ...(form === 'b' ? [merged('<w:vMerge w:val="restart"/>', 'b'), merged('<w:vMerge/>', '')] : [])];
    const narrow = tableOf(...rows).replace('<w:gridCol w:w="2000"/>', '');
    // A page break in a changed line has the whole document written.
    for (const beside of ['', paragraph(run('Mine') + PAGE)]) {
      const xml = await savedBeside(narrow + beside, run('Locked') + START + run('free') + END, (session) => {
        session.insertLineBreak(place(session, [1, lineEnd(session, 1)]));
        const mine = (session.paragraphs('body') as Array<{ paraId: string; text: string }>).find(({ text }) => text.includes('Mine'));
        if (mine) session.insertText({ story: 'body', paraId: mine.paraId, offset: 2 }, 'x');
      }, edit);
      expect(xml.replace(/<[^>]*>/g, '')).toContain('Lockedfree');
      expect(mayEdit(xml)).not.toContain('Locked');
    }
  });
}

type Line = { paraId: string; text: string };
const inCell = (row: number, column: number, edit: (session: YrsSession, story: string, lines: Line[]) => void): Edit => (session) => {
  const { rows } = session.tablePayload('body', 0) as { rows: Array<{ cells: Array<{ story: string }> }> };
  const { story } = rows[row]!.cells[column]!;
  edit(session, story, session.paragraphs(story) as Line[]);
};
const joinAt = (session: YrsSession, story: string, [one, next]: Line[], whole = false) => session.deleteRange({
  story, start: { paraId: one!.paraId, offset: one!.text.length }, end: { paraId: next!.paraId, offset: whole ? next!.text.length : 0 },
});

test('a line gone from a cell leaves the rest of the cell as it was when another cell is shaded', async () => {
  const table = tableOf(cellOf(run('a')) + cellOf(run('b')), `<w:tc><w:tcPr/>${START}${paragraph(run('Hello'))}${paragraph(run('gone'))}</w:tc>${cellOf(run('d') + END)}`);
  const xml = await savedBeside(table, run('ABC'), inCell(1, 0, (session, story, lines) => { joinAt(session, story, lines, true); }), shade(0));
  expect(texts(xml)).toEqual(['a', 'b', 'Hello', 'd']);
  expect(mayEdit(xml)).toBe('Hellod');
  expect(xml).toContain(KEPT);
});

/** A table whose first cell holds another one with these rows, each of one word. */
const around = (...words: string[]) => tableOf(`<w:tc><w:tcPr/>${tableOf(...words.map((word) => cellOf(run(word)))).replace('<w:gridCol w:w="2000"/>', '')}<w:p/></w:tc>${cellOf(run('c'))}`);
const innerRows = (edit: (session: YrsSession, inner: (row: number) => typeof at) => void): Edit => (session) => {
  const story = session.storyIds().find((id) => (session.paragraphs(id) as Line[]).some(({ text }) => text === 'a'))!;
  const [, outer, index] = /^(.*):t(\d+):r\d+c\d+$/.exec(story)!;
  edit(session, (row) => ({ story: outer!, tableIndex: Number(index), row, column: 0 }));
};
const rowComes = innerRows((session, at) => { session.insertRow(at(0), 'below'); });
const joinBehind = (word: string): Edit => (session) => {
  const lines = session.paragraphs('body') as Line[];
  joinAt(session, 'body', lines.slice(lines.findIndex(({ text }) => text.includes(word))));
};
/** The lower cell of a merge, which the editor does not show, with these lines. */
const covered = (...lines: string[]) => tableOf(merged('<w:vMerge w:val="restart"/>', 'high'), `<w:tc><w:tcPr><w:vMerge/></w:tcPr>${lines.map(paragraph).join('')}</w:tc>`).replace('<w:gridCol w:w="2000"/>', '');

for (const [beside, more] of [['', ''], [' and a covered cell holds two lines', covered(run('Hidden'), '')]] as const) {
  test(`a passage that ends beside a line takes in no locked line joined to it when a row comes into an inner table${beside}`, async () => {
    const body = around('a') + paragraph(run('Between')) + paragraph(START + run('free')) + END + paragraph(run('Locked')) + more;
    const xml = await savedBeside(body, run('ABC'), joinBehind('free'), rowComes);
    expect(xml.replace(/<[^>]*>/g, '')).toContain('freeLocked');
    expect(mayEdit(xml)).not.toContain('Locked');
  });
}

test('a passage that ends in a covered cell opens no locked words when a row comes into an inner table', async () => {
  const body = around('a') + paragraph(run('abc')) + paragraph(LINE_BREAK + run('Locked') + START + run('free')) + covered(run('Hidden') + END);
  const xml = await savedBeside(body, run('ABC'), joinBehind('abc'), (session) => {
    const line = (session.paragraphs('body') as Line[]).find(({ text }) => text.includes('Locked'))!;
    session.insertText({ story: 'body', paraId: line.paraId, offset: line.text.length }, 'X');
    session.deleteRange({ story: 'body', start: { paraId: line.paraId, offset: 0 }, end: { paraId: line.paraId, offset: 3 } });
  }, rowComes);
  expect(mayEdit(xml)).not.toContain('Locked');
});

test('a passage that ends beside a line takes in no locked line joined to it when an inner row with a covered cell goes', async () => {
  const held = tableOf(cellOf(run('a')) + cellOf(run('b')), merged('<w:vMerge w:val="restart"/>', 'high') + cellOf(run('x')), merged('<w:vMerge/>', 'Hidden') + cellOf(run('y')));
  const body = tableOf(`<w:tc><w:tcPr/>${held}<w:p/></w:tc>${cellOf(run('c'))}`) + paragraph(run('Between')) + paragraph(START + run('free')) + END + paragraph(run('Locked'));
  const xml = await savedBeside(body, run('ABC'), joinBehind('free'), innerRows((session, at) => { session.deleteRow({ anchor: at(2), head: at(2) }); }));
  expect(xml.replace(/<[^>]*>/g, '')).toContain('freeLocked');
  expect(mayEdit(xml)).not.toContain('Locked');
});

for (const [what, rows] of [
  ['goes', innerRows((session, at) => { session.deleteRow({ anchor: at(1), head: at(1) }); })],
  ['comes', rowComes],
] as const) {
  test(`a passage with a typed letter takes in nothing when a row of an inner table ${what} and a margin changes`, async () => {
    const body = around('a', 'b') + paragraph(run('Between')) + paragraph(run('Locked') + START + run('free') + END);
    const xml = await savedBeside(body, run('ABC'), (session) => {
      const line = (session.paragraphs('body') as Line[]).find(({ text }) => text.includes('free'))!;
      session.insertText({ story: 'body', paraId: line.paraId, offset: line.text.length - 2 }, 'x');
    }, rows, (session) => { session.setSectionProperties('final', { margins: { left: 1800 } }); });
    expect(xml).toContain('w:left="1800"');
    expect(xml.replace(/<[^>]*>/g, '')).toContain('Lockedfrxee');
    expect(mayEdit(xml)).not.toContain('Locked');
    if (what === 'goes') expect(mayEdit(xml)).toBe('frxee');
  });
}

const findLine = (session: YrsSession, has: string) => {
  for (const story of session.storyIds()) {
    const line = (session.paragraphs(story) as Line[]).find(({ text }) => text.includes(has));
    if (line) return { story, paraId: line.paraId };
  }
  throw new Error(`no line with ${has}`);
};
const margin: Edit = (session) => { session.setSectionProperties('final', { margins: { left: 1800 } }); };
const innerGoes = innerRows((session, at) => { session.deleteRow({ anchor: at(1), head: at(1) }); });
for (const [beside, edits] of [['', [innerGoes]], [' and a margin changes', [innerGoes, margin]]] as const) {
  for (const [place, shown, second] of [['in the cell beside it', END, ''], ['in it', '', END]] as const) test(`a passage for one column that ends ${place} stays beside a covered cell of two lines when a row of a table in it goes${beside}`, async () => {
    const inner = tableOf(cellOf(run('a')), cellOf(run('b'))).replace('<w:gridCol w:w="2000"/>', '');
    const start = '<w:permStart w:id="9" w:edGrp="everyone" w:colFirst="1" w:colLast="1"/>';
    const hidden = `<w:tc><w:tcPr><w:vMerge/></w:tcPr>${paragraph(run('Hidden'))}${paragraph(second)}</w:tc>`;
    const table = tableOf(`<w:tc><w:tcPr/>${paragraph(start + run('c'))}${inner}<w:p/></w:tc>${merged('<w:vMerge w:val="restart"/>', 'high')}`, cellOf(run('d') + shown) + hidden);
    const xml = await savedBeside(table, run('ABC'), ...edits);
    expect(texts(xml)).not.toContain('b');
    expect(xml).toContain(start + run('c'));
    expect(xml).toContain(shown ? run('d') + END : END);
    if (beside) expect(xml).toContain('w:left="1800"');
  });

  test(`a passage for one column that ends beside a line takes in no locked line joined to it when a row of a table in it goes${beside}`, async () => {
    const inner = tableOf(cellOf(run('a')), cellOf(run('b'))).replace('<w:gridCol w:w="2000"/>', '');
    const start = '<w:permStart w:id="9" w:edGrp="everyone" w:colFirst="0" w:colLast="0"/>';
    const hidden = `<w:tc><w:tcPr><w:vMerge/></w:tcPr>${paragraph(run('Hidden'))}${paragraph('')}</w:tc>`;
    const table = tableOf(`<w:tc><w:tcPr/>${paragraph(start + run('c'))}${inner}<w:p/></w:tc>${merged('<w:vMerge w:val="restart"/>', 'high')}`, `<w:tc><w:tcPr/>${paragraph(run('free'))}${END}${paragraph(run('Locked'))}</w:tc>${hidden}`);
    const xml = await savedBeside(table, run('ABC'), (session) => {
      const [one, next] = [findLine(session, 'free'), findLine(session, 'Locked')];
      session.deleteRange({ story: one.story, start: { paraId: one.paraId, offset: 4 }, end: { paraId: next.paraId, offset: 0 } });
    }, ...edits);
    expect(xml.replace(/<[^>]*>/g, '')).toContain('freeLocked');
    expect(mayEdit(xml)).not.toContain('Locked');
  });

  test(`a passage that ends beside a line takes in no locked line joined to it when an inner row with a control goes${beside}`, async () => {
    const control = `<w:sdt><w:sdtPr><w:alias w:val="x"/></w:sdtPr><w:sdtContent>${run('b')}</w:sdtContent></w:sdt>`;
    const inner = tableOf(cellOf(run('a')), cellOf(control)).replace('<w:gridCol w:w="2000"/>', '');
    const body = tableOf(`<w:tc><w:tcPr/>${inner}<w:p/></w:tc>${cellOf(run('c'))}`) + paragraph(run('Between')) + paragraph(START + run('free')) + END + paragraph(run('Locked'));
    const xml = await savedBeside(body, run('ABC'), joinBehind('free'), ...edits);
    expect(xml.replace(/<[^>]*>/g, '')).toContain('freeLocked');
    expect(xml).not.toContain('<w:alias w:val="x"/>');
    expect(mayEdit(xml)).not.toContain('Locked');
  });
}

const addColumn: Edit = (session) => { session.insertColumn(at, 'right'); };

for (const where of ['beside the table', 'in a cell'] as const) {
  const grid = (content: string) => tableOf(cellOf(run('a')) + cellOf(run('b')), (where === 'in a cell' ? `<w:tc><w:tcPr/>${content}</w:tc>` : cellOf(run('c'))) + cellOf(run('d')));
  const bodyOf = (content: string) => grid(content) + paragraph(run('Between')) + (where === 'in a cell' ? '' : content);

  for (const [what, label] of [['alone in its line', ''], ['behind a label', 'Name: ']] as const) {
    test(`a blank field ${what} ${where} holds the word typed into it when a column comes`, async () => {
      const xml = await savedBeside(bodyOf(paragraph((label ? run(label) : '') + run('Q') + START + run('z') + END)), run('ABC'), (session) => {
        const line = findLine(session, 'Qz');
        session.insertText({ ...line, offset: label.length + 2 }, 'WORD');
        session.deleteRange({ story: line.story, start: { paraId: line.paraId, offset: label.length + 1 }, end: { paraId: line.paraId, offset: label.length + 2 } });
      }, addColumn);
      expect(xml.replace(/<[^>]*>/g, '')).toContain(`${label}QWORD`);
      expect(mayEdit(xml)).toBe('WORD');
    });
  }

  test(`a blank field ${where} holds the word typed into it when a column comes`, async () => {
    const xml = await savedBeside(bodyOf(paragraph(START + END)), run('ABC'), (session) => {
      const empty = session.storyIds().flatMap((story) => (session.paragraphs(story) as Line[]).map((line) => ({ story, ...line }))).filter(({ text }) => !text);
      expect(empty).toHaveLength(1);
      session.insertText({ story: empty[0]!.story, paraId: empty[0]!.paraId, offset: 0 }, 'WORD');
    }, addColumn);
    expect(mayEdit(xml)).toBe('WORD');
  });

  test(`a locked line joined into a passage ${where} cannot be edited when a column comes`, async () => {
    const xml = await savedBeside(bodyOf(paragraph(START + run('free') + END) + paragraph(run('Locked'))), run('ABC'), (session) => {
      const [one, next] = [findLine(session, 'free'), findLine(session, 'Locked')];
      session.deleteRange({ story: one.story, start: { paraId: one.paraId, offset: 4 }, end: { paraId: next.paraId, offset: 0 } });
    }, addColumn);
    expect(xml.replace(/<[^>]*>/g, '')).toContain('freeLocked');
    expect(mayEdit(xml)).not.toContain('Locked');
  });
}

/** A place in the text of a line; a table ahead of the line counts as one place before it. */
const inLine = (session: YrsSession, text: string, offset: number) => {
  const { story, paraId } = findLine(session, text);
  const { length } = session.paragraphSpans(story).find((span) => span.paraId === paraId)!;
  return { story, paraId, offset: length - text.length + offset };
};
const fill = (session: YrsSession, row: number, column: number, text: string) => {
  const { story } = (session.tablePayload('body', 0) as { rows: { cells: { story: string }[] }[] }).rows[row]!.cells[column]!;
  session.insertText({ story, paraId: (session.paragraphs(story) as Line[])[0]!.paraId, offset: 0 }, text);
};
/** Puts a new line in the place of another, as an agent does. */
const instead = (has: string, text: string): Edit => (session) => {
  const { story, paraId } = findLine(session, has);
  for (const step of [
    { op: 'insertParagraphs', target: { story, paraId }, at: 'end', paragraphs: [{ text }] },
    { op: 'deleteParagraphs', story, firstParaId: paraId, lastParaId: paraId },
  ] as const) expect(session.applyEdits({ expectVersion: session.version(), steps: [step] }).ok).toBe(true);
};
const ANNA = `${START}${run('Anna')}${END}`;

test('a passage for one column does not open a cell filled in beside it when a column comes and another goes', async () => {
  const column = START.replace('/>', ' w:colFirst="1" w:colLast="1"/>');
  const table = tableOf(cellOf(column) + cellOf(run('free')) + cellOf(run('last'))).replace('</w:tbl>', `${END}</w:tbl>`);
  const xml = await savedBeside(table, run('ABC'), (session) => {
    fill(session, 0, 0, '100');
    session.insertColumn(at, 'left');
    session.deleteColumn({ anchor: { ...at, column: 3 }, head: { ...at, column: 3 } });
  });
  const cells = /<w:tr[ >].*?<\/w:tr>/s.exec(xml)![0].split('</w:tc>').map((cell) => cell.replace(/<[^>]*>/g, ''));
  expect(cells.slice(0, 3)).toEqual(['', '100', 'free']);
  const open = /w:colFirst="(\d)"/.exec(xml)?.[1];
  expect(open === undefined ? undefined : cells[Number(open)]).not.toBe('100');
});

test('a line written anew cannot be edited where a part of it was locked when a column comes', async () => {
  const xml = await savedBeside(TABLE + paragraph(`${run('Locked')}${START}${run('free')}${END}`), run('ABC'), (session) => {
    session.replaceRange({ story: 'body', start: inLine(session, 'Lockedfree', 0), end: inLine(session, 'Lockedfree', 10) }, 'Secret');
  }, addColumn);
  expect(xml).toContain('Secret');
  expect(mayEdit(xml)).toBe('');
});

test('a field keeps its new word when its label is changed as well and a column comes', async () => {
  const xml = await savedBeside(TABLE + paragraph(`${run('Name:')}${ANNA}`), run('ABC'), (session) => {
    session.replaceRange({ story: 'body', start: inLine(session, 'Name:Anna', 5), end: inLine(session, 'Name:Anna', 9) }, 'Bob');
    session.replaceRange({ story: 'body', start: inLine(session, 'Name:Bob', 0), end: inLine(session, 'Name:Bob', 4) }, 'Guest');
  }, addColumn);
  expect(xml.replace(/<[^>]*>/g, '')).toContain('Guest:Bob');
  expect(mayEdit(xml)).toBe('Bob');
});

test('of two equal letters the locked one stays locked when the open one goes and a column comes', async () => {
  const xml = await savedBeside(TABLE + paragraph(`${START}${run('Q')}${END}${run('Q')}`), run('ABC'), (session) => {
    session.deleteRange({ story: 'body', start: inLine(session, 'QQ', 0), end: inLine(session, 'QQ', 1) });
  }, addColumn);
  expect(xml.replace(/<[^>]*>/g, '')).toContain('Q');
  expect(mayEdit(xml)).toBe('');
});

test('a locked letter behind a field stays locked when the line below goes and a row comes', async () => {
  const body = tableOf(cellOf(run('a')) + `<w:tc><w:tcPr/>${paragraph(`${run('A')}${START}${run('free')}${END}${run('B')}`)}${paragraph(run('gone'))}</w:tc>`);
  const xml = await savedBeside(body, run('ABC'), (session) => {
    session.replaceRange({ story: findLine(session, 'AfreeB').story, start: inLine(session, 'AfreeB', 3), end: inLine(session, 'AfreeB', 5) }, 'XY');
    const { story, paraId } = findLine(session, 'gone');
    expect(session.applyEdits({ expectVersion: session.version(), steps: [{ op: 'deleteParagraphs', story, firstParaId: paraId, lastParaId: paraId }] }).ok).toBe(true);
    session.insertRow(at, 'below');
  });
  expect(xml.replace(/<[^>]*>/g, '')).toContain('AfrXYB');
  expect(mayEdit(xml)).toBe('frXY');
});

for (const [what, next] of [['a word', ''], ['two lines', 'x']] as const) {
  test(`${what} typed where a line was cut out and put into a new row cannot be edited`, async () => {
    const address = `<w:hyperlink w:anchor="K">${run('kim@ab.de')}</w:hyperlink>`;
    const xml = await savedBeside(tableOf(cellOf(run('a')) + cellOf(run('Mail:') + START + address + END), cellOf(run('c')) + cellOf(run('d'))), run('ABC'), (session) => {
      const { story } = findLine(session, 'Mail:kim@ab.de');
      session.insertRow(at, 'below');
      session.replaceRange({ story, start: inLine(session, 'Mail:kim@ab.de', 0), end: inLine(session, 'Mail:kim@ab.de', 14) }, 'Top');
      if (next) {
        session.splitParagraph(inLine(session, 'Top', 3));
        session.insertText({ story, paraId: (session.paragraphs(story) as Line[])[1]!.paraId, offset: 0 }, next);
      }
      fill(session, 1, 1, 'Mail:kim@ab.de');
    });
    expect(texts(xml).slice(0, 4)).toEqual(['a', next ? `Top|${next}` : 'Top', '', 'Mail:kim@ab.de']);
    expect(xml.match(/<w:permStart /g)).toHaveLength(1);
    expect(mayEdit(xml)).toBe('');
  });
}

for (const [where, side] of [['below', 'below'], ['above', 'above']] as const) {
  test(`words typed into a new row ${where} a filled-in field cannot be edited, those in the field can`, async () => {
    const xml = await savedBeside(tableOf(cellOf(run('a')) + cellOf(START + END), cellOf(run('c')) + cellOf(run('d'))), run('ABC'), (session) => {
      fill(session, 0, 1, 'WORD');
      session.insertRow(at, side);
      fill(session, side === 'below' ? 1 : 0, 0, 'New');
      fill(session, side === 'below' ? 1 : 0, 1, 'Row');
    });
    expect(mayEdit(xml)).toBe('WORD');
  });
}

for (const [what, edit] of [['row', (session: YrsSession) => { session.insertRow(at, 'above'); }], ['column', (session: YrsSession) => { session.insertColumn(at, 'left'); }]] as const) {
  test(`a field in the first cell keeps its new word when a ${what} comes in front of it`, async () => {
    const xml = await savedBeside(tableOf(cellOf(ANNA) + cellOf(run('b')), cellOf(run('c')) + cellOf(run('d'))), run('ABC'), (session) => {
      const { story } = findLine(session, 'Anna');
      session.replaceRange({ story, start: inLine(session, 'Anna', 0), end: inLine(session, 'Anna', 4) }, 'Bob');
      edit(session);
    });
    expect(mayEdit(xml)).toBe('Bob');
  });
}

test('a field in the first cell of a document that begins with a table keeps its new word in its own cell when a row comes above it', async () => {
  const xml = await savedBody(tableOf(cellOf(ANNA) + cellOf(run('b'))) + paragraph(run('Last')), (session) => {
    const { story } = findLine(session, 'Anna');
    session.replaceRange({ story, start: inLine(session, 'Anna', 0), end: inLine(session, 'Anna', 4) }, 'Bob');
    session.insertRow(at, 'above');
  });
  expect(texts(xml)).toEqual(['', '', 'Bob', 'b']);
  expect(xml.match(/<w:permStart /g)).toHaveLength(1);
  expect(mayEdit(xml.match(/<w:tc>.*?<\/w:tc>/gs)![2]!)).toBe('Bob');
});

test('a row put in the place of another one can be edited in the same cell', async () => {
  const xml = await savedBeside(tableOf(cellOf(run('x')) + cellOf(run('y')), cellOf(run('Name')) + cellOf(ANNA)), run('ABC'), (session) => {
    session.deleteRow({ anchor: { ...at, row: 1 }, head: { ...at, row: 1 } });
    session.insertRow(at, 'below');
    fill(session, 1, 0, 'Name');
    fill(session, 1, 1, 'Bob');
  });
  expect(mayEdit(xml)).toBe('Bob');
});

test('a line put in the place of another one in a cell can be edited as that one was', async () => {
  const body = tableOf(cellOf(run('Name')) + `<w:tc><w:tcPr/>${paragraph(ANNA)}${paragraph(run('Note'))}</w:tc>`);
  expect(mayEdit(await savedBeside(body, run('ABC'), instead('Anna', 'Bob')))).toBe('Bob');
});

test('a note between the rows of a table and the other lines stay as they were when a row of an inner table goes', async () => {
  const noted = TABLE.replace('</w:tr><w:tr>', '</w:tr><!-- note --><w:tr>');
  const xml = await savedBeside(around('a', 'b') + paragraph(run('Between')) + noted, run('ABC'), innerRows((session, at) => { session.deleteRow({ anchor: at(1), head: at(1) }); }));
  expect(xml).toContain(KEPT);
  expect(xml).toContain(noted);
  expect(texts(xml)).toEqual(['a', 'c', 'a', 'b', 'c', 'd']);
});

test('a passage with an end beside its line stays when a row of an inner table goes', async () => {
  const body = around('a', 'b') + paragraph(run('Between')) + paragraph(START + run('free')) + END;
  const xml = await savedBeside(body, run('ABC'), (session) => {
    const line = (session.paragraphs('body') as Line[]).find(({ text }) => text.includes('free'))!;
    session.insertText({ story: 'body', paraId: line.paraId, offset: 2 }, 'x');
  }, innerRows((session, at) => { session.deleteRow({ anchor: at(1), head: at(1) }); }));
  expect(mayEdit(xml)).toBe('frxee');
});

test('locked words in a cell stay locked when a line in front of them is split and joined and other cells are merged', async () => {
  const lines = paragraph(run('x')) + paragraph(run('Locked') + START + run('free'));
  const table = tableOf(cellOf(run('a')) + cellOf(run('b')), `<w:tc><w:tcPr/>${lines}</w:tc>${cellOf(run('d') + END)}`);
  const xml = await savedBeside(table, run('ABC'), inCell(1, 0, (session, story, [line]) => { session.splitParagraph({ story, paraId: line!.paraId, offset: 0 }); }), mergeBeside,
    inCell(1, 0, (session, story, held) => { joinAt(session, story, held.slice(1)); }));
  expect(texts(xml)).toEqual(['a|b', '|xLockedfree', 'd']);
  expect(mayEdit(xml)).not.toContain('Locked');
});

const control = (content: string) => `<w:sdt><w:sdtPr><w:alias w:val="x"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const PLACES: Record<string, (table: string) => string> = {
  'in a content control': control,
  'in a cell of another table': (table) => tableOf(`<w:tc><w:tcPr/>${table}<w:p/></w:tc>`),
  'with its rows in content controls': (table) => table.replace(/<w:tr>.*?<\/w:tr>/gs, control),
};
for (const [place, wrap] of Object.entries(PLACES)) {
  test(`the locked words before a passage stay locked when a line break is typed behind it and cells of a table ${place} are merged`, async () => {
    const table = wrap(tableOf(cellOf(run('A')) + cellOf(run('B'))));
    const xml = await savedBeside(table, run('Locked') + START + run('free') + END, (session) => {
      const line = (session.paragraphs('body') as Array<{ paraId: string; text: string }>).find(({ text }) => text.includes('Lockedfree'))!;
      session.insertLineBreak({ story: 'body', paraId: line.paraId, offset: line.text.length });
    }, (session) => {
      const story = session.storyIds().find((id) => (session.paragraphs(id) as Array<{ text: string }>).some(({ text }) => text === 'A'))!;
      const [, outer, index] = /^(.*):t(\d+):r\d+c\d+$/.exec(story)!;
      const first = { story: outer!, tableIndex: Number(index), row: 0, column: 0 };
      session.mergeCells({ anchor: first, head: { ...first, column: 1 } });
    });
    expect(texts(xml)).toContain('A|B');
    expect(xml.replace(/<[^>]*>/g, '')).toContain('Lockedfree');
    expect(mayEdit(xml)).not.toContain('Locked');
  });
}
