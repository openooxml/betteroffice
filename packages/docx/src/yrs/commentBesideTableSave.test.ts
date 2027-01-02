import { afterEach, expect, test } from 'bun:test';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const text = (shown: string) => `<w:r><w:t xml:space="preserve">${shown}</w:t></w:r>`;
const paragraph = (inner: string) => `<w:p>${inner}</w:p>`;
const START = '<w:commentRangeStart w:id="2"/>', END = '<w:commentRangeEnd w:id="2"/>', REFERENCE = '<w:r><w:commentReference w:id="2"/></w:r>';
const cell = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${paragraph(inner)}</w:tc>`;
const table = (first = text('a0')) =>
  `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
  `<w:tr>${cell(first)}${cell(text('a1'))}</w:tr><w:tr>${cell(text('b0'))}${cell(text('b1'))}</w:tr></w:tbl>`;
const NOTED = paragraph(`${REFERENCE}${text('Noted')}<w:proofErr w:type="spellStart"/>`);
const PLACES: [name: string, body: string][] = [
  ['ends ahead of it', paragraph(`${text('One ')}${START}${text('two')}`) + END + NOTED + table() + paragraph(text('After'))],
  ['ends behind it', paragraph(text('First')) + table() + paragraph(`${text('One ')}${START}${text('two')}`) + END + NOTED],
  ['goes around it', paragraph(`${text('One ')}${START}${text('two')}`) + table() + END + NOTED],
  ['starts in it', paragraph(text('First')) + table(START + text('a0')) + END + NOTED],
  ['has both ends between paragraphs', paragraph(text('First')) + START + paragraph(text('two')) + END + NOTED + table() + paragraph(text('After'))],
];
const at = (row: number, column: number) => ({ story: 'body', tableIndex: 0, row, column });
const COMMANDS: [name: string, run: (session: YrsSession) => unknown, cells: string[] | undefined][] = [
  ['shading a cell', (session) => session.setCellShading({ anchor: at(0, 0), head: at(0, 0) }, 'FFCC00'), ['a0', 'a1', 'b0', 'b1']],
  ['a wider column', (session) => session.setColumnWidth(at(0, 0), 2600), ['a0', 'a1', 'b0', 'b1']],
  ['a higher row', (session) => session.setRowHeight(at(0, 0), 600, 'atLeast'), ['a0', 'a1', 'b0', 'b1']],
  ['a header row', (session) => session.setTableHeaderRows({ story: 'body', tableIndex: 0 }, 1), ['a0', 'a1', 'b0', 'b1']],
  ['merging two cells', (session) => session.mergeCells({ anchor: at(1, 0), head: at(1, 1) }), ['a0', 'a1', 'b0b1']],
  ['a new row', (session) => session.insertRow(at(1, 0), 'below'), ['a0', 'a1', 'b0', 'b1', '', '']],
  ['deleting a row', (session) => session.deleteRow({ anchor: at(1, 0), head: at(1, 0) }), ['a0', 'a1']],
  ['a new column', (session) => session.insertColumn(at(0, 1), 'right'), ['a0', 'a1', '', 'b0', 'b1', '']],
  ['deleting a column', (session) => session.deleteColumn({ anchor: at(0, 1), head: at(0, 1) }), ['a0', 'b0']],
  ['splitting a cell', (session) => session.splitCell(at(1, 0), 1, 2), ['a0', 'a1', 'b0', '', 'b1']],
  ['deleting the table', (session) => session.deleteTable({ story: 'body', tableIndex: 0 }), undefined],
];
const sessions: { destroy(): void }[] = [];
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

const inner = (xml: string) => xml.replace(/<[^>]+>/g, '');
const outside = (xml: string) => xml.replace(/<w:tbl>.*<\/w:tbl>/s, '#').replace(/ w14:paraId="[^"]*"/g, '');

for (const [place, body] of PLACES) for (const [command, run, cells] of COMMANDS) if (cells || !['starts in it', 'ends behind it'].includes(place))
  test(`a comment that ${place} keeps its range beside a table command: ${command}`, async () => {
    const comment = `<w:comment w:id="2" w:author="Ada" w:date="2026-01-01T00:00:00Z" w:initials="A">${paragraph(text('Note'))}</w:comment>`;
    const session = await createYrsSession({ clientId: 7 });
    sessions.push(session);
    session.openDocx(makeDocx(body, comment), true);
    run(session);
    const parts = unzipContainer(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
    const xml = new TextDecoder().decode(parts['word/document.xml']);
    const saved = xml.slice(xml.indexOf('<w:body>') + '<w:body>'.length);
    expect(saved.match(/<w:tc>.*?<\/w:tc>/gs)?.map(inner)).toEqual(cells);
    expect(outside(saved)).toStartWith(cells ? outside(body) : outside(body).replace('#', ''));
    expect(saved.match(/<w:comment(?:RangeStart|RangeEnd|Reference) /g)).toEqual(['<w:commentRangeStart ', '<w:commentRangeEnd ', '<w:commentReference ']);
    for (const mark of [START, END]) expect(saved.indexOf(mark) > saved.indexOf('<w:tbl>')).toBe(!cells || body.indexOf(mark) > body.indexOf('<w:tbl>'));
  });

const COMMENT = `<w:comment w:id="2" w:author="Ada" w:date="2026-01-01T00:00:00Z" w:initials="A">${paragraph(text('Note'))}</w:comment>`;
async function bodyAfter(body: string | Uint8Array, run: (session: YrsSession) => unknown) {
  const session = await createYrsSession({ clientId: 7 });
  sessions.push(session);
  session.openDocx(typeof body === 'string' ? makeDocx(body, COMMENT) : body, true);
  run(session);
  const saved = await saveYrsDocx(session, { updateModifiedDate: false });
  return new TextDecoder().decode(unzipContainer(new Uint8Array(saved.bytes))['word/document.xml']);
}

test('a comment deleted in the same save as a table command leaves no mark', async () => {
  for (const [place, body] of PLACES) for (const [, run] of COMMANDS) if (place !== 'has both ends between paragraphs') {
    const xml = await bodyAfter(body, (session) => [session.applyRawOps('body', [{ op: 'removeComment', id: '2' }]), run(session)]);
    expect(xml).not.toContain('<w:comment');
  }
});

const marksOf = (xml: string) => (xml.match(/<w:comment(?:RangeStart|RangeEnd|Reference) /g) ?? []).map((mark) => mark.slice('<w:comment'.length, -1));
test('a table deleted with the start of a comment leaves its reference alone', async () => {
  const xml = await bodyAfter(PLACES.find(([place]) => place === 'starts in it')![1], (session) => session.deleteTable({ story: 'body', tableIndex: 0 }));
  expect(marksOf(xml)).toEqual(['Reference']);
});

test('a table deleted right ahead of a commented line leaves each mark of the comment once', async () => {
  const xml = await bodyAfter(PLACES.find(([place]) => place === 'ends behind it')![1], (session) => session.deleteTable({ story: 'body', tableIndex: 0 }));
  expect(marksOf(xml)).toEqual(['RangeStart', 'RangeEnd', 'Reference']);
});

test('a comment on a row, which ends between two rows, keeps its range beside every command that leaves the next row', async () => {
  const rows = paragraph(text('First')) + table(START + text('a0')).replace('</w:tr><w:tr>', `</w:tr>${END}<w:tr>`).replace(text('b0'), REFERENCE + text('b0')) + paragraph(text('After'));
  for (const [command, run] of COMMANDS) if (!['deleting a row', 'deleting the table'].includes(command)) {
    const xml = await bodyAfter(rows, run);
    expect([command, marksOf(xml)]).toEqual([command, ['RangeStart', 'RangeEnd', 'Reference']]);
    expect([command, /<\/w:tr><w:commentRangeEnd w:id="2"\/><w:tr[ >]/.test(xml)]).toEqual([command, true]);
  }
});

test('a word made bold beside a merge is written, in a line with a deleted note in a link too', async () => {
  const note = `<w:hyperlink w:anchor="a"><w:del w:id="9" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r></w:del></w:hyperlink>`;
  const parts = new Map(Object.entries(unzipContainer(makeDocx(PLACES[0]![1] + paragraph(text('Bold me') + note), COMMENT))));
  const put = (path: string, before: string, added: string) => parts.set(path, toBytes(new TextDecoder().decode(parts.get(path)).replace(before, added + before)));
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  put('[Content_Types].xml', '</Types>', '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>');
  put('word/_rels/document.xml.rels', '</Relationships>', `<Relationship Id="notes" Type="${R}/footnotes" Target="footnotes.xml"/>`);
  parts.set('word/footnotes.xml', toBytes(`<w:footnotes xmlns:w="${W}"><w:footnote w:id="1">${paragraph(text('Note'))}</w:footnote></w:footnotes>`));
  const xml = await bodyAfter(new Uint8Array(rezipPartsToArrayBuffer(parts)), (session) => {
    const { paraId } = session.paragraphs('body').find((line) => line.text.startsWith('Bold'))!;
    session.toggleMark({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 4 } }, { type: 'bold' });
    session.mergeCells({ anchor: at(1, 0), head: at(1, 1) });
  });
  expect(xml).toMatch(/<w:b ?\/>(?:(?!<\/w:r>).)*Bold/s);
  expect(xml).toContain('<w:gridSpan w:val="2"/>');
});

const intoCell = (session: YrsSession) => {
  const story = session.storyIds().find((id) => id.startsWith('body:t'))!;
  const { paraId, text: shown } = session.paragraphs(story)[0]!;
  session.setCommentRanges('2', [{ story, start: { paraId, offset: 0 }, end: { paraId, offset: shown.length } }]);
};
const body = (xml: string) => xml.slice(xml.indexOf('<w:body>') + '<w:body>'.length);
test('a comment moved into a cell stands there after a table command', async () => {
  const xml = body(await bodyAfter(PLACES[0]![1], (session) => [intoCell(session), COMMANDS[0]![1](session)]));
  expect(inner(xml.split(START)[1]!.split(END)[0]!)).toBe('a0');
  expect(xml.indexOf(START)).toBeGreaterThan(xml.indexOf('<w:tbl>'));
});

test('a comment whose move into a cell was undone stands where it did after a table command', async () => {
  const xml = body(await bodyAfter(PLACES[0]![1], (session) => [intoCell(session), session.undo(), COMMANDS[0]![1](session)]));
  expect(outside(xml)).toStartWith(outside(PLACES[0]![1]));
});

async function besidePassage(read: (saved: string) => unknown, before?: (session: YrsSession) => unknown) {
  const passage = paragraph(`${text('Locked ')}<w:permStart w:id="5" w:edGrp="everyone"/>${text('mine')}<w:permEnd w:id="5"/>`);
  const found: [command: string, value: unknown][] = [];
  for (const [command, run] of COMMANDS) {
    const session = await createYrsSession({ clientId: 7 });
    sessions.push(session);
    session.openDocx(makeDocx(passage + PLACES[0]![1]), true);
    before?.(session);
    run(session);
    const parts = unzipContainer(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
    found.push([command, read(new TextDecoder().decode(parts['word/document.xml']))]);
  }
  return found;
}
const every = (value: unknown) => COMMANDS.map(([command]): [string, unknown] => [command, value]);

test('a passage only some may edit holds the same words after a table command', async () => {
  expect(await besidePassage((saved) => inner(/<w:permStart .*?(?=<w:permEnd )/s.exec(saved)?.[0] ?? ''))).toEqual(every('mine'));
});

test('a locked line joined into a passage cannot be edited after a table command', async () => {
  const words = await besidePassage((saved) => inner(/<w:permStart .*?(?=<w:permEnd )/s.exec(saved)?.[0] ?? ''), (session) => {
    const [line, next] = session.paragraphs('body');
    session.deleteRange({ story: 'body', start: { paraId: line!.paraId, offset: line!.text.length }, end: { paraId: next!.paraId, offset: 0 } });
  });
  expect(words.filter(([, opened]) => opened !== 'mine' && opened !== '')).toEqual([]);
});

test('a line added to a passage of two lines stays in it when an inner table gets a row', async () => {
  const cell = (content: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
  const grid = (content: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${content}</w:tr></w:tbl>`;
  const session = await createYrsSession({ clientId: 7 });
  sessions.push(session);
  const passage = paragraph(`<w:permStart w:id="5" w:edGrp="everyone"/>${text('uno')}`) + paragraph(`${text('dos')}<w:permEnd w:id="5"/>`);
  session.openDocx(makeDocx(paragraph(`${text('One ')}${START}${text('two')}`) + END + NOTED + grid(cell(grid(cell(paragraph(text('in')))) + '<w:p/>')) + passage), true);
  const line = (session.paragraphs('body') as { paraId: string; text: string }[]).find((item) => item.text === 'uno')!;
  const { length } = session.paragraphSpans('body').find((span) => span.paraId === line.paraId)!;
  session.splitParagraph({ story: 'body', paraId: line.paraId, offset: length });
  const added = (session.paragraphs('body') as { paraId: string; text: string }[]);
  session.insertText({ story: 'body', paraId: added[added.findIndex((item) => item.text === 'uno') + 1]!.paraId, offset: 0 }, 'more');
  const inner = session.storyIds().find((id) => /:t0:[^:]*:t0:/.test(id))!;
  session.insertRow({ story: inner.replace(/:t0:[^:]*$/, ''), tableIndex: 0, row: 0, column: 0 }, 'below');
  const parts = unzipContainer(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
  const xml = new TextDecoder().decode(parts['word/document.xml']);
  expect(/<w:permStart .*?(?=<w:permEnd )/s.exec(xml)?.[0].split('</w:p>').map((part) => part.replace(/<[^>]+>/g, ''))).toEqual(['uno', 'more', 'dos']);
});

const W14 = ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const numbered = (body: string) => body.split('<w:p>').map((part, index) => (index ? `<w:p w14:paraId="1000000${index}">` : '') + part).join('');
const PASSAGE = ['<w:permStart w:id="5" w:edGrp="everyone"/>', '<w:permEnd w:id="5"/>'] as const;
/** A passage only some may edit from the first line to the end of the first cell: its end stands beside the line of that cell. */
const endingInCell = (body: string) => paragraph(PASSAGE[0] + text('uno')) + body.replace(paragraph(text('a0')), (line) => line + PASSAGE[1]);

/** What a save names as left out after `edit`, and whether the passage is still in the file. */
async function toldAfter(body: string, edit: (session: YrsSession) => unknown) {
  const session = await createYrsSession({ clientId: 7 });
  sessions.push(session);
  session.openDocx(makeDocx(numbered(body), COMMENT, W14), true);
  edit(session);
  const { bytes, structureDropped } = await saveYrsDocx(session, { updateModifiedDate: false });
  const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(bytes))['word/document.xml']);
  return { held: xml.includes('<w:permStart '), told: structureDropped?.flatMap(({ dropped }) => dropped) };
}
const shade = (session: YrsSession) => session.setCellShading({ anchor: at(0, 0), head: at(0, 0) }, 'FFCC00');

for (const [beside, body] of [['a comment that ends between two paragraphs', PLACES[0]![1]], ['nothing else', table() + paragraph(text('After'))]] as const) {
  test(`a save beside ${beside} names the marks of a passage that went with the shading of its cell`, async () => {
    expect(await toldAfter(endingInCell(body), shade)).toEqual({ held: false, told: ['w:permStart', 'w:permEnd'] });
  });
  test(`a save beside ${beside} names nothing of a passage that stays when a cell is shaded`, async () => {
    const { held, told } = await toldAfter(paragraph(PASSAGE[0] + text('uno') + PASSAGE[1]) + body, (session) => {
      session.insertText({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 2 }, 'X');
      shade(session);
    });
    expect({ held, told }).toEqual({ held: true, told: undefined });
  });
}

test('a save names nothing of a table somebody deleted with the passage in it', async () => {
  const body = (table() + paragraph(text('After'))).replace(paragraph(text('a0')), (line) => PASSAGE[0] + line + PASSAGE[1]);
  expect(await toldAfter(body, (session) => session.deleteTable({ story: 'body', tableIndex: 0 }))).toEqual({ held: false, told: undefined });
});
