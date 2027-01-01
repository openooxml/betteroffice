import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);

const OOXML = 'http://schemas.openxmlformats.org', MAIN = `${OOXML}/wordprocessingml/2006/main`, RED = 'E00000', BLUE = '0040E0', GREEN = '00A040';
type Place = 'table' | 'cell' | 'style' | 'first row';
const PLACES: Place[] = ['table', 'cell', 'style', 'first row'];
const line = (side: string, color: string) => `<w:${side} w:val="single" w:sz="8" w:space="0" w:color="${color}"/>`;
const paragraph = (id: number, text: string) => `<w:p w14:paraId="100000${id}"><w:r><w:t>${text}</w:t></w:r></w:p>`;

/** A table whose outer lines are red and blue under the names `first` and `last`; `more` holds lines beside them. */
function file(place: Place, first: string, last: string, { bidi = false, more = '' } = {}): Uint8Array {
  const sides = (name: string, at: Place, only = [first, last]) => place !== at ? '' :
    `<w:${name}>${only.includes(first) ? line(first, RED) : ''}${more}${only.includes(last) ? line(last, BLUE) : ''}</w:${name}>`;
  const cell = (id: number, only: string[]) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${sides('tcBorders', 'cell', only)}</w:tcPr>${paragraph(id, `Cell ${id}`)}</w:tc>`;
  const table = `<w:tbl><w:tblPr><w:tblStyle w:val="Lines"/>${bidi ? '<w:bidiVisual/>' : ''}<w:tblW w:w="4000" w:type="dxa"/>${sides('tblBorders', 'table')}<w:tblLook w:firstRow="1" w:noHBand="1" w:noVBand="1"/></w:tblPr>` +
    `<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell(11, [first])}${cell(12, [last])}</w:tr></w:tbl>`;
  const other = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid><w:tr><w:tc>${paragraph(21, 'Other')}</w:tc></w:tr></w:tbl>`;
  const style = `<w:style w:type="table" w:styleId="Lines"><w:name w:val="Lines"/><w:tblPr>${sides('tblBorders', 'style')}</w:tblPr>` +
    `${place === 'first row' ? `<w:tblStylePr w:type="firstRow"><w:tcPr>${sides('tcBorders', 'first row')}</w:tcPr></w:tblStylePr>` : ''}</w:style>`;
  const type = (part: string, kind: string) => `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const link = (id: string, kind: string, target: string) => `<Relationships xmlns="${OOXML}/package/2006/relationships"><Relationship Id="${id}" Type="${OOXML}/officeDocument/2006/relationships/${kind}" Target="${target}"/></Relationships>`;
  return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries({
    '[Content_Types].xml': `<Types xmlns="${OOXML}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${type('document', 'document.main')}${type('styles', 'styles')}</Types>`,
    '_rels/.rels': link('rId1', 'officeDocument', 'word/document.xml'), 'word/_rels/document.xml.rels': link('rId1', 'styles', 'styles.xml'),
    'word/styles.xml': `<w:styles xmlns:w="${MAIN}">${style}</w:styles>`,
    'word/document.xml': `<w:document xmlns:w="${MAIN}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>${paragraph(10, 'First')}${table}${paragraph(13, 'Between')}${other}${paragraph(14, 'Last')}<w:sectPr/></w:body></w:document>`,
  }).map(([path, xml]) => [path, toBytes(xml)]))));
}

async function opened<T>(bytes: Uint8Array, use: (session: YrsSession) => T | Promise<T>): Promise<T> {
  const session = await createYrsSession({ clientId: 7 });
  try { session.openDocx(bytes.slice(), true); return await use(session); } finally { session.destroy(); }
}
type Sides = Record<string, { color?: { rgb?: string } } | undefined>;
const cells = (bytes: Uint8Array) => opened(bytes, (session) => (session.tablePayload('body', 0) as { rows: Array<{ cells: Array<{ tcPr: { borders?: Sides } }> }> })
  .rows[0]!.cells.map(({ tcPr }) => [tcPr.borders?.left?.color?.rgb, tcPr.borders?.right?.color?.rgb]));
const saved = (bytes: Uint8Array, edit: (session: YrsSession) => void) => opened(bytes, async (session) => {
  edit(session);
  return new TextDecoder().decode(unzipContainer(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes))['word/document.xml']);
});
const firstCell = (xml: string) => xml.slice(xml.indexOf('<w:tc>'), xml.indexOf('</w:tc>')), firstTable = (xml: string) => xml.slice(xml.indexOf('<w:tbl>'), xml.indexOf('</w:tbl>'));
const at = (tableIndex: number, column = 0) => ({ story: 'body', tableIndex, row: 0, column });

for (const place of PLACES) {
  test(`start and end borders on the ${place} are the left and right lines of the table`, async () => {
    const lines = await cells(file(place, 'start', 'end'));
    expect(lines).toEqual(await cells(file(place, 'left', 'right')));
    expect([lines[0]![0], lines[1]![1]]).toEqual([RED, BLUE]);
  });
  test(`left and right on the ${place} win over start and end beside them`, async () => {
    const lines = await cells(file(place, 'left', 'right', { more: line('start', GREEN) + line('end', GREEN) }));
    expect([lines[0]![0], lines[1]![1]]).toEqual([RED, BLUE]);
  });
  test(`start and end borders on the ${place} of a right-to-left table stay unread`, async () => {
    const lines = await cells(file(place, 'start', 'end', { bidi: true }));
    expect(lines.flat().filter(Boolean)).toEqual([]);
  });
}

const sidesOf = (cell: string) => [...(cell.match(/<w:tcBorders>.*?<\/w:tcBorders>/)?.[0] ?? '').matchAll(/<w:(\w+) w:val="single"[^>]*w:color="(\w+)"/g)].map(([, side, color]) => `${side} ${color}`).sort();
const one = { anchor: at(0), head: at(0) }, green = { style: 'single', size: 8, color: { rgb: GREEN } };
const CHANGES: Array<[string, (session: YrsSession) => void, string[]]> = [
  ['shaded', (session) => { session.setCellShading(one, 'FFFF00'); }, [`start ${RED}`]],
  ['given a bottom line', (session) => { session.setCellBorders(one, { bottom: green }); }, [`bottom ${GREEN}`, `left ${RED}`]],
  ['given another left line', (session) => { session.setCellBorders(one, { left: green }); }, [`left ${GREEN}`]],
];
for (const [change, edit, sides] of CHANGES) test(`a cell with a start line has one line on its left after it is ${change}`, async () => {
  expect(sidesOf(firstCell(await saved(file('cell', 'start', 'end'), edit)))).toEqual(sides);
});

for (const [change, left, sides] of [['cleared', null, []], ['drawn anew', green, [`left ${GREEN}`]]] as const) test(`a left line that is ${change} takes the start line beside it along`, async () => {
  const both = file('cell', 'left', 'right', { more: line('start', BLUE) });
  expect(sidesOf(firstCell(await saved(both, (session) => { session.setCellBorders(one, { left }); })))).toEqual([...sides]);
});

const beside = [`bottom ${BLUE}`, `end ${BLUE}`];
for (const [side, value, cell, next] of [
  ['left', green, [`left ${GREEN}`, `start ${RED}`], beside], ['left', null, [`start ${RED}`], beside],
  ['right', green, [`end ${BLUE}`, `right ${GREEN}`], [`bottom ${BLUE}`, `left ${GREEN}`]], ['right', null, [`end ${BLUE}`], [`bottom ${BLUE}`]],
] as const) test(`the ${side} line of a cell in a right-to-left table is ${value ? 'drawn anew' : 'cleared'}, on the next cell too, and the other lines stay`, async () => {
  const both = file('cell', 'start', 'bottom', { bidi: true, more: line('end', BLUE) });
  const xml = await saved(both, (session) => { session.setCellBorders(one, side === 'left' ? { left: value } : { right: value }); });
  expect([...firstTable(xml).matchAll(/<w:tc>.*?<\/w:tc>/g)].map(([xml]) => sidesOf(xml))).toEqual([[...cell], [...next]]);
});

const bordersOf = (xml: string, element: string) => [...firstTable(xml).matchAll(new RegExp(`<w:${element}>(.*?)</w:${element}>`, 'g'))]
  .map(([, lines]) => [...lines!.matchAll(/<w:(\w+) w:val="single"[^>]*w:color="(\w+)"/g)].map(([, side, color]) => `${side} ${color}`));
const anew = (bytes: Uint8Array) => saved(bytes, (session) => { session.insertTable({ story: 'body', paraId: '10000014', offset: 0 }, 1, 1); });

for (const [place, element, lines] of [
  ['table', 'tblBorders', [[`start ${RED}`, `end ${BLUE}`]]], ['cell', 'tcBorders', [[`start ${RED}`], [`end ${BLUE}`]]],
] as const) test(`start and end borders on the ${place} survive a change that writes the text anew`, async () => {
  const xml = await anew(file(place, 'start', 'end'));
  expect(xml.match(/<w:gridCol /g)!.length).toBe(4);
  expect(bordersOf(xml, element)).toEqual(lines.map((side) => [...side]));
});

for (const [place, element, lines] of [
  ['table', 'tblBorders', [[`start ${GREEN}`, `left ${RED}`, `end ${GREEN}`, `right ${BLUE}`]]],
  ['cell', 'tcBorders', [[`start ${GREEN}`, `left ${RED}`, `end ${GREEN}`], [`start ${GREEN}`, `end ${GREEN}`, `right ${BLUE}`]]],
] as const) test(`both names on the ${place} are written in the order of the schema`, async () => {
  const both = file(place, 'left', 'right', { more: line('start', GREEN) + line('end', GREEN) });
  expect(bordersOf(await anew(both), element)).toEqual(lines.map((side) => [...side]));
});
