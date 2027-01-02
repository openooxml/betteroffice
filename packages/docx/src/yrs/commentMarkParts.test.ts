import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadOpcWasm } from '../wasm/opc';
import { partsWithStrayCommentMarks } from './commentMarkParts';

beforeAll(async () => { await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm')))); });

const START = '<w:commentRangeStart w:id="1"/>', END = '<w:commentRangeEnd w:id="1"/>', REFERENCE = '<w:r><w:commentReference w:id="1"/></w:r>';
const line = (inner: string) => `<w:p>${inner}<w:r><w:t>Words</w:t></w:r></w:p>`, cells = (...inner: string[]) => `<w:tbl><w:tr>${inner.map(text => `<w:tc>${text}</w:tc>`).join('')}</w:tr></w:tbl>`;
const parts = (body: string, header = '') => [...partsWithStrayCommentMarks(rezipPartsToArrayBuffer(new Map([
  ['word/document.xml', toBytes(`<w:document><w:body>${body}</w:body></w:document>`)], ['word/header1.xml', toBytes(`<w:hdr>${header}</w:hdr>`)], ['word/comments.xml', toBytes('<w:comments><w:comment w:id="1"/></w:comments>')],
])))].sort();
const BODY = ['word/document.xml'], BOTH = ['word/document.xml', 'word/header1.xml'];

test.each([
  ['in_one_line', line(START + END + REFERENCE), '', []],
  ['over_two_lines', line(START) + line(END + REFERENCE), '', []],
  ['around_a_table', line(START) + cells(line(''), line('')) + line(END + REFERENCE), '', []],
  ['in_one_cell', cells(line(START + END + REFERENCE), line('')), '', []],
  ['without_a_range', line(REFERENCE), '', []],
  ['from_one_cell_to_the_next', cells(line(START), line(END + REFERENCE)), '', BODY],
  ['into_a_content_control', line(START) + `<w:sdt><w:sdtContent>${line(END + REFERENCE)}</w:sdtContent></w:sdt>`, '', BODY],
  ['without_an_end', line(START + REFERENCE), '', BODY],
  ['with_two_starts', line(START + START + END + REFERENCE), '', BODY],
  ['whose_end_is_in_a_header_too', line(START + END + REFERENCE), line(END), BOTH],
])('a_comment_%s_is_told', (_, body, header, expected) => { expect(parts(body, header)).toEqual(expected); });

test('a_comment_is_told_in_a_file_with_its_main_part_in_another_folder', () => {
  const file = rezipPartsToArrayBuffer(new Map([
    ['_rels/.rels', toBytes('<Relationships><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="Other/main.xml"/></Relationships>')],
    ['Other/main.xml', toBytes(`<w:document><w:body>${line('')}</w:body></w:document>`)], ['Other/header1.xml', toBytes(`<w:hdr>${cells(line(START), line(END + REFERENCE))}</w:hdr>`)],
  ]));
  expect([...partsWithStrayCommentMarks(file)]).toEqual(['other/header1.xml']);
});
