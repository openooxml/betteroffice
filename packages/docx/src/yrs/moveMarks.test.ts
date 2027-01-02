import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { withMoveEnds } from './moveMarks';

beforeAll(async () => { await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm')))); });

const START = '<w:moveFromRangeStart w:id="7" w:name="m"/>', END = '<w:moveFromRangeEnd w:id="7"/>';
const words = (text: string) => `<w:moveFrom w:id="8"><w:r><w:t>${text}</w:t></w:r></w:moveFrom>`;
const box = (inner: string) => `<w:r><w:pict><v:shape><v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
const cell = (inner: string) => `<w:tbl><w:tr><w:tc>${inner}</w:tc></w:tr></w:tbl><w:p/>`;
const body = (inner: string) => `<w:document><w:body>${inner}<w:sectPr/></w:body></w:document>`;
const ended = (inner: string, opened = '') => {
  const xml = body(inner), file = rezipPartsToArrayBuffer(new Map([['word/document.xml', toBytes(xml)]]));
  return new TextDecoder().decode(unzipContainer(new Uint8Array(withMoveEnds(file, { xml, document: 'word/document.xml' }, () => opened)))['word/document.xml']!);
};

test.each([
  ['a_paragraph_ends_behind_it', `<w:p>${START}${words('One')}</w:p><w:p/>`, `<w:p>${START}${words('One')}</w:p>${END}<w:p/>`],
  ['two_paragraphs_ends_behind_the_second', `<w:p>${START}${words('One')}</w:p><w:p>${words('Two')}</w:p><w:p/>`, `<w:p>${START}${words('One')}</w:p><w:p>${words('Two')}</w:p>${END}<w:p/>`],
  ['two_paragraphs_with_a_comment_in_the_second_ends_behind_it', `<w:p>${START}${words('One')}</w:p><w:p><w:commentRangeStart w:id="1"/>${words('Two')}</w:p><w:p/>`, `<w:p>${START}${words('One')}</w:p><w:p><w:commentRangeStart w:id="1"/>${words('Two')}</w:p>${END}<w:p/>`],
  ['the_last_paragraph_of_a_cell_ends_in_it', cell(`<w:p>${START}${words('One')}</w:p>`), cell(`<w:p>${START}${words('One')}${END}</w:p>`)],
  ['a_paragraph_with_a_text_box_ends_behind_the_paragraph', `<w:p>${START}${words('One')}${box('<w:p><w:r><w:t>Box</w:t></w:r></w:p>')}</w:p><w:p/>`, `<w:p>${START}${words('One')}${box('<w:p><w:r><w:t>Box</w:t></w:r></w:p>')}</w:p>${END}<w:p/>`],
  ['a_second_paragraph_with_a_text_box_ends_behind_that', `<w:p>${START}${words('One')}</w:p><w:p>${box('<w:p/>')}${words('Two')}</w:p><w:p/>`, `<w:p>${START}${words('One')}</w:p><w:p>${box('<w:p/>')}${words('Two')}</w:p>${END}<w:p/>`],
  ['words_in_a_text_box_ends_in_the_box', `<w:p>${box(`<w:p>${START}${words('One')}</w:p>`)}<w:r><w:t>Behind</w:t></w:r></w:p>`, `<w:p>${box(`<w:p>${START}${words('One')}${END}</w:p>`)}<w:r><w:t>Behind</w:t></w:r></w:p>`],
  ['a_start_in_front_of_a_paragraph_ends_behind_it', `${START}<w:p>${box('<w:p/>')}${words('One')}</w:p><w:p/>`, `${START}<w:p>${box('<w:p/>')}${words('One')}</w:p>${END}<w:p/>`],
])('a_move_of_%s', (_, inner, expected) => { expect(ended(inner)).toBe(body(expected)); });

test('a_start_that_stood_alone_in_the_opened_file_stays_alone', () => {
  const inner = `<w:p>${START}${words('One')}</w:p>`;
  expect(ended(inner, body(inner))).toBe(body(inner));
});
