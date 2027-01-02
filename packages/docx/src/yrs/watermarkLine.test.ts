import { expect, test } from 'bun:test';

import { withWatermarkLine } from './watermarkLine';

const V = ' xmlns:v="urn:schemas-microsoft-com:vml"', O = ' xmlns:o="urn:schemas-microsoft-com:office:office"';
const MARK = '<w:r><w:pict><v:shape id="PowerPlusWaterMarkObject1" o:spid="_x0000_s2049"><v:textpath string="DRAFT"/></v:shape></w:pict></w:r>';
const header = (inner: string, names = '') => `<?xml version="1.0"?><w:hdr xmlns:w="w"${names}>${inner}</w:hdr>`;
const WORDS = '<w:p w:rsidR="1"><w:r><w:t xml:space="preserve">Words</w:t></w:r></w:p>', written = header(`<w:p>${MARK}</w:p><w:p><w:r><w:t>Words</w:t></w:r></w:p>`, V + O);

test.each([
  ['stands_in_front_of_the_header_as_it_is', V + O, ''],
  ['brings_the_names_the_header_does_not_have', V, O],
  ['brings_its_own_names_where_the_header_means_others', `${V} xmlns:o="urn:other"`, O],
])('the_line_of_a_watermark_%s', (_, names, brought) => {
  expect(withWatermarkLine(header(WORDS, names), written)).toBe(header(`<w:p${brought}>${MARK}</w:p>${WORDS}`, names));
});

test.each([
  ['a_header_with_a_watermark', header(`<w:p>${MARK}</w:p>${WORDS}`, V + O), written],
  ['an_empty_header', '<w:hdr xmlns:w="w"/>', written],
  ['a_watermark_in_a_line_of_words', header(WORDS), header(`<w:p>${MARK}<w:r><w:t>Words</w:t></w:r></w:p>`, V + O)],
  ['no_watermark', header(WORDS), header(WORDS)],
  ['a_header_in_the_strict_namespace', header(WORDS).replace('xmlns:w="w"', 'xmlns:w="strict"'), written],
])('%s_is_not_told', (_, opened, now) => {
  expect(withWatermarkLine(opened, now)).toBeUndefined();
});
