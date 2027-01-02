import { expect, test } from 'bun:test';

import { withSectionsAsNow } from './savedSections';

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const body = (inner: string, root = ` ${R}`) => `<?xml version="1.0"?><w:document${root}><w:body>${inner}</w:body></w:document>`;
const LINES = '<w:p><w:pPr><w:sectPr><w:titlePg/></w:sectPr></w:pPr></w:p><w:p/>', STAYS = { opened: '<w:sectPr><w:titlePg/></w:sectPr>', now: '<w:sectPr><w:titlePg/></w:sectPr>' };
const SIZE = '<w:pgSz w:w="12240" w:h="15840"/>', HEADER = '<w:headerReference w:type="default" r:id="a"/>', FIRST = '<w:headerReference w:type="first" r:id="b"/>';
const section = (inner: string) => `<w:sectPr>${inner}</w:sectPr>`;

test.each([
  ['only_what_changed_is_written', `<w:sectPr w:rsidR="1"> ${HEADER} <w:pgSz w:h="15840" w:w="12240" w:code="1"/> <w:cols w:space="720"></w:cols></w:sectPr>`,
    `${HEADER}${SIZE}`, `${HEADER}${FIRST}${SIZE}`, `<w:sectPr w:rsidR="1">${HEADER}${FIRST}<w:pgSz w:h="15840" w:w="12240" w:code="1"/><w:cols w:space="720"></w:cols></w:sectPr>`],
  ['a_setting_the_editor_does_not_know_keeps_its_place', section(`${SIZE}<w:formProt w:val="0"/><w:docGrid w:linePitch="360"/>`),
    SIZE, `${SIZE}<w:cols w:num="2"/><w:titlePg/>`, section(`${SIZE}<w:cols w:num="2"/><w:formProt w:val="0"/><w:titlePg/><w:docGrid w:linePitch="360"/>`)],
  ['a_tracked_change_stays_last_and_whole', section(`${SIZE}<w:sectPrChange w:id="1"><w:sectPr><w:cols w:num="3"/></w:sectPr></w:sectPrChange>`),
    SIZE, `${SIZE}<w:titlePg/>`, section(`${SIZE}<w:titlePg/><w:sectPrChange w:id="1"><w:sectPr><w:cols w:num="3"/></w:sectPr></w:sectPrChange>`)],
  ['a_changed_size_keeps_what_else_the_file_says_of_it', section('<w:pgSz w:w="12240" w:h="15840" w:code="1"/>'), SIZE, '<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>',
    section('<w:pgSz w:w="15840" w:h="12240" w:code="1" w:orient="landscape"/>')],
  ['a_size_set_back_upright_loses_its_side', section(`<w:pgSz w:orient='landscape' w:w="15840" w:h="12240" w:code="1"/>`), '<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>', SIZE,
    section('<w:pgSz w:w="12240" w:h="15840" w:code="1"/>')],
  ['columns_of_their_own_width_are_written_whole', section('<w:cols w:space="720"/>'), '<w:cols w:space="720"></w:cols>', '<w:cols w:num="2" w:equalWidth="0"><w:col w:w="3000"/><w:col w:w="5000"/></w:cols>',
    section('<w:cols w:num="2" w:equalWidth="0"><w:col w:w="3000"/><w:col w:w="5000"/></w:cols>')],
  ['what_was_taken_out_goes', section(`${HEADER}${SIZE}<w:titlePg/>`), `${HEADER}${SIZE}<w:titlePg/>`, SIZE, section(SIZE)],
  ['an_empty_section_is_filled', '<w:sectPr w:rsidR="1"/>', '', '<w:titlePg/>', '<w:sectPr w:rsidR="1"><w:titlePg/></w:sectPr>'],
  ['a_file_without_one_gets_it_at_the_end', '', '', '<w:titlePg/>', section('<w:titlePg/>')],
  ['none_stays_none', '', '', '', ''],
])('%s', (_, file, opened, now, expected) => {
  expect(withSectionsAsNow(body(LINES + file), [STAYS, { opened: opened && section(opened), now: now && section(now) }])).toBe(body(LINES + expected));
});

test('a_reference_brings_its_namespace_where_the_file_names_none', () => {
  expect(withSectionsAsNow(body(LINES, ''), [STAYS, { opened: '', now: section(HEADER) }])).toBe(body(`${LINES}<w:sectPr ${R}>${HEADER}</w:sectPr>`, ''));
});

test('a_section_in_the_text_gets_what_changed_in_it_and_the_line_around_it_stays', () => {
  const line = (inner: string) => `<w:p w:rsidR="7"><w:pPr><w:jc w:val="left"/>${inner}</w:pPr><w:r><w:t>Words</w:t></w:r></w:p>`;
  const change = '<w:sectPrChange w:id="1"><w:sectPr><w:cols w:num="3"/></w:sectPr></w:sectPrChange>', end = `<w:sectPr w:rsidR="2">${SIZE}</w:sectPr>`;
  expect(withSectionsAsNow(body(line(section(`${SIZE}${change}`)) + line(section(SIZE)) + end), [
    { opened: section(SIZE), now: section(`${HEADER}${SIZE}`) }, { opened: section(SIZE), now: section(SIZE) }, { opened: section(SIZE), now: section(SIZE) },
  ])).toBe(body(line(section(`${HEADER}${SIZE}${change}`)) + line(section(SIZE)) + end));
});

test.each([
  ['under_another_prefix', '<x:document><x:body><x:p/></x:body></x:document>'],
  ['with_more_sections_than_the_document', body(LINES + LINES)],
])('a_file_%s_gives_nothing', (_, xml) => {
  expect(withSectionsAsNow(xml, [STAYS, { opened: '', now: section(SIZE) }])).toBeUndefined();
});

test('a_setting_whose_name_the_file_does_not_know_gives_nothing', () => {
  const now = section('<w15:footnoteColumns w:val="2"/>'), names = ` ${R} xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"`;
  expect(withSectionsAsNow(body(LINES), [STAYS, { opened: '', now }])).toBeUndefined();
  expect(withSectionsAsNow(body(LINES, names), [STAYS, { opened: '', now }])).toBe(body(LINES + now, names));
});
