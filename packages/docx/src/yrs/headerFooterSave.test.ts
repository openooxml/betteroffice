import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { endsInSectionBreak, lackingReferences, missingHeadersFooters, namedReferences, removedHeadersFooters, withLivingHeadersFooters, withoutMissingHeadersFooters, type SectionReferences } from './headerFooterSave';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="' + R + '"';
const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

const relationships = (...entries: string[]) => `<Relationships xmlns="${PACKAGE}/relationships">${entries.join('')}</Relationships>`;
const relationship = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`;
const section = (...references: string[]) => `<w:sectPr>${references.join('')}<w:pgSz w:w="12240"/></w:sectPr>`;
const reference = (id: string, type = 'default') => `<w:headerReference w:type="${type}" r:id="${id}"/>`;
const paragraph = (text: string, properties = '') => `<w:p>${properties && `<w:pPr>${properties}</w:pPr>`}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const document = (...body: string[]) => `<w:document ${W}><w:body>${body.join('')}</w:body></w:document>`;

function build(parts: Record<string, string>): ArrayBuffer {
  const overrides = Object.keys(parts).filter(name => /^word\/(?:header|document)[^/]*\.xml$/.test(name))
    .map(name => `<Override PartName="/${name}" ContentType="${TYPE}.${name === 'word/document.xml' ? 'document.main' : 'header'}+xml"/>`);
  return rezipPartsToArrayBuffer(new Map(Object.entries({
    '[Content_Types].xml': `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>${overrides.join('')}</Types>`,
    '_rels/.rels': relationships(relationship('rId1', 'officeDocument', 'word/document.xml')),
    ...parts,
  }).map(([name, xml]) => [name, toBytes(xml)])));
}

const read = (bytes: ArrayBuffer) => Object.fromEntries(Object.entries(unzipContainer(new Uint8Array(bytes))).map(([name, data]) => [name, new TextDecoder().decode(data)]));
const header = (text: string) => `<w:hdr ${W}>${paragraph(text)}</w:hdr>`;

beforeAll(async () => {
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(process.cwd(), 'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm'))));
});

test('references to new headers without a relationship or part are left out, and nothing else changes', () => {
  const lost = [reference('rIdNoRelationship'), reference('rIdNoPart', 'first'), '<w:footerReference r:id=\'rIdNoRelationship\' w:type=\'even\'></w:footerReference>'];
  const before = build({
    'word/document.xml': document(paragraph('One', section(reference('rId5'), ...lost)), paragraph('Tail'), section(reference('rIdOpened'), lost[0]!)),
    'word/_rels/document.xml.rels': relationships(relationship('rId5', 'header', 'Header1.xml'), relationship('rIdNoPart', 'header', 'header9.xml')),
    'word/header1.xml': header('Kept'),
  });
  const source = read(before);
  expect(read(withoutMissingHeadersFooters(before, new Set(['rId5', 'rIdNoRelationship', 'rIdNoPart'])))).toEqual({ ...source,
    'word/document.xml': document(paragraph('One', section(reference('rId5'))), paragraph('Tail'), section(reference('rIdOpened'))) });
  expect(withoutMissingHeadersFooters(before, new Set(['rId5']))).toBe(before);
});

for (const [name, lost] of Object.entries({
  'other prefixes': `<x:sectPr xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:y="${R}"><x:headerReference y:id="rIdLost" x:type="default"/></x:sectPr>`,
  'alternate content': `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps">${paragraph('In', section(reference('rIdLost')))}</mc:Choice><mc:Fallback/></mc:AlternateContent>`,
  'behind another reference in a comment': `<!-- headerReference id="rId5" ${reference('rIdLost')} -->`,
  'its name in the text': paragraph('headerReference id="rIdLost"'),
  'a closing tag': "<w:sectPr><w:footerReference\n r:id = 'rIdLost' w:type='even'></w:footerReference></w:sectPr>",
})) for (const main of ['document', 'document2']) test(`a new reference without its header is found and left out: ${name}, word/${main}.xml`, () => {
  const before = build({
    '_rels/.rels': relationships(relationship('rId1', 'officeDocument', `word/${main}.xml`)),
    [`word/${main}.xml`]: document(paragraph('One', section(reference('rId5'))), lost, paragraph('Tail')),
    [`word/_rels/${main}.xml.rels`]: relationships(relationship('rId5', 'header', 'header1.xml')),
    'word/header1.xml': header('Kept'),
  });
  // What a comment or the text says is no reference.
  const none = lost.startsWith('<!--') || name === 'its name in the text';
  expect([...missingHeadersFooters(before, new Set())]).toEqual(none ? [] : ['rIdLost']);
  expect(missingHeadersFooters(before, new Set(['rIdLost'])).size).toBe(0);
  const after = withoutMissingHeadersFooters(before, new Set(['rId5', 'rIdLost']));
  if (none) return expect(after).toBe(before);
  expect(read(after)[`word/${main}.xml`]).not.toContain('rIdLost');
  expect(missingHeadersFooters(after, new Set()).size).toBe(0);
});

test('a text that repeats the name of a reference does not slow the search', () => {
  const text = 'headerReference '.repeat(100_000);
  const before = build({ 'word/document.xml': document(paragraph(text), paragraph('One', section(reference('rIdLost')))) });
  expect(missingHeadersFooters(before, new Set()).has('rIdLost')).toBe(true);
}, 5_000);

test('a removed header goes with its reference, relationship and part, and a part another one uses stays', () => {
  const rels = 'word/_rels/document.xml.rels';
  const before = build({
    'word/document.xml': document(paragraph('One', section(reference('rId1'), reference('rId2', 'first'))), section(reference('rId3'))),
    [rels]: relationships(relationship('rId1', 'header', 'header1.xml'), relationship('rId2', 'header', '/word/header2.xml'), relationship('rId3', 'header', 'header2.xml')),
    'word/header1.xml': header('Gone'),
    'word/_rels/header1.xml.rels': relationships(),
    'word/header2.xml': header('Kept'),
  });
  const { 'word/header1.xml': _part, 'word/_rels/header1.xml.rels': _rels, ...source } = read(before);
  expect(read(withoutMissingHeadersFooters(before, new Set(), new Set(['rId1', 'rId2'])))).toEqual({ ...source,
    'word/document.xml': document(paragraph('One', section()), section(reference('rId3'))),
    [rels]: relationships(relationship('rId3', 'header', 'header2.xml')),
    '[Content_Types].xml': source['[Content_Types].xml']!.replace(/<Override PartName="\/word\/header1.xml"[^>]*>/, ''),
  });
  expect(withoutMissingHeadersFooters(before, new Set(), new Set(['rIdOther']))).toBe(before);
});

test('a removed header takes its reference with a quoted end of tag along', () => {
  const quoted = '<w:headerReference xmlns:e="urn:e" e:label="a/>b" r:id="rId1" w:type="default"/>';
  const before = build({
    'word/document.xml': document(paragraph('One', section(quoted, reference('rId2', 'first'))), section()),
    'word/_rels/document.xml.rels': relationships(relationship('rId1', 'header', 'header1.xml'), relationship('rId2', 'header', 'header2.xml')),
    'word/header1.xml': header('Gone'),
    'word/header2.xml': header('Kept'),
  });
  const after = read(withoutMissingHeadersFooters(before, new Set(), new Set(['rId1'])));
  expect(after['word/document.xml']).toBe(document(paragraph('One', section(reference('rId2', 'first'))), section()));
  expect(after['word/header1.xml']).toBeUndefined();
});

test('a section names a header it lacks, in place of a lost one of its type, and every other byte stays', () => {
  const changed = '<w:sectPr><w:formProt/><w:sectPrChange w:id="1" w:author="A"><w:sectPr><w:pgSz w:w="1"/></w:sectPr></w:sectPrChange></w:sectPr>';
  const xml = (first: string, second: string, third: string) => document(paragraph('One', first), '<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>',
    paragraph('Two', second), paragraph('Three', third), section(reference('rId2')));
  const before = build({
    'word/document.xml': xml('<w:sectPr/>', changed, section(reference('rIdLost'), reference('rId1', 'first'))),
    'word/_rels/document.xml.rels': relationships(relationship('rId1', 'header', 'header1.xml'), relationship('rId2', 'header', 'header2.xml')),
    'word/header1.xml': header('One'),
    'word/header2.xml': header('Two'),
  });
  const none = { headerReferences: [], footerReferences: [] };
  const withSectionReferences = (saved: ArrayBuffer, sections: SectionReferences[]) => withoutMissingHeadersFooters(saved, new Set(), new Set(), sections);
  const names = (rId: string, type: 'default' | 'first' = 'default') => ({ ...none, headerReferences: [{ type, rId }] });
  const { 'word/document.xml': after, ...others } = read(withSectionReferences(before, [names('rId2'), names('rId1', 'first'), names('rId2')]));
  expect(after).toBe(xml(`<w:sectPr>${reference('rId2')}</w:sectPr>`, changed.replace('<w:sectPr>', `<w:sectPr>${reference('rId1', 'first')}`), section(reference('rId2'), reference('rId1', 'first'))));
  const { 'word/document.xml': _document, ...source } = read(before);
  expect(others).toEqual(source);
  expect(withSectionReferences(before, [names('rIdNoPart'), none, none])).toBe(before);
  expect(withSectionReferences(before, [names('rId2'), none])).toBe(before);
});

for (const bound of [true, false]) test(`a section names a header in the words of its file: another prefix, the strict namespaces, ${bound ? 'with' : 'without'} one for relationships`, () => {
  const strict = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
  const xml = (first: string) => `<x:document xmlns:x="http://purl.oclc.org/ooxml/wordprocessingml/main"${bound ? ` xmlns:rel="${strict}"` : ''}><x:body><x:p><x:pPr>${first}</x:pPr></x:p><x:sectPr/></x:body></x:document>`;
  const before = build({ 'word/document.xml': xml('<x:sectPr><x:pgSz x:w="1"/></x:sectPr>'),
    'word/_rels/document.xml.rels': relationships(relationship('rId1', 'footer', 'header1.xml')), 'word/header1.xml': header('One') });
  const after = withoutMissingHeadersFooters(before, new Set(), new Set(), [{ headerReferences: [], footerReferences: [{ type: 'even', rId: 'rId1' }] }]);
  expect(read(after)['word/document.xml']).toBe(xml(`<x:sectPr><x:footerReference${bound ? '' : ` xmlns:r="${strict}"`} x:type="even" ${bound ? 'rel' : 'r'}:id="rId1"/><x:pgSz x:w="1"/></x:sectPr>`));
});

test('a section lacks only a new header that it shows itself and does not name', () => {
  const headers = (...references: [type: 'default' | 'first', rId: string][]) => ({ headerReferences: references.map(([type, rId]) => ({ type, rId })) });
  const lacking = (own: ReturnType<typeof headers>[], shown: ReturnType<typeof headers>[]) => lackingReferences(own.map((authored, index) => ({ closingParagraphId: `${index}`, authored })),
    new Map(shown.map((properties, index) => [`${index}`, properties])), new Set(['new', 'other']), id => id !== 'dead')?.map(({ headerReferences }) => headerReferences.map(({ rId }) => rId));
  expect(lacking([headers(), headers()], [headers(['default', 'new']), headers(['default', 'new'])])).toEqual([['new'], []]);
  expect(lacking([headers(['default', 'dead'])], [headers(['default', 'new'])])).toEqual([['new']]);
  expect(lacking([headers(['default', 'other'])], [headers(['default', 'new'], ['first', 'new'])])).toEqual([['new']]);
  expect(lacking([headers(['default', 'opened'])], [headers(['default', 'new'])])).toBeUndefined();
  expect(lacking([headers()], [headers(['default', 'opened'])])).toBeUndefined();
});

test('a header is taken for removed only when the list lacks it, its text is gone and one section at most named it', () => {
  const headers = (...ids: string[]) => ({ headers: new Map(ids.map(id => [id, null])) });
  const names = (...ids: string[]) => ({ headerReferences: ids.map(rId => ({ type: 'default' as const, rId })) });
  const removed = (listed: Parameters<typeof removedHeadersFooters>[1], sections: ReturnType<typeof names>[], texts: string[] = []) =>
    [...removedHeadersFooters(headers('one', 'alias', 'kept'), listed, () => sections, id => id === 'alias' ? 'one' : id, story => texts.includes(story))];
  expect(removed(headers('kept'), [names('one'), names('kept')])).toEqual(['one', 'alias']);
  expect(removed(headers('kept'), [])).toEqual(['one', 'alias']);
  expect(removed(headers('kept'), [names('one'), names('alias')])).toEqual([]);
  expect(removed(headers('kept'), [names('one')], ['one'])).toEqual([]);
  expect(removed({}, [names('one')])).toEqual([]);
  expect(removed({ footers: new Map() }, [names('one')])).toEqual([]);
});

const none: SectionReferences = { headerReferences: [], footerReferences: [] };
const withHeader = (saved: ArrayBuffer, sections: (SectionReferences | null)[]) => read(withoutMissingHeadersFooters(saved, new Set(), new Set(), sections.map(entry => entry ?? none)))['word/document.xml'];
const newHeader: SectionReferences = { ...none, headerReferences: [{ type: 'default', rId: 'rIdNew' }] };
const withNew = (parts: Record<string, string>) => build({ 'word/header9.xml': header('New'),
  'word/_rels/document.xml.rels': relationships(relationship('rIdNew', 'header', 'header9.xml'), relationship('headerReference1', 'footer', 'footer1.xml'), relationship('rId1', 'header', 'header1.xml')),
  'word/header1.xml': header('One'), 'word/footer1.xml': header('Foot'), ...parts });

test('a section mark that a tracked paragraph change holds is no section of the text', () => {
  const held = `<w:pPrChange w:id="1" w:author="A"><w:pPr>${section(reference('rId1'))}</w:pPr></w:pPrChange>`;
  const file = (first: string) => withNew({ 'word/document.xml': document(`<w:p><w:pPr>${first}${held}</w:pPr><w:r><w:t>One</w:t></w:r></w:p>`, paragraph('Tail'), section()) });
  const before = file(section(reference('rId1')));
  expect(namedReferences(before)).toHaveLength(2);
  const after = read(withoutMissingHeadersFooters(before, new Set(), new Set(['rId1'])));
  expect(after['word/document.xml']).toBe(document(`<w:p><w:pPr>${section()}${held}</w:pPr><w:r><w:t>One</w:t></w:r></w:p>`, paragraph('Tail'), section()));
  expect(after['word/header1.xml']).toBe(header('One'));
  const opened = (originalBuffer: ArrayBuffer, sections: number) => ({ originalBuffer, package: { document: { content: [], sections: Array.from({ length: sections }, () => ({ properties: {}, content: [] })), finalSectionProperties: {} } } }) as never;
  expect([endsInSectionBreak(opened(file(''), 1)), endsInSectionBreak(opened(before, 2)), endsInSectionBreak(opened(before, 1))]).toEqual([false, false, true]);
});

test('a section break in content of which a reader takes one alternative is no section of the text', () => {
  const branch = (name: string) => `<mc:${name}${name === 'Choice' ? ' Requires="w14"' : ''}>${paragraph('Either', section(reference('rId9')))}</mc:${name}>`;
  const both = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">${branch('Choice')}${branch('Fallback')}</mc:AlternateContent>`;
  const file = withNew({ 'word/document.xml': document(both, paragraph('Tail'), section(reference('rId1'))) });
  expect(namedReferences(file)).toEqual([{ headerReferences: [{ type: 'default', rId: 'rId1' }], footerReferences: [] }]);
  expect(endsInSectionBreak({ originalBuffer: file, package: { document: { content: [], sections: [{ properties: {}, content: [] }], finalSectionProperties: {} } } } as never)).toBe(false);
});

test('the sections of the body say which headers they name themselves', () => {
  const inside = paragraph('No', section(reference('rId9')));
  const file = withNew({ 'word/document.xml': document(paragraph('One', section(reference('rI&#100;1'), '<w:footerReference r:id="rId2"/>', '<!-- ' + reference('rId8') + ' -->')),
    `<w:tbl><w:tr><w:tc>${inside}</w:tc></w:tr></w:tbl>`, `<w:sdt><w:sdtContent>${inside}</w:sdtContent></w:sdt>`, ...['ins', 'del'].map(kind => `<w:${kind} w:id="5" w:author="A">${inside}</w:${kind}>`),
    paragraph('Two', section()), section(reference('rId1', 'even'), reference('rId3', 'first').replace('<w:headerReference w:type', `<x:headerReference xmlns:x="${W.slice(9, W.indexOf('" '))}" x:type`), '<e:headerReference xmlns:e="urn:e" e:id="rId9"/>')) });
  expect(namedReferences(file)).toEqual([{ headerReferences: [{ type: 'default', rId: 'rId1' }], footerReferences: [{ type: 'default', rId: 'rId2' }] }, none,
    { headerReferences: [{ type: 'even', rId: 'rId1' }, { type: 'first', rId: 'rId3' }], footerReferences: [] }]);
});

test('of a kind the list says nothing about, the headers and footers whose text is there are listed', () => {
  const parts = (...ids: string[]) => new Map(ids.map(id => [id, null])), opened = { headers: parts('one', 'gone'), footers: parts('foot', 'lost') };
  const living = (listed: Parameters<typeof withLivingHeadersFooters>[0]) => Object.fromEntries(Object.entries(withLivingHeadersFooters(listed, opened, id => ['one', 'foot'].includes(id))).map(([kind, ids]) => [kind, [...ids?.keys() ?? []]]));
  expect(living({})).toEqual({ headers: ['one'], footers: ['foot'] });
  expect(living({ headers: parts('gone', 'new') })).toEqual({ headers: ['gone', 'new'], footers: ['foot'] });
  expect(withLivingHeadersFooters({}, {}, () => true)).toEqual({ headers: undefined, footers: undefined });
});

test('the settings of the opened sections are only read for a header the list lacks', () => {
  const kept = { headers: new Map([['one', null]]) };
  expect(removedHeadersFooters(kept, kept, () => { throw new Error('read'); }, id => id, () => false).size).toBe(0);
});

test('a new header takes the place of a header, not of a footer whose id sounds like one', () => {
  const footer = '<w:footerReference w:type="default" r:id="headerReference1"/>';
  expect(withHeader(withNew({ 'word/document.xml': document(paragraph('One', section(footer, reference('rId1'))), section()) }), [newHeader]))
    .toBe(document(paragraph('One', section(reference('rIdNew'), footer)), section()));
});

test('comments, instructions and character data are no paragraphs, sections or references', () => {
  const fake = [`<!-- <w:p/> -->`, `<!-- ${paragraph('No', section(reference('rId1')))} -->`, `<?x <w:p><w:pPr><w:sectPr/></w:pPr></w:p> ?>`, `<w:p><w:r><w:t><![CDATA[<w:p><w:pPr><w:sectPr/>]]></w:t></w:r></w:p>`];
  const xml = (first: string) => document(`<w:p><w:pPr>${fake[0]}${first}</w:pPr></w:p>`, paragraph('Two', section(reference('rId1'))), ...fake.slice(1), section());
  expect(withHeader(withNew({ 'word/document.xml': xml(section()) }), [newHeader, null])).toBe(xml(section(reference('rIdNew'))));
  expect(read(withoutMissingHeadersFooters(withNew({ 'word/document.xml': xml(section()) }), new Set(), new Set(['rId1'])))['word/document.xml'])
    .toBe(xml(section()).replace(paragraph('Two', section(reference('rId1'))), paragraph('Two', section())));
});

test('only the paragraphs of the body close sections, and what a tracked change held stays', () => {
  const change = `<w:sectPrChange w:id="1" w:author="A"><w:sectPr>${reference('rId1')}</w:sectPr></w:sectPrChange>`;
  const inside = paragraph('No', section(reference('rId1')));
  const xml = (first: string) => document(`<w:p><w:pPr><w:sectPr>${first}<!-- </w:sectPr> --><w:sectPrExtra></w:sectPrExtra>${reference('rId1')}${change}</w:sectPr><w:pPrChange w:id="2" w:author="A"><w:pPr><w:sectPr/></w:pPr></w:pPrChange></w:pPr></w:p>`,
    `<w:tbl><w:tr><w:tc>${inside}</w:tc></w:tr></w:tbl>`, `<w:p><w:r><w:pict><w:txbxContent>${inside}</w:txbxContent></w:pict></w:r></w:p>`, section());
  expect(withHeader(withNew({ 'word/document.xml': xml('') }), [newHeader])).toBe(xml(reference('rIdNew')).replace(`</w:sectPrExtra>${reference('rId1')}`, '</w:sectPrExtra>'));
});

test('a file with the strict namespaces and a comment in front of its document gets a strict reference', () => {
  const strict = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
  const xml = (first: string) => `<?xml version="1.0"?><!-- <meta> --><x:document xmlns:x="http://purl.oclc.org/ooxml/wordprocessingml/main"><x:body><x:p><x:pPr><x:sectPr>${first}</x:sectPr></x:pPr></x:p><x:sectPr/></x:body></x:document>`;
  expect(withHeader(withNew({ 'word/document.xml': xml('') }), [newHeader])).toBe(xml(`<x:headerReference xmlns:r="${strict}" x:type="default" r:id="rIdNew"/>`));
});

test('a removed header is found when its reference writes the id with a character code', () => {
  const before = withNew({ 'word/document.xml': document(paragraph('One', section(reference('rI&#100;1'), reference('rI&#x64;New', 'first'))), section()) });
  const after = read(withoutMissingHeadersFooters(before, new Set(), new Set(['rId1'])));
  expect(after['word/document.xml']).toBe(document(paragraph('One', section(reference('rI&#x64;New', 'first'))), section()));
  expect(after['word/header1.xml']).toBeUndefined();
});

test('a reference declares its own prefix where the usual one means something else further down', () => {
  const inner = `<w:sectPr xmlns:r="urn:other" r:note="1"><w:pgSz w:w="1"/></w:sectPr>`;
  expect(withHeader(withNew({ 'word/document.xml': document(paragraph('One', inner), section()) }), [newHeader]))
    .toBe(document(paragraph('One', inner.replace('<w:pgSz', `<w:headerReference xmlns:r="${R}" w:type="default" r:id="rIdNew"/><w:pgSz`)), section()));
});

test('a removed header that the glossary or another part uses as well keeps its part', () => {
  const glossary = { 'word/glossary/document.xml': document(section(reference('rId7'))), 'word/glossary/_rels/document.xml.rels': relationships(relationship('rId7', 'header', '../header1.xml')) };
  const before = withNew({ 'word/document.xml': document(paragraph('One', section(reference('rId1'))), section()), ...glossary });
  const after = read(withoutMissingHeadersFooters(before, new Set(), new Set(['rId1'])));
  expect(after['word/document.xml']).toBe(document(paragraph('One', section()), section()));
  expect(after['word/_rels/document.xml.rels']).not.toContain('"rId1"');
  expect(after['word/header1.xml']).toBe(header('One'));
  expect(after['[Content_Types].xml']).toContain('/word/header1.xml');
  expect(after['word/glossary/_rels/document.xml.rels']).toBe(glossary['word/glossary/_rels/document.xml.rels']);
});

test('an element of another namespace that holds something is no reference', () => {
  const other = '<e:headerReference xmlns:e="urn:e" id="rId1"><e:headerReference id="rId1">X</e:headerReference></e:headerReference>';
  const before = withNew({ 'word/document.xml': document(paragraph('One', section(reference('rId1'))), other, section()) });
  expect(read(withoutMissingHeadersFooters(before, new Set(), new Set(['rId1'])))['word/document.xml']).toBe(document(paragraph('One', section()), other, section()));
});

const control = (...content: string[]) => `<w:sdt><w:sdtContent>${content.join('')}</w:sdtContent></w:sdt>`;

for (const [place, other] of [
  ['a section in a content control', control(paragraph('Two', section(reference('rId1'))))],
  ['what a section was before a tracked change', paragraph('Two', `<w:sectPr><w:sectPrChange w:id="1" w:author="A"><w:sectPr>${reference('rId1')}</w:sectPr></w:sectPrChange></w:sectPr>`)],
  ['a reference with another id in front', paragraph('Two', section(reference('rId1').replace(' r:id', ' xml:id="x" r:id')))],
] as const) test(`a removed header keeps its part while ${place} names it`, () => {
  const before = withNew({ 'word/document.xml': document(paragraph('One', section(reference('rId1'))), other, section()) }), source = read(before);
  expect(read(withoutMissingHeadersFooters(before, new Set(), new Set(['rId1'])))).toEqual({ ...source, 'word/document.xml': document(paragraph('One', section()), other, section()) });
});

test('a removed header goes when comments stand inside its elements', () => {
  const comment = (xml: string, element: string) => xml.replace(new RegExp(`(<${element}\\b[^>]*rId1"|<${element}\\b[^>]*header1[^>]*[^/])/>`), `$1><!-- note --></${element}>`);
  const files = read(withNew({ 'word/document.xml': document(paragraph('One', section(comment(reference('rId1'), 'w:headerReference'))), section()) }));
  const before = build({ ...files, '[Content_Types].xml': comment(files['[Content_Types].xml']!, 'Override') });
  expect(read(before)['[Content_Types].xml']).toContain('<!-- note -->');
  const after = read(withoutMissingHeadersFooters(before, new Set(), new Set(['rId1'])));
  expect(after['word/document.xml']).toBe(document(paragraph('One', section()), section()));
  expect(after['word/header1.xml']).toBeUndefined();
  expect(after['[Content_Types].xml'] + after['word/_rels/document.xml.rels']!).not.toContain('header1');
});

test('a new header finds its section next to one in a content control and leaves what is not of Word', () => {
  const other = '<e:headerReference xmlns:e="urn:e" e:type="default">Keep</e:headerReference>', inside = control(paragraph('Two', section(reference('rId1'))));
  const xml = (first: string) => document(paragraph('One', `<w:sectPr>${first}${other}</w:sectPr>`), inside, section());
  expect(withHeader(withNew({ 'word/document.xml': xml('') }), [newHeader])).toBe(xml(reference('rIdNew')));
});

test('a document that calls Word by the usual prefix of relationships gets a reference with another one', () => {
  const xml = (first: string) => `<r:document xmlns:r="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:rel="${R}"><r:body><r:p xmlns:rel="urn:other"/><r:p><r:pPr><r:sectPr>${first}</r:sectPr></r:pPr></r:p><r:sectPr/></r:body></r:document>`;
  expect(withHeader(withNew({ 'word/document.xml': xml('') }), [newHeader])).toBe(xml(`<r:headerReference xmlns:rel="${R}" r:type="default" rel:id="rIdNew"/>`));
});

test('a document whose tags do not pair stays as it is', () => {
  const before = withNew({ 'word/document.xml': document(paragraph('One', `<w:sectPr>${reference('rId1')}<w:headerReference r:id="rId1"></w:sectPr>`), section()) });
  expect(withoutMissingHeadersFooters(before, new Set(), new Set(['rId1']))).toBe(before);
});
