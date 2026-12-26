import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { missingHeadersFooters, withoutMissingHeadersFooters } from './headerFooterSave';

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
  'a closing tag': "<w:sectPr><w:footerReference\n r:id = 'rIdLost' w:type='even'></w:footerReference></w:sectPr>",
})) for (const main of ['document', 'document2']) test(`a new reference without its header is found and left out: ${name}, word/${main}.xml`, () => {
  const before = build({
    '_rels/.rels': relationships(relationship('rId1', 'officeDocument', `word/${main}.xml`)),
    [`word/${main}.xml`]: document(paragraph('One', section(reference('rId5'))), lost, paragraph('Tail')),
    [`word/_rels/${main}.xml.rels`]: relationships(relationship('rId5', 'header', 'header1.xml')),
    'word/header1.xml': header('Kept'),
  });
  expect([...missingHeadersFooters(before, new Set())]).toEqual(['rIdLost']);
  expect(missingHeadersFooters(before, new Set(['rIdLost'])).size).toBe(0);
  const after = withoutMissingHeadersFooters(before, new Set(['rId5', 'rIdLost']));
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
