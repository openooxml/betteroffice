import { beforeAll, expect, it } from 'bun:test';
import { partText, rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../docx/wasm';
import type { Document } from '../types/document';
import { withoutUnreferencedNotes } from './noteSave';
import { preloadSeedParityWasm } from './projectionParity.support';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const relationships = (...entries: [type: string, target: string][]) => toBytes(
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${
    entries.map(([type, target], index) => `<Relationship Id="rId${index + 1}" Type="${TYPE}/${type}" Target="${target}"/>`).join('')}</Relationships>`);
const reference = '<w:r><w:footnoteReference w:id="1"/></w:r>';
const documentXml = (content: string) => toBytes(`<w:document ${W}><w:body><w:p>${content}</w:p></w:body></w:document>`);

beforeAll(preloadSeedParityWasm);

it.each([
  ['word/document.xml', 'footnotes.xml', 'word/footnotes.xml'],
  ['word/sub/document.xml', 'footnotes.xml', 'word/sub/footnotes.xml'],
  ['word/sub/document.xml', '/word/notes.xml', 'word/notes.xml'],
])('drops a note whose reference was deleted from %s with its notes in %s', (main, target, notes) => {
  const pack = (content: string) => rezipPartsToArrayBuffer(new Map([
    ['_rels/.rels', relationships(['officeDocument', main])],
    [main.replace(/([^/]*)$/, '_rels/$1.rels'), relationships(['footnotes', target])],
    [main, documentXml(content)],
    ['word/glossary/document.xml', documentXml(reference)],
    [notes, toBytes(`<w:footnotes ${W}><w:footnote w:id="1"><w:p><w:r><w:t>Secret</w:t></w:r></w:p></w:footnote></w:footnotes>`)],
  ]));
  const model = { package: { document: { content: [] }, footnotes: [{ type: 'footnote', id: 1, content: [] }] } } as unknown as Document;
  const text = (bytes: ArrayBuffer) => partText(unzipContainer(new Uint8Array(bytes))[notes]);
  expect(text(withoutUnreferencedNotes(pack(''), model, pack(reference), new Set()))).not.toContain('Secret');
  expect(text(withoutUnreferencedNotes(pack(''), model, pack(''), new Set()))).toContain('Secret');
  expect(text(withoutUnreferencedNotes(pack(reference), model, pack(reference), new Set()))).toContain('Secret');
});
