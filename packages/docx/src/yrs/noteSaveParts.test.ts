import { beforeAll, expect, it } from 'bun:test';
import { readModelSaveDirectory } from '../docx/modelSave';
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
  expect(text(withoutUnreferencedNotes(pack(''), model, { ...model, originalBuffer: pack(reference) }, new Set()))).not.toContain('Secret');
  expect(text(withoutUnreferencedNotes(pack(''), model, { ...model, originalBuffer: pack('') }, new Set()))).toContain('Secret');
  expect(text(withoutUnreferencedNotes(pack(reference), model, { ...model, originalBuffer: pack(reference) }, new Set()))).toContain('Secret');
  // Text that reads like a reference is none.
  const told = pack('<w:r><w:t>footnoteReference id="1"</w:t></w:r>');
  expect(text(withoutUnreferencedNotes(pack(''), model, { ...model, originalBuffer: told }, new Set()))).toContain('Secret');
  // Without its file, a document keeps every note it came with.
  expect(text(withoutUnreferencedNotes(pack(''), model, model, new Set()))).toContain('Secret');
});

it('drops a note without unpacking or packing the other parts', () => {
  const picture = Uint8Array.from({ length: 5000 }, (_, index) => (index * 7919) % 251);
  const pack = (content: string, note = '') => {
    const bytes = rezipPartsToArrayBuffer(new Map([
      ['_rels/.rels', relationships(['officeDocument', 'word/document.xml'])],
      ['word/_rels/document.xml.rels', relationships(['footnotes', 'footnotes.xml'], ['image', 'media/image1.png'])],
      ['word/document.xml', documentXml(content)],
      ['word/footnotes.xml', toBytes(`<w:footnotes ${W}><w:footnote w:id="1"><w:p><w:r><w:t>Secret</w:t></w:r></w:p></w:footnote>${note}</w:footnotes>`)],
      ['word/media/image1.png', picture],
      ['word/styles.xml', toBytes(`<w:styles ${W}/>`)],
    ]));
    // A picture that no longer fits its checksum cannot be unpacked.
    const { localOffset } = readModelSaveDirectory(bytes)!.get('word/media/image1.png')!;
    new Uint8Array(bytes)[localOffset + 30 + 'word/media/image1.png'.length + 40]! ^= 0xff;
    expect(() => unzipContainer(new Uint8Array(bytes))).toThrow();
    return bytes;
  };
  const packed = (bytes: ArrayBuffer, name: string) => {
    const member = readModelSaveDirectory(bytes)!.get(name)!;
    return new Uint8Array(bytes, member.localOffset, 30 + name.length + member.compressedSize);
  };
  const long = `<w:footnote w:id="2"><w:p><w:r><w:t>${'Kept '.repeat(400)}</w:t></w:r></w:p></w:footnote>`;
  const second = '<w:r><w:footnoteReference w:id="2"/></w:r>';
  const model = { package: { document: { content: [{ type: 'paragraph', content: [{ type: 'run', content: [{ type: 'footnoteRef', id: 2 }] }] }] },
    footnotes: [1, 2].map((id) => ({ type: 'footnote', id, content: [] })) } } as unknown as Document;
  const saved = pack(second, long);
  const cleaned = withoutUnreferencedNotes(saved, model, { ...model, originalBuffer: pack(reference + second, long) }, new Set());
  expect([...readModelSaveDirectory(cleaned)!.keys()]).toEqual([...readModelSaveDirectory(saved)!.keys()]);
  for (const name of readModelSaveDirectory(saved)!.keys()) if (name !== 'word/footnotes.xml') expect(packed(cleaned, name)).toEqual(packed(saved, name));
  const { localOffset } = readModelSaveDirectory(cleaned)!.get('word/media/image1.png')!;
  new Uint8Array(cleaned)[localOffset + 30 + 'word/media/image1.png'.length + 40]! ^= 0xff;
  const parts = unzipContainer(new Uint8Array(cleaned));
  expect(parts['word/media/image1.png']).toEqual(picture);
  expect(partText(parts['word/footnotes.xml'])).toContain('Kept');
  expect(partText(parts['word/footnotes.xml'])).not.toContain('Secret');
  // A note that the opened file did not refer to either stays, and nothing is written.
  expect(withoutUnreferencedNotes(saved, model, { ...model, originalBuffer: pack(second, long) }, new Set())).toBe(saved);
});
