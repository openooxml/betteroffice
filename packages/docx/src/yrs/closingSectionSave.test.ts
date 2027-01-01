import { beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx } from './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const OFFICE_DOC = 'application/vnd.openxmlformats-officedocument';
const SECTION = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>';

const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
function docx(blocks: string, section: string): Uint8Array {
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${OFFICE_DOC}.wordprocessingml.document.main+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>${blocks}${section}</w:body></w:document>`)],
  ])));
}

const body = (bytes: Uint8Array) => {
  const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  return xml.slice(xml.indexOf('<w:body>') + 8, xml.indexOf('</w:body>'));
};
const section = (bytes: Uint8Array) => body(bytes).match(/<w:sectPr[^>]*\/>$|<w:sectPr[^>]*>(?:(?!<w:sectPr).)*<\/w:sectPr>$/s)?.[0];

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);

describe('the closing section of a body that is written whole', () => {
  for (const [name, properties] of [
    ['empty', '<w:sectPr/>'],
    ['with elements the model does not hold', `<w:sectPr>${SECTION.slice(10, -11)}<w:formProt w:val="0"/></w:sectPr>`],
    ['that the model holds', SECTION],
  ] as const) it(`is kept ${name}`, async () => {
    // The document does not know what an element of another namespace holds: a body with one is not written line by line.
    const unknown = '<x:block xmlns:x="urn:example:unknown"><x:item/></x:block>';
    const last = `<w:p w14:paraId="1A2B3C01">${text('Seed ')}</w:p>`;
    const session = await createYrsSession({ clientId: 7 });
    try {
      session.openDocx(docx(`<w:p w14:paraId="1A2B3C02"><w:proofErr w:type="spellStart"/>${text('Other')}</w:p>${unknown}${last}`, properties), true);
      const { paraId } = session.paragraphs('body')[1]!;
      session.insertText({ story: 'body', paraId, offset: 0 }, 'Z');
      const { bytes, structureDropped } = await saveYrsDocx(session, { updateModifiedDate: false });
      expect(body(bytes)).toContain('ZSeed ');
      expect(body(bytes), 'the body was written whole').not.toContain('w:proofErr');
      expect(section(bytes)).toBe(properties);
      expect(body(bytes).match(/<w:sectPr/g)).toHaveLength(1);
      expect(JSON.stringify(structureDropped ?? [])).not.toMatch(/w:(sectPr|formProt)/);
    } finally {
      session.destroy();
    }
  });
});
