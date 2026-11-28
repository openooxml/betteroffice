import { afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const OFFICE_DOC = 'application/vnd.openxmlformats-officedocument';
const STAMP = 'w:author="Alice Editor" w:date="2026-06-01T09:30:00Z"';
const MOVED = 'The indemnity clause relocated by tracked move.';

const MOVE_FROM = `<w:p><w:moveFromRangeStart w:id="61" ${STAMP} w:name="move1"/><w:moveFrom w:id="62" ${STAMP}><w:r><w:t>${MOVED}</w:t></w:r></w:moveFrom><w:moveFromRangeEnd w:id="61"/></w:p>`;
const BETWEEN = '<w:p><w:r><w:t>Paragraph between the move ends.</w:t></w:r></w:p>';
const MOVE_TO = `<w:p><w:moveToRangeStart w:id="63" ${STAMP} w:name="move1"/><w:moveTo w:id="64" ${STAMP}><w:r><w:t>${MOVED}</w:t></w:r></w:moveTo><w:moveToRangeEnd w:id="63"/></w:p>`;
const EDITED = '<w:p><w:r><w:t>The annual fee covers support.</w:t></w:r></w:p>';
const SECTION = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>';

function docx(body: string): Uint8Array {
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${OFFICE_DOC}.wordprocessingml.document.main+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}${SECTION}</w:body></w:document>`)],
  ])));
}

const documentPart = (bytes: Uint8Array) => new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
const count = (xml: string, pattern: RegExp) => xml.match(pattern)?.length ?? 0;

const sessions: YrsSession[] = [];
let clientId = 28940;

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);
afterEach(() => { sessions.splice(0).forEach(session => session.destroy()); });

async function replacedAndSaved(bytes: Uint8Array, text: string, replacement: string): Promise<string> {
  const session = await createYrsSession({ clientId: (clientId += 1) });
  sessions.push(session);
  session.openDocx(bytes, true);
  const found = session.findText({ text, within: { kind: 'story', story: 'body' }, view: 'accepted' });
  expect(found.matches).toHaveLength(1);
  session.applyEdits({
    expectVersion: found.version,
    steps: [{ op: 'replaceText', target: { kind: 'range', ...found.matches[0]!.range }, text: replacement }],
  });
  return documentPart((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
}

const REWRITES: Array<[string, string]> = [
  ['when the paragraphs around it are spliced from source', ''],
  ['when the body is rewritten for an XML comment', '<!-- note -->'],
  ['when the body is rewritten for unpreserved leading space', '<w:p><w:r><w:t> Unpreserved.</w:t></w:r></w:p>'],
];

describe('a tracked move', () => {
  for (const [name, extra] of REWRITES) {
    it(`keeps its move markup and range markers after an edit in another paragraph ${name}`, async () => {
      const xml = await replacedAndSaved(
        docx(`${EDITED}${extra}${MOVE_FROM}${BETWEEN}${MOVE_TO}`),
        'The annual fee covers support.',
        'The annual fee covers support and hosting.',
      );
      expect(xml).toContain('The annual fee covers support and hosting.');
      expect(xml).toContain(MOVE_FROM);
      expect(xml).toContain(BETWEEN);
      expect(xml).toContain(MOVE_TO);
      expect(count(xml, /<w:(ins|del)\b/g)).toBe(0);
    });
  }
});
