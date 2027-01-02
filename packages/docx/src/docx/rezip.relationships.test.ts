import { beforeAll, expect, test } from 'bun:test';
import { addRelationship } from './rezip';
import { rezipPartsToArrayBuffer, toBytes } from './rezip/parts';
import { preloadOpcWasm, unzipContainer } from './wasm';

beforeAll(async () => { await preloadOpcWasm(); });

test('a relationship that is added gets a number that the document does not name', async () => {
  const parts = new Map([
    ['word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="t" Target="a.xml"/></Relationships>'],
    ['word/document.xml', '<w:document><a:blip r:embed="rId2"/></w:document>'],
  ].map(([path, xml]) => [path!, toBytes(xml!)] as const));
  const { buffer, rId } = await addRelationship(rezipPartsToArrayBuffer(parts), { type: 't', target: 'b.xml' });
  expect(rId).toBe('rId3');
  expect(new TextDecoder().decode(unzipContainer(new Uint8Array(buffer))['word/_rels/document.xml.rels'])).toContain('Id="rId3" Type="t" Target="b.xml"');
});
