import { beforeAll, expect, test } from 'bun:test';
import type { Document, Image } from '../types/document';
import { rezipPartsToArrayBuffer, toBytes } from './rezip/parts';
import { writeDocumentWithRust } from './rustSaveFacade';
import { attemptSelectiveSave } from './selectiveSave';
import { preloadOpcWasm, unzipContainer } from './wasm';

beforeAll(async () => { await preloadOpcWasm(); });

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const source = rezipPartsToArrayBuffer(new Map(Object.entries({
  '[Content_Types].xml': `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  '_rels/.rels': `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
  'word/document.xml': '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>',
}).map(([path, xml]) => [path, toBytes(xml)])));

const image = (src: string): Image => ({ type: 'image', rId: '', src, size: { width: 9525, height: 9525 }, wrap: { type: 'inline' } }) as Image;
const bytesOf = ({ src }: Image) => Uint8Array.from(atob(src!.split(',')[1]!), (letter) => letter.charCodeAt(0));
const run = (picture: Image) => ({ type: 'run', content: [{ type: 'drawing', image: picture }] });
const paragraph = (content: unknown[]) => ({ type: 'paragraph', content });
const info = { id: 7, author: 'A', date: '2026-01-01T00:00:00Z' };
const change = (content: unknown[]) => ({ type: 'insertion', info, content });
const link = (children: unknown[], more = {}) => ({ type: 'hyperlink', anchor: 'top', children, ...more });
const inlineControl = (content: unknown[]) => ({ type: 'inlineSdt', properties: { sdtType: 'richText', id: 3 }, content });
const control = (content: unknown[]) => ({ type: 'blockSdt', properties: { sdtType: 'richText', id: 4 }, content });
const table = (content: unknown[]) => ({ type: 'table', rows: [{ type: 'tableRow', cells: [{ type: 'tableCell', content }] }] });
const simpleField = (content: unknown[]) => ({ type: 'simpleField', instruction: ' QUOTE x ', fieldType: 'QUOTE', content });
const field = (fieldCode: unknown[], fieldResult: unknown[], more = {}) => ({ type: 'complexField', instruction: ' QUOTE x ', fieldType: 'QUOTE', fieldCode, fieldResult, ...more });

const INLINE: Record<string, (runs: unknown[]) => unknown[]> = {
  'the paragraph': (runs) => runs,
  'a link': (runs) => [link(runs)],
  'a simple field of a link': (runs) => [link([], { structuredChildren: [simpleField(runs)] })],
  'a change in a link': (runs) => [link([], { structuredChildren: [inlineControl([change(runs)])] })],
  'an inline control': (runs) => [inlineControl(runs)],
  'a link in an inline control': (runs) => [inlineControl([link(runs)])],
  'a change': (runs) => [change(runs)],
  'a change in an inline control': (runs) => [inlineControl([change(runs)])],
  'an inline control in a change': (runs) => [change([inlineControl(runs)])],
  'a link in a change': (runs) => [change([link(runs)])],
  'a simple field': (runs) => [simpleField(runs)],
  'the code of a field': (runs) => [field(runs, [])],
  'the result of a field': (runs) => [field([], runs)],
  'the structured result of a field': (runs) => [field([], [], { structuredResult: { inline: [link(runs)] } })],
};
const BLOCK: Record<string, (inline: unknown[]) => unknown[]> = {
  'the text': (inline) => [paragraph(inline)],
  'a cell': (inline) => [table([paragraph(inline)])],
  'a control': (inline) => [control([paragraph(inline)])],
  'a control in a cell in a control': (inline) => [control([table([control([paragraph(inline)])])])],
};
for (const [block, blocks] of Object.entries(BLOCK)) for (const [inline, nodes] of Object.entries(INLINE)) test(`each new picture in ${inline} in ${block} gets the id of its own file`, async () => {
  const pictures = ['AQID', 'BAUG', 'BwgJ', 'CgsM'].map((data) => image(`data:image/png;base64,${data}`));
  const unread = [image('data:image/png;base64,A'), image('https://example.com/a.png')];
  const [first, second, third, last] = pictures as [Image, Image, Image, Image];
  const document = { originalBuffer: source, package: { document: { content: [
    ...blocks(nodes([first, unread[0]!, second, unread[1]!, third].map(run))), paragraph([run(last)]),
  ] } } } as unknown as Document;
  expect(await attemptSelectiveSave(document, source, { changedParaIds: new Set<string>(), structuralChange: false, hasUntrackedChanges: false } as never)).toBeNull();
  const { buffer, warnings } = await writeDocumentWithRust(document, source);
  const files = unzipContainer(new Uint8Array(buffer)), read = (path: string) => new TextDecoder().decode(files[path]!);
  const file = (id?: string) => files[`word/${/Target="([^"]*)"/.exec(read('word/_rels/document.xml.rels').match(/<Relationship\b[^>]*>/g)!.find((tag) => tag.includes(`Id="${id}"`)) ?? '')?.[1]}`];
  expect(pictures.map(({ rId }) => file(rId))).toEqual(pictures.map(bytesOf));
  expect(unread.map(({ rId }) => rId)).toEqual(['', '']);
  expect(Array.from(read('word/document.xml').matchAll(/<a:blip\b[^>]*r:embed="([^"]*)"/g), ([, id]) => file(id))).toEqual(pictures.map(bytesOf));
  expect(warnings.filter((warning) => warning.startsWith('DOCX_NEW_PICTURES'))).toEqual([]);
  expect(warnings.filter((warning) => warning.startsWith('DOCX_STRUCTURE_DROPPED'))).toEqual(['DOCX_STRUCTURE_DROPPED [{"part":"word/document.xml","dropped":["w:drawing"],"paragraphs":[]}]']);
});

test('a picture in a control that a link does not write leaves the next picture its id, and a second save adds no file', async () => {
  const [unwritten, next] = [image('data:image/png;base64,AQID'), image('data:image/png;base64,BAUG')] as const;
  const document = { originalBuffer: source, package: { document: { content: [paragraph([link([inlineControl([run(unwritten)])]), run(next)])] } } } as unknown as Document;
  const first = await writeDocumentWithRust(document, source), media = (buffer: ArrayBuffer) => Object.entries(unzipContainer(new Uint8Array(buffer))).filter(([path]) => path.startsWith('word/media/'));
  expect(media(first.buffer)).toEqual([['word/media/image1.png', bytesOf(next)]]);
  expect([unwritten.rId, next.rId]).toEqual(['', 'rId1']);
  expect(media((await writeDocumentWithRust(document, first.buffer)).buffer)).toEqual(media(first.buffer));
});
