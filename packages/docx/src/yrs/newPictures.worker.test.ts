import { afterEach, beforeAll, expect, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { posix, resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { EditSession } from '../wasm/engineEdit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { closeCommandEngines, openCommandEngine, TIMEOUT } from './residentCommandTestSupport';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';

let start: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await openCommandEngine();
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(process.cwd(), 'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm'))));
  start = await residentWorkerFactory({ transferBuffers: true });
}, 30_000);
afterEach(closeCommandEngines);

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
/** With the names of drawings, as Word writes them: only into such a text can a save put a picture without writing all of it anew. */
const NAMES = `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${REL}"`;
const WITHOUT_DRAWINGS = NAMES.slice(NAMES.indexOf('xmlns:w='));
/** A small picture that ends in `last`, which tells it from the others. */
const picture = (last: number) => Buffer.concat([Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64'), Uint8Array.of(last)]);
const DRAWING = '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="381000" cy="190500"/><wp:docPr id="1" name="Logo"/>' +
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="Logo"/><pic:cNvPicPr/></pic:nvPicPr>' +
  '<pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="381000" cy="190500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const paragraph = (id: number, text: string, more = '') => `<w:p w14:paraId="0000000${id}"><w:r><w:t>${text}</w:t></w:r>${more}</w:p>`;

/** Text and a header in `header`; `logo` are the relationships of a header that shows a picture, `with` adds a table, a note or a comment no text names. */
function documentBytes({ header = 'header1.xml', logo, with: more, names = NAMES }: { header?: string; logo?: string; with?: 'Cell' | 'Note' | 'Comment' | 'Passage'; names?: string } = {}): Uint8Array {
  const comment = more === 'Comment', note = more === 'Note';
  const part = posix.join('word', header), type = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${type}.document.main+xml"/><Override PartName="/${part}" ContentType="${type}.header+xml"/>${note ? `<Override PartName="/word/footnotes.xml" ContentType="${type}.footnotes+xml"/>` : ''}${comment ? `<Override PartName="/word/comments.xml" ContentType="${type}.comments+xml"/>` : ''}</Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="r1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rIdH" Type="${REL}/header" Target="${header}"/>${note ? `<Relationship Id="rIdN" Type="${REL}/footnotes" Target="footnotes.xml"/>` : ''}${comment ? `<Relationship Id="rIdC" Type="${REL}/comments" Target="comments.xml"/>` : ''}</Relationships>`)],
    [part, toBytes(`<w:hdr ${NAMES}>${paragraph(1, 'Header', logo === undefined ? '' : DRAWING)}</w:hdr>`)],
    ...logo === undefined ? [] : [[posix.join(posix.dirname(part), '_rels', `${posix.basename(part)}.rels`), toBytes(logo)], ['word/media/logo.png', new Uint8Array(picture(9))]] as const,
    ...comment ? [['word/comments.xml', toBytes(`<w:comments ${NAMES}><w:comment w:id="0" w:author="Reader" w:date="2026-01-01T00:00:00Z">${paragraph(6, 'Remark')}</w:comment></w:comments>`)]] as const : [],
    ...note ? [['word/footnotes.xml', toBytes(`<w:footnotes ${NAMES}><w:footnote w:type="separator" w:id="-1"><w:p w14:paraId="00000007"><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p w14:paraId="00000008"><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1">${paragraph(2, 'Note')}</w:footnote></w:footnotes>`)]] as const : [],
    ['word/document.xml', toBytes(`<w:document ${names}><w:body>${paragraph(3, 'Text', note ? '<w:r><w:footnoteReference w:id="1"/></w:r>' : more === 'Passage' ? '<w:permStart w:id="1" w:edGrp="everyone"/><w:r><w:t>open</w:t></w:r><w:permEnd w:id="1"/>' : '')}${more === 'Cell' ? `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc>${paragraph(4, 'Cell')}</w:tc></w:tr></w:tbl>` : ''}${paragraph(5, 'Tail')}<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`)],
  ])));
}

async function openPage(bytes = documentBytes()) {
  const worker = start(9301), client = new DocxSourceWorkerClient(worker);
  await client.openSource({ bytes, collaboration: { clientId: 9301 } });
  const engine = worker.sessions[0]!;
  /** The paragraph that begins with `text`, without the pictures put into it. */
  const at = (text: string) => {
    for (const story of engine.geometryReader.storyIds()) for (const found of engine.paragraphs(story)) if (found.text.replaceAll('\uFFFC', '').startsWith(text)) return { story, paraId: found.paraId, offset: 0 };
    throw new Error(`No paragraph ${text}`);
  };
  return {
    client, engine, at,
    insert(text: string, last: number) {
      engine.addUndoBoundary();
      engine.insertImage(at(text), { src: `data:image/png;base64,${picture(last).toString('base64')}`, alt: 'picture', width: 40, height: 20 });
    },
    margins(marginLeft: number) {
      engine.addUndoBoundary();
      engine.setSectionMargins('final', { marginLeft });
    },
    pageWidth(pageWidth: number) {
      engine.addUndoBoundary();
      const document = engine.propertyDocument(), body = document.package.document;
      engine.setPropertyDocument({ ...document, package: { ...document.package, document: { ...body, finalSectionProperties: { ...body.finalSectionProperties, pageWidth } } } });
    },
    /** The last byte of each picture the text, the header and the notes of the saved file show, in order, and how many the file holds. */
    async save(header = 'word/header1.xml') {
      const files = unzipContainer(new Uint8Array((await client.save({ comments: engine.partDocument().package.document.comments ?? [] })).bytes));
      const read = (path: string) => new TextDecoder().decode(files[path] ?? new Uint8Array());
      const shown = (path: string) => {
        const folder = posix.dirname(path), tags = read(posix.join(folder, '_rels', `${posix.basename(path)}.rels`)).match(/<(?:\w+:)?Relationship\b[^>]*>/g) ?? [];
        return Array.from(read(path).matchAll(/r:embed="([^"]*)"/g), ([, id]) => {
          const named = tags.filter(tag => new RegExp(`\\bId\\s*=\\s*["']${id}["']`).test(tag));
          return named.length === 1 ? files[posix.join(folder, /\bTarget\s*=\s*["']([^"']*)/.exec(named[0]!)![1]!)]?.at(-1) : `${named.length} named ${id}`;
        });
      };
      return { text: shown('word/document.xml'), header: shown(header), note: shown('word/footnotes.xml'), held: Object.keys(files).filter(path => path.startsWith('word/media/')).length };
    },
  };
}

for (const place of ['Text', 'Cell', 'Header', 'Note'] as const) for (const change of ['margins', 'pageWidth'] as const) for (const saved of [false, true])
  test(`every save after new ${change === 'margins' ? 'margins' : 'page width'} holds the pictures put into ${{ Text: 'the text', Cell: 'a table cell', Header: 'a header', Note: 'a note' }[place]} ${saved ? 'after' : 'before'} the first one`, async () => {
    const page = await openPage(documentBytes(place === 'Cell' || place === 'Note' ? { with: place } : {}));
    const part = place === 'Header' ? 'header' : place === 'Note' ? 'note' : 'text';
    try {
      if (saved) {
        page[change](2000);
        expect(await page.save()).toMatchObject({ [part]: [], held: 0 });
      }
      page.insert(place, 1);
      if (!saved) page[change](2000);
      for (let count = 0; count < 3; count += 1) expect(await page.save()).toMatchObject({ [part]: [1] });
      page.insert(place, 2);
      page[change](2500);
      for (let count = 0; count < 2; count += 1) expect(await page.save()).toMatchObject({ [part]: [2, 1] });
      for (let undone = 0; undone < 2; undone += 1) expect(page.engine.undo()).toBe(true);
      for (let count = 0; count < 2; count += 1) expect(await page.save()).toMatchObject({ [part]: [1] });
    } finally { page.client.destroy(); }
  }, TIMEOUT);

for (const margins of [false, true])
  test(`a picture put into a header stays when a letter beside a passage${margins ? ' and then the margins are' : ' is'} taken back after a save`, async () => {
    const page = await openPage(documentBytes({ with: 'Passage' }));
    try {
      page.insert('Header', 1);
      page.margins(2000);
      page.engine.addUndoBoundary();
      page.engine.insertText(page.at('Text'), 'x');
      for (let count = 0; count < 2; count += 1) expect(await page.save()).toMatchObject({ header: [1] });
      for (let undone = 0; undone < (margins ? 2 : 1); undone += 1) expect(page.engine.undo()).toBe(true);
      for (let count = 0; count < 3; count += 1) expect(await page.save()).toMatchObject({ header: [1] });
    } finally { page.client.destroy(); }
  }, TIMEOUT);

test('every save holds a new picture whose id the save gives to a part it adds for comments', async () => {
  const page = await openPage(documentBytes({ with: 'Comment' }));
  try {
    page.insert('Text', 1);
    page.margins(2000);
    for (let count = 0; count < 3; count += 1) expect(await page.save()).toMatchObject({ text: [1], held: 1 });
  } finally { page.client.destroy(); }
}, TIMEOUT);

test('a picture is in the file once when its text cannot be patched and is written anew', async () => {
  const page = await openPage(documentBytes({ names: WITHOUT_DRAWINGS }));
  try {
    page.insert('Text', 1);
    page.margins(2000);
    for (let count = 0; count < 3; count += 1) expect(await page.save()).toMatchObject({ text: [1], held: 1 });
  } finally { page.client.destroy(); }
}, TIMEOUT);

test('a picture is in the file once after new margins are undone', async () => {
  const page = await openPage();
  try {
    page.insert('Header', 1);
    page.margins(2000);
    expect(await page.save()).toMatchObject({ header: [1], held: 1 });
    expect(page.engine.undo()).toBe(true);
    for (let count = 0; count < 2; count += 1) expect(await page.save()).toMatchObject({ header: [1], held: 1 });
  } finally { page.client.destroy(); }
}, TIMEOUT);

test('after a save that failed once its file was written, the next one shows the picture and not a deleted one', async () => {
  const page = await openPage();
  try {
    page.margins(2000);
    page.insert('Header', 1);
    expect(await page.save()).toMatchObject({ header: [1] });
    for (let undone = 0; undone < 2; undone += 1) expect(page.engine.undo()).toBe(true);
    page.insert('Header', 2);
    expect(await page.save()).toMatchObject({ header: [2] });
    page.margins(2500);
    const failing = spyOn(EditSession.prototype, 'written_paragraph_ids').mockImplementation(() => { throw new Error('Injected failure'); });
    await expect(page.save()).rejects.toThrow('Injected failure');
    failing.mockRestore();
    expect(page.engine.undo()).toBe(true);
    for (let count = 0; count < 2; count += 1) expect(await page.save()).toMatchObject({ header: [2] });
  } finally { page.client.destroy(); }
}, TIMEOUT);

const relationships = (id: string, target: string, prefix = '') => `<${prefix}Relationships xmlns${prefix && ':p'}="${PACKAGE}/relationships"><${prefix}Relationship ${id} Type="${REL}/image" Target="${target}"/></${prefix}Relationships>`;
for (const [name, source] of [
  ['named with double quotes', { logo: relationships('Id="rId1"', 'media/logo.png') }],
  ['named with single quotes', { logo: relationships("Id='rId1'", 'media/logo.png') }],
  ['named with spaces', { logo: relationships('Id = "rId1"', 'media/logo.png') }],
  ['named with a prefix', { logo: relationships('Id="rId1"', 'media/logo.png', 'p:') }],
  ['of a header in a folder', { header: 'parts/header1.xml', logo: relationships('Id="rId1"', '../media/logo.png') }],
] as const) test(`the picture of the opened file, ${name}, stays beside a new one`, async () => {
  const page = await openPage(documentBytes(source)), header = 'header' in source ? `word/${source.header}` : undefined;
  try {
    page.margins(2000);
    expect(await page.save(header)).toMatchObject({ header: [9], held: 1 });
    page.insert('Text', 1);
    for (let count = 0; count < 3; count += 1) expect(await page.save(header)).toMatchObject({ text: [1], header: [9], held: 2 });
  } finally { page.client.destroy(); }
}, TIMEOUT);
