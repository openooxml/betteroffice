import { expect, test } from 'bun:test';
import { attemptSelectiveSave, createDocx, parseDocx } from '.';
import type { Document } from '../types/document';
import { createEmptyDocx } from './rezip/createEmpty';
import { rezipPartsToArrayBuffer, toBytes } from './rezip/parts';
import { unzipContainer } from './wasm';

const ID = '10000001';
const MAIN = 'word/document.xml';
const NAMES = 'http://schemas.openxmlformats.org';
const MATH = `xmlns:m="${NAMES}/officeDocument/2006/math"`;
const DRAWING = `xmlns:wp="${NAMES}/drawingml/2006/wordprocessingDrawing"`;
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

const parse = (source: ArrayBuffer) => parseDocx(source, { preloadFonts: false });
const mainPart = (docx: ArrayBuffer) => new TextDecoder().decode(unzipContainer(new Uint8Array(docx))[MAIN]);
const save = (document: Document, source: ArrayBuffer) => attemptSelectiveSave(document, source, {
  changedParaIds: new Set([ID]),
  structuralChange: false,
  hasUntrackedChanges: false,
});

function firstParagraph(document: Document) {
  const paragraph = document.package.document.content[0];
  if (paragraph?.type !== 'paragraph') throw new Error('Missing paragraph');
  return paragraph;
}

/** An empty document whose main part and relationships `change` edits. */
async function editedPackage(change: (main: string) => string, relationship = ''): Promise<ArrayBuffer> {
  const parts = new Map(Object.entries(unzipContainer(new Uint8Array(await createEmptyDocx()))));
  const edit = (path: string, next: (xml: string) => string) =>
    parts.set(path, toBytes(next(new TextDecoder().decode(parts.get(path)))));
  edit(MAIN, change);
  edit('word/_rels/document.xml.rels', (xml) => xml.replace('</Relationships>', `${relationship}</Relationships>`));
  if (relationship) {
    edit('[Content_Types].xml', (xml) => xml.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>'));
    parts.set('word/media/image1.png', new Uint8Array(Buffer.from(PNG, 'base64')));
  }
  return rezipPartsToArrayBuffer(parts);
}

test('an equation in a document that does not declare equations is left to the whole save', async () => {
  const created = await parse(await createEmptyDocx());
  Object.assign(firstParagraph(created), {
    paraId: ID,
    content: [{ type: 'run', content: [{ type: 'text', text: 'Before' }] }],
  });
  const plain = await createDocx(created);
  expect(mainPart(plain)).not.toContain('xmlns:m=');
  const declared = new Map(Object.entries(unzipContainer(new Uint8Array(plain))));
  declared.set(MAIN, toBytes(mainPart(plain).replace('<w:document ', `<w:document ${MATH} `)));
  const edit = async (source: ArrayBuffer) => {
    const document = await parse(source);
    firstParagraph(document).content.push(
      { type: 'mathEquation', display: 'inline', ommlXml: '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>' }
    );
    return save(document, source);
  };
  expect(await edit(plain)).toBeNull();
  const saved = await edit(rezipPartsToArrayBuffer(declared));
  expect(mainPart(saved!)).toContain('<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>');
});

test.each(['id="5"', 'id=""'])('a word beside a picture that declares its own names is left to the whole save (%s)', async (id) => {
  const picture = (own: string) => `<w:p w14:paraId="${ID}"><w:r><w:t>Before</w:t></w:r><w:r><w:drawing>` +
    `<wp:inline${own}><wp:extent cx="9525" cy="9525"/><wp:docPr ${id} name="Dot"/>` +
    `<a:graphic xmlns:a="${NAMES}/drawingml/2006/main"><a:graphicData uri="${NAMES}/drawingml/2006/picture">` +
    `<pic:pic xmlns:pic="${NAMES}/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="0" name="Dot"/><pic:cNvPicPr/></pic:nvPicPr>` +
    '<pic:blipFill><a:blip r:embed="rIdDot"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    '<pic:spPr><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
  const edit = async (root: string, own: string) => {
    const source = await editedPackage(
      (xml) => xml
        .replace('<w:document ', `<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"${root} `)
        .replace(/<w:p>[\s\S]*?<\/w:p>/, picture(own)),
      `<Relationship Id="rIdDot" Type="${NAMES}/officeDocument/2006/relationships/image" Target="media/image1.png"/>`
    );
    const document = await parse(source);
    const run = firstParagraph(document).content[0];
    if (run?.type !== 'run') throw new Error('Missing run');
    run.content = [{ type: 'text', text: 'After' }];
    return save(document, source);
  };
  expect(await edit('', ` ${DRAWING}`)).toBeNull();
  const saved = await edit(` ${DRAWING}`, '');
  expect(mainPart(saved!)).toContain('After');
  expect(mainPart(saved!)).toContain('<wp:inline');
});

test('a changed word in a Strict document is saved selectively', async () => {
  const strict = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
  const source = await editedPackage((xml) => xml
    .replace(`${NAMES}/wordprocessingml/2006/main`, strict)
    .replace('<w:document ', '<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ')
    .replace(/<w:p>[\s\S]*?<\/w:p>/, `<w:p w14:paraId="${ID}"><w:r><w:t>Before</w:t></w:r></w:p>`));
  const document = await parse(source);
  const run = firstParagraph(document).content[0];
  if (run?.type !== 'run') throw new Error('Missing run');
  run.content = [{ type: 'text', text: 'After' }];
  expect(mainPart((await save(document, source))!)).toBe(mainPart(source).replace('Before', 'After'));
});
