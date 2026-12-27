import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx } from './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);

const STYLES = `<w:styles xmlns:w="${W}">` +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/></w:style>' +
  '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/>' +
  '<w:rPr><w:color w:val="0563C1" w:themeColor="hyperlink"/><w:u w:val="single"/></w:rPr></w:style>' +
  '</w:styles>';
const PLAIN = '<w:p><w:r><w:t>Visit Example</w:t></w:r></w:p>';
const STYLE_REF = '<w:rStyle w:val="Hyperlink"/>';
const UNDERLINE_OFF = '<w:u w:val="none"/>';
const UNDERLINED_STYLE = '<w:style w:type="character" w:styleId="Underlined"><w:name w:val="Underlined"/>' +
  '<w:rPr><w:u w:val="single"/></w:rPr></w:style>';
const UNDERLINED_TABLE_STYLE = '<w:style w:type="table" w:styleId="UnderlinedTable"><w:name w:val="Underlined Table"/>' +
  '<w:rPr><w:u w:val="single"/></w:rPr></w:style>';

function wordLink(underline = ''): string {
  return '<w:p><w:r><w:t xml:space="preserve">Visit </w:t></w:r><w:hyperlink w:anchor="target">' +
    `<w:r><w:rPr>${STYLE_REF}${underline}</w:rPr><w:t>Example</w:t></w:r></w:hyperlink></w:p>`;
}

function makeDocx(body: string, styles = STYLES) {
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>')],
    ['_rels/.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdStyles" Type="${R}/styles" Target="styles.xml"/></Relationships>`)],
    ['word/styles.xml', toBytes(styles)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}<w:sectPr/></w:body></w:document>`)],
  ])));
}

type Session = Awaited<ReturnType<typeof createYrsSession>>;

function exampleRange(session: Session, offset = 6, story = 'body') {
  const paraId = session.paragraphs(story)[0]!.paraId;
  return { story, start: { paraId, offset }, end: { paraId, offset: offset + 7 } };
}

function addLink(session: Session) {
  const range = exampleRange(session);
  session.setHyperlink(range, { href: '#target' });
  return range;
}

function rewriteBeforeLink(session: Session, story = 'body') {
  const range = exampleRange(session, 6, story);
  session.insertText({ story: range.story, ...range.start }, '!');
  return exampleRange(session, range.start.offset + 1, story);
}

async function savedParts(session: Session) {
  return unzipContainer((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
}

function linkRunXml(document: string): string | undefined {
  return document.match(/<w:hyperlink\b[^>]*>(<w:r>[\s\S]*?<\/w:r>)<\/w:hyperlink>/)?.[1];
}

test('a new link whose Hyperlink style sets bold saves only the style reference', async () => {
  const session = await createYrsSession();
  try {
    session.openDocx(makeDocx(PLAIN, STYLES.replace('<w:rPr>', '<w:rPr><w:b/>')), true);
    addLink(session);
    const xml = new TextDecoder().decode((await savedParts(session))['word/document.xml']);
    expect(linkRunXml(xml)).toBe(`<w:r><w:rPr>${STYLE_REF}</w:rPr><w:t>Example</w:t></w:r>`);
  } finally {
    session.destroy();
  }
}, 30_000);

test('a new link in a document without a Hyperlink style refers to the Word style saving adds', async () => {
  const session = await createYrsSession();
  try {
    const styles = STYLES.replace(/<w:style w:type="character" w:styleId="Hyperlink">[\s\S]*?<\/w:style>/, '');
    expect(styles).not.toContain('Hyperlink');
    session.openDocx(makeDocx(PLAIN, styles), true);
    addLink(session);
    const parts = await savedParts(session);
    const decoder = new TextDecoder();
    expect(linkRunXml(decoder.decode(parts['word/document.xml']))).toBe(`<w:r><w:rPr>${STYLE_REF}</w:rPr><w:t>Example</w:t></w:r>`);
    expect(decoder.decode(parts['word/styles.xml'])).toBe(styles.replace('</w:styles>',
      '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/>' +
      '<w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1" w:themeColor="hyperlink"/><w:u w:val="single"/></w:rPr>' +
      '</w:style></w:styles>'));
  } finally {
    session.destroy();
  }
}, 30_000);

test('a new styled hyperlink saves an explicit underline off', async () => {
  const session = await createYrsSession();
  try {
    session.openDocx(makeDocx(PLAIN), true);
    session.toggleMark(addLink(session), { type: 'underline' });
    const parts = await savedParts(session);
    const decoder = new TextDecoder();
    expect(linkRunXml(decoder.decode(parts['word/document.xml'])))
      .toBe('<w:r><w:rPr><w:rStyle w:val="Hyperlink"/><w:u w:val="none"/></w:rPr><w:t>Example</w:t></w:r>');
    expect(decoder.decode(parts['word/styles.xml'])).toBe(STYLES);
  } finally {
    session.destroy();
  }
}, 30_000);

test('a rewritten Word hyperlink saves an explicit underline off after toggling it', async () => {
  const session = await createYrsSession();
  try {
    session.openDocx(makeDocx(wordLink()), true);
    session.toggleMark(rewriteBeforeLink(session), { type: 'underline' });
    const xml = new TextDecoder().decode((await savedParts(session))['word/document.xml']);
    expect(xml).toContain('Visit !');
    expect(linkRunXml(xml))
      .toBe('<w:r><w:rPr><w:rStyle w:val="Hyperlink"/><w:u w:val="none"/></w:rPr><w:t>Example</w:t></w:r>');
  } finally {
    session.destroy();
  }
}, 30_000);

test.each([
  ['inherited underline', '', '<w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>Example</w:t></w:r>'],
  ['direct single underline', '<w:u w:val="single"/>', '<w:r><w:rPr><w:rStyle w:val="Hyperlink"/><w:u w:val="single"/></w:rPr><w:t>Example</w:t></w:r>'],
])('rewriting a Word hyperlink paragraph preserves its %s XML', async (_name, underline, expected) => {
  const session = await createYrsSession();
  try {
    session.openDocx(makeDocx(wordLink(underline)), true);
    rewriteBeforeLink(session);
    const xml = new TextDecoder().decode((await savedParts(session))['word/document.xml']);
    expect(xml).toContain('Visit !');
    expect(linkRunXml(xml)).toBe(expected);
  } finally {
    session.destroy();
  }
}, 30_000);

test('a Word link whose author removed its underline keeps it when its paragraph is rewritten', async () => {
  const session = await createYrsSession();
  try {
    session.openDocx(makeDocx(wordLink(UNDERLINE_OFF)), true);
    rewriteBeforeLink(session);
    const xml = new TextDecoder().decode((await savedParts(session))['word/document.xml']);
    expect(xml).toContain('Visit !');
    expect(linkRunXml(xml)).toBe(`<w:r><w:rPr>${STYLE_REF}${UNDERLINE_OFF}</w:rPr><w:t>Example</w:t></w:r>`);
  } finally {
    session.destroy();
  }
}, 30_000);

test.each([
  ['inherited underline', '', '<w:r><w:rPr><w:rStyle w:val="Underlined"/></w:rPr><w:t>Example</w:t></w:r>'],
  ['direct underline off', UNDERLINE_OFF, '<w:r><w:rPr><w:rStyle w:val="Underlined"/><w:u w:val="none"/></w:rPr><w:t>Example</w:t></w:r>'],
])('rewriting a paragraph with the Underlined character style preserves its %s XML', async (_name, underline, expected) => {
  const session = await createYrsSession();
  try {
    const paragraph = '<w:p><w:r><w:t xml:space="preserve">Visit </w:t></w:r>' +
      `<w:r><w:rPr><w:rStyle w:val="Underlined"/>${underline}</w:rPr><w:t>Example</w:t></w:r></w:p>`;
    const styles = STYLES.replace('</w:styles>', `${UNDERLINED_STYLE}</w:styles>`);
    session.openDocx(makeDocx(paragraph, styles), true);
    rewriteBeforeLink(session);
    const xml = new TextDecoder().decode((await savedParts(session))['word/document.xml']);
    expect(xml).toContain('Visit !');
    expect(xml).toContain(expected);
  } finally {
    session.destroy();
  }
}, 30_000);

test('rewriting a Word hyperlink in an underlined table style preserves its run XML', async () => {
  const session = await createYrsSession();
  try {
    const table = '<w:tbl><w:tblPr><w:tblStyle w:val="UnderlinedTable"/></w:tblPr>' +
      `<w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc>${wordLink()}</w:tc></w:tr></w:tbl>`;
    const styles = STYLES.replace('</w:styles>', `${UNDERLINED_TABLE_STYLE}</w:styles>`);
    session.openDocx(makeDocx(table, styles), true);
    rewriteBeforeLink(session, 'body:t0:r0c0');
    const xml = new TextDecoder().decode((await savedParts(session))['word/document.xml']);
    expect(xml).toContain('Visit !');
    expect(linkRunXml(xml))
      .toBe('<w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>Example</w:t></w:r>');
  } finally {
    session.destroy();
  }
}, 30_000);

test('saving Word hyperlinks without edits returns identical package bytes', async () => {
  const session = await createYrsSession();
  try {
    const source = makeDocx(wordLink() + wordLink(UNDERLINE_OFF));
    session.openDocx(source, true);
    expect((await saveYrsDocx(session, { updateModifiedDate: false })).bytes).toEqual(source);
  } finally {
    session.destroy();
  }
}, 30_000);

test('Enter at the end of a new link carries its run styling into the next paragraph', async () => {
  const session = await createYrsSession();
  try {
    session.openDocx(makeDocx(PLAIN), true);
    const range = addLink(session);
    session.splitParagraph({ story: 'body', ...range.end });
    const paraId = session.paragraphs('body')[1]!.paraId;
    session.insertText({ story: 'body', paraId, offset: 0 }, 'Typed');

    const typed = session.storySegments('body').find(segment => segment.kind === 'text' && segment.text === 'Typed');
    expect(typed?.attributes).toEqual({
      runStyle: { styleId: 'Hyperlink' },
      textColor: { rgb: '0563C1', themeColor: 'hyperlink' },
      underline: { style: 'single' },
    });
    const xml = new TextDecoder().decode((await savedParts(session))['word/document.xml']);
    const lastParagraph = xml.match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g)?.at(-1);
    expect(lastParagraph).toContain('<w:r><w:rPr><w:rStyle w:val="Hyperlink"/><w:color w:val="0563C1" w:themeColor="hyperlink"/><w:u w:val="single"/></w:rPr><w:t>Typed</w:t></w:r>');
    expect(lastParagraph).not.toContain('<w:hyperlink');
  } finally {
    session.destroy();
  }
}, 30_000);
