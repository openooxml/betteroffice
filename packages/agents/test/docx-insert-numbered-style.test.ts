import { afterEach, expect, test } from 'bun:test';
import { applyListToggle, yrsToDocument } from '@betteroffice/docx/yrs';
import JSZip from 'jszip';
import { openDocx, type DocumentToolError, type DocxAgentDocument } from '../src';
import { insertParagraphsWithAnchorFormat } from '../src/docx-edits';
import { editFixture } from './fixture';

const NUMBERING = '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>' +
  '<w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' +
  '<w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
  '<w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' +
  '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num></w:numbering>';

const LIST_STYLES =
  '<w:style w:type="paragraph" w:styleId="ListBullet"><w:name w:val="List Bullet"/><w:basedOn w:val="Normal"/>' +
  '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="ListNumber"><w:name w:val="List Number"/><w:basedOn w:val="Normal"/>' +
  '<w:pPr><w:numPr><w:numId w:val="2"/></w:numPr></w:pPr></w:style>';

async function listFixture(numbering: string | null = NUMBERING, listStyles = LIST_STYLES) {
  const zip = await JSZip.loadAsync(await editFixture());
  if (numbering) {
    const types = await zip.file('[Content_Types].xml')!.async('string');
    zip.file('[Content_Types].xml', types.replace('</Types>',
      '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>'));
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
    zip.file('word/_rels/document.xml.rels', rels.replace('</Relationships>',
      '<Relationship Id="numbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>'));
    zip.file('word/numbering.xml', numbering);
  }
  const styles = (await zip.file('word/styles.xml')!.async('string'))
    .replace(/<w:rFonts[^>]*\/>/, '')
    .replace('</w:styles>', `${listStyles}</w:styles>`);
  zip.file('word/styles.xml', styles);
  return { bytes: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), styles };
}

const opened: DocxAgentDocument[] = [];
async function open(bytes: Uint8Array) {
  const doc = await openDocx(bytes);
  opened.push(doc);
  return doc;
}
afterEach(() => { opened.splice(0).forEach(doc => doc.close()); });

const item = (doc: DocxAgentDocument, text: string) =>
  doc.list({ limit: 100 }).items.find(entry => entry.text === text)!;
const byText = (xml: string, text: string) =>
  (xml.match(/<w:p\b[\s\S]*?<\/w:p>/g) ?? []).find(block => block.includes(`>${text}<`))!;
const pilcrow = (doc: DocxAgentDocument, text: string) =>
  doc.session.paragraphs('body').find(entry => entry.text === text)!.properties;

test('insert_paragraphs with numbered styles adds bullet and numbered list items numbered by their style', async () => {
  const source = await listFixture();
  const doc = await open(source.bytes);
  await doc.edit({
    version: doc.list().version,
    edits: [{
      op: 'insert_paragraphs',
      after: item(doc, 'Revenue grew strongly in the third quarter.').ref,
      paragraphs: [
        { text: 'First bullet', style: 'ListBullet' },
        { text: 'Second bullet', style: 'List Bullet' },
        { text: 'First step', style: 'ListNumber' },
        { text: 'Second step', style: 'ListNumber' },
      ],
    }],
  });
  for (const text of ['First bullet', 'Second bullet', 'First step', 'Second step']) {
    expect(item(doc, text).list).toEqual({ level: 0 });
  }
  expect(pilcrow(doc, 'First bullet')).toMatchObject({ numPr: { numId: 1 }, listIsBullet: true });
  expect(pilcrow(doc, 'Second step')).toMatchObject({ numPr: { numId: 2 }, listNumFmt: 'decimal' });

  const bytes = await doc.export();
  const saved = await JSZip.loadAsync(bytes);
  const xml = await saved.file('word/document.xml')!.async('string');
  for (const [text, style] of [['First bullet', 'ListBullet'], ['Second step', 'ListNumber']]) {
    const paragraph = byText(xml, text);
    expect(paragraph).toContain(`<w:pStyle w:val="${style}"/>`);
    expect(paragraph).not.toContain('<w:numPr>');
    expect(paragraph).not.toContain('<w:ind');
  }
  expect(await saved.file('word/styles.xml')!.async('string')).toBe(source.styles);
  const numbering = await saved.file('word/numbering.xml')!.async('string');
  expect(numbering).toBe(NUMBERING);
  expect(numbering).toContain('<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>');
  expect(numbering).toContain('<w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>');

  const reopened = await open(bytes);
  for (const text of ['First bullet', 'Second bullet', 'First step', 'Second step']) {
    expect(item(reopened, text).list).toEqual({ level: 0 });
    expect(pilcrow(reopened, text)).toEqual(pilcrow(doc, text));
  }
  expect(reopened.read(item(reopened, 'First bullet').ref).style).toBe('ListBullet');
  expect(pilcrow(reopened, 'Second bullet')).toMatchObject({ numPr: { numId: 1 }, listIsBullet: true });
  expect(pilcrow(reopened, 'Second step')).toMatchObject({ numPr: { numId: 2 }, listNumFmt: 'decimal' });
  expect(item(reopened, 'Obsolete remark.').list).toBeUndefined();
}, 30_000);

function collidingNumberingFixture() {
  return listFixture(
    NUMBERING.replace('<w:num w:numId="1"><w:abstractNumId w:val="1"/>', '<w:num w:numId="1"><w:abstractNumId w:val="2"/>'),
    LIST_STYLES.replace('<w:numPr><w:numId w:val="1"/>', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/>'),
  );
}

test('TS save keeps bullets after toggling an inserted decimal list with the same numId and ilvl', async () => {
  const doc = await open((await collidingNumberingFixture()).bytes);
  const text = 'Inserted list item';
  await doc.edit({ version: doc.list().version, edits: [{
    op: 'insert_paragraphs', after: item(doc, 'Obsolete remark.').ref, paragraphs: [{ text, style: 'ListBullet' }],
  }] });
  const { paraId } = doc.session.paragraphs('body').find(paragraph => paragraph.text === text)!;
  const point = { paraId, offset: 0 };
  expect(pilcrow(doc, text)).toMatchObject({ numPr: { numId: 1, ilvl: 0 }, listNumFmt: 'decimal' });
  applyListToggle(doc.session, { story: 'body', start: point, end: point }, 'bullet');
  expect(pilcrow(doc, text)).toMatchObject({ numPr: { numId: 1, ilvl: 0 }, listDef: { numId: 1 }, listIsBullet: true });

  const reopened = await open(await doc.export());
  expect(pilcrow(reopened, text)).toMatchObject({ listIsBullet: true, listNumFmt: 'bullet' });
}, 30_000);

test('a style language edit and numbered insert in the same batch preserve the main refusal', async () => {
  const styles = proofingListStyles();
  const doc = await open((await listFixture(NUMBERING, styles)).bytes);
  const text = 'Inserted proofing item';
  const version = doc.list().version;
  await expect(doc.edit({ version, edits: [
    { op: 'set_language', style: 'ListBullet', lang: 'de-DE' },
    { op: 'insert_paragraphs', after: item(doc, 'Obsolete remark.').ref, paragraphs: [{ text, style: 'ListBullet' }] },
  ] })).rejects.toMatchObject({ ...numberedRefusal('ListBullet'), details: { failedIndex: 1 } });
  expect(doc.list().version).toBe(version);
}, 30_000);

const PROOFING_RUN_PROPERTIES = '<w:rPr><w:lang w:val="en-US"/></w:rPr>';

function proofingListStyles() {
  return LIST_STYLES.replace('</w:pPr></w:style>', `</w:pPr>${PROOFING_RUN_PROPERTIES}</w:style>`);
}

async function expectProofingLanguagePinned(doc: DocxAgentDocument, text: string) {
  const live = pilcrow(doc, text).defaultTextFormatting;
  const bytes = await doc.export();
  const zip = await JSZip.loadAsync(bytes);
  expect(await zip.file('word/styles.xml')!.async('string')).toContain('<w:lang w:val="de-DE"/>');
  const reopened = await open(bytes);
  const reseeded = pilcrow(reopened, text).defaultTextFormatting;
  expect(reseeded).toMatchObject({ language: { latin: 'de-DE' } });
  expect(live).toMatchObject({ language: { latin: 'en-US' } });
}

test('existing numbered-style proofing language pinned', async () => {
  const zip = await JSZip.loadAsync((await listFixture(NUMBERING, proofingListStyles())).bytes);
  const text = 'Existing proofing item';
  const xml = await zip.file('word/document.xml')!.async('string');
  const paragraph = `<w:p><w:pPr><w:pStyle w:val="ListBullet"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
  zip.file('word/document.xml', xml.replace('<w:body>', `<w:body>${paragraph}`));
  const doc = await open(await zip.generateAsync({ type: 'uint8array' }));
  await doc.edit({ version: doc.list().version, edits: [{ op: 'set_language', style: 'ListBullet', lang: 'de-DE' }] });
  await expectProofingLanguagePinned(doc, text);
}, 30_000);

test('inserted plain-style proofing language pinned', async () => {
  const style = 'PlainProofing';
  const styles = `${proofingListStyles()}<w:style w:type="paragraph" w:styleId="${style}"><w:basedOn w:val="Normal"/>${PROOFING_RUN_PROPERTIES}</w:style>`;
  const doc = await open((await listFixture(NUMBERING, styles)).bytes);
  const text = 'Inserted plain proofing item';
  await doc.edit({ version: doc.list().version, edits: [{
    op: 'insert_paragraphs', after: item(doc, 'Obsolete remark.').ref, paragraphs: [{ text, style }],
  }] });
  await doc.edit({ version: doc.list().version, edits: [{ op: 'set_language', style, lang: 'de-DE' }] });
  await expectProofingLanguagePinned(doc, text);
}, 30_000);

const numberedRefusal = (style: string) => ({
  code: 'UNSUPPORTED',
  message: `style "${style}" defines list numbering, which v1 batches do not apply; retaining numbering definitions for batches is a follow-up No batch edits were applied.`,
});

test('numbered insert before a centered anchor refuses the style', async () => {
  const zip = await JSZip.loadAsync((await listFixture()).bytes);
  const xml = await zip.file('word/document.xml')!.async('string');
  const anchor = byText(xml, 'Obsolete remark.');
  zip.file('word/document.xml', xml.replace(anchor, anchor.replace('<w:p>', '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>')));
  const doc = await open(await zip.generateAsync({ type: 'uint8array' }));
  const version = doc.list().version;
  await expect(doc.edit({ version, edits: [{
    op: 'insert_paragraphs', before: item(doc, 'Obsolete remark.').ref, paragraphs: [{ text: 'Entry', style: 'ListBullet' }],
  }] })).rejects.toMatchObject(numberedRefusal('ListBullet'));
  expect(doc.list().version).toBe(version);
}, 30_000);

test('multiple numbered insert edits refuse the first style', async () => {
  const doc = await open((await listFixture()).bytes);
  const version = doc.list().version;
  const after = item(doc, 'Obsolete remark.').ref;
  await expect(doc.edit({ version, edits: [
    { op: 'insert_paragraphs', after, paragraphs: [{ text: 'First', style: 'ListBullet' }] },
    { op: 'insert_paragraphs', after, paragraphs: [{ text: 'Second', style: 'ListNumber' }] },
  ] })).rejects.toMatchObject({ ...numberedRefusal('ListBullet'), details: { failedIndex: 0 } });
  expect(doc.list().version).toBe(version);
}, 30_000);

test('a numbered insert with an implicit plain paragraph keeps the main refusal', async () => {
  const doc = await open((await listFixture()).bytes);
  const version = doc.list().version;
  await expect(doc.edit({ version, edits: [{
    op: 'insert_paragraphs', after: item(doc, 'Obsolete remark.').ref,
    paragraphs: [{ text: 'Numbered', style: 'ListBullet' }, { text: 'Plain' }],
  }] })).rejects.toMatchObject(numberedRefusal('ListBullet'));
  expect(doc.list().version).toBe(version);
}, 30_000);

test('anchor-format refusal names the first numbered style', async () => {
  const doc = await open((await listFixture()).bytes);
  const version = doc.list().version;
  const after = item(doc, 'Obsolete remark.').ref;
  await expect(doc.edit({ version, edits: [{
    op: 'insert_paragraphs', after, runFormat: 'anchor', paragraphs: [
      { text: 'First', style: 'ListBullet' },
      { text: 'café', style: 'ListNumber' },
    ],
  }] })).rejects.toMatchObject(numberedRefusal('ListBullet'));
  expect(doc.list().version).toBe(version);
}, 30_000);

test('TS save preserves existing style and direct numbering bytes', async () => {
  const zip = await JSZip.loadAsync((await listFixture()).bytes);
  const xml = await zip.file('word/document.xml')!.async('string');
  const inherited = '<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="ListNumber"/></w:pPr><w:r><w:t>Inherited</w:t></w:r></w:p>';
  const direct = '<w:p w14:paraId="00000002"><w:pPr><w:pStyle w:val="ListNumber"/><w:numPr><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>Direct</w:t></w:r></w:p>';
  zip.file('word/document.xml', xml
    .replace('<w:document ', '<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ')
    .replace('<w:body>', `<w:body>${inherited}${direct}`));
  const bytes = await zip.generateAsync({ type: 'uint8array' });
  for (const style of [undefined, 'ListNumber']) {
    const doc = await open(bytes);
    await doc.edit({ version: doc.list().version, edits: [{
      op: 'insert_paragraphs', after: item(doc, 'Obsolete remark.').ref, paragraphs: [{ text: 'Inserted', style }],
    }] });

    const saved = await JSZip.loadAsync(await doc.export());
    const savedXml = await saved.file('word/document.xml')!.async('string');
    expect(byText(savedXml, 'Inherited')).toBe(inherited);
    expect(byText(savedXml, 'Direct')).toBe(direct);
    expect(byText(savedXml, 'Inserted')).toBeDefined();
  }
}, 30_000);

test('numbered anchor-format insert validates the full operation before refusing the style', async () => {
  const doc = await open((await listFixture()).bytes);
  const { paraId } = doc.session.paragraphs('body').find(paragraph => paragraph.text === 'Obsolete remark.')!;
  const paragraphs = [{ text: 'Numbered', styleId: 'ListNumber' }, ...Array.from({ length: 1024 }, () => ({ text: 'Plain' }))];
  const version = doc.session.version();
  let error: unknown;
  try {
    insertParagraphsWithAnchorFormat(doc.session, { story: 'body', paraId }, paragraphs);
  } catch (caught) {
    error = caught;
  }
  expect(error).toMatchObject({ code: 'LIMIT_EXCEEDED', message: 'a batch inserts at most 1024 paragraphs' });
  expect(doc.session.version()).toBe(version);
}, 30_000);

async function styleNumberedAnchor() {
  const source = await collidingNumberingFixture();
  const zip = await JSZip.loadAsync(source.bytes);
  const xml = await zip.file('word/document.xml')!.async('string');
  const anchor = byText(xml, 'Obsolete remark.');
  zip.file('word/document.xml', xml.replace(anchor, anchor.replace('<w:p>', '<w:p><w:pPr><w:pStyle w:val="ListBullet"/></w:pPr>')));
  return open(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

test('TS save keeps a created list that reuses the style numbering marker', async () => {
  const doc = await styleNumberedAnchor();
  const text = 'Obsolete remark.';
  const { paraId } = doc.session.paragraphs('body').find(paragraph => paragraph.text === text)!;
  const point = { paraId, offset: 0 };
  expect(pilcrow(doc, text)).toMatchObject({ numPr: { numId: 1, ilvl: 0 }, listNumFmt: 'decimal' });
  applyListToggle(doc.session, { story: 'body', start: point, end: point }, 'bullet');
  expect(pilcrow(doc, text)).toMatchObject({ numPr: { numId: 1, ilvl: 0 }, listDef: { numId: 1 }, listIsBullet: true });

  const bytes = await doc.export();
  const zip = await JSZip.loadAsync(bytes);
  const paragraph = byText(await zip.file('word/document.xml')!.async('string'), text);
  const numId = paragraph.match(/<w:numId w:val="(\d+)"\/>/)?.[1];
  expect(Number(numId)).toBeGreaterThan(2);
  expect(await zip.file('word/numbering.xml')!.async('string')).toContain(`<w:num w:numId="${numId}">`);
  const reopened = await open(bytes);
  expect(pilcrow(reopened, text)).toMatchObject({ numPr: { numId: Number(numId), ilvl: 0 }, listIsBullet: true });
});

test('TS save preserves direct numbering with an extra key', async () => {
  const doc = await styleNumberedAnchor();
  const text = 'Obsolete remark.';
  const { paraId } = doc.session.paragraphs('body').find(paragraph => paragraph.text === text)!;
  const numPr = { numId: 1, ilvl: 0 };
  const direct = { ...numPr, revisionTag: 'direct' };
  doc.session.setParagraphAttr(paraId, 'numPrFromStyle', numPr);
  doc.session.setParagraphAttr(paraId, 'numPr', direct);
  const projected = yrsToDocument(doc.session, doc.session.materializeDocx()!);
  expect(projected.package.document.content).toContainEqual(expect.objectContaining({
    type: 'paragraph',
    formatting: expect.objectContaining({ numPr: direct }),
  }));
  const zip = await JSZip.loadAsync(await doc.export());
  const paragraph = byText(await zip.file('word/document.xml')!.async('string'), text);
  expect(paragraph).toContain('<w:numId w:val="1"/>');
});

test('insert_paragraphs refuses a numbered style whose numbering the document does not define', async () => {
  const source = await listFixture(null);
  const doc = await open(source.bytes);
  const version = doc.list().version;
  let error: DocumentToolError | undefined;
  try {
    await doc.edit({
      version,
      edits: [{ op: 'insert_paragraphs', after: item(doc, 'Obsolete remark.').ref, paragraphs: [{ text: 'Orphan bullet', style: 'ListBullet' }] }],
    });
  } catch (caught) {
    error = caught as DocumentToolError;
  }
  expect(error?.code).toBe('UNSUPPORTED');
  expect(error?.message).toBe('style "ListBullet" defines list numbering, which v1 batches do not apply; retaining numbering definitions for batches is a follow-up No batch edits were applied.');
  expect(doc.list().version).toBe(version);
  expect(item(doc, 'Orphan bullet')).toBeUndefined();
}, 30_000);
