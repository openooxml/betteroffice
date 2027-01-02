import { afterEach, expect, test } from 'bun:test';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import {
  TIMEOUT, closeCommandEngines, command, context, execute, openCommandEngine, selection, type OpenedCommandArm,
} from './residentCommandTestSupport';
import { assertBookmarkInvariant } from '../docx/__testSupport__/bookmarkInvariant';
import { preflightDocxCommand } from './residentCommandActions';
import type { DocxCommandHooksEnvironment, DocxCommandPayloads } from './residentCommandProtocol';
import { decodeDocxHostJson } from './yrsSessionFacade';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (content: string, properties = '') => `<w:p>${properties && `<w:pPr>${properties}</w:pPr>`}${content}</w:p>`;
const cell = (content: string) => `<w:tc><w:tcPr/>${content}</w:tc>`;
const table = (rows: string[]) => `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.map((row) => `<w:tr>${row}</w:tr>`).join('')}</w:tbl>`;
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';

const picture = '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="95250" cy="95250"/><wp:docPr id="1" name="Dot" descr="A dot"/>' +
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:nvPicPr><pic:cNvPr id="1" name="Dot"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="95250" cy="95250"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const rich = [
  cell(paragraph(run('Picture '), '') + paragraph(picture)) + cell(paragraph(`<w:hyperlink r:id="rLink">${run('Link')}</w:hyperlink>`)),
  cell(paragraph(`<w:commentRangeStart w:id="0"/>${run('Noted')}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>`)) +
    cell(paragraph(`${run('Foot')}<w:r><w:footnoteReference w:id="1"/></w:r>`)),
  cell(paragraph(run('Item'), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')) +
    cell(paragraph(`<w:fldSimple w:instr=" DATE ">${run('today')}</w:fldSimple>`)),
];

function source(body: string): Uint8Array {
  const parts = new Map<string, Uint8Array>();
  const kinds = { document: 'document.main', numbering: 'numbering', comments: 'comments', footnotes: 'footnotes' };
  const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  parts.set('[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>' +
    Object.entries(kinds).map(([name, type]) => `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml"/>`).join('') + '</Types>'));
  parts.set('_rels/.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rDoc" Type="${office}/officeDocument" Target="word/document.xml"/></Relationships>`));
  parts.set('word/_rels/document.xml.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    ['numbering', 'comments', 'footnotes'].map((name) => `<Relationship Id="r-${name}" Type="${office}/${name}" Target="${name}.xml"/>`).join('') +
    `<Relationship Id="rImage" Type="${office}/image" Target="media/image1.png"/><Relationship Id="rLink" Type="${office}/hyperlink" Target="https://example.com/link" TargetMode="External"/></Relationships>`));
  parts.set('word/media/image1.png', Uint8Array.from(atob(PNG), (char) => char.charCodeAt(0)));
  parts.set('word/numbering.xml', toBytes(`<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`));
  parts.set('word/comments.xml', toBytes(`<w:comments ${NS}><w:comment w:id="0" w:author="Ada" w:date="2026-01-01T00:00:00Z">${paragraph(run('A comment'))}</w:comment></w:comments>`));
  parts.set('word/footnotes.xml', toBytes(`<w:footnotes ${NS}><w:footnote w:id="1">${paragraph(run('A footnote'))}</w:footnote></w:footnotes>`));
  parts.set('word/document.xml', toBytes(`<w:document ${NS}><w:body>${paragraph(run('Before'))}${body}${paragraph(run('After'))}<w:sectPr/></w:body></w:document>`));
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

async function open(bytes: Uint8Array): Promise<OpenedCommandArm> {
  return openCommandEngine([], { bytes });
}

function select(arm: OpenedCommandArm, text: string): void {
  const story = arm.engine.geometryReader.storyIds()
    .find((id) => id.includes(':t') && arm.engine.paragraphs(id).some((entry) => entry.text.includes(text)))!;
  const at = arm.engine.paragraphs(story).find((entry) => entry.text.includes(text))!;
  execute(arm, command(arm, 'select', { selection: selection(at.paraId, 0, 0, story) }));
}

const convert = (arm: OpenedCommandArm, payload: Partial<DocxCommandPayloads['convertTableToText']> = {}) =>
  execute(arm, command(arm, 'convertTableToText', { separator: 'tab', ...payload }));
const texts = (arm: OpenedCommandArm) => arm.engine.paragraphs('body').map((entry) => entry.text);
const save = async (arm: OpenedCommandArm, bytes: Uint8Array, record = { full: false }) => {
  const { comments = [] } = decodeDocxHostJson(arm.hostJson!, bytes.slice()).document.package.document;
  return new Uint8Array(await arm.resident.save(bytes.slice(), arm.hostJson!, undefined, comments, record));
};
const documentXml = (bytes: Uint8Array) => new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);

afterEach(closeCommandEngines);

test('a table becomes text with the caret at its start and one undo brings it back', async () => {
  const bytes = source(table([cell(paragraph(run('A'))) + cell(paragraph(run('B'))), cell(paragraph(run('C'))) + cell(paragraph(run('D')))]));
  const arm = await open(bytes);
  select(arm, 'D');
  const before = arm.engine.storySegments('body');
  const applied = convert(arm);
  expect(applied).toMatchObject({ status: 'applied', selection: { focus: { story: 'body', offset: 0 } } });
  expect(texts(arm)).toEqual(['Before', 'A\tB', 'C\tD', 'After']);
  expect(execute(arm, command(arm, 'insertText', { text: 'x' })).status).toBe('applied');
  expect(texts(arm)[1]).toBe('xA\tB');
  for (const _step of ['typing', 'conversion']) expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
  expect(arm.engine.storySegments('body')).toEqual(before);
  expect(execute(arm, command(arm, 'redo', {})).status).toBe('applied');
  expect(texts(arm)).toEqual(['Before', 'A\tB', 'C\tD', 'After']);
}, TIMEOUT);

test('pictures, links, comments, footnotes, lists and fields are in the saved text', async () => {
  for (const separator of ['tab', 'paragraph', ';']) {
    const bytes = source(table(rich));
    const arm = await open(bytes);
    select(arm, 'Link');
    expect(convert(arm, { separator }).status).toBe('applied');
    const saved = await save(arm, bytes);
    const xml = documentXml(saved);
    for (const kept of ['<w:drawing>', 'r:embed="rImage"', 'r:id="rLink"', '>Link<', '<w:commentRangeStart w:id="0"/>', '<w:commentRangeEnd w:id="0"/>',
      '<w:commentReference w:id="0"/>', '<w:footnoteReference w:id="1"/>', '<w:numId w:val="1"/>', '>today<', ' DATE ']) {
      expect([separator, kept, xml.split(kept).length - 1]).toEqual([separator, kept, 1]);
    }
    expect(xml).not.toContain('<w:tbl>');
    const parts = unzipContainer(saved);
    expect(new TextDecoder().decode(parts['word/comments.xml'])).toContain('A comment');
    expect(new TextDecoder().decode(parts['word/footnotes.xml'])).toContain('A footnote');

    const again = await open(saved);
    expect(texts(again)).toEqual(texts(arm));
    expect(documentXml(await save(again, saved))).toBe(xml);
  }
}, TIMEOUT);

test('a nested table stays whole between paragraph marks and is saved', async () => {
  const inner = table([cell(paragraph(run('x'))) + cell(paragraph(run('y')))]);
  const bytes = source(table([cell(paragraph(run('A'))) + cell(paragraph(run('B')) + inner + paragraph(run('z')))]));
  const kept = await open(bytes);
  select(kept, 'A');
  expect(convert(kept, { separator: 'paragraph' }).status).toBe('applied');
  expect(texts(kept)).toEqual(['Before', 'A', 'B', 'z', 'After']);
  const saved = await save(kept, bytes);
  expect(documentXml(saved).match(/<w:tbl>|>[ABxyz]</gu)).toEqual(['>A<', '>B<', '<w:tbl>', '>x<', '>y<', '>z<']);
  const again = await open(saved);
  expect(documentXml(await save(again, saved))).toBe(documentXml(saved));

  const unrolled = await open(bytes);
  select(unrolled, 'A');
  expect(convert(unrolled, { separator: 'paragraph', nestedTables: true }).status).toBe('applied');
  expect(texts(unrolled)).toEqual(['Before', 'A', 'B', 'x', 'y', 'z', 'After']);
}, TIMEOUT);

test('a bookmark around the table, or up to it, keeps its place around the text', async () => {
  const mark = { start: '<w:bookmarkStart w:id="7" w:name="Area"/>', end: '<w:bookmarkEnd w:id="7"/>' };
  const two = table([cell(paragraph(run('A'))) + cell(paragraph(run('B'))), cell(paragraph(run('C'))) + cell(paragraph(run('D')))]);
  const order = (xml: string) => xml.replaceAll(/<w:bookmarkStart[^>]*>/gu, '[').replaceAll(/<w:bookmarkEnd[^>]*>/gu, ']')
    .replaceAll('</w:p>', '¶').replaceAll(/<[^>]*>/gu, '');
  for (const [body, expected] of [
    [mark.start + two + mark.end, 'Before¶[A;B¶C;D¶]After¶'],
    [mark.start + two + paragraph(run('Mid')) + mark.end, 'Before¶[A;B¶C;D¶Mid¶]After¶'],
    [mark.start + paragraph(run('Mid')) + mark.end + two, 'Before¶[Mid¶]A;B¶C;D¶After¶'],
    [two + mark.start + paragraph(run('Mid')) + mark.end, 'Before¶A;B¶C;D¶[Mid¶]After¶'],
  ]) {
    const bytes = source(body!);
    const arm = await open(bytes);
    select(arm, 'C');
    expect(convert(arm, { separator: ';' }).status).toBe('applied');
    // Each save starts from what the one before it wrote.
    const record = { full: false };
    const saved = await save(arm, bytes, record);
    assertBookmarkInvariant(bytes, saved);
    expect(order(documentXml(saved))).toBe(expected!);
    const again = await open(saved);
    expect(order(documentXml(await save(again, saved)))).toBe(expected!);
    for (const [step, text] of [['undo', order(documentXml(bytes))], ['redo', expected!]] as const) {
      expect(execute(arm, command(arm, step, {})).status).toBe('applied');
      expect(order(documentXml(await save(arm, bytes, record)))).toBe(text);
    }
  }
}, TIMEOUT);

test('a shared document refuses the conversion', async () => {
  const arm = await open(source(table([cell(paragraph(run('A'))) + cell(paragraph(run('B')))])));
  select(arm, 'A');
  const intent = command(arm, 'convertTableToText', { separator: 'tab' });
  const shared = { collaboration: {} } as unknown as DocxCommandHooksEnvironment;
  expect(preflightDocxCommand(arm.engine, arm.state, intent, context(arm, intent), shared))
    .toMatchObject({ status: 'refused', reason: 'unsupported-collaboration' });
  expect(preflightDocxCommand(arm.engine, arm.state, intent, context(arm, intent))).toMatchObject({ status: 'ready' });
}, TIMEOUT);

test('a conversion the document cannot make says why and changes nothing', async () => {
  const control = `<w:sdt><w:sdtPr/><w:sdtContent>${paragraph(run('in'))}</w:sdtContent></w:sdt>`;
  const item = paragraph(run('Item'), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>');
  const arm = await open(source(table([cell(paragraph(run('A'))) + cell(item)])));
  select(arm, 'A');
  const version = arm.engine.proposalEngine.version();
  for (const [payload, reason] of [
    [{}, 'list-item'], [{ separator: '' }, 'invalid-payload'], [{ separator: ';;' }, 'invalid-payload'], [{ separator: '\n' }, 'invalid-payload'],
    [{ separator: '\uFFFE' }, 'invalid-payload'], [{ separator: '\uFFFF' }, 'invalid-payload'],
    [{ separator: 'tab', nestedTables: 1 as never }, 'invalid-payload'],
    [{ suggesting: { name: 'W', date: '2026-01-01' } }, 'unsupported-suggesting'],
  ] as const) expect([reason, convert(arm, payload)]).toMatchObject([reason, { status: 'refused', reason }]);
  expect(arm.engine.proposalEngine.version()).toBe(version);
  expect(convert(arm, { separator: 'paragraph' }).status).toBe('applied');
  expect(convert(arm)).toMatchObject({ status: 'refused', reason: 'invalid-cell-target' });

  const held = await open(source(table([cell(paragraph(run('A'))) + cell(control)])));
  select(held, 'A');
  expect(convert(held)).toMatchObject({ status: 'refused', reason: 'unsupported-content' });
  const pending = await open(source(table([cell(paragraph(run('A'))) + cell(paragraph(run('B')))])));
  select(pending, 'A');
  expect(execute(pending, command(pending, 'insertTableRow', { side: 'below', suggesting: { name: 'W', date: '2026-01-01' } })).status).toBe('applied');
  expect(convert(pending)).toMatchObject({ status: 'refused', reason: 'pending-revisions' });
}, TIMEOUT);
