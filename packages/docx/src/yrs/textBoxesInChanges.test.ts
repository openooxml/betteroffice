import { afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { toBytes } from '../docx/rezip/parts';
import { buildResidentRegionLayoutRequest } from '../editor/computeLayout';
import { applyFrameDelta, decodeFrameDelta } from '../layout/render/frameDelta';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import type { Document } from '../types/document';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { buildDocxFromParts, preloadSeedParityWasm } from './projectionParity.support';

const NAMESPACES = Object.entries({
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  wps: 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
  v: 'urn:schemas-microsoft-com:vml',
}).map(([prefix, uri]) => `xmlns:${prefix}="${uri}"`).join(' ');

const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const words = `<w:txbxContent><w:p>${text('Boxed')}</w:p></w:txbxContent>`;
const PICT = `<w:pict><v:rect style="width:108pt;height:24pt" fillcolor="#ffc000"><v:textbox>${words}</v:textbox></v:rect></w:pict>`;
const DRAWING = '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1371600" cy="304800"/><wp:docPr id="4" name="Text Box 4"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>' +
  '<a:xfrm><a:off x="0" y="0"/><a:ext cx="1371600" cy="304800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>' +
  `<wps:txbx>${words}</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>`;
const BOXES = {
  'a drawing': DRAWING,
  'a drawing with an older copy': `<mc:AlternateContent><mc:Choice Requires="wps">${DRAWING}</mc:Choice><mc:Fallback>${PICT}</mc:Fallback></mc:AlternateContent>`,
  'an older box': PICT,
};

const by = (id: number) => `w:id="${id}" w:author="Grace" w:date="2025-03-04T05:06:07Z"`;
const link = (content: string) => `<w:hyperlink w:anchor="here">${content}</w:hyperlink>`;
/** What holds the box, and whether it is there after accepting and after rejecting every change. */
const PLACES: Record<string, [(run: string) => string, boolean, boolean]> = {
  'an insertion': [run => `<w:ins ${by(1)}>${run}</w:ins>`, true, false],
  'a deletion': [run => `<w:del ${by(1)}>${run}</w:del>`, false, true],
  'the source of a move': [run => `<w:moveFromRangeStart ${by(2)} w:name="move1"/><w:moveFrom ${by(1)}>${run}</w:moveFrom><w:moveFromRangeEnd w:id="2"/>`, false, true],
  'the target of a move': [run => `<w:moveToRangeStart ${by(2)} w:name="move1"/><w:moveTo ${by(1)}>${run}</w:moveTo><w:moveToRangeEnd w:id="2"/>`, true, false],
  'a link': [link, true, true],
};

const wasm = (file: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated', file)));
const FONT = new Uint8Array(readFileSync(resolve(import.meta.dir, '../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf')));
beforeAll(async () => {
  await preloadSeedParityWasm();
  await preloadOpcWasm(wasm('opc/ooxml_opc_bg.wasm'));
}, 30_000);

const sessions: YrsSession[] = [];
afterEach(() => { for (const session of sessions.splice(0)) session.destroy(); });

function fixture(content: string): Uint8Array {
  return buildDocxFromParts(new Map([['word/document.xml', toBytes(
    `<w:document ${NAMESPACES}><w:body><w:p>${text('Head ')}${content}${text(' tail')}</w:p><w:p>${text('Second line')}</w:p>` +
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>')]]));
}

async function open(bytes: Uint8Array) {
  const session = await createYrsSession();
  sessions.push(session);
  return { session, document: session.openDocx(bytes.slice(), true).document };
}

const xml = (bytes: Uint8Array) => new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
const save = async (session: YrsSession) => xml((await saveYrsDocx(session)).bytes);
const count = (value: string, part: string) => value.split(part).length - 1;

/** How often the words of the box are on the page of the open document. */
function boxesOn({ session, document }: { session: YrsSession; document: Document }): number {
  const request = buildResidentRegionLayoutRequest(document, 24, {});
  const fontChains: Record<string, number[]> = {};
  request.measurement = { fontChains, defaults: { fontSize: 11, fontFamily: 'Calibri' },
    compat: { compatibilityMode: 15, noLeading: false, doNotExpandShiftReturn: false }, authoritativeShaping: true };
  const font = session.registerFont(FONT);
  for (const { key } of JSON.parse(session.layoutFontRequirementsJson(JSON.stringify(request))) as { key: string }[]) fontChains[key] = [font];
  session.layoutDocumentWithRegionsRetainedJson(JSON.stringify(request));
  const frame = applyFrameDelta(null, decodeFrameDelta(session.buildDisplayListFrame(JSON.stringify({ fontChains }), 0)));
  return count([...JSON.stringify(frame.displayList).matchAll(/"text":"([^"]*)"/g)].map(([, part]) => part).join(''), 'Boxed');
}

const boxesShown = async (bytes: Uint8Array) => boxesOn(await open(bytes));
/** What the page of a document with `content` in the text itself shows. */
const inText = async (content: string) => {
  const shown = await boxesShown(fixture(content));
  expect(shown).toBeGreaterThan(0);
  return shown;
};

describe.each(Object.entries(PLACES))('a text box in %s', (_place, [hold, accepted, rejected]) => {
  it.each(Object.entries(BOXES))('is shown and stays in the file: %s', async (_kind, box) => {
    const bytes = fixture(hold(`<w:r>${box}</w:r>`));
    const shown = await inText(`<w:r>${box}</w:r>`);
    expect(await boxesShown(bytes)).toBe(shown);

    const { session } = await open(bytes);
    expect(await save(session)).toBe(xml(bytes));
    const { paraId } = session.paragraphs('body')[0]!;
    session.insertText({ story: 'body', paraId, offset: 0 }, 'Q');
    const typed = await saveYrsDocx(session);
    expect(xml(typed.bytes)).toContain(box);
    expect(await boxesShown(typed.bytes)).toBe(shown);
  });

  it.each(Object.entries(BOXES))('follows the answer to the change: %s', async (_kind, box) => {
    const shown = await inText(`<w:r>${box}</w:r>`);
    for (const [answer, there] of [['acceptChange', accepted], ['rejectChange', rejected]] as const) {
      const opened = await open(fixture(hold(`<w:r>${box}</w:r>`)));
      const { session } = opened;
      const [start, end] = session.paragraphs('body').map(({ paraId }) => ({ paraId, offset: 0 }));
      if (_place !== 'a link') session[answer]({ story: 'body', start: start!, end: end! });
      expect(boxesOn(opened)).toBe(there ? shown : 0);
      const { bytes } = await saveYrsDocx(session);
      expect(count(xml(bytes), box)).toBe(there ? 1 : 0);
      expect(await boxesShown(bytes)).toBe(there ? shown : 0);
    }
  });
});

it('a hidden box in a link stays hidden beside the same box in the text', async () => {
  const box = `<w:r>${BOXES['a drawing with an older copy']}</w:r>`;
  const hidden = box.replace('<wp:docPr ', '<wp:docPr hidden="1" ');
  expect(await boxesShown(fixture(box + link(hidden)))).toBe(await inText(box));
  expect(await boxesShown(fixture(link(hidden + box)))).toBe(await inText(box));
});

it('every box of one insertion is shown once', async () => {
  const boxes = Array.from({ length: 40 }, (_, at) => `<w:r>${DRAWING.replace('id="4"', `id="${at + 4}"`)}</w:r><w:r>${PICT}</w:r>`).join('');
  expect(await boxesShown(fixture(`<w:ins ${by(1)}>${boxes}</w:ins>`))).toBe(await inText(boxes));
});

const LISTS = Object.entries(BOXES).flatMap(([kind, box]) => ([['decimal', '%1.'], ['bullet', '•']] as const)
  .map(([format, marker]) => [kind, format, box, marker] as const));
it.each(LISTS)('a list item with a box counts once: %s, %s', async (_kind, format, box, marker) => {
  const item = (content: string) => `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${content}</w:p>`;
  const run = `<w:r>${box}</w:r>`;
  const items = [text('One'), `${text('Two ')}${run}${text(' more')}`, text('Three'), `${text('Four ')}<w:ins ${by(1)}>${run}</w:ins>${text(' more')}`,
    text('Five'), `${text('Six ')}${link(run)}${text(' more')}`, text('Seven'), run, `<w:ins ${by(2)}>${run}</w:ins>`, link(run), text('Last')];
  const { session } = await open(buildDocxFromParts(new Map([
    ['word/_rels/document.xml.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>')],
    ['word/numbering.xml', toBytes(`<w:numbering ${NAMESPACES}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${format}"/>` +
      `<w:lvlText w:val="${marker}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>` +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>')],
    ['word/document.xml', toBytes(`<w:document ${NAMESPACES}><w:body>${items.map(item).join('')}<w:sectPr/></w:body></w:document>`)],
  ])));
  const blocks = session.yrsBlocksForStory('body') as { kind: string; attrs?: { listMarker?: string; indent?: { hanging?: number } } }[];
  const paragraphs = blocks.filter(({ kind }) => kind === 'paragraph');
  expect(paragraphs.flatMap(({ attrs }) => attrs?.listMarker ?? [])).toEqual(items.map((_, at) => marker.replace('%1', String(at + 1))));
  for (const { attrs } of paragraphs) expect(attrs?.indent?.hanging === undefined).toBe(attrs?.listMarker === undefined);
});

it('a page break before a line with a box breaks once', async () => {
  const { session } = await open(buildDocxFromParts(new Map([['word/document.xml', toBytes(
    `<w:document ${NAMESPACES}><w:body><w:p>${text('One')}</w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr>${text('Two ')}<w:r>${PICT}</w:r>${text(' more')}</w:p><w:sectPr/></w:body></w:document>`)]])));
  const blocks = session.yrsBlocksForStory('body') as { attrs?: { pageBreakBefore?: boolean } }[];
  expect(blocks.filter(({ attrs }) => attrs?.pageBreakBefore)).toHaveLength(1);
});

describe('the next box of the line keeps its bookmark and its paragraph ID', () => {
  const marked = (box: string, id: number, name: string) => box
    .replace('<w:txbxContent>', `<w:txbxContent><w:bookmarkStart w:id="${id}" w:name="${name}"/>`)
    .replace('</w:txbxContent>', `<w:bookmarkEnd w:id="${id}"/></w:txbxContent>`);
  const kept = `<w:r>${marked(DRAWING, 11, 'Kept')}</w:r>`;
  const keeps = async (content: string, act: (session: YrsSession, start: string, end: string) => void) => {
    const { session } = await open(fixture(content));
    const [start, end] = session.paragraphs('body');
    expect(session.persistParagraphIds().status).toBe('applied');
    act(session, start!.paraId, end!.paraId);
    const [box, ...others] = [...(await save(session)).matchAll(/<wps:txbx>.*?<\/wps:txbx>/g)].map(([found]) => found);
    expect(others).toEqual([]);
    expect(count(box!, '<w:bookmarkStart ')).toBe(1);
    expect(box).toContain('w:name="Kept"');
    expect(box).toMatch(/<w:p [^>]*paraId="/);
  };

  it.each([['acceptChange', 'del'], ['rejectChange', 'ins']] as const)('after %s takes the box of a w:%s', async (answer, change) => {
    await keeps(`<w:${change} ${by(1)}><w:r>${marked(DRAWING, 10, 'Gone')}</w:r></w:${change}>${kept}`, (session, start, end) =>
      session[answer]({ story: 'body', start: { paraId: start, offset: 0 }, end: { paraId: end, offset: 0 } }));
  });

  it('after a suggested alignment beside a link with a bookmark and a box', async () => {
    await keeps(link(`<w:bookmarkStart w:id="0" w:name="Mark"/><w:r>${PICT}</w:r><w:bookmarkEnd w:id="0"/>`) + kept, (session, start) => {
      const at = { paraId: start, offset: 0 };
      session.setParagraphAttrs({ story: 'body', start: at, end: at }, { alignment: 'center' }, { name: 'Grace', date: '2025-03-04T05:06:07Z' });
    });
  });
});
