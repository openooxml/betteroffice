import { afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseDocx } from '../docx';
import { toBytes } from '../docx/rezip/parts';
import { buildResidentRegionLayoutRequest } from '../editor/computeLayout';
import { applyFrameDelta, decodeFrameDelta } from '../layout/render/frameDelta';
import type { Document, TabStop } from '../types/document';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { preloadParseWasm } from '../wasm/parse';
import { documentToYrs } from './documentToYrs';
import { fieldsInChangesSessions, readingFieldsInChanges } from './fieldsInChanges';
import { readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { buildDocxFromParts, preloadSeedParityWasm } from './projectionParity.support';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const BY = { name: 'Ann', date: '2026-01-01T00:00:00Z' };

const tab = (position: number, alignment: TabStop['alignment'] = 'left', leader?: TabStop['leader']): TabStop =>
  ({ position, alignment, ...(leader ? { leader } : {}) });
const tabsXml = (...stops: TabStop[]) => `<w:tabs>${stops.map(({ position, alignment, leader }) =>
  `<w:tab w:val="${alignment}"${leader ? ` w:leader="${leader}"` : ''} w:pos="${position}"/>`).join('')}</w:tabs>`;

const PAGE = tab(7200, 'right', 'dot');
const style = (id: string, basedOn: string, ...stops: TabStop[]) =>
  `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/><w:basedOn w:val="${basedOn}"/><w:pPr>${tabsXml(...stops)}</w:pPr></w:style>`;
const LEAD_RUN = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:i/><w:color w:val="C00000"/><w:sz w:val="40"/>';
const STYLES = `<w:styles xmlns:w="${W}"><w:docDefaults><w:pPrDefault><w:pPr>${tabsXml(tab(5000))}</w:pPr></w:pPrDefault></w:docDefaults>` +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  style('Entry', 'Normal', tab(600), PAGE) +
  style('Child', 'Entry', tab(600, 'clear'), tab(1000)) +
  `<w:style w:type="paragraph" w:styleId="Lead"><w:name w:val="Lead"/><w:pPr>${tabsXml(tab(1500))}<w:spacing w:before="240"/><w:jc w:val="center"/></w:pPr>` +
  `<w:rPr>${LEAD_RUN}</w:rPr></w:style><w:style w:type="character" w:styleId="Loud"><w:name w:val="Loud"/><w:rPr><w:b/></w:rPr></w:style>` +
  '<w:style w:type="paragraph" w:styleId="Listed"><w:name w:val="Listed"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style></w:styles>';
const NUMBERING = `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>` +
  '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>';

const RUN = '<w:r><w:t>A</w:t><w:tab/><w:t>B</w:t></w:r>';
const paragraph = (ppr: string, runs = RUN) => `<w:p><w:pPr>${ppr}</w:pPr>${runs}</w:p>`;
const fixture = (ppr: string, runs?: string) => body(paragraph(ppr, runs));

function body(content: string): Uint8Array {
  return buildDocxFromParts(new Map([
    ['word/_rels/document.xml.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rIdStyles" Type="${R}/styles" Target="styles.xml"/>` +
      `<Relationship Id="rIdNumbering" Type="${R}/numbering" Target="numbering.xml"/></Relationships>`)],
    ['word/numbering.xml', toBytes(NUMBERING)],
    ['word/styles.xml', toBytes(STYLES)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${W}"><w:body>${content}` +
      '<w:p><w:r><w:t>Two</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>')],
  ]));
}

const owned: YrsSession[] = [];
afterEach(() => {
  for (const session of owned.splice(0)) session.destroy();
});

const wasm = (file: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated', file)));
beforeAll(async () => {
  await preloadSeedParityWasm();
  await preloadOpcWasm(wasm('opc/ooxml_opc_bg.wasm'));
  await preloadParseWasm(wasm('parse/docx_parse_bg.wasm'));
}, 30_000);

async function open(bytes: Uint8Array): Promise<{ session: YrsSession; document: Document }> {
  const session = await createYrsSession();
  owned.push(session);
  return { session, document: session.openDocx(bytes.slice(), true).document };
}

async function project(bytes: Uint8Array): Promise<{ session: YrsSession; document: Document }> {
  const document = await parseDocx(bytes.slice().buffer, { preloadFonts: false });
  const session = await createYrsSession();
  owned.push(session);
  documentToYrs(session, document);
  return { session, document };
}

const shown = (session: YrsSession) => session.paragraphs('body')[0]!.properties.tabs as TabStop[] | undefined;
const all = (session: YrsSession) => {
  const [start, end] = session.paragraphs('body').map(({ paraId }) => ({ paraId, offset: 0 }));
  return { story: 'body', start: start!, end: end! };
};
const first = (session: YrsSession) => ({ story: 'body', start: all(session).start, end: all(session).start });
const save = async (session: YrsSession) => (await saveYrsDocx(session)).bytes;

/** The stops written for the paragraph itself and for its earlier formatting. */
function written(bytes: Uint8Array): { own: TabStop[]; earlier: TabStop[] } {
  const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']).match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/)![0];
  const change = xml.match(/<w:pPrChange .*<\/w:pPrChange>/)?.[0] ?? '';
  const stops = (part: string) => [...part.matchAll(/<w:tab [^>]*w:pos=[^>]*>/g)].map(([element]) => {
    const value = (name: string) => element.match(new RegExp(`w:${name}="([^"]*)"`))?.[1];
    return tab(Number(value('pos')), value('val') as TabStop['alignment'], value('leader') as TabStop['leader']);
  });
  return { own: stops(xml.replace(change, '')), earlier: stops(change) };
}

/** Distance in twips from the left margin to the text behind the tab, as laid out for the page. */
function textAfterTab(session: YrsSession, document: Document): number {
  const request = buildResidentRegionLayoutRequest(document, 24, {});
  const fontChains: Record<string, number[]> = {};
  request.measurement = { fontChains, defaults: { fontSize: 11, fontFamily: 'Calibri' },
    compat: { compatibilityMode: 15, noLeading: false, doNotExpandShiftReturn: false }, authoritativeShaping: true };
  const requirements = JSON.parse(session.layoutFontRequirementsJson(JSON.stringify(request))) as { key: string }[];
  const font = session.registerFont(new Uint8Array(readFileSync(
    resolve(import.meta.dir, '../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'))));
  for (const { key } of requirements) fontChains[key] = [font];
  session.layoutDocumentWithRegionsRetainedJson(JSON.stringify(request));
  const frame = applyFrameDelta(null, decodeFrameDelta(session.buildDisplayListFrame(JSON.stringify({ fontChains }), 0)));
  for (const primitive of frame.displayList.pages[0]!.primitives) {
    if (primitive.kind === 'glyphRun' && primitive.text === 'B') return Math.round(primitive.glyphs[0]!.x * 15) - 1440;
    if (primitive.kind === 'text' && primitive.text === 'B') return Math.round(primitive.x * 15) - 1440;
  }
  throw new Error('Expected the text behind the tab');
}

const CASES: [string, string, TabStop[], TabStop[], number][] = [
  ['a stop added over a style', `<w:pStyle w:val="Entry"/>${tabsXml(tab(2000))}`, [tab(2000)],
    [tab(600), tab(2000), tab(5000), PAGE], 600],
  ['a stop cleared over a style', `<w:pStyle w:val="Entry"/>${tabsXml(tab(600, 'clear'))}`, [tab(600, 'clear')],
    [tab(600, 'clear'), tab(5000), PAGE], 5000],
  ['a stop cleared and set again at one place', `<w:pStyle w:val="Entry"/>${tabsXml(tab(600, 'clear'), tab(600, 'left', 'dot'))}`,
    [tab(600, 'clear'), tab(600, 'left', 'dot')], [tab(600, 'clear'), tab(600, 'left', 'dot'), tab(5000), PAGE], 600],
  ['a style that clears a stop of its parent', '<w:pStyle w:val="Child"/>', [],
    [tab(600, 'clear'), tab(1000), tab(5000), PAGE], 1000],
  ['a stop cleared in the paragraph and one in its style', `<w:pStyle w:val="Child"/>${tabsXml(tab(1000, 'clear'))}`, [tab(1000, 'clear')],
    [tab(600, 'clear'), tab(1000, 'clear'), tab(5000), PAGE], 5000],
];

describe.each(CASES)('%s', (_name, ppr, own, effective, x) => {
  it.each([['opened', open], ['projected', project]] as const)('keeps the other inherited stops on the page when %s', async (_route, load) => {
    const { session, document } = await load(fixture(ppr));
    expect(shown(session)).toEqual(effective);
    expect(textAfterTab(session, document)).toBe(x);
  });

  it('is saved as it was and reads the same again', async () => {
    const { session } = await open(fixture(ppr));
    session.setParagraphAttrs(first(session), { alignment: 'both' });
    const saved = await save(session);
    expect(written(saved).own).toEqual(own);
    expect(shown((await open(saved)).session)).toEqual(effective);
  });

  it('comes back when a suggestion is saved, opened and rejected', async () => {
    const { session } = await open(fixture(ppr));
    session.setParagraphAttrs(first(session), { tabs: [tab(3000)] }, BY);
    const suggested = await save(session);
    const again = (await open(suggested)).session;
    again.rejectChange(all(again));
    expect(shown(again)).toEqual(effective);
    const rejected = await save(again);
    expect(shown((await open(rejected)).session)).toEqual(effective);
  });
});

it('the earlier formatting of a suggestion lists only the stops of the paragraph', async () => {
  const { session } = await open(fixture(`<w:pStyle w:val="Entry"/>${tabsXml(tab(2000))}`));
  session.setParagraphAttrs(first(session), { alignment: 'center' }, BY);
  expect(written(await save(session))).toEqual({ own: [tab(2000)], earlier: [tab(2000)] });
});

it.each([['with stops', tabsXml(tab(2000)), [tab(600), tab(2000), tab(5000), PAGE]], ['without stops', '', [tab(600), tab(5000), PAGE]]] as const)(
  'rejecting a change read from a file %s shows the inherited stops', async (_name, earlier, effective) => {
    const change = `<w:pPrChange w:id="7" w:author="Ann"><w:pPr><w:pStyle w:val="Entry"/>${earlier}</w:pPr></w:pPrChange>`;
    const { session } = await open(fixture(`<w:pStyle w:val="Entry"/>${tabsXml(tab(3000))}${change}`));
    session.rejectChange(all(session));
    expect(shown(session)).toEqual([...effective]);
    expect(shown((await open(await save(session))).session)).toEqual([...effective]);
  });

const ENTRY = '<w:pStyle w:val="Entry"/>';
const LEAD = '<w:pStyle w:val="Lead"/>';
it.each([
  ['with its own stops', LEAD, ENTRY + tabsXml(tab(2000))],
  ['when neither has own stops', LEAD, ENTRY],
  ['when only the rejected formatting has own stops', LEAD + tabsXml(tab(3000)), ENTRY],
  ['when the earlier paragraph had no style', LEAD, tabsXml(tab(2000))],
  ['instead of a numbered style', '<w:pStyle w:val="Listed"/>', LEAD],
  ['instead of a style with a list', LEAD + '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>', ENTRY],
  ['with direct formatting beside the style', ENTRY + '<w:jc w:val="right"/>', LEAD + tabsXml(tab(400)) + '<w:spacing w:before="60"/>'],
])('rejecting a change of the style brings back the earlier style %s', async (_name, current, earlier) => {
  const change = `<w:pPrChange w:id="7" w:author="Ann"><w:pPr>${earlier}</w:pPr></w:pPrChange>`;
  const { session, document } = await open(fixture(current + change));
  const before = await open(fixture(earlier));
  session.rejectChange(all(session));
  expect(shown(session)).toEqual(shown(before.session));
  expect(session.yrsBlocksForStory('body')).toEqual(before.session.yrsBlocksForStory('body'));
  expect(textAfterTab(session, document)).toBe(textAfterTab(before.session, before.document));
  const saved = await save(session);
  const xml = new TextDecoder().decode(unzipContainer(saved)['word/document.xml']);
  expect(xml.match(/<w:pPr>.*?<\/w:pPr>/s)![0]).toBe(`<w:pPr>${earlier}</w:pPr>`);
  expect(xml).not.toContain('<w:rPr>');
  expect((await open(saved)).session.yrsBlocksForStory('body')).toEqual(before.session.yrsBlocksForStory('body'));
});

const run = (rpr: string, text = 'text') => `<w:r>${rpr && `<w:rPr>${rpr}</w:rPr>`}<w:t>${text}</w:t></w:r>`;
const LINK = `<w:hyperlink w:anchor="x">${run('<w:b/>', 'link')}</w:hyperlink>`;
const FIELD = (rpr: string) => `<w:fldSimple w:instr=" AUTHOR ">${run(rpr)}</w:fldSimple>`;
const tracked = (style: string) => `<w:pPrChange w:id="7" w:author="Ann"><w:pPr>${style}</w:pPr></w:pPrChange>`;
const runProperties = (bytes: Uint8Array) => {
  const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  return [...xml.matchAll(/<w:rPr>.*?<\/w:rPr>/gs)].map(([element]) => element);
};
const blocks = (session: YrsSession) => session.yrsBlocksForStory('body');

describe.each([
  ['bold', run('<w:b/>') + run('')],
  ['italic', run('<w:i/>') + run('')],
  ['size', run('<w:sz w:val="40"/>') + run('')],
  ['colour', run('<w:color w:val="C00000"/>') + run('')],
  ['font', run('<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>') + run('')],
  ['everything the other style sets', run(LEAD_RUN) + run('')],
  ['bold switched off', run('<w:b w:val="0"/>') + run('')],
  ['a character style', run('<w:rStyle w:val="Loud"/>') + run('<w:rStyle w:val="Loud"/><w:b/>') + run('')],
  ['a link', run('<w:b/>') + LINK + run('')],
  ['a field', FIELD('<w:b/>') + run('') + run('<w:b/>')],
  ['a line break', '<w:r><w:rPr><w:b/></w:rPr><w:t>a</w:t><w:br/></w:r>' + run('')],
  ['no text', ''],
])('rejecting a change of the style with %s', (_name, runs) => {
  it.each([['a plain style', LEAD, ENTRY], ['a bold style', ENTRY, LEAD], ['no style', LEAD, '']])(
    'keeps the direct formatting of the runs under %s', async (_style, current, earlier) => {
      const { session } = await open(fixture(current + tracked(earlier), runs));
      const before = (await open(fixture(earlier, runs))).session;
      session.rejectChange(all(session));
      expect(blocks(session)).toEqual(blocks(before));
      const saved = await save(session);
      // A save leaves out a colour that the style gives as well.
      const written = earlier === LEAD ? runs.replaceAll('<w:color w:val="C00000"/>', '').replaceAll('<w:rPr></w:rPr>', '') : runs;
      expect(runProperties(saved)).toEqual(runProperties(fixture(earlier, written)));
      expect(blocks((await open(saved)).session)).toEqual(blocks(before));
    });
});

it('rejecting a change of the style keeps direct formatting after the text was edited', async () => {
  const runs = run('<w:b/>', 'bold') + run('', 'plain');
  const { session } = await open(fixture(LEAD + tracked(ENTRY), runs));
  const paraId = session.paragraphs('body')[0]!.paraId;
  session.insertText({ story: 'body', paraId, offset: 2 }, 'xx');
  session.rejectChange(all(session));
  const expected = (await open(fixture(ENTRY, run('<w:b/>', 'boxxld') + run('', 'plain')))).session;
  const saved = await save(session);
  expect(blocks((await open(saved)).session)).toEqual(blocks(expected));
});

it('rejecting a change of the style in a table cell keeps the direct formatting', async () => {
  const table = (ppr: string) => body('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' +
    `${paragraph(ppr, run('<w:b/>') + run(''))}</w:tc></w:tr></w:tbl>`);
  const { session } = await open(table(LEAD + tracked(ENTRY)));
  const before = (await open(table(ENTRY))).session;
  session.rejectChange({ revisionId: session.listRevisions()[0]!.revisionId });
  expect(blocks(session)).toEqual(blocks(before));
  const saved = await save(session);
  expect(runProperties(saved)).toEqual(['<w:rPr><w:b/></w:rPr>']);
  expect(blocks((await open(saved)).session)).toEqual(blocks(before));
});

it('rejecting a change of the style together with a change of the runs', async () => {
  const change = '<w:rPrChange w:id="8" w:author="Ann"><w:rPr><w:b/></w:rPr></w:rPrChange>';
  const { session } = await open(fixture(LEAD + tracked(ENTRY), run(`<w:b/><w:i/>${change}`) + run('')));
  const before = (await open(fixture(ENTRY, run('<w:b/>') + run('')))).session;
  session.rejectChange(all(session));
  expect(blocks(session)).toEqual(blocks(before));
  const saved = await save(session);
  expect(blocks((await open(saved)).session)).toEqual(blocks(before));
});

const PARAGRAPH = { revisionId: '7' };
const RUNS = { revisionId: '8' };
const changed = (now: string, before: string, text?: string) =>
  run(`${now}<w:rPrChange w:id="8" w:author="Ann"><w:rPr>${before}</w:rPr></w:rPrChange>`, text);
const reopen = async (session: YrsSession) => (await open(await save(session))).session;

/** The page now and after saving, against a file that never held the changes. */
async function expectSame(session: YrsSession, style: string, runs: string): Promise<void> {
  const plain = (await open(fixture(style, runs))).session;
  expect(blocks(session)).toEqual(blocks(plain));
  expect(blocks(await reopen(session))).toEqual(blocks(plain));
}

describe.each([
  ['bold', '<w:b/>'],
  ['bold switched off', '<w:b w:val="0"/>'],
  ['size', '<w:sz w:val="40"/>'],
  ['colour', '<w:color w:val="C00000"/>'],
  ['font', '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>'],
  ['a character style', '<w:rStyle w:val="Loud"/>'],
])('a change of the style and one of the runs: %s', (name, own) => {
  describe.each([
    ['added', own, ''],
    ['removed', '', own],
    ['kept', `${own}<w:u w:val="single"/>`, own],
  ])('%s', (_kind, now, before) => {
    it.each([['a plain style', LEAD, ENTRY], ['a bold style', ENTRY, LEAD]])('resolves in any order under %s', async (_style, current, earlier) => {
      const load = async () => (await open(fixture(current + tracked(earlier), changed(now, before) + run('')))).session;
      const [kept, undone] = [run(now) + run(''), run(before) + run('')];
      const together = await load();
      together.rejectChange(all(together));
      await expectSame(together, earlier, undone);
      for (const order of [[PARAGRAPH, RUNS], [RUNS, PARAGRAPH]]) {
        const session = await load();
        for (const change of order) session.rejectChange(change);
        await expectSame(session, earlier, undone);
        // A save leaves out a colour that the style gives as well.
        if (name === 'colour' && current === LEAD) continue;
        const saved = await load();
        saved.rejectChange(order[0]!);
        const again = await reopen(saved);
        again.rejectChange(all(again));
        await expectSame(again, earlier, undone);
      }
      for (const last of [false, true]) {
        const style = await load();
        const text = await load();
        if (last) { style.acceptChange(RUNS); text.acceptChange(PARAGRAPH); }
        style.rejectChange(PARAGRAPH);
        text.rejectChange(RUNS);
        if (!last) { style.acceptChange(RUNS); text.acceptChange(PARAGRAPH); }
        await expectSame(style, earlier, kept);
        await expectSame(text, current, undone);
      }
    });
  });
});

it.each([['the style first', true], ['the runs first', false]])('rejects a change of a part of a run with %s', async (_name, first) => {
  const { session } = await open(fixture(LEAD + tracked(ENTRY), changed('<w:b/>', '') + run('')));
  const paraId = session.paragraphs('body')[0]!.paraId;
  if (first) session.rejectChange(PARAGRAPH);
  session.rejectChange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 2 } });
  if (!first) session.rejectChange(PARAGRAPH);
  session.acceptChange(RUNS);
  await expectSame(session, ENTRY, run('', 'te') + run('<w:b/>', 'xt') + run(''));
});

it('rejects a change of the style and one of the runs in a link', async () => {
  const link = (text: string) => `<w:hyperlink w:anchor="x">${text}</w:hyperlink>${run('')}`;
  for (const order of [undefined, [PARAGRAPH, RUNS], [RUNS, PARAGRAPH]]) {
    const { session } = await open(fixture(LEAD + tracked(ENTRY), link(changed('<w:b/>', ''))));
    for (const change of order ?? [all(session)]) session.rejectChange(change);
    await expectSame(session, ENTRY, link(run('')));
  }
});

it('rejects a change of the style around an insertion whose runs changed too', async () => {
  const inserted = `<w:ins w:id="9" w:author="Ann">${changed('<w:b/>', '', 'new')}</w:ins>`;
  const load = async () => (await open(fixture(LEAD + tracked(ENTRY), run('<w:b/>') + inserted + run('')))).session;
  const together = await load();
  together.rejectChange(all(together));
  await expectSame(together, ENTRY, run('<w:b/>') + run(''));
  for (const order of [[PARAGRAPH, RUNS], [RUNS, PARAGRAPH]]) {
    const session = await load();
    session.acceptChange({ revisionId: '9' });
    for (const change of order) session.rejectChange(change);
    await expectSame(session, ENTRY, run('<w:b/>') + run('', 'new') + run(''));
  }
});

const struck = `<w:del w:id="9" w:author="Ann">${FIELD('<w:b/>').replaceAll('w:t>', 'w:delText>')}</w:del>`;
const broken = `<w:ins w:id="9" w:author="Ann">${run('', 'new')}<w:r><w:br w:type="page"/></w:r></w:ins>`;
describe.each([['a page break in an insertion', broken, ''], ['a field in a deletion', struck, FIELD('<w:b/>')]])(
  'a change of the style and one of the runs beside %s', (_name, change, kept) => {
    it.skipIf(!readFieldsInChanges).each(['together', '7 8 9', '9 8 7', '8 9 7'])('are rejected in the order %s', async (order) => {
      const session = await createYrsSession();
      owned.push(session);
      const runs = (two: string, last: string) => run('<w:b/>') + two + last + run('');
      readingFieldsInChanges(() => session.openDocx(fixture(LEAD + tracked(ENTRY), runs(changed('<w:i/>', '<w:b/>', 'two'), change)), true));
      fieldsInChangesSessions.add(session);
      if (order === 'together') session.rejectChange(all(session));
      else for (const revisionId of order.split(' ')) session.rejectChange({ revisionId });
      await expectSame(session, ENTRY, runs(run('<w:b/>', 'two'), kept));
    });
  });

it.each([['a plain style', LEAD, ENTRY], ['a bold style', ENTRY, LEAD]])(
  'rejects a suggested change of the runs with a change of the style from the file under %s', async (_name, current, earlier) => {
    const runs = run('<w:b/>') + run('');
    for (const order of ['together', 'style first', 'runs first']) {
      const { session } = await open(fixture(current + tracked(earlier), runs));
      session.formatRange(all(session), { strike: true }, BY);
      const own = session.listRevisions().map(({ revisionId }) => revisionId).filter(id => id !== '7');
      if (order === 'style first') session.rejectChange(PARAGRAPH);
      if (order === 'runs first') for (const revisionId of own) session.rejectChange({ revisionId });
      session.rejectChange(all(session));
      await expectSame(session, earlier, runs);
    }
  });

it.each([
  ['abc', 'x', 'y'],
  ['aaa', 'x', 'y'],
  ['aaa', 'a', 'a'],
  ['a😃c', 'x', 'y'],
])('restores inherited formatting between two edits in %s with %s and %s', async (text, left, right) => {
  const [a, b, c] = [...text];
  const direct = (part: string) => run('<w:b/>', part);
  const runs = direct(a!) + run('', b) + direct(c!);
  const { session } = await open(fixture(LEAD + tracked(ENTRY), runs));
  const paraId = session.paragraphs('body')[0]!.paraId;
  session.insertText({ story: 'body', paraId, offset: text.length }, right);
  session.insertText({ story: 'body', paraId, offset: 0 }, left);
  session.rejectChange(PARAGRAPH);
  await expectSame(session, ENTRY, direct(left + a) + run('', b) + direct(c + right));
});

it('restores inherited formatting before a paragraph split', async () => {
  const prefix = run('<w:b/>', 'a') + run('', 'b') + run('<w:b/>', 'c');
  const { session } = await open(fixture(LEAD + tracked(ENTRY), prefix + run('', 'd')));
  session.splitParagraph({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 3 });
  session.rejectChange(PARAGRAPH);
  const expected = blocks((await open(fixture(ENTRY, prefix))).session)[0];
  expect(blocks(session)[0]).toEqual(expected);
  expect(blocks(await reopen(session))[0]).toEqual(expected);
});

it('rejecting a change from the file and a later suggestion brings back the first style', async () => {
  const runs = run('<w:b/>') + run('');
  const { session } = await open(fixture(LEAD + tracked(ENTRY), runs));
  const before = (await open(fixture(ENTRY, runs))).session;
  session.applyParagraphStyle(first(session), 'Child', BY);
  session.rejectChange(all(session));
  expect(blocks(session)).toEqual(blocks(before));
  const saved = await save(session);
  expect(blocks((await open(saved)).session)).toEqual(blocks(before));
});

it('a removed stop of a parent style stays removed', async () => {
  const { session } = await open(fixture('<w:pStyle w:val="Child"/>'));
  session.setParagraphAttrs(first(session), { tabs: [tab(1000), tab(5000)] });
  const reopened = (await open(await save(session))).session;
  expect(shown(reopened)!.filter(({ alignment }) => alignment !== 'clear')).toEqual([tab(1000), tab(5000)]);
});
