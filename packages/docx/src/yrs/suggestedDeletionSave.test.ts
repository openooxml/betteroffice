import { afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { openedAsSet, readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const O = 'http://schemas.openxmlformats.org';
const R = `${O}/officeDocument/2006/relationships`;
const DRAWING = `${O}/drawingml/2006`;
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const NAMESPACES = `xmlns:w="${O}/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${R}" xmlns:m="${O}/officeDocument/2006/math" xmlns:wp="${DRAWING}/wordprocessingDrawing" xmlns:a="${DRAWING}/main" xmlns:mc="${O}/markup-compatibility/2006" xmlns:wps="${WPS}"`;
const CY = { name: 'Cy', date: '2026-03-03T00:00:00Z' };

const sessions: YrsSession[] = [];
let clientId = 500;
beforeAll(async () => {
  const wasm = (path: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated', path)));
  await preloadEditWasm(wasm('edit/docx_edit_bg.wasm'));
  await preloadOpcWasm(wasm('opc/ooxml_opc_bg.wasm'));
});
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
  readFieldsInChanges?.(false);
});

const run = (inner: string) => `<w:r>${inner}</w:r>`;
const t = (text: string) => run(`<w:t xml:space="preserve">${text}</w:t>`);
const char = (type: string) => run(`<w:fldChar w:fldCharType="${type}"/>`);
const FIELD = `${char('begin')}${run('<w:instrText xml:space="preserve"> AUTHOR </w:instrText>')}${char('separate')}${t('FIELD')}${char('end')}`;
const letter = (text: string) => `<m:r><m:t>${text}</m:t></m:r>`;
const math = (inner: string) => `<m:oMath>${inner}</m:oMath>`;
const X = math(letter('x=1'));
const FRACTION = `<m:f><m:num>${letter('p')}</m:num><m:den>${letter('q')}</m:den></m:f>`;
const ROOT = `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${letter('s')}</m:e></m:rad>`;
const box = '<a:xfrm><a:off x="0" y="0"/><a:ext cx="360000" cy="360000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
const graphic = (uri: string, inner: string) => `<wp:docPr id="1" name="Thing"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="${uri}">${inner}</a:graphicData></a:graphic>`;
const SIZE = '<wp:extent cx="360000" cy="360000"/><wp:effectExtent l="0" t="0" r="0" b="0"/>';
const inline = (uri: string, inner: string) => `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">${SIZE}${graphic(uri, inner)}</wp:inline></w:drawing>`;
const anchored = (uri: string, inner: string) => `<w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>3000000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>${SIZE}<wp:wrapSquare wrapText="bothSides"/>${graphic(uri, inner)}</wp:anchor></w:drawing>`;
const PICTURE = `<pic:pic xmlns:pic="${DRAWING}/picture"><pic:nvPicPr><pic:cNvPr id="0" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId7"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>${box}</pic:spPr></pic:pic>`;
const shape = (text = '') => run(`<mc:AlternateContent><mc:Choice Requires="wps">${inline(WPS, `<wps:wsp><wps:cNvSpPr/><wps:spPr>${box}</wps:spPr>${text}<wps:bodyPr/></wps:wsp>`)}</mc:Choice><mc:Fallback/></mc:AlternateContent>`);
const control = (inner: string) => `<w:sdt><w:sdtPr><w:id w:val="771"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
const link = (inner: string) => `<w:hyperlink w:anchor="top">${inner}</w:hyperlink>`;

/** What can stand between words, and how {@link view} draws it. */
const THINGS: Record<string, [xml: string, drawn: string]> = {
  words: [t('mid'), 'mid'],
  'an equation': [X, '(x=1)'],
  'a fraction and a root': [math(FRACTION + letter('+') + ROOT), '(f[pq]+rad[s])'],
  'a display equation': [`<m:oMathPara>${X}</m:oMathPara>`, '(x=1)'],
  'an equation between words of another direction': [`<w:dir w:val="rtl">${t('ab')}${X}${t('cd')}</w:dir>`, 'ab(x=1)cd'],
  'an equation in a control': [control(X), '<sdt (x=1)>'],
  'a field': [FIELD, '<field FIELD>'],
  'a simple field': [`<w:fldSimple w:instr=" AUTHOR ">${t('SIMPLE')}</w:fldSimple>`, '<field SIMPLE>'],
  'a picture in the line': [run(inline(`${DRAWING}/picture`, PICTURE)), '<pic>'],
  'a picture beside the text': [run(anchored(`${DRAWING}/picture`, PICTURE)), '<pic>'],
  'a shape': [shape(), '<wsp>'],
  'a text box': [shape(`<wps:txbx><w:txbxContent><w:p>${t('inbox')}</w:p></w:txbxContent></wps:txbx>`), '<wsp inbox>'],
  'a chart': [run(inline(`${DRAWING}/chart`, `<c:chart xmlns:c="${DRAWING}/chart" r:id="rId8"/>`)), '<chart>'],
  'a footnote mark': [run('<w:footnoteReference w:id="2"/>'), '<footnoteReference>'],
  'an endnote mark': [run('<w:endnoteReference w:id="2"/>'), '<endnoteReference>'],
  'a control': [control(t('control')), '<sdt control>'],
  'a symbol': [run('<w:sym w:font="Wingdings" w:char="F04A"/>'), '<sym>'],
  'a tab': [run('<w:tab/>'), '<tab>'],
  'a line break': [run('<w:br/>'), '<br>'],
  'a link': [link(t('link')), '<link link>'],
  'a hyphen that does not break': [run('<w:noBreakHyphen/>'), '<noBreakHyphen>'],
  'a soft hyphen': [run('<w:softHyphen/>'), '<softHyphen>'],
  'an old shape': [run('<w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" id="r1" style="width:30pt;height:30pt"/></w:pict>'), '<pict>'],
};
const FIELDS = ['a field', 'a simple field'];

const LEAVES = ['sym', 'tab', 'br', 'noBreakHyphen', 'softHyphen', 'footnoteReference', 'endnoteReference'];
/** The line between its words, with what is struck in braces. */
function view(line: string): string {
  return line
    .replace(/<w:pPr>.*?<\/w:pPr>|<wp:position[HV]\b.*?<\/wp:position[HV]>|<w:sdtPr>.*?<\/w:sdtPr>|<w:sdtEndPr>.*?<\/w:sdtEndPr>|<w:(?:delI|i)nstrText.*?<\/w:(?:delI|i)nstrText>|<mc:Fallback>.*?<\/mc:Fallback>/gs, '')
    .replace(/<w:pict\b.*?<\/w:pict>/gs, '⟨pict⟩')
    .replace(/<pic:pic\b.*?<\/pic:pic>/gs, '⟨pic⟩').replace(/<c:chart\b[^>]*>/g, '⟨chart⟩')
    .replace(/<wps:wsp\b.*?<\/wps:wsp>/gs, wsp => `⟨${`wsp ${wsp.replace(/<[^>]*>/g, '')}`.trim()}⟩`)
    .replace(new RegExp(`<w:(${LEAVES.join('|')})\\b[^>]*/>`, 'g'), '⟨$1⟩')
    .replace(/<w:fldChar w:fldCharType="begin"[^>]*>|<w:fldSimple\b[^>]*>/g, '⟨field ').replace(/<w:fldChar w:fldCharType="end"[^>]*>|<\/w:fldSimple>/g, '⟩')
    .replace(/<w:hyperlink\b[^>]*>/g, '⟨link ').replace(/<w:sdt>/g, '⟨sdt ').replace(/<\/w:(?:hyperlink|sdt)>/g, '⟩')
    .replace(/<m:oMath>/g, '(').replace(/<\/m:oMath>/g, ')').replace(/<m:(f|rad)>/g, '$1[').replace(/<\/m:(?:f|rad)>/g, ']')
    .replace(/<w:del\b[^>]*>/g, '{').replace(/<\/w:del>/g, '}').replace(/<[^>]*>/g, '').replaceAll('⟨', '<').replaceAll('⟩', '>')
    .replaceAll('{}', '').replaceAll('}{', '');
}

const note = (kind: string) => `<w:${kind}s ${NAMESPACES}><w:${kind} w:id="2"><w:p>${t('The note')}</w:p></w:${kind}></w:${kind}s>`;
const CHART = `<c:chartSpace xmlns:c="${DRAWING}/chart"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='), byte => byte.charCodeAt(0));
/** Where a line stands alone: each is a story of its own, with one line. */
const PLACES: Record<string, { part: string; story: RegExp; body?: (line: string) => string; lines?: (line: string) => Record<string, string> }> = {
  'a document of one line': { part: 'word/document.xml', story: /^body$/, body: line => line },
  'a cell of one line': { part: 'word/document.xml', story: /^body:/, body: line => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${line}</w:tc></w:tr></w:tbl><w:p w14:paraId="1A2B3C02">${t('Last')}</w:p>` },
  'a header of one line': { part: 'word/header1.xml', story: /^(?:hf|hdr)/, lines: line => ({ 'word/header1.xml': `<w:hdr ${NAMESPACES}>${line}</w:hdr>` }) },
  'a footnote of one line': { part: 'word/footnotes.xml', story: /^fn:/, body: () => `<w:p w14:paraId="1A2B3C02">${t('Body')}${run('<w:footnoteReference w:id="2"/>')}</w:p>`, lines: line => ({ 'word/footnotes.xml': `<w:footnotes ${NAMESPACES}><w:footnote w:id="2">${line}</w:footnote></w:footnotes>` }) },
};
function docx(line: string, place?: string): Uint8Array {
  const { body, lines } = PLACES[place ?? ''] ?? {};
  const paragraph = `<w:p w14:paraId="1A2B3C01">${line}</w:p>`, own = place ? lines?.(paragraph) ?? {} : {};
  const text = place ? body?.(paragraph) ?? `<w:p w14:paraId="1A2B3C02">${t('Last')}</w:p>` : `${paragraph}<w:p w14:paraId="1A2B3C02">${t('Last')}</w:p>`;
  const override = (name: string, type: string) => `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.${type}+xml"/>`;
  const relation = (id: number, type: string, target: string) => `<Relationship Id="rId${id}" Type="${R}/${type}" Target="${target}"/>`;
  const relations = (inner: string) => toBytes(`<Relationships xmlns="${O}/package/2006/relationships">${inner}</Relationships>`);
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${O}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>${override('document', 'wordprocessingml.document.main')}${override('footnotes', 'wordprocessingml.footnotes')}${override('endnotes', 'wordprocessingml.endnotes')}${override('chart1', 'drawingml.chart')}${override('header1', 'wordprocessingml.header')}</Types>`)],
    ['_rels/.rels', relations(relation(1, 'officeDocument', 'word/document.xml'))],
    ['word/_rels/document.xml.rels', relations(relation(5, 'footnotes', 'footnotes.xml') + relation(6, 'endnotes', 'endnotes.xml') + relation(7, 'image', 'p.png') + relation(8, 'chart', 'chart1.xml') + relation(9, 'header', 'header1.xml'))],
    ['word/document.xml', toBytes(`<w:document ${NAMESPACES}><w:body>${text}<w:sectPr><w:headerReference w:type="default" r:id="rId9"/></w:sectPr></w:body></w:document>`)],
    ['word/footnotes.xml', toBytes(note('footnote'))],
    ['word/endnotes.xml', toBytes(note('endnote'))],
    ['word/chart1.xml', toBytes(CHART)],
    ['word/p.png', PNG],
    ...Object.entries({ 'word/header1.xml': `<w:hdr ${NAMESPACES}><w:p/></w:hdr>`, ...own }).map(([name, xml]) => [name, toBytes(xml)] as const),
  ])));
}

async function opened(bytes: Uint8Array, shared: boolean): Promise<YrsSession> {
  readFieldsInChanges?.(!shared);
  const join = async (seed: boolean) => {
    const session = openedAsSet(await createYrsSession({ clientId: (clientId += 1) }));
    sessions.push(session);
    session.openDocx(bytes, seed);
    return session;
  };
  const first = await join(true);
  if (!shared) return first;
  const second = await join(false);
  second.loadState(first.encodeState());
  return second;
}
const save = async (session: YrsSession) => new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
const lineOf = (bytes: Uint8Array) => view(new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']).split(/<w:p [^>]*1A2B3C01"[^>]*>/)[1]!.split('</w:p><w:p ')[0]!);
const decide = (session: YrsSession, how: 'acceptChange' | 'rejectChange') => {
  for (let next = session.listRevisions()[0]; next; next = session.listRevisions()[0]) session[how]({ revisionId: next.revisionId });
};

describe('what somebody suggests to delete', () => {
  for (const shared of readFieldsInChanges ? [false, true] : [true]) {
    for (const [name, [xml, drawn]] of Object.entries(THINGS)) {
      for (const [ahead, behind] of [['a ', ' b'], ['', '']] as const) {
        it(`${name} ${ahead ? 'between words' : 'alone in its line'} stands struck in the file, and comes back or goes when it is opened again, ${shared ? 'shared' : 'one person alone'}`, async () => {
          const session = await opened(docx(`${ahead && t(ahead)}${xml}${behind && t(behind)}`), shared);
          const width = session.paragraphSpans('body')[0]!.length;
          const at = (offset: number) => ({ paraId: '1A2B3C01', offset });
          session.deleteRange({ story: 'body', start: at(ahead.length), end: at(width - behind.length) }, CY);
          const struck = await save(session);
          expect(lineOf(struck).replaceAll(/[{}]/g, '')).toBe(`${ahead}${drawn}${behind}`);
          expect(lineOf(struck)).toContain('{');
          decide(session, 'rejectChange');
          expect(lineOf(await save(session))).toBe(`${ahead}${drawn}${behind}`);
          if (shared && FIELDS.includes(name)) return;
          for (const [how, left] of [['rejectChange', `${ahead}${drawn}${behind}`], ['acceptChange', `${ahead}${behind}`]] as const) {
            const again = await opened(struck, shared);
            expect(again.listRevisions().length).toBeGreaterThan(0);
            decide(again, how);
            expect(again.listRevisions()).toHaveLength(0);
            expect(lineOf(await save(again))).toBe(left);
          }
        });
      }
    }

    for (const [place, { part, story: isStory }] of Object.entries(PLACES)) {
      for (const enters of [0, 1, 3]) {
        it(`an equation struck in ${place} stands struck in the file ${enters ? `after ${enters} Enter` : 'without another line'}, ${shared ? 'shared' : 'one person alone'}`, async () => {
          const lines = (bytes: Uint8Array) => view(new TextDecoder().decode(unzipContainer(bytes)[part]).split(/<w:p [^>]*1A2B3C01"[^>]*>/)[1]!.split(/<\/w:(?:tc|hdr|footnote|body)>|<w:sectPr/)[0]!.replaceAll('</w:p>', '|'));
          const storyOf = (session: YrsSession) => session.storyIds().find(id => isStory.test(id))!;
          const session = await opened(docx(`${t('a ')}${math(FRACTION)}${t(' b')}`, place), shared);
          const story = storyOf(session);
          session.deleteRange({ story, start: { paraId: '1A2B3C01', offset: 2 }, end: { paraId: '1A2B3C01', offset: 3 } }, CY);
          for (let time = 0; time < enters; time += 1) session.splitParagraph({ story, paraId: session.paragraphs(story).at(-1)!.paraId, offset: time ? 0 : 4 });
          const struck = await save(session);
          const behind = enters ? `${'|'.repeat(enters)}b|` : ' b|';
          expect(lines(struck)).toBe(`a (f[{pq}])${enters ? ' ' : ''}${behind}`);
          for (const [how, left] of [['rejectChange', '(f[pq])'], ['acceptChange', '']] as const) {
            const again = await opened(struck, shared);
            expect(again.listRevisions()).toHaveLength(1);
            decide(again, how);
            expect(lines(await save(again))).toBe(`a ${left}${enters ? ' ' : ''}${behind}`);
          }
        });
      }
    }

    it(`an equation somebody struck already stays theirs when it is struck again, ${shared ? 'shared' : 'one person alone'}`, async () => {
      const line = `${t('a ')}${math('<m:r><w:del w:id="31" w:author="Ada" w:date="2026-01-01T00:00:00Z"><m:t>x=1</m:t></w:del></m:r>')}${t(' b')}`;
      const session = await opened(docx(line), shared);
      session.deleteRange({ story: 'body', start: { paraId: '1A2B3C01', offset: 2 }, end: { paraId: '1A2B3C01', offset: 3 } }, CY);
      const struck = await save(session);
      const marks = new TextDecoder().decode(unzipContainer(struck)['word/document.xml']).match(/<w:del\b[^>]*>/g)!;
      expect(marks).toEqual(['<w:del w:id="31" w:author="Ada" w:date="2026-01-01T00:00:00Z">']);
      for (const [how, left] of [['rejectChange', 'a (x=1) b'], ['acceptChange', 'a  b']] as const) {
        const again = await opened(struck, shared);
        decide(again, how);
        expect(lineOf(await save(again))).toBe(left);
      }
    });

    it(`what was suggested for an equation inside a control stays as it is in the file, listed and to be decided, ${shared ? 'shared' : 'one person alone'}`, async () => {
      for (const [element, rejected, accepted] of [['del', 'a <sdt (x=1)> b', 'a <sdt > b'], ['ins', 'a <sdt > b', 'a <sdt (x=1)> b']] as const) {
        const inside = control(`<w:${element} w:id="31" w:author="Ada" w:date="2026-01-01T00:00:00Z">${X}</w:${element}>`);
        const session = await opened(docx(`${t('a ')}${inside}${t(' b')}`), shared);
        session.insertText({ story: 'body', paraId: '1A2B3C01', offset: 0 }, 'Z');
        const edited = await save(session);
        expect(new TextDecoder().decode(unzipContainer(edited)['word/document.xml'])).toContain(inside);
        for (const [how, left] of [['rejectChange', rejected], ['acceptChange', accepted]] as const) {
          const again = await opened(edited, shared);
          expect(again.listRevisions()).toHaveLength(1);
          decide(again, how);
          expect(again.listRevisions()).toHaveLength(0);
          expect(lineOf(await save(again))).toBe(`Z${left}`);
        }
      }
    });

    it(`words, a fraction, a sum and a root struck at once are one change of one person in the file, ${shared ? 'shared' : 'one person alone'}`, async () => {
      const sum = `<m:nary><m:naryPr><m:chr m:val="∑"/><m:ctrlPr/></m:naryPr><m:sub>${letter('i')}</m:sub><m:sup>${letter('n')}</m:sup><m:e>${letter('a')}</m:e></m:nary>`;
      const session = await opened(docx(`${t('one ')}${math(FRACTION)}${t(' two ')}${math(sum + ROOT)}${t(' three')}`), shared);
      const width = session.paragraphSpans('body')[0]!.length;
      session.deleteRange({ story: 'body', start: { paraId: '1A2B3C01', offset: 2 }, end: { paraId: '1A2B3C01', offset: width - 2 } }, CY);
      const struck = await save(session);
      const marks = new TextDecoder().decode(unzipContainer(struck)['word/document.xml']).match(/<w:del\b[^>]*>/g)!;
      expect(marks.length).toBeGreaterThan(10);
      expect(new Set(marks).size).toBe(1);
      expect(marks[0]).toContain('w:author="Cy" w:date="2026-03-03T00:00:00Z"');
      const again = await opened(struck, shared);
      again.acceptChange({ revisionId: again.listRevisions()[0]!.revisionId });
      expect(again.listRevisions()).toHaveLength(0);
      expect(lineOf(await save(again))).toBe('onee');
    });
  }
});
