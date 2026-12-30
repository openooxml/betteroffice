import { afterEach, expect, test } from 'bun:test';

import { unzipContainer } from '../wasm/opc';
import { makeDocx, TARGET } from './__fixtures__/structureKeptDocx';
import { fieldsInChangesSessions, readingFieldsInChanges } from './fieldsInChanges';
import { readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const run = (content: string) => `<w:r>${content}</w:r>`;
const text = (value: string) => run(`<w:t xml:space="preserve">${value}</w:t>`);
const mark = (kind: string, data = '') => run(data ? `<w:fldChar w:fldCharType="${kind}">${data}</w:fldChar>` : `<w:fldChar w:fldCharType="${kind}"/>`);
const DATA = '<w:fldData xml:space="preserve">QUFB</w:fldData>';
const citation = (data = DATA) => mark('begin', data) + run('<w:instrText xml:space="preserve"> ADDIN EN.CITE </w:instrText>') + mark('separate') + text('(1)') + mark('end');
const struck = (content: string) => `<w:del w:id="7" w:author="Ada" w:date="2026-01-01T00:00:00Z">${content
  .replaceAll('<w:t ', '<w:delText ').replaceAll('</w:t>', '</w:delText>').replaceAll('w:instrText', 'w:delInstrText')}</w:del>`;
const line = (content: string) => `<w:p>${content}</w:p>`;
const UNTOUCHED = line(`${text('Last ')}${citation()}<w:smartTag w:uri="urn:x" w:element="place">${text('Place')}</w:smartTag>`);
const COMMENTED = line(`<w:commentRangeStart w:id="1"/>${text('Noted')}<w:commentRangeEnd w:id="1"/>${run('<w:commentReference w:id="1"/>')}`);
const typedIn = {
  'a comment': COMMENTED,
  'a page break': line(text('Before') + run('<w:br w:type="page"/>') + text('after')),
};
const count = (xml: string, pattern: RegExp) => (xml.match(pattern) ?? []).length;
const MARKS = [/<w:commentRangeStart /g, /<w:commentRangeEnd /g, /<w:commentReference /g, /<w:br w:type="page"\/>/g, /"begin"/g, /"separate"/g, /"end"/g];

/** The words and the breaks of `xml` in order, whatever paragraph they stand in. */
const reads = (xml: string) => [...xml.matchAll(/<w:(?:t|delText)(?: [^>]*)?>([^<]*)|<w:br w:type="(page|column)"\/>/g)].map(([, words, kind]) => words ?? `[${kind}]`).join('');

const sessions: YrsSession[] = [];
afterEach(() => { for (const session of sessions.splice(0)) session.destroy(); });

/** The text after every change was decided and somebody typed in the last line. */
async function decided(body: string, decision: 'accept' | 'reject', alone: boolean, beside: (session: YrsSession) => void = () => {}) {
  const bytes = makeDocx(body, `<w:comment w:id="1" w:author="Ben">${line(text('Why?'))}</w:comment>`);
  const session = await createYrsSession();
  sessions.push(session);
  if (alone) {
    readingFieldsInChanges(() => session.openDocx(bytes, true));
    fieldsInChangesSessions.add(session);
  } else session.openDocx(bytes, true);
  for (const revisionId of new Set(session.listRevisions().map(revision => revision.revisionId))) session[`${decision}Change`]({ revisionId });
  beside(session);
  session.insertText({ story: 'body', paraId: session.paragraphs('body').at(-1)!.paraId, offset: 0 }, 'q');
  const saved = await saveYrsDocx(session, { updateModifiedDate: false });
  const documentOf = (file: Uint8Array) => new TextDecoder().decode(unzipContainer(file)['word/document.xml']);
  return { before: documentOf(bytes), after: documentOf(new Uint8Array(saved.bytes)), saved };
}

for (const [thing, last] of Object.entries(typedIn)) for (const decision of ['accept', 'reject'] as const) {
  for (const data of [DATA, '']) {
    test.skipIf(!readFieldsInChanges)(`${decision}ing a struck citation ${data ? 'with' : 'without'} data and typing in a line with ${thing} keeps ${thing === 'a comment' ? 'the other lines' : 'every mark'}`, async () => {
      const { after } = await decided(line(text('See ') + struck(citation(data)) + text(' first.')) + UNTOUCHED + last, decision, true);
      if (thing === 'a comment') expect(after).toContain(UNTOUCHED);
      expect(after).toContain('q');
      expect(count(after, /ADDIN EN\.CITE/g)).toBe(decision === 'accept' ? 1 : 2);
      expect(MARKS.slice(0, 4).map(pattern => count(after, pattern))).toEqual(thing === 'a comment' ? [1, 1, 1, 0] : [0, 0, 0, 1]);
    });
  }
  for (const alone of [true, false]) {
    test.skipIf(alone && !readFieldsInChanges)(`${decision}ing words beside a citation and typing in a line with ${thing} keeps ${thing === 'a comment' ? 'the other lines' : 'every mark'}, ${alone ? 'alone' : 'shared'}`, async () => {
      const { before, after } = await decided(line(struck(text('old ')) + citation('') + text(' first.')) + UNTOUCHED + last, decision, alone);
      if (thing === 'a comment') expect(after).toContain(UNTOUCHED);
      expect(MARKS.map(pattern => count(after, pattern))).toEqual(MARKS.map(pattern => count(before, pattern)));
    });
    test.skipIf(alone && !readFieldsInChanges)(`${decision}ing words in a field that goes on in the next line keeps the field, with ${thing}, ${alone ? 'alone' : 'shared'}`, async () => {
      const contents = mark('begin') + run('<w:instrText xml:space="preserve"> TOC \\o </w:instrText>') + mark('separate');
      const { before, after } = await decided(line(contents + struck(text('old ')) + text('One')) + line(text('Two') + mark('end')) + UNTOUCHED + last, decision, alone);
      expect(MARKS.map(pattern => count(after, pattern))).toEqual(MARKS.map(pattern => count(before, pattern)));
      expect(reads(after)).toStartWith(`${decision === 'accept' ? '' : 'old '}OneTwoLast `);
    });
  }
}

const DECIDED = line(struck(text('old ')) + citation('') + text(' first.'));
const at = (session: YrsSession, start: string) => ({ story: 'body', paraId: session.paragraphs('body').find(paragraph => paragraph.text.startsWith(start))!.paraId, offset: 0 });
const inLine = (session: YrsSession, start: string, length: number) => {
  const { story, ...first } = at(session, start);
  return { story, start: first, end: { ...first, offset: length } };
};

test('new formatting that costs a smart tag is written, not left out', async () => {
  const { after, saved } = await decided(DECIDED + TARGET + UNTOUCHED + COMMENTED, 'accept', false, session => session.clearFormatting(inLine(session, 'Target', 6)));
  expect(after).not.toContain('snapToGrid');
  expect(after).not.toContain('old ');
  expect(saved.keptUnchanged).toBeUndefined();
});

test.each(['accept', 'reject'] as const)('%sing beside two lines with page breaks writes each break once', async (decision) => {
  const page = run('<w:br w:type="page"/>');
  const { before, after } = await decided(DECIDED + line(text('One') + run('<w:br/>') + page) + line(text('Two') + page + text('more')), decision, false,
    session => session.insertText(at(session, 'Two'), 'x'));
  expect(count(after, /<w:br w:type="page"\/>/g)).toBe(count(before, /<w:br w:type="page"\/>/g));
});

test.each(['accept', 'reject'] as const)('%sing with a page break in front of the commented line writes it once', async (decision) => {
  const broken = line(text('One') + run('<w:br/>') + run('<w:br w:type="page"/>'));
  const { before, after } = await decided(DECIDED + broken + COMMENTED, decision, false);
  expect(MARKS.map(pattern => count(after, pattern))).toEqual(MARKS.map(pattern => count(before, pattern)));
});

test.each([['accept', 'page'], ['reject', 'page'], ['accept', 'column'], ['reject', 'column']] as const)('%sing in a line that ends with a break like the next one keeps both in their place, with %s breaks', async (decision, kind) => {
  const end = run('<w:br/>') + run(`<w:br w:type="${kind}"/>`);
  const { before, after } = await decided(line(struck(text('old ')) + citation('') + text(' first.') + end) + line(text('One') + end) + line(text('Two')) + COMMENTED, decision, false);
  expect(reads(after)).toBe(reads(before).replace('old ', decision === 'accept' ? '' : 'old ').replace('Noted', 'qNoted'));
});

const END = run('<w:br/>') + run('<w:br w:type="page"/>');
const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
test.each([
  ['footnote', line(run('<w:footnoteReference w:id="2"/>') + END)],
  ['endnote', line(run('<w:endnoteReference w:id="2"/>') + END)],
  ['picture', line(run('<w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" style="width:9pt;height:9pt"/></w:pict>') + END)],
  ['symbol', line(run('<w:sym w:font="Wingdings" w:char="F04A"/>') + END)],
  ['formula', line(`<m:oMath ${M}><m:r><m:t>x</m:t></m:r></m:oMath>` + END)],
])('a %s alone between two page breaks stays between them', async (_what, alone) => {
  const { before, after } = await decided(DECIDED.replace('</w:p>', `${END}</w:p>`) + alone + line(text('Two')) + COMMENTED, 'accept', false);
  const places = (xml: string) => [...xml.matchAll(/<w:br w:type="page"\/>|<w:(?:foot|end)noteReference |<w:(?:pict|drawing)>|<w:sym |<m:oMath[ >]|<w:t(?: [^>]*)?>[^<]*/g)]
    .map(([part]) => /^<w:(?:pict|drawing)>$/.test(part) ? 'picture' : part.startsWith('<m:oMath') ? 'formula' : part.replace(/<w:t(?: [^>]*)?>/, '')).join('|');
  expect(places(after)).toBe(places(before).replace('Noted', 'q|Noted'));
});

test.each([
  ['its alignment', { alignment: 'center' }, '<w:jc w:val="center"/>'],
  ['its list level', { numPr: { numId: 1, ilvl: 2 } }, '<w:ilvl w:val="2"/>'],
] as const)('another line that changed %s in the same save is written too', async (_what, attrs, written) => {
  const middle = `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${text('Middle')}</w:p>`;
  const { after } = await decided(DECIDED + middle + UNTOUCHED + COMMENTED, 'accept', false, session => session.setParagraphAttrs(inLine(session, 'Middle', 0), attrs));
  expect(after).toContain(UNTOUCHED);
  expect(after).toContain(written);
  expect(after).not.toContain('old ');
});
