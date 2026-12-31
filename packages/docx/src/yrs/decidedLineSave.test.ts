import { afterEach, expect, test } from 'bun:test';

import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { makeDocx, TARGET } from './__fixtures__/structureKeptDocx';
import { fieldsInChangesSessions, readingFieldsInChanges } from './fieldsInChanges';
import { readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';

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

/** `file` with an ID on each paragraph of its body, as Word writes them. */
function withIds(file: Uint8Array): Uint8Array {
  const parts = unzipContainer(file);
  let id = 0;
  parts['word/document.xml'] = toBytes(new TextDecoder().decode(parts['word/document.xml'])
    .replace('<w:document ', '<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ')
    .replaceAll('<w:p>', () => `<w:p w14:paraId="${(++id).toString().padStart(8, '0')}">`));
  return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts))));
}

/** The text after every change was decided and somebody typed in the last line. */
async function decided(body: string, decision: 'accept' | 'reject', alone: boolean, beside: (session: YrsSession) => void = () => {}, typed = true, ids = false, only?: string) {
  const plain = makeDocx(body, `<w:comment w:id="1" w:author="Ben">${line(text('Why?'))}</w:comment>`);
  const bytes = ids ? withIds(plain) : plain;
  const session = await createYrsSession();
  sessions.push(session);
  if (alone) {
    readingFieldsInChanges(() => session.openDocx(bytes, true));
    fieldsInChangesSessions.add(session);
  } else session.openDocx(bytes, true);
  for (const revisionId of new Set(session.listRevisions().map(revision => revision.revisionId))) if (!only || revisionId === only) session[`${decision}Change`]({ revisionId });
  beside(session);
  if (typed) session.insertText({ story: 'body', paraId: session.paragraphs('body').at(-1)!.paraId, offset: 0 }, 'q');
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

test.skipIf(!readFieldsInChanges).each(['page', 'column'])('a line of one space between two %s breaks keeps its place when the second break goes', async (kind) => {
  const end = run(`<w:br w:type="${kind}"/>`);
  const { after } = await decided(line(struck(citation()) + text(' first.') + run('<w:br/>') + end) + line(text(' ') + end) + line(text('Two')) + UNTOUCHED + COMMENTED, 'accept', true, (session) => {
    const { paraId } = at(session, 'Two');
    const line = { story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 1 } };
    session.deleteRange(line);
    session.applyParagraphStyle(line, 'Heading1');
  });
  expect(reads(after)).toContain(`first.[${kind}] Two`);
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

const PICT = line(run('<w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" style="width:9pt;height:9pt"/></w:pict>'));
test.each([
  ['a picture in the older notation', PICT],
  ['a tab set by the margin', line(`${text('Left')}${run('<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>')}${text('right')}`)],
  ['a space that its run keeps, in front of a note', line('<w:r xml:space="preserve"><w:t> </w:t><w:footnoteReference w:id="2"/></w:r>')],
  ['a field in a field', line(citation(DATA).replace(mark('separate'), citation('') + mark('separate')))],
  ['a comment around a line of one space', line(`<w:commentRangeStart w:id="1"/>${text(' ')}`) + line(`<w:commentRangeEnd w:id="1"/>${run('<w:commentReference w:id="1"/>')}${text('Behind')}`)],
])('%s is no reason to write the lines nobody touched', async (_what, beside) => {
  const { after } = await decided(DECIDED + beside + UNTOUCHED + (beside.includes('commentReference') ? line(text('Noted')) : COMMENTED), 'accept', false);
  expect(after).toContain(beside + UNTOUCHED);
});

const change = (kind: 'ins' | 'del', id: number) => `<w:${kind} w:id="${id}" w:author="Ada" w:date="2026-01-01T00:00:00Z"`;
/** A line that goes with its changes: a deleted one that is accepted, or an inserted one that is rejected. */
const goes = (decision: 'accept' | 'reject', content: string, properties = '') => {
  const kind = decision === 'accept' ? 'del' : 'ins';
  const held = decision === 'accept' ? struck(content) : `${change(kind, 7)}>${content}</w:ins>`;
  return `<w:p><w:pPr><w:rPr>${change(kind, 8)}/></w:rPr>${properties}</w:pPr>${held}</w:p>`;
};
const KEPT = line(`<w:bookmarkStart w:id="4" w:name="Mark"/>${text('Marked')}<w:bookmarkEnd w:id="4"/>`)
  + `<w:p><w:pPr><w:sectPr><w:pgSz w:w="15840" w:h="12240"/></w:sectPr></w:pPr>${text('Section')}</w:p>`;
const cell = (content: string) => `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`;

for (const decision of ['accept', 'reject'] as const) {
  const places: Record<string, (gone: string) => string> = {
    'between two lines': gone => line(text('One')) + gone + KEPT + UNTOUCHED + COMMENTED,
    'in front of all': gone => gone + line(text('One')) + KEPT + UNTOUCHED + COMMENTED,
    'in a cell': gone => cell(line(text('One')) + gone + line(text('Two'))) + KEPT + UNTOUCHED + COMMENTED,
  };
  for (const [place, body] of Object.entries(places)) for (const data of ['', DATA]) {
    test.skipIf(!readFieldsInChanges)(`${decision}ing a whole line with a field ${data && 'and its data '}${place} takes that line and ${data ? 'no other word' : 'nothing else'}`, async () => {
      const gone = goes(decision, text('gone ') + citation(data));
      const { before, after } = await decided(body(gone), decision, true, undefined, false);
      expect(before).toContain(gone);
      if (data) expect(reads(after)).toBe(reads(before.replace(gone, '')));
      else expect(after).toBe(before.replace(gone, ''));
    });
  }
  const reaching: Record<string, [string, string]> = {
    'the start of a bookmark': [goes(decision, `<w:bookmarkStart w:id="5" w:name="Far"/>${text('gone ')}${citation('')}`), line(text('Two') + '<w:bookmarkEnd w:id="5"/>')],
    'the end of a section': [goes(decision, text('gone ') + citation(''), '<w:sectPr><w:pgSz w:w="9000" w:h="9000"/></w:sectPr>'), line(text('Two'))],
    'the start of a field': [goes(decision, text('gone ') + mark('begin') + run('<w:instrText xml:space="preserve"> TOC </w:instrText>') + mark('separate')), line(text('Two') + mark('end'))],
  };
  for (const [what, [gone, next]] of Object.entries(reaching)) for (const alone of [true, false]) {
    test.skipIf(alone && !readFieldsInChanges)(`${decision}ing a whole line that holds ${what} keeps every other word, ${alone ? 'alone' : 'shared'}`, async () => {
      const { after } = await decided(line(text('One')) + gone + next + KEPT + UNTOUCHED + COMMENTED, decision, alone, undefined, false);
      expect(reads(after)).toBe('OneTwoMarkedSectionLast (1)PlaceNoted');
      expect(count(after, /<w:commentRangeStart /g)).toBe(1);
    });
  }
  test.skipIf(!readFieldsInChanges)(`${decision}ing a whole line in front of which a comment starts keeps the comment`, async () => {
    const gone = goes(decision, text('gone ') + citation('')).replace('</w:pPr>', '</w:pPr><w:commentRangeStart w:id="1"/>');
    const { after } = await decided(line(text('One')) + gone + line(`${text('Two')}<w:commentRangeEnd w:id="1"/>${run('<w:commentReference w:id="1"/>')}`) + KEPT + UNTOUCHED, decision, true, undefined, false);
    expect(reads(after)).toBe('OneTwoMarkedSectionLast (1)Place');
    expect([/<w:commentRangeStart /g, /<w:commentRangeEnd /g, /<w:commentReference /g].map(pattern => count(after, pattern))).toEqual([1, 1, 1]);
  });
  test.skipIf(!readFieldsInChanges)(`${decision}ing a whole line with a field beside a deleted comment takes the comment too`, async () => {
    const body = line(text('One')) + goes(decision, text('gone ') + citation('')) + KEPT + UNTOUCHED + COMMENTED;
    const remove = (session: Pick<YrsSession, 'applyRawOps'>) => session.applyRawOps('body', [{ op: 'removeComment', id: '1' }]);
    const { after } = await decided(body, decision, true, remove, false);
    const worker = (await residentWorkerFactory())(9701);
    const client = new DocxSourceWorkerClient(worker);
    const source = { bytes: makeDocx(body, `<w:comment w:id="1" w:author="Ben">${line(text('Why?'))}</w:comment>`), fieldsInChanges: true };
    try {
      await client.openSource(source);
      const engine = worker.sessions.at(-1)!;
      for (const revisionId of new Set(engine.geometryReader.listRevisions().map(revision => revision.revisionId))) engine[`${decision}Change`]({ revisionId });
      remove(engine);
      engine.markProjectionStories(engine.geometryReader.storyIds());
      const edited = new TextDecoder().decode(unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes))['word/document.xml']);
      for (const xml of [after, edited]) {
        expect(reads(xml)).toBe('OneMarkedSectionLast (1)PlaceNoted');
        expect(xml).not.toContain('<w:comment');
      }
    } finally {
      client.destroy();
    }
  });
  test.skipIf(!readFieldsInChanges)(`${decision}ing the last line with a field keeps every other line`, async () => {
    const { after } = await decided(KEPT + UNTOUCHED + goes(decision, text('gone ') + citation('')), decision, true, undefined, false);
    expect(after).toContain(KEPT + UNTOUCHED);
    expect(after).not.toContain('gone');
  });
}

for (const alone of [true, false]) for (const data of ['', DATA]) {
  const how = `${data && ' and its data'}, ${alone ? 'alone' : 'shared'}`;
  test.skipIf(alone && !readFieldsInChanges)(`deleting a line with a field${how} writes no line but the one it is joined to`, async () => {
    const { after } = await decided(line(text('One')) + line(text('gone ') + citation(data)) + KEPT + UNTOUCHED + COMMENTED, 'accept', alone, (session) => {
      const { story, ...start } = at(session, 'gone');
      session.deleteRange({ story, start, end: { paraId: at(session, 'Marked').paraId, offset: 0 } });
    }, false);
    expect(reads(after)).toBe('OneMarkedSectionLast (1)PlaceNoted');
    expect(after).toContain(line(text('One')));
    expect(after).toContain(KEPT.slice(KEPT.indexOf('</w:p>') + 6) + UNTOUCHED + COMMENTED);
    expect(count(after, /<w:bookmark(?:Start|End) /g)).toBe(2);
  });
  test.skipIf(alone && !readFieldsInChanges)(`joining a line with a field${how} to the one before it ${data ? 'keeps every other word' : 'writes no other line'}`, async () => {
    const { after } = await decided(line(text('One')) + line(text('two ') + citation(data)) + KEPT + UNTOUCHED + COMMENTED, 'accept', alone, (session) => {
      const { story, ...end } = at(session, 'two');
      session.deleteRange({ story, start: { paraId: at(session, 'One').paraId, offset: 3 }, end });
    }, false);
    expect(reads(after)).toBe('Onetwo (1)MarkedSectionLast (1)PlaceNoted');
    if (!data) expect(after).toContain(KEPT + UNTOUCHED);
  });
}

const FORM = mark('begin', '<w:ffData><w:name w:val="Text1"/><w:enabled/><w:calcOnExit w:val="0"/><w:textInput/></w:ffData>')
  + run('<w:instrText xml:space="preserve"> FORMTEXT </w:instrText>') + mark('separate') + text('form') + mark('end');
test.skipIf(!readFieldsInChanges).each(['accept', 'reject'] as const)('%sing a whole line with a form field takes that line and nothing else', async (decision) => {
  const gone = goes(decision, text('gone ') + FORM);
  const { before, after } = await decided(line(text('One')) + gone + KEPT + UNTOUCHED + COMMENTED, decision, true, undefined, false);
  expect(before).toContain(gone);
  expect(after).toBe(before.replace(gone, ''));
});

const OTHER = DATA.replace('QUFB', 'QkJC');
// Two lines, and from where in the first to where in the second somebody deletes.
const alike: Record<string, [string, number]> = {
  'a line in front of one that reads the same': [line(text('See ') + citation()) + line(text('See ') + citation(OTHER)), 0],
  'from behind the words of a line to behind those of the next': [line(text('See ') + citation()) + line(text('But ') + citation(OTHER)), 4],
  'the same in front of words both lines end with': [line(text('See ') + citation() + text(' too')) + line(text('But ') + citation(OTHER) + text(' too')), 4],
};
for (const [what, [lines, offset]] of Object.entries(alike)) for (const ids of [true, false]) for (const alone of [true, false]) {
  test.skipIf(alone && !readFieldsInChanges)(`deleting ${what} leaves no data of the citation that went, ${ids ? 'with' : 'without'} paragraph IDs, ${alone ? 'alone' : 'shared'}`, async () => {
    const { after } = await decided(line(text('One')) + lines + line(text('End')), 'accept', alone, (session) => {
      const [, first, second] = session.paragraphs('body').map(paragraph => paragraph.paraId) as [string, string, string];
      session.deleteRange({ story: 'body', start: { paraId: first, offset }, end: { paraId: second, offset } });
    }, false, ids);
    expect(count(after, /ADDIN EN\.CITE/g)).toBe(1);
    expect(after).not.toContain(DATA);
  });
}

const PAGE = run('<w:br w:type="page"/>');
// The model keeps the page break of such lines with the next one.
const FIRST = line(text('One') + END);
const hoisting = {
  'the first line': FIRST,
  'a line that ends with a suggested one': line(text('Intro')) + line(`${text('One')}<w:ins w:id="19" w:author="Ada" w:date="2026-01-01T00:00:00Z">${PAGE}</w:ins>`),
};
const LINKED = line(struck(text('old ')) + `<w:hyperlink w:anchor="a">${mark('begin')}${run('<w:instrText xml:space="preserve"> PAGEREF a </w:instrText>')}${mark('separate')}${text('7')}${mark('end')}</w:hyperlink>`);
for (const decision of ['accept', 'reject'] as const) {
  for (const [which, lines] of Object.entries(hoisting)) test(`${decision}ing beside a linked field writes the page break of ${which} once`, async () => {
    const tail = line(text('Before') + PAGE + text('after'));
    const { after } = await decided(lines + COMMENTED + LINKED + tail, decision, false, undefined, false, false, '7');
    expect(count(after, /<w:br w:type="page"\/>/g)).toBe(2);
    expect(after).not.toContain('<w:delText');
    expect(count(after, />old </g)).toBe(decision === 'reject' ? 1 : 0);
  });

  test(`${decision}ing a change keeps the other lines when an empty line stands between two page breaks`, async () => {
    const { after } = await decided(FIRST + line('') + line(PAGE + text('Two')) + DECIDED + UNTOUCHED + COMMENTED, decision, false);
    const order = [...after.matchAll(/>(One|Two)<|(w:type="page")|<\/w:p>|<w:p(?: [^>]*)?\/>/g)].map(([, words, page]) => words ?? (page ? '#' : '/')).join('');
    expect(order).toMatch(/^One\/?#\/+#Two[^#]*$/);
    expect(after).toContain(UNTOUCHED);
  });
}

test('deleting a deleted page break with the line behind it keeps the ordinary break that follows', async () => {
  const lines = line(text('A') + struck(PAGE)) + line(citation('') + PAGE) + line(text('B') + PAGE) + line(text('C'));
  const { after } = await decided(lines, 'accept', false, session => {
    const units = session.storySegments('body').flatMap(segment => segment.kind === 'text' ? [...segment.text].map(() => 'text') : [segment.kind === 'embed' ? segment.embedKind : segment.kind]);
    const first = units.indexOf('pageBreak'), end = units.indexOf('pilcrow', units.indexOf('field'));
    expect(first).toBeGreaterThan(0);
    session.applyRawOps('body', [{ op: 'delete', index: first, len: end - first + 1 }]);
  }, true, false, 'none');
  expect(after).not.toContain('EN.CITE');
  expect(after).toMatch(/>q[^<]*</);
  const kept = after.replace(/<w:del .*?<\/w:del>/g, '');
  expect(count(kept, /<w:br w:type="page"\/>/g)).toBe(2);
  expect(kept.indexOf('w:type="page"')).toBeLessThan(kept.indexOf('>B<'));
});

