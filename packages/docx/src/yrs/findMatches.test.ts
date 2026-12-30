import { beforeAll, expect, mock, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { findBodyMatches } from './findMatches';
import { createYrsSession, type YrsLoc, type YrsSession } from './index';
import { readOutlineHeadings } from './sidebarReads';

const WASM = resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm');
beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(WASM))), 30_000);

const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const p = (content: string) => `<w:p>${content}</w:p>`;
const field = `<w:fldSimple w:instr=" PAGE ">${run('1')}</w:fldSimple>`;
const br = '<w:r><w:br/></w:r>';
const control = (content: string) =>
  `<w:sdt><w:sdtPr><w:tag w:val="control"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const note = '<w:r><w:footnoteReference w:id="1"/></w:r>';
const picture = `<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="picture"/>
  <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <pic:pic><pic:blipFill><a:blip r:embed="image"/></pic:blipFill></pic:pic>
  </a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const table = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
  <w:tr><w:tc>${p(run('cell'))}</w:tc></w:tr></w:tbl>`;

function docx(body: string): Uint8Array {
  const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const parts = new Map<string, Uint8Array>([
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>
      <Override PartName="/word/document.xml" ContentType="${type}.document.main+xml"/>
      <Override PartName="/word/footnotes.xml" ContentType="${type}.footnotes+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="doc" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="image" Type="${rel}/image" Target="media/image.png"/>
      <Relationship Id="notes" Type="${rel}/footnotes" Target="footnotes.xml"/></Relationships>`)],
    ['word/media/image.png', Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGNgYPj/HwADAgH/5ncLrgAAAABJRU5ErkJggg==', 'base64')],
    ['word/footnotes.xml', toBytes(`<w:footnotes xmlns:w="${w}"><w:footnote w:id="1">${p(run('note'))}</w:footnote></w:footnotes>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${w}" xmlns:r="${rel}"
      xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
      xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
      <w:body>${body}<w:sectPr/></w:body></w:document>`)],
  ]);
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

async function withBody(body: string, check: (session: YrsSession) => void) {
  const session = await createYrsSession({ clientId: 52003 });
  try {
    session.openDocx(docx(body), true);
    check(session);
  } finally {
    session.destroy();
  }
}

const options = { matchCase: false, matchWholeWord: false };
const display = (loc: YrsLoc) => loc.offset + 10;
const tail = run('tail');
const head = run('Head');

function hit(paraId: string, startOffset: number, endOffset: number, from: number, to: number) {
  return {
    paragraphIndex: 0, contentIndex: 0, startOffset, endOffset, text: 'tail',
    displayFrom: from + 10, displayTo: to + 10,
    yrsRange: { story: 'body', start: { paraId, offset: from }, end: { paraId, offset: to } },
  };
}

for (const [name, body, ranges, after] of [
  ['field', p(head + field + tail), [[4, 8, 5, 9]], 'Head[field]END'],
  ['line break', p(head + br + tail), [[4, 8, 5, 9]], 'Head[break]END'],
  ['inline control', p(head + control(run('value')) + tail), [[4, 8, 5, 9]], 'Head[sdt]END'],
  ['note reference', p(head + note + tail), [[4, 8, 5, 9]], 'Head[noteRef]END'],
  ['picture', p(head + picture + tail), [[4, 8, 5, 9]], 'Head[image]END'],
  ['two matches', p(tail + field + tail), [[0, 4, 0, 4], [4, 8, 5, 9]], 'END[field]END'],
  ['items on both sides', p(field + tail + br), [[0, 4, 1, 5]], '[field]END[break]'],
  ['emoji', p(run('😀') + field + tail), [[2, 6, 3, 7]], '😀[field]END'],
  ['table', table + p(tail), [[0, 4, 1, 5]], '[table]END'],
  ['block control', control(p(run('value'))) + p(tail), [[0, 4, 1, 5]], '[blockSdt]END'],
  ['plain text', p(head + tail), [[4, 8, 4, 8]], 'HeadEND'],
] as const) {
  test(`find and replace preserves surrounding content: ${name}`, () => withBody(body, (session) => {
    const [{ paraId }] = session.paragraphs('body');
    const matches = findBodyMatches(session, display, 'tail', options);
    expect(matches).toEqual(ranges.map(([start, end, from, to]) => hit(paraId, start, end, from, to)));
    for (const match of matches.reverse()) session.replaceRange(match.yrsRange, 'END');
    const content = session.storySegments('body').map((segment) => {
      if (segment.kind === 'text') return segment.text;
      return segment.kind === 'embed' ? `[${segment.embedKind}]` : '¶';
    });
    expect(content.join('')).toBe(after + '¶');
  }));
}

test('a match across a field includes the field in its range', () =>
  withBody(p(run('ta') + field + run('il')), (session) => {
    const [{ paraId }] = session.paragraphs('body');
    expect(findBodyMatches(session, display, 'tail', options)).toEqual([hit(paraId, 0, 4, 0, 5)]);
  }));

const contents = (number: string) => `<w:hyperlink w:anchor="_Toc1">${run('Intro')}<w:r><w:tab/></w:r>
  <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGEREF _Toc1 \\h </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(number)}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:hyperlink>`;

for (const [query, text, ranges] of [
  ['12', 'Intro\t12', [[6, 8, 6, 7]]],
  ['Intro\t12', 'Intro\t12', [[0, 8, 0, 7]]],
  ['1', 'Intro\t12', []],
  ['2', 'Intro\t12', []],
  ['12tail', 'Intro\t12tail', [[6, 12, 6, 11]]],
  ['tail', 'Intro\t12tail12', [[8, 12, 7, 11]]],
  ['12', 'Intro\t12tail12', [[6, 8, 6, 7], [12, 14, 11, 13]]],
] as const) {
  test(`a page number in a contents line is found whole: ${query} in ${text}`, () =>
    withBody(p(contents('12') + run(text.slice(8))), (session) => {
      const [{ paraId }] = session.paragraphs('body');
      expect(session.paragraphs('body').map((entry) => entry.text)).toEqual([text]);
      expect(findBodyMatches(session, display, query, options)).toEqual(ranges.map(([start, end, from, to]) =>
        ({ ...hit(paraId, start, end, from, to), text: query })));
    }));
}

test('the outline shows the page number a heading holds in a link', () =>
  withBody(p(`<w:pPr><w:outlineLvl w:val="0"/></w:pPr>${contents('12')}`), (session) => {
    expect(readOutlineHeadings(session, session.version())!.map(({ text }) => text)).toEqual(['Intro\t12']);
  }));

function trackedReader(session: YrsSession) {
  return {
    paragraphs: session.paragraphs,
    storyLength: mock(session.storyLength),
    paragraphSpans: mock(session.paragraphSpans),
    paragraphSegments: mock(session.paragraphSegments),
    storySegments: mock(session.storySegments),
  };
}

test('matches in a plain body need neither spans nor segments', () =>
  withBody(p(tail) + p('') + p(run('😀') + tail), (session) => {
    const reader = trackedReader(session);
    const paragraphs = session.paragraphs('body');
    expect(findBodyMatches(reader, display, 'tail', options)).toEqual([
      hit(paragraphs[0].paraId, 0, 4, 0, 4),
      { ...hit(paragraphs[2].paraId, 2, 6, 2, 6), paragraphIndex: 2 },
    ]);
    expect(reader.storyLength).toHaveBeenCalledTimes(1);
    expect(reader.paragraphSpans).not.toHaveBeenCalled();
    expect(reader.paragraphSegments).not.toHaveBeenCalled();
    expect(reader.storySegments).not.toHaveBeenCalled();
  }));

test('no segment read for a miss or a match in a plain paragraph', () =>
  withBody(p(head + field) + p(tail), (session) => {
    const reader = trackedReader(session);
    expect(findBodyMatches(reader, display, 'absent', options)).toEqual([]);
    expect(reader.storyLength).not.toHaveBeenCalled();
    expect(reader.paragraphSpans).not.toHaveBeenCalled();
    expect(findBodyMatches(reader, display, 'tail', options)).toEqual([
      { ...hit(session.paragraphs('body')[1].paraId, 0, 4, 0, 4), paragraphIndex: 1 },
    ]);
    expect(reader.paragraphSpans).toHaveBeenCalledTimes(1);
    expect(reader.paragraphSegments).not.toHaveBeenCalled();
    expect(reader.storySegments).not.toHaveBeenCalled();
  }));

test('only matched paragraphs with items need their segments', () =>
  withBody(p(head + field) + p(tail + br + tail) + p(tail), (session) => {
    const reader = trackedReader(session);
    const [, mixed, plain] = session.paragraphs('body');
    expect(findBodyMatches(reader, display, 'tail', options)).toEqual([
      { ...hit(mixed.paraId, 0, 4, 0, 4), paragraphIndex: 1 },
      { ...hit(mixed.paraId, 4, 8, 5, 9), paragraphIndex: 1 },
      { ...hit(plain.paraId, 0, 4, 0, 4), paragraphIndex: 2 },
    ]);
    expect(reader.paragraphSegments.mock.calls).toEqual([['body', mixed.paraId]]);
    expect(reader.storySegments).not.toHaveBeenCalled();
  }));

test('readers without storyLength still use spans and story segments', () =>
  withBody(p(field + tail), (session) => {
    const reader = { ...trackedReader(session), storyLength: undefined };
    const [{ paraId }] = session.paragraphs('body');
    expect(findBodyMatches(reader, display, 'tail', options)).toEqual([hit(paraId, 0, 4, 1, 5)]);
    expect(reader.paragraphSpans).toHaveBeenCalledTimes(1);
    expect(reader.paragraphSegments).not.toHaveBeenCalled();
    expect(reader.storySegments).toHaveBeenCalledTimes(1);
  }));

test('one segment read covers multiple matches and paragraphs with the same id', () =>
  withBody(p(tail + field + tail) + p(br + tail), (session) => {
    const paraId = 'shared';
    const reader = {
      ...trackedReader(session),
      paragraphs: () => session.paragraphs('body').map((entry) => ({ ...entry, paraId })),
      paragraphSpans: mock(() => session.paragraphSpans('body').map((entry) => ({ ...entry, paraId }))),
      storySegments: mock(() => session.storySegments('body').map((segment) =>
        segment.kind === 'pilcrow' ? { ...segment, paraId } : segment
      )),
    };
    expect(findBodyMatches(reader, display, 'tail', options)).toEqual([
      hit(paraId, 0, 4, 0, 4),
      hit(paraId, 4, 8, 5, 9),
      { ...hit(paraId, 0, 4, 1, 5), paragraphIndex: 1 },
    ]);
    expect(reader.paragraphSpans).toHaveBeenCalledTimes(1);
    expect(reader.paragraphSegments).not.toHaveBeenCalled();
    expect(reader.storySegments).toHaveBeenCalledTimes(1);
  }));
