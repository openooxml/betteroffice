import { describe, expect, test } from 'bun:test';
import { rezipContainer, unzipContainer } from '../wasm/opc';
import { toBytes } from '../docx/rezip/parts';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { SAVE_PATHS, W, W14, documentXml, setupStructuralPackageSaves, structuralFixture } from './structuralSaveTestSupport';

const save = setupStructuralPackageSaves();
const root = `<w:document xmlns:w="${W}" xmlns:w14="${W14}">`;
let paraId = 0;
const paragraph = (text = '', properties = '') =>
  `<w:p w14:paraId="${(++paraId).toString(16).toUpperCase().padStart(8, '0')}">${properties}${text && `<w:r><w:t>${text}</w:t></w:r>`}</w:p>`;
const cell = (content: string, properties = '') =>
  `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/>${properties}</w:tcPr>${content}</w:tc>`;
const row = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`;
const changedRow = (change: string, content: string) => `<w:tr><w:trPr>${change}</w:trPr>${content}</w:tr>`;
const table = (...rows: string[]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>${rows.join('')}</w:tbl>`;
const FIELD = `<w:p w14:paraId="0A000001"><w:r><w:fldChar w:fldCharType="begin"><w:fldData xml:space="preserve">AAAA</w:fldData></w:fldChar></w:r>` +
  '<w:r><w:instrText xml:space="preserve"> ADDIN X </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>field</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
const restart = '<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>';
const on = '<w:gridSpan w:val="2"/><w:vMerge/>';
const look = '<w:tcBorders><w:bottom w:val="single" w:sz="24" w:space="0" w:color="FF0000"/></w:tcBorders><w:shd w:val="clear" w:color="auto" w:fill="00FF00"/>';
const OWNER = row(cell(paragraph('merged'), restart + look));
const COVERED = row(cell(paragraph('', '<w:pPr><w:jc w:val="center"/></w:pPr>') + paragraph(),
  `${on}${look}<w:noWrap/>`));
const PLAIN = row(cell(paragraph('left')), cell(paragraph('right')));

function docx(body: string): Uint8Array {
  const parts = unzipContainer(structuralFixture(root));
  parts['word/document.xml'] = toBytes(`${root}<w:body>${body}</w:body></w:document>`);
  return rezipContainer(parts);
}

type Engine = Parameters<Parameters<typeof save>[2]>[0];
const at = (index: number, column = 0) => ({ story: 'body', tableIndex: 0, row: index, column });
const insert = (index: number, side: 'above' | 'below') => (engine: Engine) =>
  void (engine as YrsSession).insertRow(at(index), side);
const remove = (index: number, column = 0) => (engine: Engine) =>
  void engine.deleteRow({ anchor: at(index, column), head: at(index, column) });
const splitParagraph = (text: string) => (engine: Engine) => {
  const session = engine as YrsSession;
  for (const story of session.storyIds()) for (const { paraId: id } of session.paragraphs(story)) {
    if (session.paragraphSegments(story, id!)?.some((segment) => 'text' in segment && segment.text === text)) {
      session.splitParagraph({ story, paraId: id!, offset: 2 });
      return;
    }
  }
  throw new Error(`no paragraph ${text}`);
};

describe.each([...SAVE_PATHS])('%s: a merge over whole rows', (path) => {
  test.each([
    ['a row inserted above', insert(0, 'above'), [OWNER, COVERED, PLAIN], 4],
    ['a row inserted below', insert(0, 'below'), [OWNER, COVERED, PLAIN], 4],
    ['a row inserted at the end', insert(2, 'below'), [OWNER, COVERED, PLAIN], 4],
    ['the last row deleted', remove(2), [OWNER, COVERED], 2],
    ['the merged rows deleted', remove(0), [PLAIN], 1],
    ['a paragraph split in the merged cell', splitParagraph('merged'), [COVERED, PLAIN], 3],
    ['a paragraph split in another cell', splitParagraph('left'), [OWNER, COVERED], 3],
    ['a paragraph split before the table', splitParagraph('before'), [OWNER, COVERED, PLAIN], 3],
  ] as const)('%s leaves the other rows and the rest of the document as they were', async (_, edit, kept, rows) => {
    const source = docx(paragraph('before') + FIELD + table(OWNER, COVERED, PLAIN) + paragraph('after'));
    const xml = documentXml(await save(path, source, edit));
    expect(xml).toContain(FIELD);
    for (const source of kept) expect(xml).toContain(source);
    if (kept.length > 1 && kept[0] === OWNER) expect(xml).toContain(OWNER + COVERED);
    expect(xml.match(/<w:tr>/g)).toHaveLength(rows);
  });

  test.each([
    ['the row where one of them ends', [row(cell(paragraph('A'), '<w:vMerge w:val="restart"/>'), cell(paragraph('B'), '<w:vMerge w:val="restart"/>')),
      row(cell(paragraph(), '<w:vMerge/>'), cell(paragraph(), '<w:vMerge/>')), row(cell(paragraph(), '<w:vMerge/>'), cell(paragraph('right')))], remove(1, 1)],
    ['the row where one of them starts', [row(cell(paragraph('A'), '<w:vMerge w:val="restart"/>'), cell(paragraph('right'))),
      row(cell(paragraph(), '<w:vMerge/>'), cell(paragraph('B'), '<w:vMerge w:val="restart"/>')), row(cell(paragraph(), '<w:vMerge/>'), cell(paragraph(), '<w:vMerge/>'))], remove(2, 1)],
  ] as const)('of uneven merges, deleting %s keeps the rest of the document', async (_, rows, edit) => {
    const source = docx(paragraph('before') + FIELD + table(...rows) + paragraph('after'));
    expect(documentXml(await save(path, source, edit))).toContain(FIELD);
  });
});

test.each([
  ['a row covered whole that has borders and shading of its own', [row(cell(paragraph('merged'), restart)), COVERED, PLAIN]],
  ['a row covered whole that looks like the merged cell', [OWNER, COVERED, PLAIN]],
] as const)('%s keeps its borders and shading when the whole document is written', async (_, rows) => {
  const xml = documentXml(await save('main-thread (hybrid and in-thread)', docx(table(...rows)), (engine) => void (engine as YrsSession).insertColumn(at(2, 1), 'right')));
  const covered = xml.split('<w:tr>')[2]!;
  for (const color of ['w:color="FF0000"', 'w:fill="00FF00"']) expect(covered).toContain(color);
});

const ann = (name: string, id: number, content = '') => `<w:${name} w:id="${id}" w:author="Ann" w:date="2026-01-01T00:00:00Z"${content ? `>${content}</w:${name}>` : '/>'}`;
const markup = (properties: string) => row(cell(paragraph('', `<w:pPr>${properties}</w:pPr>`), on + look));
function resolveOnly(session: YrsSession, accept: boolean) {
  const revisions = session.listRevisions();
  expect(revisions).toHaveLength(1);
  for (const { revisionId } of revisions) {
    if (accept) session.acceptChange({ revisionId });
    else session.rejectChange({ revisionId });
  }
  expect(session.listRevisions()).toHaveLength(0);
}

test.each([
  ['inserted paragraph mark', `<w:rPr>${ann('ins', 7)}</w:rPr>`],
  ['deleted paragraph mark', `<w:rPr>${ann('del', 7)}</w:rPr>`],
  ['paragraph format', `<w:jc w:val="center"/>${ann('pPrChange', 7, '<w:pPr/>')}`],
])('a tracked %s in a covered row is listed, accepted and rejected', async (_, properties) => {
  for (const accept of [true, false]) {
    const session = await createYrsSession();
    try {
      session.openDocx(docx(paragraph('before') + table(OWNER, markup(properties), PLAIN) + paragraph('after')), true);
      resolveOnly(session, accept);
      expect(documentXml((await saveYrsDocx(session)).bytes)).not.toMatch(/<w:(?:ins|del|pPrChange)\b/);
    } finally {
      session.destroy();
    }
  }
});

test.each([
  ['deletion of the first row', changedRow(ann('del', 7), cell(paragraph('merged'), restart + look)) + COVERED, true],
  ['insertion of the covered row', OWNER + changedRow(ann('ins', 7), cell(paragraph(), on + look)), false],
])('resolving a tracked %s of a merge over whole rows keeps the rest of the document', async (_, rows, accept) => {
  const session = await createYrsSession();
  try {
    session.openDocx(docx(paragraph('before') + FIELD + table(rows, PLAIN) + paragraph('after')), true);
    resolveOnly(session, accept);
    const xml = documentXml((await saveYrsDocx(session)).bytes);
    expect(xml).toContain(FIELD);
    expect(xml.match(/<w:tr>/g)).toHaveLength(2);
  } finally {
    session.destroy();
  }
});

test.each([
  ['the same', look, look],
  ['a different top', look, ''],
  ['a different bottom', '', look],
])('two whole rows with %s borders and shading stay merged after merging, saving and opening', async (_, top, bottom) => {
  const session = await createYrsSession();
  const reopened = await createYrsSession();
  const spans = (from: YrsSession) => (from.yrsBlocksForStory('body') as unknown as { kind: string; rows: { cells: { rowSpan?: number }[] }[] }[])
    .find(({ kind }) => kind === 'table')!.rows.map(({ cells }) => cells.map(({ rowSpan }) => rowSpan ?? 1));
  try {
    session.openDocx(docx(table(row(cell(paragraph('A'), top), cell(paragraph('B'), top)), row(cell(paragraph('C'), bottom), cell(paragraph('D'), bottom)), PLAIN) + paragraph('after')), true);
    session.mergeCells({ anchor: at(0), head: at(1, 1) });
    const merged = [[2], [], [1, 1]];
    expect(spans(session)).toEqual(merged);
    reopened.openDocx((await saveYrsDocx(session)).bytes, true);
    expect(spans(reopened)).toEqual(merged);
  } finally {
    session.destroy();
    reopened.destroy();
  }
});
