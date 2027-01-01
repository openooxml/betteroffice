import { describe, expect, test } from 'bun:test';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { createResidentEngineSession } from './residentEngineSession';

const OFFICE = 'http://schemas.openxmlformats.org';
const RELATIONS = `${OFFICE}/officeDocument/2006/relationships`;
const NAMESPACES =
  `xmlns:w="${OFFICE}/wordprocessingml/2006/main" xmlns:r="${RELATIONS}" ` +
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const WAYS = ['alone', 'in a shared document', 'in the editor'] as const;
type Way = (typeof WAYS)[number];

const line = (text: string, id: string) =>
  `<w:p w14:paraId="${id}"><w:r><w:t>${text}</w:t></w:r></w:p>`;
const table = (held: string) =>
  '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr>' +
  `<w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${held}</w:tc></w:tr></w:tbl>`;
const BODIES = {
  'a table': line('Title', '10000001') + table(line('one', '10000002')),
  'a table without paragraph ids': (
    line('Title', '10000001') + table(line('one', '10000002'))
  ).replace(/ w14:paraId="\w+"/g, ''),
  'two tables': table(line('one', '10000002')) + table(line('two', '10000003')),
  'a control around a table': `${line('Title', '10000001')}<w:sdt><w:sdtPr><w:id w:val="9"/></w:sdtPr><w:sdtContent>${table(line('one', '10000002'))}</w:sdtContent></w:sdt>`,
};

const word = (name: string, kind: string) =>
  `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;

function document(body: string, header?: string) {
  const story = header === undefined ? '' : word('header1', 'header');
  const reference =
    header === undefined ? '' : '<w:headerReference w:type="default" r:id="rId8"/>';
  const parts: Record<string, string> = {
    '[Content_Types].xml': `<Types xmlns="${OFFICE}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${word('document', 'document.main')}${story}</Types>`,
    '_rels/.rels': `<Relationships xmlns="${OFFICE}/package/2006/relationships"><Relationship Id="rId1" Type="${RELATIONS}/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/document.xml': `<w:document ${NAMESPACES}><w:body>${body}<w:sectPr>${reference}</w:sectPr></w:body></w:document>`,
  };
  if (header !== undefined) {
    parts['word/header1.xml'] = `<w:hdr ${NAMESPACES}>${header}</w:hdr>`;
    parts['word/_rels/document.xml.rels'] =
      `<Relationships xmlns="${OFFICE}/package/2006/relationships"><Relationship Id="rId8" Type="${RELATIONS}/header" Target="header1.xml"/></Relationships>`;
  }
  return new Uint8Array(
    rezipPartsToArrayBuffer(
      new Map(Object.entries(parts).map(([path, xml]) => [path, toBytes(xml)]))
    )
  );
}

type Session = Pick<
  YrsSession,
  'deleteRange' | 'destroy' | 'insertText' | 'paragraphs' | 'splitParagraph'
>;
type Edit = (session: Session, story: string) => unknown;
/** What reads the lines: the editor's session has a reader of its own. */
const reader = (session: Session) =>
  (session as { geometryReader?: Pick<YrsSession, 'paragraphSpans' | 'storyIds'> }).geometryReader ??
  (session as YrsSession);
/** The end of the `back`th line from the end. */
function end(session: Session, story: string, back = 1) {
  const { paraId } = session.paragraphs(story).at(-back)!;
  const { length } = reader(session).paragraphSpans(story).find((span) => span.paraId === paraId)!;
  return { story, paraId, offset: length };
}
const enter: Edit = (session, story) => session.splitParagraph(end(session, story));
const backspace: Edit = (session, story) => {
  const at = end(session, story);
  const { text } = session.paragraphs(story).at(-1)!;
  const start = text ? { ...at, offset: at.offset - 1 } : end(session, story, 2);
  session.deleteRange({ story, start, end: at });
};
const letter: Edit = (session, story) => session.insertText(end(session, story), 'x');
const EDITS: [string, Edit[]][] = [
  ['a letter, taken out', [letter, backspace]],
  ['Enter, taken back', [enter, backspace]],
  ['a letter and Enter, taken out', [letter, enter, backspace, backspace]],
  ['two times Enter, taken back', [enter, enter, backspace, backspace]],
];

const headerOf = (session: Session) =>
  reader(session)
    .storyIds()
    .find((story) => story !== 'body' && !/:r\d+c\d+/.test(story))!;

/** The parts after each of two saves of one session. */
async function saved(bytes: Uint8Array, way: Way, edits: Edit[], inHeader = false) {
  const open: { destroy(): void }[] = [];
  const run = (session: Session) => {
    for (const edit of edits) edit(session, inHeader ? headerOf(session) : 'body');
  };
  const xmlOf = (file: ArrayBuffer | Uint8Array) => {
    const parts = unzipContainer(new Uint8Array(file));
    const text = (name: string) => new TextDecoder().decode(parts[`word/${name}.xml`]);
    return { body: text('document'), header: text('header1') };
  };
  try {
    if (way === 'in the editor') {
      const session = await createResidentEngineSession();
      open.push(session);
      const host = session.openSourceDocx(bytes.slice(), { fieldsInChanges: true } as object);
      run(session as unknown as Session);
      const save = () => session.save(bytes.slice(), host, undefined, [], { full: false });
      return [xmlOf(await save()), xmlOf(await save())];
    }
    let session = await createYrsSession({ clientId: 5 });
    open.push(session);
    session.openDocx(bytes.slice(), true);
    if (way === 'in a shared document') {
      const state = session.encodeStateAsUpdate();
      session = await createYrsSession({ clientId: 6 });
      open.push(session);
      session.openDocx(bytes.slice(), false);
      session.loadState(state);
    }
    run(session);
    const save = async () => (await saveYrsDocx(session, { updateModifiedDate: false })).bytes;
    return [xmlOf(await save()), xmlOf(await save())];
  } finally {
    for (const session of open) session.destroy();
  }
}

const EMPTY = '<w:p(?: [^>]*)?(?:/>|>(?:<w:pPr/>)?</w:p>)';
/** `xml` has `before` as it was, an empty line behind it, and then `after`. */
function expectLineBehind(xml: string, before: string, after: string, line = EMPTY) {
  const [, behind] = xml.split(before);
  expect(behind).toMatch(new RegExp(`^${line}${after}`));
}

describe('a document that ends with', () => {
  for (const [name, body] of Object.entries(BODIES))
    for (const [edit, edits] of EDITS)
      for (const way of WAYS)
        test(`${name} is saved after ${edit}, ${way}`, async () => {
          for (const xml of await saved(document(body), way, edits))
            expectLineBehind(xml.body, `<w:body>${body}`, '<w:sectPr');
        });
});

const HEADER = line('Head', '10000005') + table(line('cell', '10000006'));
describe('with a header', () => {
  for (const [edit, edits] of EDITS)
    for (const way of WAYS)
      test(`that ends with a table, ${edit} there, ${way}`, async () => {
        const body = line('Title', '10000001');
        for (const xml of await saved(document(body, HEADER), way, edits, true)) {
          expectLineBehind(xml.header, HEADER, '</w:hdr>', `(?:${EMPTY})?`);
          expect(xml.body).toContain(`<w:body>${body}<w:sectPr`);
        }
      });
  for (const way of WAYS)
    test(`the header nobody edited and the body nobody edited stay as they were, ${way}`, async () => {
      const body = BODIES['a table'];
      for (const edits of [[], [letter]])
        for (const xml of await saved(document(body, HEADER), way, edits))
          expect(xml.header).toContain(`${HEADER}</w:hdr>`);
      for (const xml of await saved(document(body, HEADER), way, []))
        expect(xml.body).toContain(`<w:body>${body}<w:sectPr`);
    });
});
