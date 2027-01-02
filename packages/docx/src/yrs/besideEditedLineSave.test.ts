import { describe, expect, test } from 'bun:test';
import { parseDocx } from '../docx';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { createResidentEngineSession } from './residentEngineSession';

const run = (shown: string) => `<w:r><w:t xml:space="preserve">${shown}</w:t></w:r>`;
const mark = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
const field = (code: string, result: string) =>
  `${mark('begin')}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>${mark('separate')}${result}${mark('end')}`;
const link = (held: string) => `<w:hyperlink w:anchor="plan">${held}</w:hyperlink>`;
const bookmark = (id: number, held: string) =>
  `<w:bookmarkStart w:id="${id}" w:name="mark${id}"/>${held}<w:bookmarkEnd w:id="${id}"/>`;

/** An emoji as Word writes it. */
const EMOJI =
  '<w:r><w:rPr><mc:AlternateContent><mc:Choice Requires="w16se"/><mc:Fallback><w:rFonts w:ascii="Segoe UI Emoji"/></mc:Fallback></mc:AlternateContent></w:rPr>' +
  '<mc:AlternateContent><mc:Choice Requires="w16se"><w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F60A"/></mc:Choice><mc:Fallback><w:t>\u{1F60A}</w:t></mc:Fallback></mc:AlternateContent></w:r>';
/** A line nobody edits, with an emoji in a field and a bookmark in a link. */
const BESIDE =
  link(run('See ') + bookmark(31, run('there'))) + field('REF plan', run('Plan ') + EMOJI);

const ENTRY = link(run('Plan ') + field('PAGEREF plan \\h', run('7')));
const edited: Record<string, string> = {
  'a contents entry': ENTRY,
  'a line with a page number': field('PAGE', run('7')),
  'a contents entry behind a bookmark': bookmark(41, run('QQ')) + ENTRY,
  'a page number behind a page break':
    '<w:r><w:br w:type="page"/></w:r>' + field('PAGE', run('7')),
  'plain text': '',
};

type Session = Pick<
  YrsSession,
  | 'deleteRange'
  | 'destroy'
  | 'formatRange'
  | 'insertImage'
  | 'insertLineBreak'
  | 'insertText'
  | 'paragraphs'
  | 'splitParagraph'
  | 'storySegments'
>;
const at = (session: Session, line: number, offset: number) => ({
  story: 'body',
  paraId: session.paragraphs('body')[line]!.paraId,
  offset,
});
const PICTURE =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

const count = (xml: string, tag: string) => xml.split(tag).length - 1;
const textOf = (xml: string) => xml.replace(/<[^>]*>/g, '');
const boldIn = (line: string) =>
  [...line.matchAll(/<w:r>(.*?)<\/w:r>/gs)]
    .filter(([, held]) => held!.includes('<w:b/>'))
    .map(([, held]) => textOf(held!))
    .join('');

/** What goes into a line, and the element the saved line has for it. */
type Put = (session: Session, line: number, offset: number) => void;
const objects: Record<string, [put: Put, tag: string]> = {
  'a line break': [
    (session, line, offset) => session.insertLineBreak(at(session, line, offset)),
    '<w:br/>',
  ],
  'a picture': [
    (session, line, offset) =>
      session.insertImage(at(session, line, offset), { src: PICTURE, width: 10, height: 10 }),
    '<w:drawing>',
  ],
};

/** An edit of the second line, what to look at in the saved line, and what has to be there. */
type Act = [edit: (session: Session) => void, look: (line: string) => unknown, expected: unknown];
const putIn = (object: string): Act => {
  const [put, tag] = objects[object]!;
  return [(session) => put(session, 1, 2), (line) => count(line, tag), 1];
};
const acts: Record<string, Act> = {
  'a line break': putIn('a line break'),
  'a picture': putIn('a picture'),
  'letters deleted': [
    (session) =>
      session.deleteRange({ story: 'body', start: at(session, 1, 2), end: at(session, 1, 5) }),
    (line) => textOf(line).match(/^abc?/)?.[0],
    'ab',
  ],
  bold: [
    (session) =>
      session.formatRange(
        { story: 'body', start: at(session, 1, 0), end: at(session, 1, 2) },
        { bold: true }
      ),
    boldIn,
    'ab',
  ],
};

/** As the editor opens a document for one person, as a session by itself does, and as a guest. */
const WAYS = ['in the editor', 'alone', 'in a shared document'] as const;
const ways = WAYS.filter((way) => way !== 'in the editor' || readFieldsInChanges !== undefined);

const NAMESPACES =
  'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex" mc:Ignorable="w16se"';

const document = (line: string) =>
  written(
    `<w:p>${run('First')}</w:p><w:p>${run('abc')}${line}${run('jkl')}</w:p>` +
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p>${BESIDE}</w:p></w:tc></w:tr></w:tbl>` +
      `<w:p>${BESIDE.replaceAll('31', '32')}</w:p><w:p>${run('Last')}</w:p>`
  );

function written(content: string, comments = '') {
  const parts = unzipContainer(makeDocx(content, comments));
  const body = new TextDecoder().decode(parts['word/document.xml']);
  return new Uint8Array(
    rezipPartsToArrayBuffer(
      new Map([
        ...Object.entries(parts),
        ['word/document.xml', toBytes(body.replace('<w:document ', `<w:document ${NAMESPACES} `))],
      ])
    )
  );
}

/** The content of the lines of the file, by paragraph. */
const linesOf = (bytes: Uint8Array) =>
  new TextDecoder()
    .decode(unzipContainer(bytes)['word/document.xml'])
    .match(/<w:p[ >].*?<\/w:p>/gs)!
    .map((line) => line.slice(line.indexOf('>') + 1, -'</w:p>'.length));

async function saved(
  bytes: Uint8Array,
  way: (typeof WAYS)[number],
  edit: (session: Session) => void
) {
  const open: Session[] = [];
  try {
    if (way === 'in the editor') {
      const session = await createResidentEngineSession();
      open.push(session);
      const host = session.openSourceDocx(bytes.slice(), { fieldsInChanges: true } as object);
      edit(session);
      const { document } = (await parseDocx(bytes.slice().buffer, { preloadFonts: false })).package;
      return new Uint8Array(
        await session.save(bytes.slice(), host, undefined, document.comments ?? [], { full: false })
      );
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
    edit(session);
    return new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
  } finally {
    for (const session of open) session.destroy();
  }
}

describe('the lines beside an edited one stay as they were opened', () => {
  for (const [line, held] of Object.entries(edited))
    for (const [act, [edit, look, expected]] of Object.entries(acts).filter(
      // A contents entry takes no format.
      ([act]) => act !== 'bold' || !line.startsWith('a contents entry')
    ))
      for (const further of line.endsWith('a page break') ? [false] : [false, true])
        for (const way of ways)
          test(`${act} in ${line}${further ? ', and Enter in another' : ''}, ${way}`, async () => {
            const bytes = document(held);
            const before = linesOf(bytes);
            const after = linesOf(
              await saved(bytes, way, (session) => {
                edit(session);
                if (further) session.splitParagraph(at(session, 0, 2));
              })
            );
            expect(after.length).toBe(before.length + Number(further));
            expect(look(after[1 + Number(further)]!)).toEqual(expected);
            expect(after.slice(-3)).toEqual(before.slice(-3));
            for (const tag of ['<w:bookmarkStart ', '<w:bookmarkEnd '])
              expect(count(after.join(''), tag)).toBe(count(before.join(''), tag));
          });
});

describe('a line made bold stays bold where another line gets a picture', () => {
  const held: Record<string, string> = {
    'a smart tag and a page number': `<w:smartTag w:uri="urn:place" w:element="place">${run('Oslo')}</w:smartTag><w:fldSimple w:instr=" PAGE ">${run('7')}</w:fldSimple>`,
    'custom XML': `<w:customXml w:element="place">${run('Oslo')}</w:customXml>`,
  };
  const [put, tag] = objects['a picture']!;
  for (const [name, content] of Object.entries(held))
    for (const way of ways)
      test(`${name}, ${way}`, async () => {
        const bytes = await saved(document(`${content}<w:r><w:br/></w:r>`), way, (session) => {
          session.formatRange(
            { story: 'body', start: at(session, 1, 0), end: at(session, 1, 11) },
            { bold: true }
          );
          put(session, 0, 2);
        });
        const [other, line] = linesOf(bytes);
        expect(count(other!, tag)).toBe(1);
        expect(boldIn(line!)).toStartWith('abcOslo');
      });
});

describe('a word made bold stays bold beside what no patch writes', () => {
  /** What a run may hold by the schema and no patch of a line takes. */
  const held = [
    '<w:object w:dxaOrig="300" w:dyaOrig="300"><v:shape id="s1" style="width:15pt;height:15pt"/></w:object>',
    '<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>',
    '<w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/><w:hpsRaise w:val="18"/><w:hpsBaseText w:val="21"/><w:lid w:val="ja-JP"/></w:rubyPr><w:rt><w:r><w:t>a</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>b</w:t></w:r></w:rubyBase></w:ruby>',
    ...['pgNum', 'dayShort', 'monthShort', 'yearShort', 'dayLong', 'monthLong', 'yearLong'],
    ...['annotationRef', 'separator', 'continuationSeparator'],
  ].map((child) => (child.startsWith('<') ? child : `<w:${child}/>`));
  const tag = `<w:smartTag w:uri="urn:place" w:element="place">${run('Oslo')}</w:smartTag>`;
  for (const child of held)
    for (const [act, [put, mark]] of Object.entries(objects))
      for (const way of ways)
        test(`${child.match(/w:\w+/)![0]}, ${act} in another line, ${way}`, async () => {
          const bytes = written(
            `<w:p>${ENTRY}</w:p>` +
              `<w:p>${run('long where ')}<w:r>${child}</w:r>${run(' is ')}${tag}${run(' end')}</w:p><w:p>${run('Last')}</w:p>`
          );
          const [other, line] = linesOf(
            await saved(bytes, way, (session) => {
              put(session, 0, 2);
              session.formatRange(
                { story: 'body', start: at(session, 1, 0), end: at(session, 1, 4) },
                { bold: true }
              );
            })
          );
          expect(count(other!, mark)).toBe(1);
          expect(boldIn(line!)).toBe('long');
        });
});

for (const way of ways)
  test(`a bookmark from between two lines into the second stays whole when they are joined, ${way}`, async () => {
    const bytes = written(
      `<w:p>${bookmark(1, run('Heading'))}</w:p><w:bookmarkStart w:id="5" w:name="five"/>` +
        `<w:p>${run('xy')}<w:bookmarkEnd w:id="5"/></w:p><w:p>${run('Last')}</w:p>`
    );
    const joined = await saved(bytes, way, (session) =>
      session.deleteRange({ story: 'body', start: at(session, 0, 7), end: at(session, 1, 0) })
    );
    const xml = new TextDecoder().decode(unzipContainer(joined)['word/document.xml']);
    expect(textOf(linesOf(joined)[0]!)).toBe('Headingxy');
    const [start, id] = xml.match(/<w:bookmarkStart w:id="(\d+)" w:name="five"/)!;
    expect(xml.indexOf(`<w:bookmarkEnd w:id="${id}"/>`)).toBeGreaterThan(xml.indexOf(start!));
  });

test('beside a passage that some may edit a line is not written alone', async () => {
  const passage = `<w:permStart w:id="1" w:edGrp="everyone"/>${run('free')}<w:permEnd w:id="1"/>`;
  const plans: unknown[] = [];
  for (const held of [run('free'), passage]) {
    const session = await createYrsSession({ clientId: 5 });
    try {
      session.openDocx(
        written(`<w:p>${run('First')}</w:p><w:p>${run('Second')}</w:p><w:p>${held}</w:p>`),
        true
      );
      objects['a line break']![0](session, 0, 2);
      session.formatRange(
        { story: 'body', start: at(session, 1, 0), end: at(session, 1, 6) },
        { bold: true }
      );
      session.insertText(at(session, 1, 2), 'X');
      const { splicedParts } = session.paragraphSavePlan() as {
        splicedParts?: {
          legacyParagraphs?: { detail: string }[];
          paragraphPatches?: { runEdits: unknown[] }[];
        }[];
      };
      const [part] = splicedParts!;
      plans.push([
        part!.legacyParagraphs!.map(({ detail }) => detail.split(':')[0]),
        part!.paragraphPatches!.map(({ runEdits }) => runEdits.length),
      ]);
    } finally {
      session.destroy();
    }
  }
  expect(plans).toEqual([
    [['ambiguous'], [2]],
    [['marker'], [1]],
  ]);
});

describe('a letter typed into formatted text leaves the rest of its line as it was', () => {
  const held: Record<string, string> = {
    'a smart tag': `<w:smartTag w:uri="urn:place" w:element="place">${run('Oslo')}</w:smartTag>`,
    'a bookmark in a link': link(run('See ') + bookmark(41, run('there'))),
    'a bookmark in a field': `<w:fldSimple w:instr=" REF plan ">${bookmark(41, run('there'))}</w:fldSimple>`,
    'spelling marks': `<w:proofErr w:type="spellStart"/>${run('Olso')}<w:proofErr w:type="spellEnd"/>`,
  };
  const typed: Record<string, (session: Session) => void> = {
    'a word made bold, then a letter in it': (session) => {
      session.formatRange(
        { story: 'body', start: at(session, 1, 0), end: at(session, 1, 3) },
        { bold: true }
      );
      session.insertText(at(session, 1, 1), 'X');
    },
    'a letter, then its word made bold': (session) => {
      session.insertText(at(session, 1, 1), 'X');
      session.formatRange(
        { story: 'body', start: at(session, 1, 0), end: at(session, 1, 4) },
        { bold: true }
      );
    },
  };
  for (const [name, content] of Object.entries(held))
    for (const [act, edit] of Object.entries(typed))
      for (const way of ways)
        test(`${name}: ${act}, ${way}`, async () => {
          const line = linesOf(await saved(document(content), way, edit))[1]!;
          expect(line).toContain(content);
          expect(textOf(line)).toBe(`aXbc${textOf(content)}jkl`);
          expect(boldIn(line)).toBe('aXbc');
        });
});

describe('a comment that ends in a line and has its mark in the next stays whole', () => {
  const comment =
    '<w:comment w:id="1" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:comment>';
  const content =
    `<w:p><w:commentRangeStart w:id="1"/>${run('Noted')}<w:commentRangeEnd w:id="1"/></w:p>` +
    `<w:p><w:r><w:commentReference w:id="1"/></w:r>${run('abc')}${field('PAGE', run('7'))}${run('jkl')}</w:p><w:p>${run('Last')}</w:p>`;
  for (const [act, [put, tag]] of Object.entries(objects))
    for (const further of [false, true])
      for (const way of ways)
        test(`${act}${further ? ', and a letter in the first line' : ''}, ${way}`, async () => {
          const bytes = await saved(written(content, comment), way, (session) => {
            if (further) session.insertText(at(session, 0, 2), 'X');
            put(session, 1, 3);
          });
          const lines = linesOf(bytes);
          expect(textOf(lines[0]!)).toBe(further ? 'NoXted' : 'Noted');
          expect(count(lines[1]!, tag)).toBe(1);
          for (const mark of ['commentRangeStart', 'commentRangeEnd', 'commentReference'])
            expect(count(lines.join(''), `<w:${mark} `)).toBe(1);
        });
});
