import { afterEach, describe, expect, test } from 'bun:test';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { fieldsInChangesSessions, readingFieldsInChanges } from './fieldsInChanges';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const OFFICE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const RELATIONS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${RELATIONS}"`;
const HEADER = 'hf:rIdH';
const ADA = { name: 'Ada', date: '2026-01-01T00:00:00Z' };
const sessions: YrsSession[] = [];
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

/** Lines with a passage everyone may edit from "[" to "]" and one for editors from "{" to "}": a mark at the edge of a line stands between two paragraphs. */
function paragraphs(lines: string): string {
  const marks = (text: string) => text.replaceAll('[', '<w:permStart w:id="1" w:edGrp="everyone"/>').replaceAll(']', '<w:permEnd w:id="1"/>')
    .replaceAll('{', '<w:permStart w:id="2" w:edGrp="editors"/>').replaceAll('}', '<w:permEnd w:id="2"/>');
  return lines.split('|').map((line, k) => {
    const [, before, text, after] = /^([[{]*)(.*?)([\]}]*)$/.exec(line)!;
    const runs = text!.split(/([[\]{}])/).filter(Boolean).map((piece) => (/[[\]{}]/.test(piece) ? piece : `<w:r><w:t xml:space="preserve">${piece}</w:t></w:r>`));
    return marks(`${before}<w:p w14:paraId="0000003${k}">${runs.join('')}</w:p>${after}`);
  }).join('');
}

function docx(lines: string, story: string, front = ''): Uint8Array {
  const part = (name: string, type: string) => `<Override PartName="/word/${name}.xml" ContentType="${OFFICE}.${type}+xml"/>`;
  const relations = (id: string, type: string, target: string) => toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="${id}" Type="${RELATIONS}/${type}" Target="${target}"/></Relationships>`);
  const [body, header] = story === 'body' ? [paragraphs(lines), '<w:p/>'] : ['<w:p/>', paragraphs(lines)];
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${part('document', 'document.main')}${part('header1', 'header')}</Types>`)],
    ['_rels/.rels', relations('rId1', 'officeDocument', 'word/document.xml')],
    ['word/_rels/document.xml.rels', relations('rIdH', 'header', 'header1.xml')],
    ['word/header1.xml', toBytes(`<w:hdr ${W}>${header}</w:hdr>`)],
    ['word/document.xml', toBytes(`<w:document ${W}><w:body>${front}${body}<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/></w:sectPr></w:body></w:document>`)],
  ])));
}

/** The saved lines, with the signs of `paragraphs` where the file has the marks. */
const shown = (xml: string) => [...xml.matchAll(/<w:perm(Start|End) w:id="(\d)"|<\/w:p>|<w:(?:t|delText)(?: [^>]*)?>([^<]*)</g)]
  .map(([tag, mark, id, text]) => (mark ? (mark === 'Start' ? '[{' : ']}')[Number(id) - 1] : tag === '</w:p>' ? '|' : text)).join('');

type Edit = (session: YrsSession, story: string) => void;
const at = (session: YrsSession, story: string, line: number, offset?: number) => {
  const { paraId, text } = session.paragraphs(story)[line]!;
  return { story, paraId, offset: offset ?? text.length };
};
const join = (line: number): Edit => (session, story) => void session.deleteRange({ story, start: at(session, story, line), end: at(session, story, line + 1, 0) });
const remove = (from: [number, number], to: [number, number]): Edit => (session, story) =>
  void session.deleteRange({ story, start: at(session, story, ...from), end: at(session, story, ...to) });
const type = (line: number, offset: number | undefined, text: string): Edit => (session, story) => void session.insertText(at(session, story, line, offset), text);
const again = (line: number, from: number, to: number): Edit => (session, story) => {
  session.addUndoBoundary();
  remove([line, from], [line, to])(session, story);
  session.addUndoBoundary();
  session.undo();
};
const filled = (line: number, from: number, to: number, text: string): Edit => (session, story) =>
  void session.replaceRange({ story, start: at(session, story, line, from), end: at(session, story, line, to) }, text);
const all = (...edits: Edit[]): Edit => (session, story) => edits.forEach((edit) => edit(session, story));
const suggested = (line: number, how: 'acceptChange' | 'rejectChange'): Edit => (session, story) => {
  session.mergeParagraphs(story, at(session, story, line).paraId, ADA);
  for (const { revisionId } of session.listRevisions()) session[how]({ revisionId });
};

async function saved(source: Uint8Array, story: string, alone: boolean, edit: Edit): Promise<{ bytes: Uint8Array; text: string }> {
  const session = await createYrsSession();
  sessions.push(session);
  if (alone) {
    readingFieldsInChanges(() => session.openDocx(source, true));
    fieldsInChangesSessions.add(session);
  } else session.openDocx(source, true);
  edit(session, story);
  const bytes = new Uint8Array((await saveYrsDocx(session)).bytes);
  const xml = new TextDecoder().decode(unzipContainer(bytes)[`word/${story === 'body' ? 'document' : 'header1'}.xml`]);
  return { bytes, text: shown(story === 'body' ? xml.slice(0, xml.indexOf('<w:sectPr')) : xml) };
}

const ROWS: [what: string, lines: string, edit: Edit, expected: string][] = [
  ['the next line joined to a passage of a whole line', 'Name|[Open]|Locked|End', join(1), 'Name|[Open]Locked|End|'],
  ['two lines, which are the whole document', '[Open]|Locked', join(0), '[Open]Locked|'],
  ['the next line joined to a passage of two lines', '[One|Two]|Locked|End', join(1), '[One|Two]Locked|End|'],
  ['two lines joined to a passage', '[Open]|Locked|Too|End', all(join(0), join(0)), '[Open]LockedToo|End|'],
  ['deleted from a passage into the next line', '[Open line]|Locked|End', remove([0, 4], [1, 4]), '[Open]ed|End|'],
  ['the line behind a passage deleted up to the one after', '[Open]|Locked|Too|End', remove([0, 4], [2, 0]), '[Open]Too|End|'],
  ['a passage emptied and the next line joined to it', 'Name|[Open]|Locked|End', all(remove([1, 0], [1, 4]), join(1)), 'Name|[]Locked|End|'],
  ['typed at the end of a passage and the next line joined', '[Name: ]|Locked|End', all(type(0, undefined, 'Ada'), join(0)), '[Name: Ada]Locked|End|'],
  ['an empty line deleted below a passage that reads like the line behind', '[Date:]||Date:|End', join(1), '[Date:|]Date:|End|'],
  ['a line deleted between two that read alike', '[Date:]|Locked|Date:|End', remove([0, 5], [1, 6]), '[Date:|]Date:|End|'],
  ['a passage for editors in one for everyone, the next line joined', '[{Open}]|Locked|End', join(0), '[{Open}]Locked|End|'],
  ['two passages side by side joined', '[Ada]|{Ben}|Locked|End', join(0), '[Ada]{Ben|}Locked|End|'],
  ['two passages side by side, the second one in its line', '[Ada]|x{Ben}|Locked|End', all(remove([1, 0], [1, 1]), join(0)), '[Ada]{Ben|}Locked|End|'],
  ['two passages side by side, the second one of a part of its line', '[Ada]|{Be}n|End', join(0), '[Ada]{Be}n|End|'],
  ['a line joined to one with a passage in it', 'Name|To [Ada] and|End', join(0), 'NameTo [Ada] and|End|'],
  ['a line joined to one where a passage begins', 'Name|To [Ada|Ben]|End', join(0), 'NameTo [Ada|Ben|]End|'],
  ['a passage from one line into the next, joined', 'To [Ada |Love]lace|End', join(0), 'To [Ada Love]lace|End|'],
  ['two passages side by side, the second one of two lines', '[Ada]|{Ben|Cid}|End', join(0), '[Ada]{Ben|Cid|}End|'],
  ['two passages and the line behind them joined', '[Ada]|{Ben}|Locked|End', all(join(1), join(0)), '[Ada]{Ben}Locked|End|'],
  ['the two lines of a passage that ends inside the second one', '[One|Two]too|End', join(0), '[OneTwo]too|End|'],
  ['the two lines of such a passage, whose letters are alike', '[Name|N]ame|End', join(0), '[NameN]ame|End|'],
  ['deleted from a passage in a line into the next line', '[Open] line|Locked|End', remove([0, 2], [1, 3]), '[Op]ked|End|'],
  ['deleted from the words ahead of a passage into its second line', 'Name [Open|Line]|End', remove([0, 2], [1, 2]), 'Na[ne|]End|'],
  // Words that were deleted and brought back are new ones: nobody knows where they stood.
  ['the words behind a passage deleted and brought back, its line joined', 'Name|To [Ada] and|End', all(again(1, 6, 10), join(0)), 'NameTo Ada and|End|'],
  ['some words behind a passage deleted and brought back, its line joined', 'Name|To [Ada] and|End', all(again(1, 6, 8), join(0)), 'NameTo Ada and|End|'],
  ['the words ahead of a passage deleted and brought back, its line joined', 'Name|To [Ada] and|End', all(again(1, 0, 3), join(0)), 'NameTo Ada and|End|'],
  ['a line behind two passages side by side brought back in part, all joined', '[Ada]|{Ben}|Locked|End', all(again(2, 0, 4), join(1), join(0)), '[AdaBenLock}ed|]{End|'],
  ['a field filled in, then its line joined to a passage', '[Ada]|To {____}|End', all(filled(1, 3, 7, 'Ben'), join(0)), '[AdaTo Ben|]}End|'],
  ['a field emptied, then its line joined to a passage', '[Ada]|To {____}|End', all(filled(1, 3, 7, ''), join(0)), '[Ada]To |}End|'],
  ['letters that are alike at the joint', '[aaa]|aaa|End', all(remove([0, 0], [0, 1]), join(0)), '[aa]aaa|End|'],
  ['a passage that begins in its line', 'To [Ada]|Locked|End', join(0), 'To [Ada]Locked|End|'],
  // The line that is left is the second one, which the passage ended ahead of.
  ['a suggested joining accepted', 'Name|[Open]|Locked|End', suggested(1, 'acceptChange'), 'Name|[]OpenLocked|End|'],
  ['a suggested joining rejected', 'Name|[Open]|Locked|End', suggested(1, 'rejectChange'), 'Name|[Open|]Locked|End|'],
  ['the two lines of a passage joined', '[One|Two]|Locked|End', join(0), '[OneTwo|]Locked|End|'],
];

for (const alone of [true, false]) {
  describe(alone ? 'one person alone' : 'a shared document', () => {
    for (const [what, lines, edit, expected] of ROWS) {
      test(`${what}: the passage ends where it did`, async () => {
        for (const story of ['body', HEADER]) {
          expect(`${story} ${(await saved(docx(lines, story), story, alone, edit)).text}`).toBe(`${story} ${expected}`);
        }
      });
    }

    test('a line joined to a passage in a table cell', async () => {
      const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paragraphs('[Open]|Locked')}</w:tc></w:tr></w:tbl>`;
      const source = docx('End', 'body', cell);
      const { text } = await saved(source, 'body', alone, (session) => join(0)(session, 'body:t0:r0c0'));
      expect(text).toBe('[Open]Locked|End|');
    });

    for (const [lines, kept] of [['____]|____|More', '____'], ['____]|____|____|More', '____|____'], ['____]|____', '____']] as const) {
      test(`a line joined where its passage ends in a cell whose lines read alike, ${lines}`, async () => {
        const cell = paragraphs(lines).replaceAll('"0000003', '"0000004');
        const source = docx('End', 'body', `${paragraphs('Name|To [Ada').replaceAll('"0000003', '"0000005')}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${cell}</w:tc></w:tr></w:tbl>`);
        const { text } = await saved(source, 'body', alone, (session) => {
          const story = 'body:t0:r0c0';
          // The first line holds the words of the second one now, and there are more new lines than old ones.
          remove([0, 0], [1, 0])(session, story);
          for (let line = 0; line < 5; line++) void session.splitParagraph(at(session, story, session.paragraphs(story).length - 1));
          join(0)(session, 'body');
        });
        const more = lines.endsWith('More') ? '|More' : '';
        expect(text.replaceAll(']', '')).toBe(`NameTo Ada|${kept}${more}||||||End|`);
      });
    }

    test('a line joined to the passage of a file saved before', async () => {
      const first = await saved(docx('[Open]|Locked|Too|End', 'body'), 'body', alone, join(0));
      expect((await saved(first.bytes, 'body', alone, join(0))).text).toBe('[Open]LockedToo|End|');
    });
  });
}

test('a line joined while a colleague types at the end of the passage', async () => {
  const [ada, ben] = [await createYrsSession(), await createYrsSession()];
  sessions.push(ada, ben);
  const source = docx('[Open]|Locked|End', 'body');
  ada.openDocx(source, true);
  ben.openDocx(source, false);
  ben.loadState(ada.encodeStateAsUpdate());
  join(0)(ada, 'body');
  type(0, undefined, 'X')(ben, 'body');
  ada.applyUpdate(ben.encodeStateAsUpdate());
  const xml = new TextDecoder().decode(unzipContainer(new Uint8Array((await saveYrsDocx(ada)).bytes))['word/document.xml']);
  expect(shown(xml.slice(0, xml.indexOf('<w:sectPr')))).toBe('[OpenX]Locked|End|');
});
