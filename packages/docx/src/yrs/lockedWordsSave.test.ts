import { afterEach, describe, expect, test } from 'bun:test';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { fieldsInChangesSessions, readingFieldsInChanges } from './fieldsInChanges';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:schemas-microsoft-com:vml"';
const ADA = { name: 'Ada', date: '2026-01-01T00:00:00Z' };
const UNDERLINED = '<w:u w:val="single"/>';
const ids = ['00000030', '00000031'];
const AROUND = ['First', 'Second', 'Third'];

const sessions: YrsSession[] = [];
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

/** `Name [Ada{ Lovelace}] here|Next`: a passage everyone may edit in brackets, a suggested deletion in braces. */
function body(lines: string, look: string): string {
  let id = 0;
  let open = 0;
  return lines.split('|').map((line, at) => {
    let content = '';
    let struck = false;
    for (const part of line.split(/([[\]{}])/).filter(Boolean)) {
      if (part === '[') content += `<w:permStart w:id="${(open = ++id)}" w:edGrp="everyone"/>`;
      else if (part === ']') [content, open] = [`${content}<w:permEnd w:id="${open}"/>`, 0];
      else if (part === '{' || part === '}') struck = part === '{';
      else {
        const text = struck ? 'delText' : 't';
        const run = `<w:r>${open && look ? `<w:rPr>${look}</w:rPr>` : ''}<w:${text} xml:space="preserve">${part}</w:${text}></w:r>`;
        content += struck ? `<w:del w:id="9${at}" w:author="Ben" w:date="2026-01-01T00:00:00Z">${run}</w:del>` : run;
      }
    }
    return `<w:p w14:paraId="${ids[at]}">${content}</w:p>`;
  }).join('') + AROUND.map((text, at) => `<w:p w14:paraId="0000004${at}"><w:r><w:t>${text}</w:t></w:r></w:p>`).join('');
}

function docx(xml: string): Uint8Array {
  const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${type}"/></Types>`)],
    ['_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
    ['word/document.xml', toBytes(`<w:document ${W}><w:body>${xml}<w:sectPr/></w:body></w:document>`)],
  ])));
}

type Edit = (session: YrsSession) => void;

/** The saved lines as {@link body} takes them, each line break as "/". */
async function saved(xml: string, alone: boolean, edits: Edit[]): Promise<string> {
  const session = await createYrsSession();
  sessions.push(session);
  if (alone) {
    readingFieldsInChanges(() => session.openDocx(docx(xml), true));
    fieldsInChangesSessions.add(session);
  } else session.openDocx(docx(xml), true);
  for (const edit of edits) edit(session);
  const bytes = new Uint8Array((await saveYrsDocx(session)).bytes);
  const written = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  const shown = [...written.matchAll(/<w:permStart|<w:permEnd|<w:br\/>|<\/w:p>|<w:(?:t|delText)(?: [^>]*)?>([^<]*)</g)].map(([tag, text]) =>
    tag === '<w:permStart' ? '[' : tag === '<w:permEnd' ? ']' : tag === '<w:br/>' ? '/' : tag === '</w:p>' ? '|' : text);
  const text = shown.join('');
  const behind = `${AROUND.join('|')}|`;
  expect(text).toEndWith(behind);
  return text.slice(0, -behind.length).replace(/\|$/, '');
}

const at = (line: number, offset: number) => ({ story: 'body', paraId: ids[line]!, offset });
const type = (line: number, offset: number, text: string): Edit => (session) => session.insertText(at(line, offset), text);
const suggest = (line: number, offset: number, text: string): Edit => (session) => session.insertText(at(line, offset), text, ADA);
const remove = (line: number, from: number, to: number): Edit => (session) =>
  session.deleteRange({ story: 'body', start: at(line, from), end: at(line, to) });
const lineBreak = (line: number, offset: number): Edit => (session) => session.insertLineBreak(at(line, offset));
const accept: Edit = (session) => {
  for (const { revisionId } of session.listRevisions()) session.acceptChange({ revisionId });
};
const undone = (...edits: Edit[]): Edit => (session) => {
  for (const edit of edits) {
    session.addUndoBoundary();
    edit(session);
  }
  for (const _ of edits) session.undo();
};

const CASES: [string, string, Edit[], string][] = [
  ['a line break in the passage', 'Name [Ada] here', [lineBreak(0, 6)], 'Name [A/da] here'],
  ['a line break ahead of it', 'Name [Ada] here', [lineBreak(0, 2)], 'Na/me [Ada] here'],
  ['a suggestion in the passage', 'Name [Ada] here', [suggest(0, 6, 'z')], 'Name [Azda] here'],
  ['a suggestion ahead of it', 'Name [Ada] here', [suggest(0, 2, 'z')], 'Nazme [Ada] here'],
  ['the last word taken out of the passage', '[Ada Lovelace] here', [remove(0, 3, 12), lineBreak(0, 6)], '[Ada] he/re'],
  ['its deletion accepted', '[Ada{ Lovelace}] here', [accept], '[Ada] here'],
  ['a deletion that ends like the text behind it', 'Name [Ada{ Lovelace}] Ltd', [accept], 'Name [Ada] Ltd'],
  ['a digit deleted ahead of the same one', 'Room [1{2}]2b', [accept], 'Room [1]2b'],
  ['a blank deleted ahead of another', '[Ada{ }] and', [accept], '[Ada] and'],
  ['a title deleted ahead of the passage', 'Herr {Dr. }[Drexler]', [accept], 'Herr [Drexler]'],
  ['a word typed at its end', '[Ada] here', [type(0, 3, ' Lovelace'), lineBreak(0, 15)], '[Ada Lovelace] he/re'],
  ['a passage over two lines, another count in the last', '[Terms|1 item]', [remove(1, 0, 1), type(1, 0, '2'), type(1, 6, 's, 1 left'), lineBreak(0, 2)], '[Te/rms|2 items, 1 left]'],
  ['two passages filled in', 'From [1.5.] to [2.5.]', [type(0, 9, '2026'), remove(0, 17, 18), type(0, 17, '3'), type(0, 21, '2026'), lineBreak(0, 2)], 'Fr/om [1.5.2026] to [3.5.2026]'],
  ['a locked word deleted and brought back', 'Name [Ada] here', [undone(remove(0, 0, 5)), lineBreak(0, 2)], 'Na/me [Ada] here'],
];

for (const alone of [true, false]) {
  describe(alone ? 'one person alone' : 'a shared document', () => {
    for (const [look, underlined] of [['of the same look', ''], ['underlined', UNDERLINED]] as const) {
      for (const [name, lines, edits, expected] of CASES) {
        test(`${name}, ${look}: locked words stay locked and editable ones editable`, async () => {
          expect(await saved(body(lines, underlined), alone, edits)).toBe(expected);
        });
      }
    }
    const run = (content: string, look = '') => `<w:r>${look && `<w:rPr>${look}</w:rPr>`}${content}</w:r>`;
    const word = (text: string, look = '') => run(`<w:t xml:space="preserve">${text}</w:t>`, look);
    const start = (id = 1) => `<w:permStart w:id="${id}" w:edGrp="everyone"/>`;
    const end = (id = 1) => `<w:permEnd w:id="${id}"/>`;
    const line = (content: string) => body('Line', '').replace(/(<w:p [^>]*>).*?(<\/w:p>)/, `$1${content}$2`);
    const symbol = run('<mc:AlternateContent><mc:Choice Requires="w14"><w:sym w:font="Wingdings" w:char="F0FC"/></mc:Choice><mc:Fallback><w:t>Tick</w:t></mc:Fallback></mc:AlternateContent>');
    const box = (content: string) => run(`<w:pict><v:shape style="width:90pt;height:20pt"><v:textbox><w:txbxContent><w:p>${content}</w:p></w:txbxContent></v:textbox></v:shape></w:pict>`);
    test('a symbol with a text for other programs is not cut', async () => {
      expect(await saved(line(symbol + word(' Name ') + start() + word('Ada') + end() + word(' here')), alone, [lineBreak(0, 3)])).toMatch(/N\/ame \[Ada\] here$/);
    });
    test('a text box beside the passage stays outside it', async () => {
      expect(await saved(line(word('Name ') + start() + word('Ada') + end() + box(word('Box'))), alone, [lineBreak(0, 2)])).toBe('Na/me [Ada]Box|');
    });
    test('passages that cross keep their own words each', async () => {
      const crossing = word('A') + start(1) + word('KJW') + start(2) + word('XYZ') + end(1) + word('C123') + end(2) + word(' end');
      expect(await saved(line(crossing), alone, [remove(0, 2, 3), lineBreak(0, 12)])).toBe('A[KW[XYZ]C123] e/nd');
    });
    test('a look that is a suggestion makes the passage smaller, and its marks stay in order', async () => {
      const changed = '<w:b/><w:rPrChange w:id="77" w:author="Ben" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange>';
      const written = await saved(line(word('Name ', changed) + start() + word('Ada', changed) + end() + word(' here', changed)), alone, [lineBreak(0, 2)]);
      expect(written.replace(/[[\]]/g, '')).toBe('Na/me Ada here');
      const passage = /\[(.*)\]/.exec(written);
      expect(passage).not.toBeNull();
      expect('Ada').toContain(passage![1]!);
    });
    const goBack = '<w:bookmarkStart w:id="90" w:name="_GoBack"/><w:bookmarkEnd w:id="90"/>';
    test('an emptied passage with a bookmark in it keeps its marks in order', async () => {
      const content = word('Name: ') + start() + goBack + word('Ada') + end() + word(' here');
      expect(await saved(line(content), alone, [remove(0, 6, 9)])).toBe('Name: [] here');
      expect(await saved(line(word('Name: ') + start() + goBack + end() + word(' here')), alone, [lineBreak(0, 2)])).toBe('Na/me: [] here');
    });
    test('text over the edge of a passage brought back never opens a locked letter', async () => {
      const edits = [undone(remove(0, 3, 6)), lineBreak(0, 2)];
      expect(await saved(body('Name [Ada] here', UNDERLINED), alone, edits)).toBe('Na/me [Ada] here');
      // In one look nothing says which of the letters that came back belong to the passage.
      expect(await saved(body('Name [Ada] here', ''), alone, edits)).toBe('Na/me A[da] here');
    });
    test('a passage that begins with another and ends in the next line keeps what is typed over both', async () => {
      const content = word('a') + start(2) + start(1) + word('b') + end(2) + word('a');
      const next = `</w:p><w:p w14:paraId="${ids[1]}">${word('next')}${end(1)}</w:p>`;
      const lines = line(content).replace('</w:p>', next);
      expect(await saved(lines, alone, [remove(0, 0, 3), type(0, 0, 'aa ')])).toBe('a[[]a |next]');
    });
    // A letter beside a mark is new to the document once an undo, or the same key again, brought it back.
    const again = (from: number, text: string): Edit => (session) => {
      remove(0, from, from + text.length)(session);
      type(0, from, text)(session);
    };
    for (const [how, back] of [['an undo', (from: number, text: string) => undone(remove(0, from, from + text.length))], ['typing it again', again]] as const) {
      test(`what is typed ahead of a passage stays outside it after ${how} brought its words back`, async () => {
        const inPassage = how === 'an undo' ? 'Na/me y [Ada] here' : 'Na/me [y Ada] here';
        expect(await saved(body('Name [Ada] here', UNDERLINED), alone, [back(5, 'Ada'), type(0, 5, 'y '), lineBreak(0, 2)])).toBe(inPassage);
      });
      test(`what is typed in a passage stays in it after ${how} brought the blank behind it back`, async () => {
        const written = how === 'an undo' ? '[Adax] h/ere' : '[Adax ]h/ere';
        expect(await saved(body('[Ada] here', UNDERLINED), alone, [back(3, ' '), type(0, 3, 'x'), lineBreak(0, 6)])).toBe(written);
      });
      test(`a passage in another opens nothing after ${how} brought equal letters back`, async () => {
        const content = start(2) + word('bb') + start(1) + word(' ') + end(1) + word('b  ') + end(2) + word('ba');
        expect(await saved(line(content), alone, [back(1, 'b '), type(0, 3, 'b'), lineBreak(0, 9)])).toBe('[bb b[]b  ]ba/');
      });
    }
    test('two passages side by side do not share what is typed between them', async () => {
      const content = start(1) + word('Ada') + end(1) + start(2) + word('Bob') + end(2);
      expect(await saved(line(content), alone, [type(0, 3, 'x'), lineBreak(0, 1)])).toBe('[A/dax][Bob]');
    });
    test('a shape ahead of the passage keeps its bytes when a letter is typed in the passage', async () => {
      const shape = run('<mc:AlternateContent><mc:Choice Requires="w14"><w:pict><v:rect style="width:9pt;height:9pt"/></w:pict></mc:Choice><mc:Fallback><w:pict><v:oval style="width:9pt;height:9pt"/></w:pict></mc:Fallback></mc:AlternateContent>');
      const session = await createYrsSession();
      sessions.push(session);
      session.openDocx(docx(line(shape + word('Name ') + start() + word('Ada') + end())), true);
      type(0, 7, 'x')(session);
      const written = new TextDecoder().decode(unzipContainer(new Uint8Array((await saveYrsDocx(session)).bytes))['word/document.xml']);
      expect(written).toContain(shape);
      expect(written).toMatch(/permStart[^>]*>.*Axda.*permEnd/);
    });
    test('a passage inside a link keeps its words', async () => {
      const link = (content: string) => content.replace(/(<w:p [^>]*>)(.*?)(<\/w:p>)/, '$1<w:hyperlink w:anchor="a">$2</w:hyperlink>$3');
      expect(await saved(link(body('Name [Ada] here', '')), alone, [lineBreak(0, 2)])).toBe('Na/me [Ada] here');
    });
  });
}
