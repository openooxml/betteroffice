import { afterEach, describe, expect, test } from 'bun:test';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { fieldsInChangesSessions, readingFieldsInChanges } from './fieldsInChanges';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:schemas-microsoft-com:vml"';
const UNDERLINED = '<w:u w:val="single"/>';
const TIMEOUT = 60_000;
const sessions: YrsSession[] = [];
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

const run = (content: string, look = '') => `<w:r>${look && `<w:rPr>${look}</w:rPr>`}${content}</w:r>`;
const text = (value: string, look = '') => run(`<w:t xml:space="preserve">${value}</w:t>`, look);
const change = (name: string, inner: string, id: number) => `<w:${name} w:id="${id}" w:author="Ben" w:date="2026-01-01T00:00:00Z">${inner}</w:${name}>`;
const equation = (id: number) => `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>part${id}</m:t></m:r></m:oMath>`;
const mark = (type: string) => run(`<w:fldChar w:fldCharType="${type}"/>`);

/** What the model leaves out of a line in a shared document. One person alone sees the first two. */
const PARTS: Record<string, (id: number) => string> = {
  'an equation in an insertion': (id) => change('ins', equation(id), id),
  'a deletion in an insertion': (id) => change('ins', change('del', run(`<w:delText>part${id}</w:delText>`), id + 1), id),
  'a field in an insertion': (id) => change('ins', `${mark('begin')}${run(`<w:instrText>part${id}</w:instrText>`)}${mark('separate')}${text('7')}${mark('end')}`, id),
  'an insertion in a link': (id) => `<w:hyperlink w:anchor="part${id}">${change('ins', text('link'), id)}</w:hyperlink>`,
};
/** A passage everyone may edit in brackets, a part as "@", an insertion in braces. */
const LINES = [
  'Name [Ada]@ here', 'Name @[Ada] here', 'Name [@Ada] here', 'Name [Ada@] here', 'Name [A@da] here', 'Name [Ada] @ here',
  'Name []@ here', 'Name @[] here', 'Name [@] here', 'Name [Ada]@[Bob] here', 'Name [Ada@]@ here', 'Name @[@Ada] here', 'Name [Ada]@@ here',
  '@[Ada] here', 'Name [Ada]@', 'Na[me [A]@da] here',
];
const INSIDE = ['Name {[@]} here', 'Name {new [@ wo]rds} here', 'Name {[new @] words} here', 'Name [Ada]{@ words} here', 'Name {words @}[Ada] here'];

function paragraph(line: string, part: (id: number) => string, look: string): { xml: string; parts: string[] } {
  const [open, parts]: [number[], string[]] = [[], []];
  let id = 0;
  const xml = line.split(/([[\]@{}])/).filter(Boolean).map((piece) => {
    if (piece === '[') return `<w:permStart w:id="${open[open.push(++id) - 1]}" w:edGrp="everyone"/>`;
    if (piece === ']') return `<w:permEnd w:id="${open.pop()}"/>`;
    if (piece === '{') return '<w:ins w:id="90" w:author="Ben" w:date="2026-01-01T00:00:00Z">';
    if (piece === '}') return '</w:ins>';
    if (piece === '@') return parts[parts.push(part(10 * parts.length + 50)) - 1]!;
    return text(piece, open.length ? look : '');
  }).join('');
  return { xml: `<w:p w14:paraId="00000030">${xml}</w:p>`, parts };
}

/** `line` with the letters from `from` to `to` replaced by `by`. */
function edited(line: string, from: number, to: number, by: string): string {
  let at = -1;
  const pieces = [...line].map((piece) => ('[]@{}'.includes(piece) ? piece : ++at < from || at >= to ? (at === from && from === to ? by + piece : piece) : at === from ? by : ''));
  return pieces.join('');
}

function docx(xml: string): Uint8Array {
  const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${type}"/></Types>`)],
    ['_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
    ['word/document.xml', toBytes(`<w:document ${W}><w:body>${xml}<w:sectPr/></w:body></w:document>`)],
  ])));
}

/** Where the letters of a line stand: in front of and behind letter `offset`, and the range of those from `from` to `to`. */
interface Places {
  letters: number;
  at: (offset: number) => { story: string; paraId: string; offset: number };
  behind: (offset: number) => ReturnType<Places['at']>;
  range: (from: number, to: number) => { story: string; start: ReturnType<Places['at']>; end: ReturnType<Places['at']> };
}
type Edit = (session: YrsSession, places: Places) => void;

/** The places in `line`, whose parts take `width` units each. */
function placesOf(line: string, width: number): Places {
  const units: number[] = [];
  let unit = 0;
  for (const piece of line.replace(/[[\]{}]/g, '')) {
    if (piece === '@') unit += width;
    else units.push(unit++);
  }
  const place = (offset: number) => ({ story: 'body', paraId: '00000030', offset });
  const at = (offset: number) => place(units[offset] ?? unit);
  const behind = (offset: number) => place((units[offset] ?? -1) + 1);
  return { letters: units.length, at, behind, range: (from, to) => ({ story: 'body', start: at(from), end: behind(to - 1) }) };
}

/** The saved lines as `LINES` takes them, each paragraph end as "|". */
async function saved(line: string, part: (id: number) => string, look: string, alone: boolean, edit: Edit): Promise<string> {
  const { xml, parts } = paragraph(line, part, look);
  const session = await createYrsSession();
  sessions.push(session);
  const around = ['Next', 'One', 'Two', 'Three'].map((words, k) => `<w:p w14:paraId="0000003${k + 1}">${text(words)}</w:p>`).join('');
  const source = docx(xml + around);
  if (alone) {
    readingFieldsInChanges(() => session.openDocx(source, true));
    fieldsInChangesSessions.add(session);
  } else session.openDocx(source, true);
  const width = !alone ? 0 : part === PARTS['a deletion in an insertion'] ? 'part50'.length : 1;
  edit(session, placesOf(line, width));
  const written = new TextDecoder().decode(unzipContainer(new Uint8Array((await saveYrsDocx(session)).bytes))['word/document.xml']);
  const shown = parts.reduce((rest, each) => rest.replace(each, '<@>'), written);
  return [...shown.matchAll(/<@>|<w:permStart|<w:permEnd|<w:br\/>|<\/w:p>|<w:(?:t|delText)(?: [^>]*)?>([^<]*)</g)]
    .map(([tag, value]) => (tag === '<@>' ? '@' : tag === '<w:permStart' ? '[' : tag === '<w:permEnd' ? ']' : tag === '<w:br/>' ? '/' : tag === '</w:p>' ? '|' : value))
    .join('');
}

const EDITS: [name: string, edit: (offset: number) => Edit, expected: (line: string, offset: number) => string][] = [
  ['a line break', (offset) => (session, { at }) => session.insertLineBreak(at(offset)), (line, offset) => edited(line, offset, offset, '/')],
  ['a letter typed', (offset) => (session, { at }) => session.insertText(at(offset), 'x'), (line, offset) => edited(line, offset, offset, 'x')],
  ['a letter deleted', (offset) => (session, { range }) => session.deleteRange(range(offset, offset + 1)), (line, offset) => edited(line, offset, offset + 1, '')],
  ['bold letters', () => (session, { letters, range }) => session.formatRange(range(0, letters), { bold: true }), (line) => line],
];

for (const alone of [true, false]) {
  // Of these only letters and marks are compared: what one person alone saves, and a part with marks in it.
  const compared = (line: string, source: string) => line.replace(/[{}]/g, '').replace(alone || source === 'Name {[@]} here' ? /@|part\d+/g : /$^/, '');
  describe(alone ? 'one person alone' : 'a shared document', () => {
    for (const [name, part] of [...Object.entries(PARTS).slice(0, alone ? 2 : undefined), ['an equation', equation] as const]) {
      for (const look of ['', UNDERLINED]) for (const line of name === 'an equation' ? INSIDE : LINES) {
        test(`${name} beside a passage${look && ', underlined'}, ${line}: what was locked stays locked`, async () => {
          const letters = line.replace(/[[\]@{}]/g, '').length;
          for (const [what, edit, expected] of EDITS) for (const offset of [1, letters - 2]) {
            const written = compared((await saved(line, part, look, alone, edit(offset))).split('|')[0]!, line);
            expect(`${what} at ${offset}: ${written}`).toBe(`${what} at ${offset}: ${compared(expected(line, offset), line)}`);
          }
        }, TIMEOUT);
      }
    }
    for (const look of ['', UNDERLINED]) for (const line of ['a [bc]@ de', 'a @[bc] de', 'a [@bc] de', 'a [bc@] de', 'a [b@c] de']) {
      test(`any letters replaced${look && ', underlined'}, ${line}: what is left of the line keeps its place`, async () => {
        const [letters, ahead] = [line.replace(/[[\]@]/g, '').length, line.split('@')[0]!.replace(/[[\]]/g, '').length];
        for (let from = 0; from < letters; from++) for (let to = from + 1; to <= letters; to++) {
          const written = (await saved(line, PARTS['an equation in an insertion']!, look, alone, (session, { behind, range }) => {
            session.deleteRange(range(from, to));
            session.insertText(behind(from - 1), 'x');
          })).split('|')[0]!;
          // A part goes with the letters on both sides of it.
          const left = edited(from < ahead && ahead < to ? line.replace('@', '') : line, from, to, '');
          expect(`${from} to ${to}: ${compared(written.replace('x', ''), line)}`).toBe(`${from} to ${to}: ${compared(left, line)}`);
          if (look && from === 3 && to > 4 && to < letters) expect(`${from} to ${to}: ${written}`).toMatch(/\[[@b]+x/);
        }
      }, TIMEOUT);
    }
    for (const look of ['', UNDERLINED]) {
      test(`letters over the edge of a passage${look && ', underlined'}, deleted and brought back, keep their side of it`, async () => {
        const line = 'Name [Ada]@ here';
        for (const [from, to] of [[6, 10], [7, 9], [3, 7], [4, 6], [3, 10]] as const) {
          const written = await saved(line, PARTS['an equation in an insertion']!, look, alone, (session, { at, range }) => {
            session.deleteRange(range(from, to));
            session.undo();
            session.insertLineBreak(at(1));
          });
          expect(`${from} to ${to}: ${written.split('|')[0]!.replace('@', '')}`).toBe(`${from} to ${to}: N/ame [Ada] here`);
        }
      }, TIMEOUT);
      test(`Enter in a passage${look && ', underlined'} behind a part leaves the words ahead of both locked`, async () => {
        for (const offset of [6, 7]) {
          const written = await saved('Name @[Ada] here', PARTS['an equation in an insertion']!, look, alone, (session, { at }) => session.splitParagraph(at(offset)));
          expect(written.replace('@', '').slice(0, 5)).toBe('Name ');
        }
      }, TIMEOUT);
    }
    if (alone) return;
    for (const look of ['', UNDERLINED]) for (const line of LINES) {
      test(`Enter at any letter${look && ', underlined'} leaves a part between its letters, ${line}`, async () => {
        const letters = line.replace(/[[\]]/g, '');
        for (let offset = 1; offset <= letters.replaceAll('@', '').length; offset++) {
          const written = await saved(line, PARTS['an equation in an insertion']!, look, alone, (session, { at }) => session.splitParagraph(at(offset)));
          expect(`${offset}: ${written.split('|Next')[0]!.replace(/[[\]|]/g, '')}`).toBe(`${offset}: ${letters}`);
        }
      }, TIMEOUT);
    }
  });
}
