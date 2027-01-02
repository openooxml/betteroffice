import { afterEach, describe, expect, test } from 'bun:test';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { fieldsInChangesSessions, readingFieldsInChanges } from './fieldsInChanges';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const PARTS = [
  ['[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${TYPE}"/></Types>`],
  ['_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'],
] as const;
const sessions: YrsSession[] = [];
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

const run = (content: string) => `<w:r>${content}</w:r>`;
const text = (value: string) => run(`<w:t xml:space="preserve">${value}</w:t>`);
const page = run('<w:br w:type="page"/>');
const inserted = (inner: string) => `<w:ins w:id="7" w:author="Ada" w:date="2026-01-05T10:00:00Z">${inner}</w:ins>`;
/** A deletion in a link in an insertion, which the document shows to nobody. */
const hidden = '<w:hyperlink w:anchor="top"><w:del w:id="8" w:author="Ben" w:date="2026-01-06T10:00:00Z"><w:r><w:delText>gone</w:delText></w:r></w:del></w:hyperlink>';
const SECTION = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';
const OPEN = '<w:permStart w:id="5" w:edGrp="everyone"/>';
const CLOSE = '<w:permEnd w:id="5"/>';
const FIRST = { 'something hidden': text('The ') + inserted(text('na') + hidden + text('me ')) + text('Ada'), 'an empty passage at its end': `${text('The ')}${inserted(text('name '))}${text('Ada')}${OPEN}${CLOSE}` };
/** A passage of the last word of the first line, which ends there or ahead of the words of the last one. */
const PASSAGES = {
  'ends with the line': [`${text('The ')}${inserted(text('name '))}${OPEN}${text('Ada')}${CLOSE}`, ''],
  'holds the end of the line': [`${text('The ')}${inserted(text('name '))}${OPEN}${text('Ada')}`, CLOSE],
} as const;
const LAST = {
  'a page break between its words': text('Date') + page + text('here'),
  'a page break at its end': text('Date here') + page,
  'a page break ahead of its words': page + text('Date here'),
  'two page breaks': text('Date') + page + text('here') + page,
  'a column break': text('Date') + run('<w:br w:type="column"/>') + text('here'),
  'a page break and the end of a section': `<w:pPr>${SECTION}</w:pPr>${text('Date')}${page}${text('here')}`,
  'the end of a section': `<w:pPr>${SECTION}</w:pPr>${text('Date here')}`,
  'only words': text('Date here'),
};
const at = (offset: number, paraId = '00000031') => ({ story: 'body', paraId, offset });
const END = 'The name Ada'.length;
const EDITS: Record<string, (session: YrsSession) => void> = {
  'a letter': (session) => session.insertText(at(4), 'x'),
  'Enter and a letter': (session) => {
    session.splitParagraph(at(END));
    session.insertText(at(4), 'x');
  },
  'Enter three times and a letter': (session) => {
    for (let times = 0; times < 3; times++) session.splitParagraph(at(END));
    session.insertText(at(4), 'x');
  },
  'Enter, undo, Enter and a letter': (session) => {
    session.splitParagraph(at(END));
    session.undo();
    session.splitParagraph(at(END));
    session.insertText(at(4), 'x');
  },
  'one more page break behind the last words, Enter and a letter': (session) => {
    const last = session.paragraphs('body')[1]!;
    session.insertPageBreak(at(last.text.length, last.paraId));
    session.splitParagraph(at(END));
    session.insertText(at(4), 'x');
  },
  'a letter in the last line, Enter and a letter': (session) => {
    session.insertText(at(4, '00000032'), 'x');
    session.splitParagraph(at(END));
    session.insertText(at(4), 'x');
  },
};
/** In the passage of the first line, behind its first letter. */
const INSIDE = 'The name A'.length;
const ENTERS: Record<string, (session: YrsSession) => void> = {
  'Enter in it': (session) => session.splitParagraph(at(INSIDE)),
  'Enter in it and a letter ahead': (session) => {
    session.splitParagraph(at(INSIDE));
    session.insertText(at(4), 'x');
  },
  'Enter in it three times': (session) => {
    for (let times = 0; times < 3; times++) session.splitParagraph(at(INSIDE));
  },
  'Enter in it, undo, and Enter': (session) => {
    session.splitParagraph(at(INSIDE));
    session.undo();
    session.splitParagraph(at(INSIDE));
  },
};

async function saved(first: string, last: string, alone: boolean, edit: (session: YrsSession) => void): Promise<string> {
  const body = `<w:p w14:paraId="00000031">${first}</w:p><w:p w14:paraId="00000032">${last}</w:p>${SECTION}`;
  const source = new Uint8Array(rezipPartsToArrayBuffer(new Map([...PARTS, ['word/document.xml', `<w:document ${W}><w:body>${body}</w:body></w:document>`]].map(([name, xml]) => [name!, toBytes(xml!)]))));
  const session = await createYrsSession();
  sessions.push(session);
  if (alone) {
    readingFieldsInChanges(() => session.openDocx(source, true));
    fieldsInChangesSessions.add(session);
  } else session.openDocx(source, true);
  edit(session);
  return new TextDecoder().decode(unzipContainer(new Uint8Array((await saveYrsDocx(session)).bytes))['word/document.xml']);
}

for (const alone of [false, true]) describe(alone ? 'one person alone' : 'a shared document', () => {
  for (const [last, xml] of Object.entries(LAST)) for (const [edit, act] of Object.entries(EDITS)) {
    test(`something hidden in the first line stays after ${edit}, where the last line holds ${last}`, async () => {
      const written = await saved(FIRST['something hidden'], xml, alone, act);
      const [line] = written.replace(hidden, '<w:t>@</w:t>').match(/<w:p [^>]*>.*?<\/w:p>/s)!;
      expect(line.replace(/<[^>]*>/g, '')).toBe('The xna@me Ada');
      expect(written.split(hidden)).toHaveLength(2);
      const added = Number(edit.startsWith('one more page break'));
      expect(written.match(/<w:br /g)?.length ?? 0).toBe((xml.match(/<w:br /g)?.length ?? 0) + added);
    });
    test(`an empty passage at the end of the first line opens none of its words after ${edit}, where the last line holds ${last}`, async () => {
      const written = await saved(FIRST['an empty passage at its end'], xml, alone, act);
      const open = written.slice(written.indexOf('<w:permStart'), written.lastIndexOf('<w:permEnd')).replace(/<[^>]*>/g, '');
      expect([written.includes('<w:permStart'), open]).toEqual([true, '']);
    });
  }
  for (const [last, xml] of Object.entries(LAST)) for (const [end, [first, close]] of Object.entries(PASSAGES)) for (const [edit, act] of Object.entries(ENTERS)) {
    test(`a passage that ${end} opens no other word after ${edit}, where the last line holds ${last}`, async () => {
      const written = await saved(first, xml.replace(/^(<w:pPr>.*?<\/w:pPr>)?/, `$1${close}`), alone, act);
      const open = written.slice(written.indexOf('<w:permStart'), written.lastIndexOf('<w:permEnd')).replace(/<[^>]*>/g, '');
      expect([written.match(/<w:perm(Start|End) /g)?.length, open]).toEqual([2, 'Ada']);
    });
  }
});
