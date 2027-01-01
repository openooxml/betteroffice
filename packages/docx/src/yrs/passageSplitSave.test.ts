import { afterEach, describe, expect, test } from 'bun:test';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { fieldsInChangesSessions, readingFieldsInChanges } from './fieldsInChanges';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const TIMEOUT = 60_000;
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const OFFICE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const RELATIONS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const ADA = { name: 'Ada', date: '2026-01-01T00:00:00Z' };
const sessions: YrsSession[] = [];
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

/** Lines with passages everyone may edit in brackets; no letter stands twice. */
const LINES = ['abc [def] ghi', 'abc [def]', '[def] ghi', 'ab[cd]ef[gh]ij', 'ab[c[d]e]f', 'ab[cd][ef]gh', 'abc [] def', 'See [open W]lckd'];
/**
 * Lines with equations, and where a letter typed at each place stands when Enter is pressed behind it and ahead of it: `o` in the
 * passage, `.` outside. `x` is outside too, where Word takes it in: a letter that Enter parts from the passage is given up there.
 */
const EQUATIONS: Record<string, [behind: string, ahead: string]> = {
  'abc [def]= ghi': ['....xooo....', '....ooox....'],
  'abc [def]=': ['....xooo', '....ooox'],
  'abc =[def] ghi': ['....xooo....', '....ooox....'],
  'ab[c=d]ef': ['..xoo..', '..oox..'],
  'abc [def=]= ghi': ['....xooo....', '....ooox....'],
  'abc =[=def] ghi': ['....xooo....', '....ooox....'],
  'abc [def]==[jkl] ghi': ['....xoooooo....', '....oooooox....'],
  'abc []= ghi': ['....o....', '....x....'],
  '[]=abc def': ['x.......', 'x.......'],
  '[=abc] def': ['oooo....', 'ooox....'],
  '=[abc]= def': ['xooo....', 'ooox....'],
  'ab=c[def]= ghi': ['...xooo....', '...ooox....'],
};
const PLACES: Record<string, string> = { 'the text': 'body', 'a cell': 'body:t0:r0c0', 'a header': 'hf:rIdH', 'a footnote': 'fn:2' };

/** What the shared document does not hold, at `=` of a line: each stands in the insertion 70. */
const inserted = (xml: string) => `<w:ins w:id="70" w:author="Ben" w:date="2026-01-01T00:00:00Z">${xml}</w:ins>`;
const mark = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
const THINGS = {
  'an equation': inserted('<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>5</m:t></m:r></m:oMath>'),
  'a deletion': inserted('<w:del w:id="71" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>5</w:delText></w:r></w:del>'),
  'a field': inserted(`${mark('begin')}<w:r><w:instrText>PAGE</w:instrText></w:r>${mark('separate')}<w:r><w:t>5</w:t></w:r>${mark('end')}`),
  'a link': `<w:hyperlink w:anchor="a">${inserted('<w:r><w:t>5</w:t></w:r>')}</w:hyperlink>`,
};

/** What nobody reads in a link or a change, each at `=` of a line. */
const DRAWN = {
  'an emoji': '<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="w16se"><w16se:symEx xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex" w16se:font="Segoe UI Emoji" w16se:char="1F60A"/></mc:Choice><mc:Fallback><w:t>5</w:t></mc:Fallback></mc:AlternateContent></w:r>',
  'ruby text': '<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/></w:rubyPr><w:rt><w:r><w:t>5</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>6</w:t></w:r></w:rubyBase></w:ruby></w:r>',
};
const linked = (xml: string) => `<w:hyperlink w:anchor="a">${xml}</w:hyperlink>`;
const added = (xml: string) => `<w:ins w:id="72" w:author="Ben" w:date="2026-01-01T00:00:00Z">${xml}</w:ins>`;
const UNREAD: Record<string, string> = {
  ...Object.fromEntries(Object.entries(DRAWN).flatMap(([name, xml]) => [[`${name} in a link`, linked(xml)], [`${name} in an insertion`, added(xml)], [`${name} in a link in an insertion`, added(linked(xml))]])),
  'a control in a link': linked('<w:sdt><w:sdtContent><w:r><w:t>5</w:t></w:r></w:sdtContent></w:sdt>'),
};

const text = (value: string, look = '') => `<w:r>${look}<w:t xml:space="preserve">${value}</w:t></w:r>`;
function paragraph(line: string, look: string, thing = THINGS['an equation']): string {
  const open: number[] = [];
  let id = 0;
  const content = line.split(/([[\]=])/).filter(Boolean).map((piece) => {
    if (piece === '[') return `<w:permStart w:id="${open[open.push(++id) - 1]}" w:edGrp="everyone"/>`;
    if (piece === ']') return `<w:permEnd w:id="${open.pop()}"/>`;
    return piece === '=' ? thing : text(piece, open.length ? look : '');
  });
  return `<w:p w14:paraId="00000030">${content.join('')}</w:p>`;
}

/** A document with `line` in `place` and as many lines `behind` it. */
function docx(line: string, place = 'the text', look = '', behind = 3, thing?: string): Uint8Array {
  const own = `${paragraph(line, look, thing)}${['1', '2', '3'].slice(0, behind).map((value, k) => `<w:p w14:paraId="0000004${k}">${text(value)}</w:p>`).join('')}`;
  const other = `<w:p w14:paraId="00000060">${text('9')}</w:p>`;
  const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${own}</w:tc></w:tr></w:tbl>${other}`;
  const body = place === 'the text' ? own : place === 'a cell' ? cell : other;
  const part = (name: string, type: string) => `<Override PartName="/word/${name}.xml" ContentType="${OFFICE}.${type}+xml"/>`;
  const relation = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${RELATIONS}/${type}" Target="${target}"/>`;
  const relations = (...all: string[]) => toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${all.join('')}</Relationships>`);
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${part('document', 'document.main')}${part('header1', 'header')}${part('footnotes', 'footnotes')}</Types>`)],
    ['_rels/.rels', relations(relation('rId1', 'officeDocument', 'word/document.xml'))],
    ['word/_rels/document.xml.rels', relations(relation('rIdH', 'header', 'header1.xml'), relation('rIdF', 'footnotes', 'footnotes.xml'))],
    ['word/header1.xml', toBytes(`<w:hdr ${W}>${place === 'a header' ? own : '<w:p w14:paraId="00000061"/>'}</w:hdr>`)],
    ['word/footnotes.xml', toBytes(`<w:footnotes ${W}><w:footnote w:type="separator" w:id="0"><w:p w14:paraId="00000062"/></w:footnote><w:footnote w:id="2">${place === 'a footnote' ? own : '<w:p w14:paraId="00000063"/>'}</w:footnote></w:footnotes>`)],
    ['word/document.xml', toBytes(`<w:document ${W} xmlns:r="${RELATIONS}"><w:body>${body}<w:p w14:paraId="00000064">${text('8')}<w:r><w:footnoteReference w:id="2"/></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rIdH"/></w:sectPr></w:body></w:document>`)],
  ])));
}

/** Each letter of `xml` in order, `=` for the insertion 70, in brackets where a passage holds it: from a start to the next end with its number. */
function held(xml: string): string {
  const pieces = [...xml.matchAll(/<w:perm(Start|End)[^>]*w:id="(\d+)"|<w:ins w:id="70"|<w:t(?: [^>]*)?>([^<]*)</g)].flatMap(([, kind, id, value = '=']) => (kind ? [`${kind} ${id}`] : [...value.replace(/[^a-zA-Z=]/g, '')]));
  return pieces.map((piece, at) => {
    if (piece.length > 1) return '';
    const inside = pieces.some((start, from) => from < at && start.startsWith('Start') && pieces.indexOf(start.replace('Start', 'End'), from) > at);
    return inside ? `[${piece}]` : piece;
  }).join('');
}

const PARTS: Record<string, string> = { 'a header': 'word/header1.xml', 'a footnote': 'word/footnotes.xml' };
async function saved(session: YrsSession, place = 'the text'): Promise<string> {
  const parts = unzipContainer(new Uint8Array((await saveYrsDocx(session)).bytes));
  return held(new TextDecoder().decode(parts[PARTS[place] ?? 'word/document.xml']));
}
async function opened(bytes: Uint8Array, alone: boolean, clientId?: number): Promise<YrsSession> {
  const session = await createYrsSession(clientId === undefined ? undefined : { clientId });
  sessions.push(session);
  if (alone) {
    readingFieldsInChanges(() => session.openDocx(bytes, true));
    fieldsInChangesSessions.add(session);
  } else session.openDocx(bytes, true);
  return session;
}
const at = (offset: number, place = 'the text') => ({ story: PLACES[place]!, paraId: '00000030', offset });
const width = (line: string) => line.replace(/[[\]=]/g, '').length;
const expected = (line: string) => held(paragraph(line, ''));

for (const alone of [true, false]) {
  describe(alone ? 'one person alone' : 'a shared document', () => {
    for (const look of ['', '<w:rPr><w:u w:val="single"/></w:rPr>']) for (const line of LINES) {
      test(`Enter at any letter of ${line}${look && ', underlined'}: a passage holds the letters it held`, async () => {
        for (let offset = 0; offset <= width(line); offset++) {
          const session = await opened(docx(line, 'the text', look), alone);
          session.splitParagraph(at(offset));
          expect(`${offset}: ${await saved(session)}`).toBe(`${offset}: ${expected(line)}`);
        }
      }, TIMEOUT);
    }
    const COURSES: [string, (session: YrsSession, offset: number) => unknown][] = [
      ['a letter typed and Enter behind it', (session, offset) => [session.insertText(at(offset), 'X'), session.splitParagraph(at(offset + 1))]],
      ['a letter typed and Enter ahead of it', (session, offset) => [session.insertText(at(offset), 'X'), session.splitParagraph(at(offset))]],
      ['Enter', (session, offset) => session.splitParagraph(at(offset))],
      ['two Enters', (session, offset) => [session.splitParagraph(at(offset)), session.splitParagraph(at(offset))]],
    ];
    if (!alone) for (const [line, stands] of Object.entries(EQUATIONS)) for (const [index, [course, go]] of COURSES.entries()) {
      test(`${course} at any letter of ${line}: letters and equations stay on their side of the passage`, async () => {
        let typed = '';
        for (let offset = 0; offset <= width(line); offset++) {
          const session = await opened(docx(line), alone);
          go(session, offset);
          const now = await saved(session);
          expect(`${offset}: ${now.replace(/\[X\]|X/, '')}`).toBe(`${offset}: ${expected(line)}`);
          typed += now.includes('[X]') ? 'o' : '.';
        }
        if (stands[index]) expect(typed).toBe(stands[index]!.replaceAll('x', '.'));
      }, TIMEOUT);
    }
    if (!alone) {
      test('a letter typed in a line that shows nothing but equations, and Enter: the passage keeps it and the equation', async () => {
        const session = await opened(docx('=[=]'), alone);
        session.insertText(at(0), 'X');
        session.splitParagraph(at(1));
        expect(await saved(session)).toBe('=[X][=]');
      }, TIMEOUT);
      test('equations on both sides of the end of a passage in one look, Enter ahead of a letter typed there: the second one stays outside, and the letter with it', async () => {
        const session = await opened(docx('abc [def=]= ghi', 'the text', '<w:rPr><w:u w:val="single"/></w:rPr>'), alone);
        session.insertText(at(7), 'X');
        session.splitParagraph(at(7));
        expect(await saved(session)).toBe('abc[d][e][f][=]=Xghi');
      }, TIMEOUT);
      test('the words of a passage deleted, and Enter there and ahead of it: an equation behind it stays outside', async () => {
        for (const line of ['abc [def]=', 'abc [def]= ghi']) {
          const session = await opened(docx(line), alone);
          session.deleteRange({ story: 'body', start: at(4), end: at(7) });
          session.splitParagraph(at(4));
          session.splitParagraph(at(2));
          expect(await saved(session)).toBe(line.endsWith('ghi') ? 'abc=ghi' : 'abc=');
        }
      }, TIMEOUT);
      test('a passage number that stands twice in a line nobody split: an equation stays in the passage that is known', async () => {
        const parts = unzipContainer(docx('abc [[=def]] x[h] i', 'the text', '<w:rPr><w:u w:val="single"/></w:rPr>'));
        const path = 'word/document.xml';
        const twice = new TextDecoder().decode(parts[path]).replace(/(<w:perm(?:Start|End) w:id=)"3"/g, '$1"2"');
        const session = await opened(new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries({ ...parts, [path]: toBytes(twice) })))), alone);
        session.insertText(at(7), 'X');
        const xml = new TextDecoder().decode(unzipContainer(new Uint8Array((await saveYrsDocx(session)).bytes))[path]);
        const start = (id: number) => xml.indexOf(`<w:permStart w:id="${id}"`);
        const order = [start(1), xml.indexOf('<w:ins w:id="70"'), start(2)];
        expect(order).toEqual([...order].sort((one, other) => one - other));
      }, TIMEOUT);
    }
    if (!alone) for (const [name, thing] of Object.entries(THINGS)) for (const [line, typed, behind] of [
      ['abc [def]= ghi', 'abc[d][e][f][X]=ghi', 'abc[d][e][f]=Xghi'],
      ['abc [def]=', 'abc[d][e][f][X]=', 'abc[d][e][f]=X'],
      ['abc [def]=[jkl] ghi', 'abc[d][e][f][X]=[j][k][l]ghi', 'abc[d][e][f]=[X][j][k][l]ghi'],
    ] as const) {
      test(`a letter typed at the end of a passage and Enter, or Enter and a letter, in ${line} with ${name}: it stays outside`, async () => {
        const session = await opened(docx(line, 'the text', '', 3, thing), alone);
        session.insertText(at(7), 'X');
        session.splitParagraph(at(8));
        expect(await saved(session)).toBe(typed);
        const other = await opened(docx(line, 'the text', '', 3, thing), alone);
        other.splitParagraph(at(7));
        const lines = other.paragraphSpans('body');
        const { paraId } = lines[lines.findIndex((own) => own.paraId === '00000030') + 1]!;
        other.insertText({ story: 'body', paraId, offset: 0 }, 'X');
        expect(await saved(other)).toBe(behind);
      }, TIMEOUT);
    }
    for (const [name, thing] of Object.entries(UNREAD)) for (const line of ['abc [def]= ghi', 'abc =[def] ghi', 'ab[cd=ef] ghi']) {
      test(`a letter typed or Enter at any letter of ${line} with ${name}: the passage holds the letters it held`, async () => {
        const letters = expected(line).replace(/\[=\]|=/, '');
        for (let offset = 0; offset <= width(line); offset++) {
          const typed = await opened(docx(line, 'the text', '', 3, thing), alone);
          typed.insertText(at(offset), 'X');
          expect(`typed at ${offset}: ${(await saved(typed)).replace(/\[X\]|X/, '')}`).toBe(`typed at ${offset}: ${letters}`);
          const split = await opened(docx(line, 'the text', '', 3, thing), alone);
          split.splitParagraph(at(offset));
          expect(`Enter at ${offset}: ${await saved(split)}`).toBe(`Enter at ${offset}: ${letters}`);
        }
      }, TIMEOUT);
    }
    test('a letter typed in a line with words in custom XML and emoji in links: the passage stays on its words', async () => {
      const parts = unzipContainer(docx('w[d]e', 'the text', '<w:rPr><w:u w:val="single"/></w:rPr>'));
      const path = 'word/document.xml';
      const emoji = DRAWN['an emoji'];
      const line = new TextDecoder().decode(parts[path])
        .replace(text('w'), `$&<w:customXml w:element="part">${text('b')}</w:customXml>`)
        .replace(text('e'), `$&${linked(emoji.replace('<w:r>', '<w:r><w:t>a</w:t>'))}${linked(emoji)}`);
      const session = await opened(new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries({ ...parts, [path]: toBytes(line) })))), alone);
      session.insertText(at(0), 'X');
      expect(await saved(session)).toBe('Xwb[d]ea');
    }, TIMEOUT);
    for (const place of Object.keys(PLACES)) {
      test(`Enter in a passage in ${place}, saved twice and opened again`, async () => {
        for (const offset of [4, 5, 7, 8]) {
          const session = await opened(docx('abc [def] ghi', place), alone);
          session.splitParagraph(at(offset, place));
          expect(`${offset}: ${await saved(session, place)}`).toBe(`${offset}: abc[d][e][f]ghi`);
          const again = await opened(new Uint8Array((await saveYrsDocx(session)).bytes), alone);
          expect(`${offset}: ${await saved(again, place)}`).toBe(`${offset}: abc[d][e][f]ghi`);
        }
      }, TIMEOUT);
    }
    for (const place of Object.keys(PLACES)) for (const behind of [0, 1]) {
      test(`Enter once and more often than there were lines in ${place}, ${behind} lines behind: a passage holds the letters it held`, async () => {
        for (const offset of [0, 3, 4, 5, 6, 7, 8, 11]) for (const times of [1, 2, 4]) {
          const session = await opened(docx('abc [def] ghi', place, '', behind), alone);
          for (let time = 0; time < times; time++) session.splitParagraph(at(offset, place));
          expect(`${times} at ${offset}: ${await saved(session, place)}`).toBe(`${times} at ${offset}: abc[d][e][f]ghi`);
        }
      }, TIMEOUT);
    }
    for (const line of ['abc [def]= ghi', 'abc= [def] ghi']) for (const place of Object.keys(PLACES)) {
      test(`more lines added below ${line} in ${place} than there were: a passage beside an equation holds the letters it held`, async () => {
        const session = await opened(docx(line, place, '', 1), alone);
        for (let time = 0; time < 2; time++) session.splitParagraph({ ...at(0, place), paraId: '00000040' });
        session.insertText(at(0, place), 'X');
        // An edited line of a short text does not get back what the shared document does not hold.
        expect(await saved(session, place)).toBe(alone ? `X${expected(line)}` : 'Xabc[d][e][f]ghi');
      }, TIMEOUT);
      if (place !== 'the text') test(`Enter taken back and a letter typed in ${line}, the only line of ${place}: a passage beside an equation holds the letters it held`, async () => {
        const session = await opened(docx(line, place, '', 0), alone);
        session.splitParagraph(at(5, place));
        session.undo();
        session.insertText(at(0, place), 'X');
        expect(await saved(session, place)).toBe(alone ? `X${expected(line)}` : 'Xabc[d][e][f]ghi');
      }, TIMEOUT);
    }
    const EDITS: [string, (session: YrsSession) => unknown, string][] = [
      ['two Enters', (session) => [session.splitParagraph(at(6)), session.splitParagraph(at(5))], 'abc[d][e][f]ghi'],
      ['Enter, then a letter typed in the passage', (session) => [session.splitParagraph(at(6)), session.insertText(at(5), 'X')], 'abc[d][X][e][f]ghi'],
      ['Enter, then a letter typed behind the passage', (session) => [session.insertText(at(8), 'X'), session.splitParagraph(at(5))], 'abc[d][e][f]Xghi'],
      ['Enter taken back, then a letter typed', (session) => [session.splitParagraph(at(5)), session.undo(), session.insertText(at(0), 'X')], 'Xabc[d][e][f]ghi'],
      ['Enter as a suggestion', (session) => session.splitParagraph(at(5), ADA), 'abc[d][e][f]ghi'],
      ['Enter as a suggestion, accepted', (session) => { session.splitParagraph(at(5), ADA); for (const { revisionId } of session.listRevisions()) session.acceptChange({ revisionId }); }, 'abc[d][e][f]ghi'],
      ['Enter as a suggestion, rejected', (session) => { session.splitParagraph(at(5), ADA); for (const { revisionId } of session.listRevisions()) session.rejectChange({ revisionId }); }, 'abc[d][e][f]ghi'],
    ];
    for (const [name, edit, whole] of EDITS) {
      test(`${name}: a passage holds the letters it held`, async () => {
        const session = await opened(docx('abc [def] ghi'), alone);
        edit(session);
        expect(await saved(session)).toBe(whole);
      }, TIMEOUT);
    }
  });
}

test('Enter by one person while another types, or both press it: a passage holds the letters it held', async () => {
  for (const [name, edit, whole] of [
    ['typed', (session: YrsSession) => session.insertText(at(9), 'X'), 'abc[d][e][f]gXhi'],
    ['Enter in the passage too', (session: YrsSession) => session.splitParagraph(at(6)), 'abc[d][e][f]ghi'],
    ['Enter behind it', (session: YrsSession) => session.splitParagraph(at(9)), 'abc[d][e][f]ghi'],
  ] as const) for (const first of [1, 2]) {
    const bytes = docx('abc [def] ghi');
    const session = await opened(bytes, false, 10 + first);
    const colleague = await createYrsSession({ clientId: 13 - first });
    sessions.push(colleague);
    colleague.openDocx(bytes, false);
    colleague.loadState(session.encodeState());
    session.splitParagraph(at(5));
    edit(colleague);
    session.applyUpdate(colleague.encodeStateAsUpdate(session.encodeStateVector()));
    colleague.applyUpdate(session.encodeStateAsUpdate(colleague.encodeStateVector()));
    for (const from of [session, colleague]) expect(`${name}: ${await saved(from)}`).toBe(`${name}: ${whole}`);
  }
}, TIMEOUT);
