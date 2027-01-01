import { afterEach, describe, expect, test } from 'bun:test';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { fieldsInChangesSessions, readingFieldsInChanges } from './fieldsInChanges';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const TIMEOUT = 60_000;
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const OFFICE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const RELATIONS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const sessions: YrsSession[] = [];
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

const PLACES: Record<string, string> = { 'the text': 'body', 'a cell': 'body:t0:r0c0', 'a header': 'hf:rIdH', 'a footnote': 'fn:2' };

/** An equation in a tracked insertion, at `=` of a line. */
const EQUATION = '<w:ins w:id="70" w:author="Ben" w:date="2026-01-01T00:00:00Z"><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>5</m:t></m:r></m:oMath></w:ins>';

const text = (value: string, look = '') => `<w:r>${look}<w:t xml:space="preserve">${value}</w:t></w:r>`;
function paragraph(line: string, look: string): string {
  const open: number[] = [];
  let id = 0;
  const content = line.split(/([[\]=])/).filter(Boolean).map((piece) => {
    if (piece === '[') return `<w:permStart w:id="${open[open.push(++id) - 1]}" w:edGrp="everyone"/>`;
    if (piece === ']') return `<w:permEnd w:id="${open.pop()}"/>`;
    return piece === '=' ? EQUATION : text(piece, open.length ? look : '');
  });
  return `<w:p w14:paraId="00000030">${content.join('')}</w:p>`;
}

/** A document with `line` in `place` and as many lines `behind` it. */
function docx(line: string, place = 'the text', look = '', behind = 3): Uint8Array {
  const own = `${paragraph(line, look)}${['1', '2', '3'].slice(0, behind).map((value, k) => `<w:p w14:paraId="0000004${k}">${text(value)}</w:p>`).join('')}`;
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
async function opened(bytes: Uint8Array, alone: boolean): Promise<YrsSession> {
  const session = await createYrsSession();
  sessions.push(session);
  if (alone) {
    readingFieldsInChanges(() => session.openDocx(bytes, true));
    fieldsInChangesSessions.add(session);
  } else session.openDocx(bytes, true);
  return session;
}
const at = (offset: number, place = 'the text') => ({ story: PLACES[place]!, paraId: '00000030', offset });

for (const alone of [true, false]) {
  describe(alone ? 'one person alone' : 'a shared document', () => {
    for (const line of ['abc [def]= ghi', 'abc= [def] ghi']) for (const place of Object.keys(PLACES)) {
      test(`more lines added below ${line} in ${place} than there were: a passage beside an equation holds the letters it held`, async () => {
        const session = await opened(docx(line, place, '', 1), alone);
        for (let time = 0; time < 2; time++) session.splitParagraph({ ...at(0, place), paraId: '00000040' });
        session.insertText(at(0, place), 'X');
        // An edited line of a short text does not get back what the shared document does not hold.
        expect(await saved(session, place)).toBe('Xabc[d][e][f]ghi');
      }, TIMEOUT);
      if (place !== 'the text') test(`Enter taken back and a letter typed in ${line}, the only line of ${place}: a passage beside an equation holds the letters it held`, async () => {
        const session = await opened(docx(line, place, '', 0), alone);
        session.splitParagraph(at(5, place));
        session.undo();
        session.insertText(at(0, place), 'X');
        expect(await saved(session, place)).toBe('Xabc[d][e][f]ghi');
      }, TIMEOUT);
    }
  });
}
