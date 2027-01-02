import { afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import type { Document } from '../types/document';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { type EditorSaveRecord, saveEditorDocument } from './editorSave';
import { openedAsSet, readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, type YrsSession } from './index';
import { closeCommandEngines, openCommandEngine } from './residentCommandTestSupport';
import { yrsToDocument } from './yrsToDocument';

const O = 'http://schemas.openxmlformats.org';
const R = `${O}/officeDocument/2006/relationships`;
const NAMESPACES = `xmlns:w="${O}/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${R}" xmlns:m="${O}/officeDocument/2006/math"`;
let [HEAD, OWN, LAST] = ['1A2B3C01', '1A2B3C02', '1A2B3C03'];
const IDS = [HEAD, OWN, LAST];

const run = (inner: string) => `<w:r>${inner}</w:r>`;
const t = (text: string) => run(`<w:t>${text}</w:t>`);
const change = (kind: 'ins' | 'del', id: number, author: string, inner: string) => `<w:${kind} w:id="${id}" w:author="${author}" w:date="2026-01-01T00:00:00Z">${inner}</w:${kind}>`;
const line = (id: string, inner: string) => `<w:p w14:paraId="${id}" w14:textId="77777777">${inner}</w:p>`;

/** What stands in a line and nobody is shown. */
const HIDDEN: Record<string, string> = {
  'an equation somebody inserted': change('ins', 41, 'Ada', '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>'),
  'an equation between words of one insertion': change('ins', 41, 'Ada', t('new') + '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>' + t('est')),
  'a word one person inserted and another struck': change('ins', 41, 'Ada', change('del', 42, 'Ben', run('<w:delText>word</w:delText>'))),
  'words somebody inserted with some struck by another': change('ins', 41, 'Ada', t('newer') + change('del', 42, 'Ben', run('<w:delText>new words</w:delText>')) + t('ago')),
  'a field of Word': change('ins', 41, 'Ada', run('<w:fldChar w:fldCharType="begin"/>') + run('<w:instrText> PAGE </w:instrText>')) + run('<w:fldChar w:fldCharType="separate"/>') + t('12') + change('ins', 42, 'Ada', run('<w:fldChar w:fldCharType="end"/>')),
};
const table = (inner: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc></w:tr></w:tbl>`;
const PARTS = { 'the body': 'word/document.xml', 'a cell': 'word/document.xml', 'the header': 'word/header1.xml', 'a footnote': 'word/footnotes.xml', 'an endnote': 'word/endnotes.xml' };
type Place = keyof typeof PARTS;

function docx(hidden: string, place: Place, ahead = '', own = line(IDS[1]!, t('abc') + hidden + t('def'))): Uint8Array {
  const at = (name: Place, rest = '') => (place === name ? own : rest);
  const override = (name: string, type: string) => `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml"/>`;
  const relation = (id: number, type: string, target: string) => `<Relationship Id="rId${id}" Type="${R}/${type}" Target="${target}"/>`;
  const relations = (inner: string) => toBytes(`<Relationships xmlns="${O}/package/2006/relationships">${inner}</Relationships>`);
  const notes = (kind: 'footnote' | 'endnote', place: Place) => toBytes(`<w:${kind}s ${NAMESPACES}><w:${kind} w:id="2">${at(place, line('1A2B3C07', t('Note')))}</w:${kind}></w:${kind}s>`);
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${O}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${override('document', 'document.main')}${override('header1', 'header')}${override('footnotes', 'footnotes')}${override('endnotes', 'endnotes')}</Types>`)],
    ['_rels/.rels', relations(relation(1, 'officeDocument', 'word/document.xml'))],
    ['word/_rels/document.xml.rels', relations(relation(2, 'header', 'header1.xml') + relation(3, 'footnotes', 'footnotes.xml') + relation(4, 'endnotes', 'endnotes.xml'))],
    ['word/document.xml', toBytes(`<w:document ${NAMESPACES}><w:body>${line(IDS[0]!, t('First') + run('<w:footnoteReference w:id="2"/>') + run('<w:endnoteReference w:id="2"/>'))}${at('the body', '') && ahead + own}${place === 'a cell' ? table(own) : ''}${line(IDS[2]!, `<w:bookmarkStart w:id="9" w:name="End"/>${t('Last')}<w:bookmarkEnd w:id="9"/>`)}<w:sectPr><w:headerReference w:type="default" r:id="rId2"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`)],
    ['word/header1.xml', toBytes(`<w:hdr ${NAMESPACES}>${at('the header', line('1A2B3C08', t('Head')))}</w:hdr>`)],
    ['word/footnotes.xml', notes('footnote', 'a footnote')],
    ['word/endnotes.xml', notes('endnote', 'an endnote')],
  ])));
}

/** The document with an empty footer, as the editor makes one when somebody double-clicks there. */
function withFooter(document: Document): Document {
  const { package: pkg } = document;
  const id = 'rId_new_footer_default';
  const properties = pkg.document.finalSectionProperties;
  return { ...document, package: {
    ...pkg,
    footers: new Map([...pkg.footers ?? [], [id, { type: 'footer', hdrFtrType: 'default', content: [{ type: 'paragraph', content: [] }] }]]),
    relationships: new Map([...pkg.relationships ?? [], [id, { id, type: `${R}/footer`, target: 'footer1.xml' }]]),
    document: { ...pkg.document, finalSectionProperties: { ...properties, footerReferences: [...properties?.footerReferences ?? [], { type: 'default', rId: id }] } },
  } } as Document;
}

const letter = (session: YrsSession, paraId: string): void => void session.insertText({ story: 'body', paraId, offset: 1 }, 'Q');
const margins = (session: YrsSession): void => void session.setSectionProperties('final', { margins: { left: 1800 } });
/** What somebody does before each save. */
type Step = (session: YrsSession, document: Document) => Document | void;
const ROUTES: Record<string, Step[]> = {
  'a new footer': [(_, document) => withFooter(document), () => {}],
  'a new footer and a letter after each save': [(_, document) => withFooter(document), session => letter(session, LAST!), session => letter(session, HEAD!)],
  'a section break': [session => void session.insertSectionBreak({ story: 'body', paraId: LAST!, offset: 2 }, 'nextPage'), session => letter(session, HEAD!)],
  'other margins and a letter': [session => { margins(session); letter(session, LAST!); }, session => letter(session, HEAD!)],
  'a letter, then other margins': [session => letter(session, LAST!), margins, () => {}],
};

const sessions: YrsSession[] = [];
let clientId = 44300;
beforeAll(async () => {
  const wasm = (path: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated', path)));
  await preloadEditWasm(wasm('edit/docx_edit_bg.wasm'));
  await preloadOpcWasm(wasm('opc/ooxml_opc_bg.wasm'));
}, 30_000);
afterEach(() => {
  closeCommandEngines();
  for (const session of sessions.splice(0)) session.destroy();
  readFieldsInChanges?.(false);
});

/** One person alone is shown an equation in a change, which then is written inside it: puts the change back around it. */
const around = (xml: string) => xml
  .replace(/<m:oMath><m:r>(<w:ins [^>]*>)(.*?)<\/w:ins><\/m:r><\/m:oMath>/g, '$1<m:oMath><m:r>$2</m:r></m:oMath></w:ins>')
  .replace(/(<w:ins [^>]*>)((?:(?!<\/w:ins>).)*)<\/w:ins>(?=\1)/g, '$1$2\n').replace(/\n<w:ins [^>]*>/g, '');
const ownLine = (bytes: ArrayBuffer, place: Place, alone = false) => {
  const saved = new TextDecoder().decode(unzipContainer(new Uint8Array(bytes))[PARTS[place]]);
  const xml = alone ? around(saved) : saved;
  const lines = [...xml.matchAll(/<w:p(?: [^>]*)?>(.*?)<\/w:p>/gs)].map(([, inner]) => inner!);
  return lines.find(inner => inner.includes('abc<'))?.replaceAll(' xml:space="preserve"', '').replaceAll(t(''), '');
};

describe('what nobody is shown in a line stays in every file the editor saves', () => {
  for (const ids of [true, false]) for (const alone of readFieldsInChanges ? [true, false] : [false]) for (const place of Object.keys(PARTS) as Place[]) {
    for (const [name, hidden] of Object.entries(HIDDEN)) for (const [route, steps] of Object.entries(ROUTES)) {
      it(`${name} in ${place}, after ${route}, ${alone ? 'one person alone' : 'shared'}${ids ? '' : ', without IDs'}`, async () => {
        readFieldsInChanges?.(alone);
        const session = openedAsSet(await createYrsSession({ clientId: (clientId += 1) }));
        sessions.push(session);
        open(session, docx(hidden, place), ids);
        const record: EditorSaveRecord = { full: false };
        let document = session.materializeDocx()!;
        for (const [save, step] of steps.entries()) {
          document = yrsToDocument(session, step(session, document) ?? document);
          document.originalBuffer = await saveEditorDocument(session, document, [], record);
          expect(ownLine(document.originalBuffer, place, alone), `save ${save + 1}`).toBe(t('abc') + hidden + t('def'));
          expect(record.structureDropped ?? []).toEqual([]);
        }
      });
    }
  }
});

/** The document as a program writes it that gives no line an ID, or only those `but` names. */
const withoutIds = (bytes: Uint8Array, but?: RegExp) => new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(unzipContainer(bytes)).map(([part, content]) =>
  [part, part.endsWith('.xml') ? toBytes(new TextDecoder().decode(content).replace(/ w14:paraId="(\w+)" w14:textId="\w+"/g, (ids, id: string) => but?.test(id) ? ids : '')) : content]))));
/** Opens the document and says which lines the steps are for. */
function open(session: YrsSession, bytes: Uint8Array, ids: boolean): void {
  session.openDocx(ids ? bytes : withoutIds(bytes), true);
  const lines = session.paragraphs('body');
  const named = (text: string) => lines.find(line => line.text.includes(text))?.paraId;
  [HEAD, OWN, LAST] = ids ? IDS : [named('First')!, named('abc') ?? '', named('Last')!];
}

/** `bytes` with its notes in parts of other names and, where `left`, parts nothing links under the usual ones. */
function withOtherNames(bytes: Uint8Array, names: Record<'footnotes' | 'endnotes', string>, left: boolean): Uint8Array {
  const parts = new Map(Object.entries(unzipContainer(bytes)));
  for (const [kind, name] of Object.entries(names)) {
    parts.set(`word/${name}`, parts.get(`word/${kind}.xml`)!);
    parts.delete(`word/${kind}.xml`);
    if (left) parts.set(`word/${kind}.xml`, toBytes(`<w:${kind} ${NAMESPACES}><w:${kind.slice(0, -1)} w:id="2">${line(IDS[1]!, t('left over'))}</w:${kind.slice(0, -1)}></w:${kind}>`));
    for (const part of ['[Content_Types].xml', 'word/_rels/document.xml.rels']) {
      parts.set(part, toBytes(new TextDecoder().decode(parts.get(part)).replace(`${kind}.xml"`, `${name}"`)));
    }
  }
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}
/** A letter at the start of the line that holds what nobody is shown. */
const beside = (session: YrsSession): void => {
  for (const story of session.storyIds()) {
    const own = session.paragraphs(story).find(({ text }) => text.includes('abc'));
    if (own) session.insertText({ story, paraId: own.paraId, offset: 0 }, 'Q');
  }
};
const TWO_SAVES: Record<string, Step[]> = {
  'a letter beside it, then a new footer': [beside, (_, document) => withFooter(document)],
  'a new footer, then a letter beside it': [(_, document) => withFooter(document), beside],
};
describe('a document whose notes are in parts of other names is saved twice as one with the usual names', () => {
  const NAMED = [{ footnotes: 'footnotes2.xml', endnotes: 'endnotes2.xml' }, { footnotes: 'notes/f.xml', endnotes: 'notes/e.xml' }];
  for (const ids of [true, false]) for (const alone of readFieldsInChanges ? [true, false] : [false]) for (const place of ['the body', 'the header', 'a footnote', 'an endnote'] as const) {
    for (const [name, hidden] of Object.entries(HIDDEN)) for (const [route, steps] of Object.entries(TWO_SAVES)) {
      it(`${name} in ${place}, ${route}, ${alone ? 'one person alone' : 'shared'}${ids ? '' : ', without IDs'}`, async () => {
        readFieldsInChanges?.(alone);
        const saved = async (bytes: Uint8Array) => {
          const session = openedAsSet(await createYrsSession({ clientId: (clientId += 1) }));
          sessions.push(session);
          session.openDocx(bytes, true);
          const record: EditorSaveRecord = { full: false }, lines: Array<string | undefined> = [];
          let document = session.materializeDocx()!;
          for (const step of steps) {
            document = yrsToDocument(session, step(session, document) ?? document);
            document.originalBuffer = await saveEditorDocument(session, document, [], record);
            lines.push(ownLine(document.originalBuffer, place, alone));
          }
          return { lines, dropped: record.structureDropped ?? [] };
        };
        const source = ids ? docx(hidden, place) : withoutIds(docx(hidden, place)), usual = await saved(source);
        for (const line of usual.lines) expect(line).toContain(hidden);
        for (const names of NAMED) for (const left of [false, true]) {
          expect(await saved(withOtherNames(source, names, left)), `${names.footnotes}, left over: ${left}`).toEqual(usual);
        }
      });
    }
  }
});

const inOwn = (offset: number) => ({ story: 'body', paraId: OWN!, offset });
const span = (from: number, to: number) => ({ story: 'body', start: inOwn(from), end: inOwn(to) });
const decide = (session: YrsSession, how: 'acceptChange' | 'rejectChange'): void => {
  for (let change = session.listRevisions()[0]; change; change = session.listRevisions()[0]) session[how]({ revisionId: change.revisionId });
};
/** What somebody does in the line itself. */
const ACTS: Record<string, (session: YrsSession, place: number) => void> = {
  'a letter typed where it stands': (session, place) => void session.insertText(inOwn(place), 'Q'),
  'Enter pressed where it stands': (session, place) => void session.splitParagraph(inOwn(place)),
  'a letter typed': session => void session.insertText(inOwn(1), 'Q'),
  'a letter deleted': session => void session.deleteRange(span(0, 1)),
  'its first letters made bold': session => void session.formatRange(span(0, 2), { bold: true }),
  'Enter pressed in it': session => void session.splitParagraph(inOwn(2)),
  'the next line joined to it': session => void session.mergeParagraphs('body', OWN!),
  'its first letters made bold and a row added to the table above': session => {
    session.insertRow({ story: 'body', tableIndex: 0, row: 0, column: 0 }, 'below');
    session.formatRange(span(0, 2), { bold: true });
  },
  'its changes accepted': session => decide(session, 'acceptChange'),
  'its changes rejected': session => decide(session, 'rejectChange'),
};
/** The body as letters: `[]` an insertion, `()` a deletion, `{|}` the marks of a field, `~` the ends of an equation, `/` the end of a line. */
const drawn = (bytes: ArrayBuffer) => {
  const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(bytes))['word/document.xml']);
  const marks: Array<[RegExp, string]> = [[/<w:ins [^>]*>/g, '['], [/<\/w:ins>/g, ']'], [/<w:del [^>]*>/g, '('], [/<\/w:del>/g, ')'], [/<w:fldChar [^>]*"begin"[^>]*>/g, '{'], [/<w:fldChar [^>]*"separate"[^>]*>/g, '|'], [/<w:fldChar [^>]*"end"[^>]*>/g, '}'], [/<\/?m:oMath>/g, '~'], [/<\/w:p>/g, '/'], [/<[^>]*>/g, ''], [/\]\[|\)\(|\[\]|\(\)/g, '']];
  return marks.reduce((text, [from, to]) => text.replace(from, to), xml.slice(xml.indexOf('<w:body>')));
};

const mark = (kind: string) => run(`<w:fldChar w:fldCharType="${kind}"/>`);
const code = (text: string) => run(`<w:instrText xml:space="preserve"> ${text} </w:instrText>`);
const shown = (page: string) => mark('begin') + code('PAGEREF End \\h') + mark('separate') + t(page) + mark('end');
const contents = (inner: string) => mark('begin') + code('TOC \\o "1-3" \\h') + mark('separate') + inner + mark('end');
const ENTRIES: Record<string, (page: string) => string> = {
  'beside an equation somebody inserted': page => contents(t('abc') + HIDDEN['an equation somebody inserted'] + shown(page)),
  'in a link with a word somebody inserted': page => contents(`<w:hyperlink w:anchor="End" w:history="1">${t('abc')}${change('ins', 41, 'Ada', t('new'))}${shown(page)}</w:hyperlink>`),
};
describe('every file the editor saves after an update of page numbers has the new one', () => {
  for (const alone of readFieldsInChanges ? [true, false] : [false]) for (const [name, entry] of Object.entries(ENTRIES)) {
    it(`${name}, ${alone ? 'one person alone' : 'shared'}`, async () => {
      readFieldsInChanges?.(alone);
      const bytes = docx('', 'the body', '', line(IDS[1]!, entry('12')));
      const { engine } = await openCommandEngine([], { bytes });
      expect(engine.refreshPageNumbers()).toEqual({ ok: true, changed: 1 });
      [HEAD, OWN, LAST] = IDS;
      const session = openedAsSet(await createYrsSession({ clientId: (clientId += 1) }));
      sessions.push(session);
      session.openDocx(bytes, false);
      session.loadState(engine.encodeState());
      const record: EditorSaveRecord = { full: false };
      let document = session.materializeDocx()!;
      for (const [save, step] of ROUTES['a new footer and a letter after each save']!.entries()) {
        document = yrsToDocument(session, step(session, document) ?? document);
        document.originalBuffer = await saveEditorDocument(session, document, [], record);
        expect(ownLine(document.originalBuffer, 'the body'), `save ${save + 1}`).toBe(entry('1').replaceAll(' xml:space="preserve"', ''));
      }
    });
  }
});

describe('a save of the whole file writes an edited line as an ordinary save does', () => {
  for (const ids of [true, false]) for (const alone of readFieldsInChanges ? [true, false] : [false]) for (const [name, hidden] of Object.entries(HIDDEN)) for (const [act, edit] of Object.entries(ACTS)) {
    it(`${name}, ${act}, ${alone ? 'one person alone' : 'shared'}${ids ? '' : ', without IDs'}`, async () => {
      readFieldsInChanges?.(alone);
      const saves: string[][] = [];
      for (const whole of [true, false]) {
        const session = openedAsSet(await createYrsSession({ clientId: (clientId += 1) }));
        sessions.push(session);
        open(session, docx(hidden, 'the body', act.includes('table') ? table(line('1A2B3C09', t('Cell'))) : ''), ids);
        const files: string[] = [], record: EditorSaveRecord = { full: whole };
        let document = session.materializeDocx()!;
        const opened = document.originalBuffer;
        for (const step of [(session: YrsSession) => edit(session, name === 'an equation between words of one insertion' ? 6 : 3), (session: YrsSession) => letter(session, HEAD!), (session: YrsSession) => void session.undo()]) {
          session.addUndoBoundary();
          step(session);
          document = yrsToDocument(session, document);
          const saved = await saveEditorDocument(session, document, [], record);
          document.originalBuffer = whole ? saved : opened;
          files.push(drawn(saved));
        }
        saves.push(files);
      }
      expect(saves[0]).toEqual(saves[1]!);
    });
  }
});

const EQUATION = HIDDEN['an equation somebody inserted']!;
const ALIKE = line('1A2B3C0A', t('abc') + t('def'));
const GONE = line('1A2B3C0B', t('Gone')) + line('1A2B3C0E', t('Stays'));
/** A block of a program's own, which is kept as it is. */
const kept = (...lines: string[]) => `<own:block xmlns:own="urn:own">${lines.join('')}</own:block>`;
/** What else stands in the body ahead of the line with the equation. */
const BESIDE: Record<string, string> = {
  'a line that reads alike': ALIKE,
  'lines in custom XML': `<w:customXml w:element="e">${line('1A2B3C0C', t('custom'))}${line('1A2B3C0D', t('XML'))}</w:customXml>`,
  'lines kept as XML': kept(line('1A2B3C0C', t('kept')), line('1A2B3C0D', t('as XML'))),
  'a text box in lines kept as XML, with a cell without a line at the end': kept(line('1A2B3C0C', t('kept') + run(`<w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape><v:textbox><w:txbxContent>${line('1A2B3C0D', t('box'))}</w:txbxContent></v:textbox></v:shape></w:pict>`))),
  'a line in a content control': `<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>${line('1A2B3C0C', t('control'))}</w:sdtContent></w:sdt>`,
  'a cell without a line': table(''),
  'a table': table(line('1A2B3C0C', t('cell')) + line('1A2B3C0D', t('two'))),
};
describe('in a document without IDs what nobody is shown stays in its own line', () => {
  for (const alone of readFieldsInChanges ? [true, false] : [false]) for (const [name, beside] of Object.entries(BESIDE)) for (const some of [false, true]) {
    it(`beside ${name}, one line added and one taken away${some ? ', some lines with an ID' : ''}, ${alone ? 'one person alone' : 'shared'}`, async () => {
      readFieldsInChanges?.(alone);
      const source = docx('', 'the body', GONE + beside, line(IDS[1]!, t('abc') + EQUATION + t('def')) + ALIKE + (name.includes('at the end') ? table('') : ''));
      const session = openedAsSet(await createYrsSession({ clientId: (clientId += 1) }));
      sessions.push(session);
      session.openDocx(some ? withoutIds(source, /1A2B3C0[13B]/) : withoutIds(source), true);
      const named = (text: string) => session.paragraphs('body').find(line => line.text.startsWith(text))!.paraId;
      const record: EditorSaveRecord = { full: false };
      let document = withFooter(session.materializeDocx()!);
      const steps = [
        () => void session.splitParagraph({ story: 'body', paraId: named('First'), offset: 2 }),
        () => {
          const lines = session.paragraphs('body'), at = lines.findIndex(line => line.text === 'Gone');
          session.deleteRange({ story: 'body', start: { paraId: lines[at]!.paraId, offset: 0 }, end: { paraId: lines[at + 1]!.paraId, offset: 0 } });
        },
        () => void session.insertText({ story: 'body', paraId: named('Stays'), offset: 1 }, 'Q'),
      ];
      for (const [save, step] of steps.entries()) {
        step();
        document = yrsToDocument(session, document);
        document.originalBuffer = await saveEditorDocument(session, document, [], record);
        expect(record.full).toBe(true);
        const saved = drawn(document.originalBuffer);
        // Which line is which cannot be told beside a text box in such a block; one person alone is shown the equation.
        const own = alone ? 'abc(?:\\[~x~\\]|~\\[x\\]~)def' : name.includes('text box') ? 'abcdef' : 'abc\\[~x~\\]def';
        expect(saved.replace(/kept(?:box\/\/|\/as XML\/)/, ''), `save ${save + 1}`).toMatch(new RegExp(`/${own}/abcdef/+Last/$`));
        expect(saved).toContain(save === 2 ? '/SQtays/' : '/Stays/');
      }
    });
  }
});
