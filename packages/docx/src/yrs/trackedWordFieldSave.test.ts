import { afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { applyClipboardFragment } from './clipboardFragment';
import { openedAsSet, readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const O = 'http://schemas.openxmlformats.org';
const R = `${O}/officeDocument/2006/relationships`;
const NAMESPACES = `xmlns:w="${O}/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${R}"`;
const [FIRST, OWN, NEXT] = ['1A2B3C01', '1A2B3C02', '1A2B3C03'];

const run = (inner: string) => `<w:r>${inner}</w:r>`;
const t = (text: string) => run(`<w:t>${text}</w:t>`);
const char = (type: string) => run(`<w:fldChar w:fldCharType="${type}"/>`);
const code = (text: string) => run(`<w:instrText xml:space="preserve"> ${text} </w:instrText>`);
const ins = (inner: string) => `<w:ins w:id="41" w:author="Ada" w:date="2026-01-01T00:00:00Z">${inner}</w:ins>`;
const line = (id: string, inner: string) => `<w:p w14:paraId="${id}" w14:textId="77777777">${inner}</w:p>`;

/** A field put in with Track Changes on, as Word writes it: its separator stands in no change, what it shows in one or not. */
const FIELDS: Record<string, string> = {
  'a page number': ins(char('begin') + code('PAGE')) + char('separate') + t('12') + ins(char('end')),
  'a reference': ins(char('begin') + code('REF chap \\h')) + char('separate') + ins(t('Chapter') + char('end')),
  'the number of a caption': ins(char('begin') + code('SEQ Figure')) + char('separate') + ins(t('3') + char('end')),
  'a link': ins(char('begin') + code('HYPERLINK "https://example.com/"') + char('separate')) + t('link') + ins(char('end')),
  'an entry of a list of contents': ins(char('begin') + code('TOC')) + char('separate')
    + ins(char('begin') + code('PAGEREF a') + char('separate') + t('7') + char('end') + char('end')),
  'two fields': ins(char('begin') + code('PAGE')) + char('separate') + t('12') + ins(char('end')) + t('of')
    + ins(char('begin') + code('NUMPAGES')) + char('separate') + ins(t('34') + char('end')),
};

/** Where the lines stand, and the story they are. */
const PLACES: Record<string, { part: string; story: RegExp }> = {
  'the body': { part: 'word/document.xml', story: /^body$/ },
  'a cell': { part: 'word/document.xml', story: /^body:/ },
  'a header': { part: 'word/header1.xml', story: /^(?:hf|hdr)/ },
  'a footnote': { part: 'word/footnotes.xml', story: /^fn:/ },
};

function docx(field: string, place: string): Uint8Array {
  const lines = line(FIRST, t('First')) + line(OWN, t('abc') + field + t('def')) + line(NEXT, t('Next'));
  const at = (name: string, held: string) => (place === name ? held : '');
  const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${lines}</w:tc></w:tr></w:tbl>`;
  const override = (name: string, type: string) => `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml"/>`;
  const relation = (id: number, type: string, target: string) => `<Relationship Id="rId${id}" Type="${R}/${type}" Target="${target}"/>`;
  const relations = (inner: string) => toBytes(`<Relationships xmlns="${O}/package/2006/relationships">${inner}</Relationships>`);
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${O}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${override('document', 'document.main')}${override('header1', 'header')}${override('footnotes', 'footnotes')}</Types>`)],
    ['_rels/.rels', relations(relation(1, 'officeDocument', 'word/document.xml'))],
    ['word/_rels/document.xml.rels', relations(relation(2, 'header', 'header1.xml') + relation(3, 'footnotes', 'footnotes.xml'))],
    ['word/document.xml', toBytes(`<w:document ${NAMESPACES}><w:body>${at('the body', lines)}${at('a cell', cell)}${line('1A2B3C09', t('Last') + run('<w:footnoteReference w:id="2"/>'))}<w:sectPr><w:headerReference w:type="default" r:id="rId2"/></w:sectPr></w:body></w:document>`)],
    ['word/header1.xml', toBytes(`<w:hdr ${NAMESPACES}>${at('a header', lines) || line('1A2B3C08', t('Head'))}</w:hdr>`)],
    ['word/footnotes.xml', toBytes(`<w:footnotes ${NAMESPACES}><w:footnote w:id="2">${at('a footnote', lines) || line('1A2B3C07', t('Note'))}</w:footnote></w:footnotes>`)],
  ])));
}

const sessions: YrsSession[] = [];
let clientId = 44700;
beforeAll(async () => {
  const wasm = (path: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated', path)));
  await preloadEditWasm(wasm('edit/docx_edit_bg.wasm'));
  await preloadOpcWasm(wasm('opc/ooxml_opc_bg.wasm'));
}, 30_000);
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
  readFieldsInChanges?.(false);
});

interface Line { session: YrsSession; story: string; width: number }

/** What somebody does in the line, and the words on both sides of the field then, `|` for a new line. */
const ACTS: Record<string, [act: (line: Line) => unknown, ahead: string, behind: string]> = {
  'a letter ahead of it': [({ session, story }) => session.insertText({ story, paraId: OWN, offset: 1 }, 'Q'), 'aQbc', 'def'],
  'a letter right ahead of it': [({ session, story }) => session.insertText({ story, paraId: OWN, offset: 3 }, 'Q'), 'abcQ', 'def'],
  'a letter behind it': [({ session, story, width }) => session.insertText({ story, paraId: OWN, offset: width - 1 }, 'Q'), 'abc', 'deQf'],
  'a letter gone behind it': [({ session, story, width }) => session.deleteRange({ story, start: { paraId: OWN, offset: width - 1 }, end: { paraId: OWN, offset: width } }), 'abc', 'de'],
  'the letter right ahead of it gone': [({ session, story }) => session.deleteRange({ story, start: { paraId: OWN, offset: 2 }, end: { paraId: OWN, offset: 3 } }), 'ab', 'def'],
  'the letters on both sides gone': [({ session, story, width }) => {
    session.deleteRange({ story, start: { paraId: OWN, offset: width - 3 }, end: { paraId: OWN, offset: width - 2 } });
    session.deleteRange({ story, start: { paraId: OWN, offset: 2 }, end: { paraId: OWN, offset: 3 } });
  }, 'ab', 'ef'],
  'Enter ahead of it': [({ session, story }) => session.splitParagraph({ story, paraId: OWN, offset: 1 }), 'a|bc', 'def'],
  'Enter behind it': [({ session, story, width }) => session.splitParagraph({ story, paraId: OWN, offset: width - 1 }), 'abc', 'de|f'],
  'the next line joined to it': [({ session, story }) => session.mergeParagraphs(story, OWN), 'abc', 'defNext'],
};

const plain = (xml: string) => xml.replaceAll(' xml:space="preserve"', '');
/** The lines from the first one to the one behind the field, `|` between them, without empty runs. */
const linesOf = (xml: string) => plain(xml).replace(/^.*?(?=<w:r><w:t>First)/s, '').replace(/(Next<\/w:t><\/w:r>).*$/s, '$1')
  .replaceAll(t(''), '').replaceAll('<w:r><w:t/></w:r>', '').replace(/<\/w:p><w:p [^>]*>/g, '|').replaceAll('</w:t></w:r><w:r><w:t>', '');

async function saved(field: string, place: string, alone: boolean, edit: (line: Line) => unknown): Promise<string> {
  readFieldsInChanges?.(alone);
  const session = openedAsSet(await createYrsSession({ clientId: (clientId += 1) }));
  sessions.push(session);
  session.openDocx(docx(field, place), true);
  const story = session.storyIds().find(id => PLACES[place]!.story.test(id))!;
  edit({ session, story, width: session.paragraphSpans(story)[1]!.length });
  const { bytes, structureDropped } = await saveYrsDocx(session, { updateModifiedDate: false });
  expect(structureDropped ?? []).toEqual([]);
  return linesOf(new TextDecoder().decode(unzipContainer(bytes)[PLACES[place]!.part]));
}

const CY = { name: 'Cy', date: '2026-03-03T00:00:00Z' };
const FIELD = /\{([^{|}]*)\|([^{|}]*)\}/g;
/** The line with each field as `{code|what it shows}` and everything else as what somebody sees of it, `/` for a new line. */
const seen = (lines: string) => lines.replaceAll(char('begin'), '{').replaceAll(char('separate'), '|').replaceAll(char('end'), '}')
  .replace(/<w:instrText[^>]*>([^<]*)<\/w:instrText>/g, '$1').replace(/<\/w:p><w:p [^>]*>/g, '/').replace(/<[^>]*>/g, '');

/** Lines in which Word keeps words and a field in one insertion, as it does for what one person puts in at a time. */
const TOGETHER: Record<string, string> = {
  'a word and a page number': ins(t('Page ') + char('begin') + code('PAGE')) + char('separate') + t('12') + ins(char('end')),
  'a page number of how many': ins(t('Page ') + char('begin') + code('PAGE')) + char('separate') + t('12') + ins(char('end') + t(' of ') + char('begin') + code('NUMPAGES')) + char('separate') + t('34') + ins(char('end')),
  'a word, a reference and a word': ins(t('see ') + char('begin') + code('REF chap')) + char('separate') + ins(t('Chapter') + char('end') + t(' too')),
};

describe('a field that Word put in with Track Changes on', () => {
  for (const alone of readFieldsInChanges ? [true, false] : [false]) for (const [name, own] of Object.entries(TOGETHER)) {
    for (const [how, put, typed] of [
      ['a letter', (session, at) => session.insertText(at, 'Q'), 'Q'],
      ['a suggested letter', (session, at) => session.insertText(at, 'Q', CY), 'Q'],
      ['a paste', (session, at) => applyClipboardFragment(session, { story: at.story, start: at, end: at }, { paragraphs: [{ text: 'QR' }] }), 'QR'],
      ['Enter', (session, at) => session.splitParagraph(at), '/'],
    ] as Array<[string, (session: YrsSession, at: { story: string; paraId: string; offset: number }) => unknown, string]>) {
      it(`${name} in one insertion: ${how} at every place of the line is seen and leaves the fields, ${alone ? 'one person alone' : 'shared'}`, async () => {
        const words = `abc${seen(own).replace(FIELD, '$2')}def`;
        // The code of each field, and where what it shows begins and ends among the words.
        const fields = [...seen(own).matchAll(FIELD)].map(({ 1: code, 2: shown, index }) => {
          const from = 'abc'.length + seen(own).slice(0, index).replace(FIELD, '$2').length;
          return { code: code!, from, to: from + shown!.length };
        });
        for (let offset = 0; offset <= words.length; offset += 1) {
          readFieldsInChanges?.(alone);
          const open = async (bytes: Uint8Array) => {
            const session = openedAsSet(await createYrsSession({ clientId: (clientId += 1) }));
            sessions.push(session);
            session.openDocx(bytes, true);
            return session;
          };
          const session = await open(docx(own, 'the body'));
          expect(session.paragraphs('body')[1]!.text).toBe(words);
          put(session, { story: 'body', paraId: OWN, offset });
          const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
          const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
          const line = seen(xml.slice(xml.indexOf(t('First')) + t('First').length + '</w:p>'.length, xml.indexOf(t('Next'))).replace(/^<w:p [^>]*>/, '').replace(/<\/w:p><w:p [^>]*>$/, ''));
          // Enter inside what a field shows divides it: it is words then.
          const left = fields.filter(({ from, to }) => !(how === 'Enter' && from < offset && offset < to));
          expect([...line.matchAll(FIELD)].map(([, code]) => code), `${offset}: ${line}`).toEqual(left.map(({ code }) => code));
          expect(line.replace(FIELD, '$2'), `${offset}: ${line}`).toBe(words.slice(0, offset) + typed + words.slice(offset));
          const again = await open(bytes);
          expect(again.paragraphs('body').slice(1, -2).map(({ text }) => text).join('/')).toBe(words.slice(0, offset) + typed + words.slice(offset));
          for (const opened of sessions.splice(0)) opened.destroy();
        }
      });
    }
  }
  for (const alone of readFieldsInChanges ? [true, false] : [false]) {
    const who = alone ? 'one person alone' : 'shared';
    for (const place of Object.keys(PLACES)) for (const [name, field] of Object.entries(FIELDS)) for (const [act, [edit, ahead, behind]] of Object.entries(ACTS)) {
      // Shown to nobody, it goes with the letters it stood between.
      if (!alone && name.startsWith('an entry') && act === 'the letters on both sides gone') continue;
      it(`${name} in ${place} stays as it is after ${act}, ${who}`, async () => {
        const lines = (words: string) => words.split('|').map(t).join('|');
        // Shared, nobody is shown a field inside a change: a letter at its place goes behind it.
        const [front, back] = !alone && name.startsWith('an entry') && ahead === 'abcQ' ? ['abc', 'Qdef'] : [ahead, behind];
        expect(await saved(field, place, alone, edit)).toBe(`${t('First')}|${lines(front)}${plain(field)}${lines(back)}${back.endsWith('Next') ? '' : `|${t('Next')}`}`);
      });
    }

    const suggested = `<w:ins w:id="ID" w:author="Cy" w:date="${CY.date}">${t('Q')}</w:ins>`;
    const ids = (xml: string) => xml.replace(/w:id="\d+" w:author="Cy"/g, 'w:id="ID" w:author="Cy"');
    const bens = (words: string) => `<w:ins w:id="51" w:author="Ben" w:date="2026-02-02T00:00:00Z">${t(words)}</w:ins>`;
    for (const name of ['a page number', 'a reference']) for (const how of ['acceptChange', 'rejectChange'] as const) {
      it(`${name} stays as it is when somebody else's change on each side of it is decided: ${how}, ${who}`, async () => {
        const field = plain(FIELDS[name]!);
        const lines = await saved(`${bens('new')}${FIELDS[name]!}${bens('er')}`, 'the body', alone, ({ session }) => {
          const next = () => session.listRevisions().find(({ author }) => author === 'Ben');
          for (let change = next(); change; change = next()) session[how]({ revisionId: change.revisionId });
        });
        const [ahead, behind] = how === 'acceptChange' ? ['abcnew', 'erdef'] : ['abc', 'def'];
        expect(lines).toBe(`${t('First')}|${t(ahead)}${field}${t(behind)}|${t('Next')}`);
      });
    }

    for (const [name, was, now] of [
      ['a page number', t('12'), (typed: string) => t('1') + typed + t('2')],
      ['a link', t('link'), (typed: string) => t('l') + typed + t('ink')],
      ['a reference', t('Chapter') + char('end'), (typed: string) => `${t('C')}</w:ins>${typed}${ins('').replace('</w:ins>', '')}${t('hapter')}${char('end')}`],
    ] as const) for (const [how, author, typed] of [['typed', undefined, t('Q')], ['suggested', CY, suggested]] as const) {
      it(`${name} stays around a letter ${how} in what it shows, ${who}`, async () => {
        const field = plain(FIELDS[name]!).replace(was, now(typed)).replaceAll('</w:t></w:r><w:r><w:t>', '');
        const lines = await saved(FIELDS[name]!, 'the body', alone, ({ session, story }) => session.insertText({ story, paraId: OWN, offset: 4 }, 'Q', author));
        expect(ids(lines)).toBe(`${t('First')}|${t('abc')}${field}${t('def')}|${t('Next')}`);
      });
    }
  }
});
