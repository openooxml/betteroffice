import { beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { attemptSelectiveSave, parseDocx } from '../docx';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import type { Paragraph } from '../types/document';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const WASM = resolve(import.meta.dir, '../wasm/generated');
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const PART = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const FIRST = 'https://example.com/first?a=1&b=2';
const SECOND = 'https://example.com/second';
const OLD = 'https://example.com/old';
const ADA = { name: 'Ada', date: '2026-07-14T12:00:00Z' };

const run = (text: string, tag = 't') => `<w:r><w:${tag} xml:space="preserve">${text}</w:${tag}></w:r>`;
const change = (tag: string, content: string) =>
  `<w:${tag} w:id="7" w:author="${ADA.name}" w:date="${ADA.date}">${content}</w:${tag}>`;
const relationships = (entries: string) => toBytes(
  `<Relationships xmlns="${PACKAGE}/relationships">${entries}` +
  `<Relationship Id="rIdOld" Type="${R}/hyperlink" Target="${OLD}" TargetMode="External"/></Relationships>`
);

const PLACES = {
  body: { story: 'body', part: 'document', id: '10000001' },
  cell: { story: 'body:t0:r0c0', part: 'document', id: '10000002' },
  header: { story: 'hf:rIdHeader', part: 'header1', id: '10000003' },
  footer: { story: 'hf:rIdFooter', part: 'footer1', id: '10000004' },
  footnote: { story: 'fn:2', part: 'footnotes', id: '10000005' },
  endnote: { story: 'en:2', part: 'endnotes', id: '10000006' },
};
type Place = keyof typeof PLACES;

function file(place: Place, content: string): Uint8Array {
  const paragraph = (at: Place) => `<w:p w14:paraId="${PLACES[at].id}">${at === place ? content : run('other')}</w:p>`;
  const root = (tag: string, inner: string) => toBytes(`<w:${tag} xmlns:w="${W}" xmlns:r="${R}" xmlns:w14="${W14}">${inner}</w:${tag}>`);
  const type = (part: string, kind: string) => `<Override PartName="/word/${part}.xml" ContentType="${PART}.${kind}+xml"/>`;
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${type('document', 'document.main')}${type('header1', 'header')}${type('footer1', 'footer')}${type('footnotes', 'footnotes')}${type('endnotes', 'endnotes')}</Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', relationships(`<Relationship Id="rIdHeader" Type="${R}/header" Target="header1.xml"/><Relationship Id="rIdFooter" Type="${R}/footer" Target="footer1.xml"/><Relationship Id="rIdFootnotes" Type="${R}/footnotes" Target="footnotes.xml"/><Relationship Id="rIdEndnotes" Type="${R}/endnotes" Target="endnotes.xml"/>`)],
    ['word/_rels/footnotes.xml.rels', relationships('')],
    ['word/_rels/endnotes.xml.rels', relationships('')],
    ['word/footnotes.xml', root('footnotes', `<w:footnote w:id="2">${paragraph('footnote')}</w:footnote>`)],
    ['word/endnotes.xml', root('endnotes', `<w:endnote w:id="2">${paragraph('endnote')}</w:endnote>`)],
    ['word/_rels/header1.xml.rels', relationships('')],
    ['word/_rels/footer1.xml.rels', relationships('')],
    ['word/header1.xml', root('hdr', paragraph('header'))],
    ['word/footer1.xml', root('ftr', paragraph('footer'))],
    ['word/document.xml', root('document', `<w:body>${paragraph('body')}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${paragraph('cell')}</w:tc></w:tr></w:tbl><w:p><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:endnoteReference w:id="2"/></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:footerReference w:type="default" r:id="rIdFooter"/></w:sectPr></w:body>`)],
  ])));
}

function link(session: YrsSession, story: string, start: number, end: number, href = FIRST): void {
  const { paraId } = session.paragraphs(story)[0]!;
  session.setHyperlink({ story, start: { paraId, offset: start }, end: { paraId, offset: end } }, { href });
}

const shownLinks = (session: YrsSession, story: string) =>
  session.storySegments(story).flatMap(({ attributes }) => (attributes?.hyperlink as { href?: string } | undefined)?.href ?? []);

/**
 * The edited paragraph as saved: its words, its changes and fields in braces, and its links in square brackets
 * with their address; the addresses the part has; and the addresses shown when the file is opened again.
 */
async function savedLinks(place: Place, content: string, edit: (session: YrsSession, story: string) => void) {
  const { story, part, id } = PLACES[place];
  const session = await createYrsSession();
  const reopened = await createYrsSession();
  try {
    session.openDocx(file(place, content), true);
    edit(session, story);
    const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
    const text = (path: string) => new TextDecoder().decode(unzipContainer(bytes)[path]);
    const entries = [...text(`word/_rels/${part}.xml.rels`).matchAll(/<Relationship\b[^>]*TargetMode="External"[^>]*>/g)].map(([entry]) => {
      const attribute = (name: string) => new RegExp(`\\b${name}="([^"]*)"`).exec(entry)![1]!;
      return { id: attribute('Id'), target: attribute('Target').replaceAll('&amp;', '&') };
    });
    expect(entries[0]).toEqual({ id: 'rIdOld', target: OLD });
    const target = (rId: string) => entries.filter((entry) => entry.id === rId).map((entry) => entry.target).join() || `${rId} is missing`;
    const saved = new RegExp(`<w:p w14:paraId="${id}">[^]*?</w:p>`).exec(text(`word/${part}.xml`))![0]
      .replace(/<w:p [^>]*>|<\/?w:(?:r|p)>|<w:instrText[^]*?<\/w:instrText>/g, '')
      .replace(/<w:(?:t|delText)(?: [^>]*)?>([^<]*)<\/w:(?:t|delText)>/g, '$1')
      .replace(/<w:hyperlink r:id="([^"]*)"[^>]*>/g, (_, rId: string) => `[${target(rId)} `).replace(/<w:hyperlink w:anchor="([^"]*)">/g, '[#$1 ').replaceAll('</w:hyperlink>', ']')
      .replace(/<w:(ins|del|moveTo|moveFrom)\b[^>]*>/g, '{$1 ').replace(/<\/w:(?:ins|del|moveTo|moveFrom)>/g, '}')
      .replace(/<w:fldChar w:fldCharType="(\w+)"\/>/g, (_, type: string) => ({ begin: '{', separate: 'field ', end: '}' })[type]!);
    reopened.openDocx(bytes, true);
    return { saved, addresses: entries.map((entry) => entry.target), shown: shownLinks(reopened, story) };
  } finally {
    session.destroy();
    reopened.destroy();
  }
}

describe('a new link inside a tracked change or a field', () => {
  beforeAll(async () => {
    await preloadEditWasm(new Uint8Array(readFileSync(`${WASM}/edit/docx_edit_bg.wasm`)));
    await preloadOpcWasm(new Uint8Array(readFileSync(`${WASM}/opc/ooxml_opc_bg.wasm`)));
  }, 60_000);

  for (const place of Object.keys(PLACES) as Place[]) {
    for (const [kind, tag] of Object.entries({ inserted: 'ins', struck: 'del', 'moved in': 'moveTo', 'moved away': 'moveFrom' })) {
      it(`keeps its address on ${kind} words of the ${place}`, async () => {
        const content = change(tag, run('one two', tag === 'del' ? 'delText' : 't'));
        expect(await savedLinks(place, content, (session, story) => link(session, story, 0, 3)))
          .toEqual({ saved: `{${tag} [${FIRST} one] two}`, addresses: [OLD, FIRST], shown: [FIRST] });
      });
    }
  }

  it('keeps its address on words typed as a suggestion', async () => {
    expect(await savedLinks('body', run('one two'), (session, story) => {
      session.insertText({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 3 }, 'new', ADA);
      link(session, story, 3, 6);
    })).toEqual({ saved: `one{ins [${FIRST} new]} two`, addresses: [OLD, FIRST], shown: [FIRST] });
  });

  it('keeps its address beside another new link and a link of the file, whose id stays', async () => {
    const content = change('ins', `<w:hyperlink r:id="rIdOld">${run('old')}</w:hyperlink>${run('one two')}`);
    expect(await savedLinks('body', content, (session, story) => {
      link(session, story, 3, 6);
      link(session, story, 7, 10, SECOND);
    })).toEqual({
      saved: `{ins [${OLD} old][${FIRST} one] [${SECOND} two]}`, addresses: [OLD, FIRST, SECOND], shown: [OLD, FIRST, SECOND],
    });
  });

  it('keeps its address in place of a link in the result of a field', async () => {
    const field = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
    const content = `${run('see ')}${field('begin')}<w:r><w:instrText> QUOTE </w:instrText></w:r>${field('separate')}<w:hyperlink r:id="rIdOld">${run('old')}</w:hyperlink>${field('end')}`;
    expect(await savedLinks('body', content, (session, story) => link(session, story, 4, 7)))
      .toEqual({ saved: `see {field [${FIRST} old]}`, addresses: [OLD, FIRST], shown: [FIRST] });
  });

  it('leaves links of the file as they are when a letter is typed beside them', async () => {
    const content = change('ins', `<w:hyperlink r:id="rIdOld">${run('old')}</w:hyperlink><w:hyperlink r:id="rIdGone">${run('gone')}</w:hyperlink>${run('one')}`);
    const { saved, addresses } = await savedLinks('body', content, (session, story) =>
      session.insertText({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 8 }, 'x'));
    expect(saved).toBe(`{ins [${OLD} old][rIdGone is missing gone]o}x{ins ne}`);
    expect(addresses).toEqual([OLD]);
  });

  it('does not take the id of a link whose own entry is missing', async () => {
    const content = change('ins', `<w:hyperlink r:id="rId1">${run('gone')}</w:hyperlink>${run('one two')}`);
    const { saved, addresses } = await savedLinks('body', content, (session, story) => link(session, story, 4, 7));
    expect(saved).toBe(`{ins [rId1 is missing gone][${FIRST} one] two}`);
    expect(addresses).toEqual([OLD, FIRST]);
  });

  it('is left to the full save, as a new link on ordinary text is', async () => {
    const source = file('body', change('ins', run('one two'))).slice().buffer;
    const document = await parseDocx(source);
    const paragraph = document.package.document.content[0] as Paragraph;
    const [insertion] = paragraph.content;
    if (insertion?.type !== 'insertion') throw new Error('expected an insertion');
    const save = () => attemptSelectiveSave(document, source, {
      changedParaIds: new Set([PLACES.body.id]),
      structuralChange: false,
      hasUntrackedChanges: false,
    });
    expect(await save()).not.toBeNull();
    insertion.content = [{ type: 'hyperlink', href: FIRST, children: insertion.content.filter((item) => item.type === 'run') }];
    expect(await save()).toBeNull();
  });
});
