import { afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { breaksInTheirPlaces } from './breakPlaces';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const WASM = resolve(import.meta.dir, '../wasm/generated');
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';

const run = (inner: string) => `<w:r>${inner}</w:r>`;
const t = (text: string) => run(`<w:t xml:space="preserve">${text}</w:t>`);
const PAGE = run('<w:br w:type="page"/>');
const COLUMN = run('<w:br w:type="column"/>');
const SOFT = run('<w:br/>');
const LINK = `<w:hyperlink w:anchor="here">${t('Go')}<w:fldSimple w:instr=" PAGE ">${t('1')}</w:fldSimple></w:hyperlink>`;
const TAG = `<w:smartTag w:uri="urn:x" w:element="place">${t('tag')}</w:smartTag>`;

const paragraph = (id: string, inner: string) => `<w:p w14:paraId="${id}">${inner}</w:p>`;
const AROUND = [
  ['cell', (inner: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${inner}</w:tc></w:tr></w:tbl>`],
  ['control', (inner: string) => `<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`],
] as const;

/** A document of `lines`, whose paragraphs are L1, L2 and so on, with `block` behind the first. */
function docx(lines: readonly string[], block = ''): Uint8Array {
  const type = '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>';
  const body = lines.map((inner, index) => paragraph(id(index + 1), inner) + (index === 0 ? block : '')).join('');
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${type}</Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="d" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>${body}<w:sectPr/></w:body></w:document>`)],
  ])));
}

const id = (line: number) => `0000000${line}`;
const sessions: YrsSession[] = [];
let clientId = 95100;

async function opened(lines: readonly string[], block = ''): Promise<YrsSession> {
  const session = await createYrsSession({ clientId: (clientId += 1) });
  sessions.push(session);
  session.openDocx(docx(lines, block), true);
  return session;
}

/** A colleague's session of the same document, which did not open the file into it. */
async function colleague(session: YrsSession, lines: readonly string[], block = ''): Promise<YrsSession> {
  const other = await createYrsSession({ clientId: (clientId += 1) });
  sessions.push(other);
  other.openDocx(docx(lines, block), false);
  other.applyUpdate(session.encodeState());
  return other;
}

/** The saved lines: `|` ends one, `#` is a page break, `%` a column break, `~` a line break, `[` opens a smart tag. */
async function saved(session: YrsSession, useLocalProvenance = false): Promise<string> {
  const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false, useLocalProvenance });
  const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  const signs: Record<string, string> = { page: '#', column: '%' };
  const tokens = /<w:t(?: [^>]*)?>([^<]*)<|<w:br w:type="(page|column)"\/>|(<\/w:p>)|(<w:br\/>)|(<w:smartTag )/g;
  return [...xml.matchAll(tokens)].map(([, text, kind, end, soft]) => text ?? signs[kind!] ?? (end ? '|' : soft ? '~' : '[')).join('');
}

/** Where line `line` stands in the story, by its place, and how wide it is. */
const line = (session: YrsSession, place: number) => session.paragraphs('body')[place - 1]!.paraId;
/** Deletes the break in front of the line at `place`. */
const removeBreak = (session: YrsSession, place: number) =>
  session.deleteRange({ story: 'body', start: { paraId: line(session, place), offset: 0 }, end: { paraId: line(session, place), offset: 1 } });
const putBreak = (session: YrsSession, place: number) => session.insertPageBreak({ story: 'body', paraId: line(session, place), offset: 0 });
/** Enter at the end of the line at `place`, whose words are `width` wide. */
const newLine = (session: YrsSession, place: number, offset: number) => session.splitParagraph({ story: 'body', paraId: line(session, place), offset });

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(`${WASM}/edit/docx_edit_bg.wasm`)));
  await preloadOpcWasm(new Uint8Array(readFileSync(`${WASM}/opc/ooxml_opc_bg.wasm`)));
}, 60_000);

afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

const OWN = [
  ['words', t('cat') + PAGE + t('dog'), 'cat#dog', 6],
  ['a line break', t('x') + SOFT + t('cat') + PAGE + t('dog'), 'x~cat#dog', 8],
  ['a link that holds a field', LINK + PAGE + t('dog'), 'Go1#dog', 6],
  ['a column break', t('x') + SOFT + t('cat') + COLUMN + t('dog'), 'x~cat%dog', 8],
] as const;

describe('a break is told by what it is, not by how many there are', () => {
  for (const [name, own, shown, width] of OWN) {
    it(`goes from its line when it is deleted, and a smart tag beside it stays: ${name}`, async () => {
      const session = await opened([t('a'), TAG + own, t('b'), t('c'), t('d')]);
      removeBreak(session, 3);
      expect(await saved(session)).toBe(`a|[tag${shown.replace(/[#%]/, '')}|b|c|d|`);
    });

    it(`stays between its words when a line is put behind it: ${name}`, async () => {
      const session = await opened([t('a'), own, t('b'), t('c'), t('d')]);
      newLine(session, 2, width);
      expect(await saved(session)).toBe(`a|${shown}||b|c|d|`);
    });

    it(`goes, and a new one in front of the next line stays: ${name}`, async () => {
      const session = await opened([t('a'), own, t('b'), t('c'), t('d')]);
      removeBreak(session, 3);
      newLine(session, 2, width);
      putBreak(session, 4);
      expect(await saved(session)).toBe(`a|${shown.replace(/[#%]/, '')}||#b|c|d|`);
    });

    it(`stays, and so does a new one in front of its line: ${name}`, async () => {
      const session = await opened([t('a'), own, t('b'), t('c'), t('d')]);
      putBreak(session, 2);
      expect(await saved(session)).toBe(`a|#${shown}|b|c|d|`);
    });

    it(`is deleted and its line is then made bold: ${name}`, async () => {
      const session = await opened([t('a'), own, t('b'), t('c'), t('d')]);
      removeBreak(session, 3);
      session.formatRange({ story: 'body', start: { paraId: id(2), offset: 0 }, end: { paraId: id(2), offset: 1 } }, { bold: true });
      expect(await saved(session)).toBe(`a|${shown.replace(/[#%]/, '')}|b|c|d|`);
    });

    it(`stays in an edited line in front of one with a break of its own: ${name}`, async () => {
      const session = await opened([t('a'), own, t('y') + SOFT + t('z') + PAGE + t('e'), t('c'), t('d')]);
      session.insertText({ story: 'body', paraId: id(2), offset: 0 }, 'q');
      expect(await saved(session)).toBe(`a|q${shown}|y~z#e|c|d|`);
    });

    it(`stays in each of two such lines when a letter comes into the first: ${name}`, async () => {
      const session = await opened([t('a'), own, own, t('b'), t('c')]);
      session.insertText({ story: 'body', paraId: id(2), offset: width }, 'q');
      expect(await saved(session)).toBe(`a|${shown}q|${shown}|b|c|`);
    });

    it(`stays in each of two such lines when the second is made bold: ${name}`, async () => {
      const session = await opened([t('a'), own, own, t('b'), t('c')]);
      session.formatRange({ story: 'body', start: { paraId: id(3), offset: 1 }, end: { paraId: id(3), offset: 1 + width } }, { bold: true });
      expect(await saved(session)).toBe(`a|${shown}|${shown}|b|c|`);
    });

    it(`stays once when Enter is pressed in front of the next line and that one is made bold: ${name}`, async () => {
      const session = await opened([t('a'), own, t('bb'), t('c')]);
      newLine(session, 3, 0);
      const behind = session.paragraphs('body').find(({ text }) => text.includes('bb'))!;
      session.formatRange({ story: 'body', start: { paraId: behind.paraId, offset: 0 }, end: { paraId: behind.paraId, offset: 2 } }, { bold: true });
      expect(await saved(session)).toBe(`a|${shown}||bb|c|`);
      session.insertText({ story: 'body', paraId: id(4), offset: 0 }, 'q');
      expect(await saved(session)).toBe(`a|${shown}||bb|qc|`);
    });

    it(`is the same for a colleague: ${name}`, async () => {
      const lines = [t('a'), TAG + own, t('b'), t('c'), t('d')];
      const session = await opened(lines);
      const other = await colleague(session, lines);
      removeBreak(other, 3);
      session.applyUpdate(other.encodeStateAsUpdate(session.encodeStateVector()));
      expect(await saved(other)).toBe(`a|[tag${shown.replace(/[#%]/, '')}|b|c|d|`);
      expect(await saved(session)).toBe(await saved(other));
    });
  }

  it('stays between the same letters when its line is divided, joined or edited', async () => {
    const lines = [t('a'), t('ab') + PAGE + t('cd'), t('b'), t('c')];
    const edits: Array<[string, (session: YrsSession) => void]> = [
      ['a|a|b#cd|b|c|', (session) => newLine(session, 2, 1)],
      ['a|ab#c|d|b|c|', (session) => newLine(session, 2, 3)],
      ['aab#cd|b|c|', (session) => session.mergeParagraphs('body', id(1))],
      ['a|b#cd|b|c|', (session) => session.deleteRange({ story: 'body', start: { paraId: id(2), offset: 0 }, end: { paraId: id(2), offset: 1 } })],
      ['aab#cd|b|c|', (session) => {
        session.mergeParagraphs('body', id(1));
        const { paraId } = session.paragraphs('body')[0]!;
        session.formatRange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 1 } }, { bold: true });
      }],
      ['a|a#d|b|c|', (session) => session.deleteRange({ story: 'body', start: { paraId: id(2), offset: 1 }, end: { paraId: id(2), offset: 3 } })],
    ];
    for (const [wanted, edit] of edits) {
      const session = await opened(lines);
      edit(session);
      expect(await saved(session)).toBe(wanted);
    }
  });

  it('stays where it is in a document of one line that is divided', async () => {
    for (const [at, wanted] of [[1, 'a|b#cd|'], [3, 'ab#c|d|'], [4, 'ab#cd||']] as const) {
      const session = await opened([t('ab') + PAGE + t('cd')]);
      newLine(session, 1, at);
      expect(await saved(session)).toBe(wanted);
    }
  });

  it('stays in its place behind a symbol in an edited line', async () => {
    const symbol = run('<w:sym w:font="Wingdings" w:char="F0E0"/>');
    const session = await opened([symbol + t('cat') + PAGE + LINK, t('b'), t('c')]);
    session.insertText({ story: 'body', paraId: id(1), offset: 2 }, 'q');
    expect(await saved(session)).toBe('cqat#Go1|b|c|');
  });

  it('at the end of the last line stays or goes with the line behind it', async () => {
    const lines = [t('a'), t('b') + PAGE];
    const typed = await opened(lines);
    newLine(typed, 1, 1);
    expect(await saved(typed)).toBe('a||b#|');
    const removed = await opened([t('a') + PAGE, t('b') + PAGE]);
    removeBreak(removed, 2);
    expect(await saved(removed)).toBe('a|b#|');
  });

  it('that closed its line closes a line put between', async () => {
    const session = await opened([t('a'), t('b') + PAGE, t('c'), t('d'), t('e')]);
    newLine(session, 2, 1);
    session.insertText({ story: 'body', paraId: line(session, 3), offset: 0 }, 'z');
    expect(await saved(session)).toBe('a|b|z#|c|d|e|');
  });

  it('is there again after an undo, in its place, also when somebody types in its line then', async () => {
    const letter = await opened([t('a'), t('cat') + PAGE, t('b'), t('c')]);
    letter.deleteRange({ story: 'body', start: { paraId: id(2), offset: 2 }, end: { paraId: id(2), offset: 3 } });
    letter.undo();
    letter.insertText({ story: 'body', paraId: id(2), offset: 2 }, 'q');
    letter.mergeParagraphs('body', id(1));
    expect(await saved(letter)).toBe('acaqt#|b|c|');
    const own = await opened([t('a'), t('cat') + PAGE + t('dog'), t('b'), t('c')]);
    removeBreak(own, 3);
    own.undo();
    own.insertText({ story: 'body', paraId: id(2), offset: 1 }, 'q');
    newLine(own, 2, 7);
    expect(await saved(own)).toBe('a|cqat#dog||b|c|');
    const session = await opened([t('a'), t('x') + SOFT + t('cat') + PAGE + t('dog'), t('b'), t('c')]);
    removeBreak(session, 3);
    session.undo();
    session.insertText({ story: 'body', paraId: id(4), offset: 0 }, 'q');
    expect(await saved(session)).toBe('a|x~cat#dog|b|qc|');
  });

  it('alone in its line stays there when that line is joined, undone and joined to the one before', async () => {
    const session = await opened([t('a'), PAGE, PAGE, t('b'), t('c')]);
    session.mergeParagraphs('body', id(3));
    session.undo();
    session.mergeParagraphs('body', id(2));
    expect(await saved(session)).toBe('a|##|b|c|');
  });

  it('in front of a line leaves that line its smart tag when somebody types in it', async () => {
    const session = await opened([t('a'), t('ab') + PAGE + t('cd'), TAG + t('b'), t('c')]);
    session.insertText({ story: 'body', paraId: id(3), offset: 5 }, 'q');
    expect(await saved(session)).toBe('a|ab#cd|[tagbq|c|');
  });

  it('in front of the words of a line stays when somebody types behind a line that closes with another', async () => {
    const session = await opened([t('a'), LINK + COLUMN + t('dog'), PAGE + t('ab')]);
    session.insertText({ story: 'body', paraId: id(3), offset: 3 }, 'q');
    expect(await saved(session)).toBe('a|Go1%dog|#abq|');
  });

  it('stays inside the link that holds the letters on both sides of it', async () => {
    const link = (inner: string) => `<w:hyperlink w:anchor="there">${inner}</w:hyperlink>`;
    const session = await opened([t('a'), link(t('Go') + PAGE + t('on')) + LINK, t('b'), t('c')]);
    session.insertText({ story: 'body', paraId: id(2), offset: 1 }, 'q');
    session.mergeParagraphs('body', id(1));
    expect(await saved(session)).toBe('aGqo#onGo1|b|c|');
    const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
    expect(new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']).split('<w:hyperlink ')).toHaveLength(3);
  });

  it('of two lines one behind the other goes alone', async () => {
    const session = await opened([t('ab') + PAGE + t('cd'), t('x') + SOFT + t('cat') + PAGE + t('dog'), t('b'), t('c')]);
    removeBreak(session, 2);
    expect(await saved(session)).toBe('abcd|x~cat#dog|b|c|');
  });
});

describe('a break that goes or comes while the page gets another width', () => {
  const wider = (session: YrsSession) => session.setSectionProperties('final', { pageWidth: 15000 });
  const lines = [t('a'), t('ab') + PAGE, t('cd'), t('e')];
  for (const [name, edit, wanted] of [
    ['is deleted', (session: YrsSession) => removeBreak(session, 3), 'a|ab|cd|e|'],
    ['is new', (session: YrsSession) => putBreak(session, 4), 'a|ab#|cd|#e|'],
  ] as const) {
    for (const first of ['width', 'break']) {
      it(`${name}, the ${first} first`, async () => {
        const session = await opened(lines);
        for (const act of first === 'width' ? [wider, edit] : [edit, wider]) act(session);
        expect(await saved(session)).toBe(wanted);
        const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
        expect(new TextDecoder().decode(unzipContainer(bytes)['word/document.xml'])).toContain('w:w="15000"');
      });
    }
  }

  // A file with either is not read just as it is written.
  for (const [file, last] of [['a raw &', t('A & B')], ['a comment that holds a tag', `${t('end')}<!-- <draft/> -->`]] as const)
    for (const [where, around] of [['the text', (inner: string) => inner], ['a control', AROUND[1][1]]] as const)
      for (const bold of [false, true]) for (const [name, came] of [['is deleted', false], ['is new', true]] as const) {
        it(`${name}${bold ? ', with a bold elsewhere' : ''}, in ${where} of a file with ${file}`, async () => {
          const session = await opened([t('a'), t('mid'), t('e'), last], around([t('ab') + PAGE, t('cd'), t('ef')].map((line, n) => paragraph(`0000005${n + 1}`, line)).join('')));
          const story = session.storyIds().find((id) => session.paragraphs(id).some(({ text }) => text === 'cd'))!;
          const at = (words: string) => session.storyIds().flatMap((id) => session.paragraphs(id)).find(({ text }) => text === words)!.paraId;
          if (came) session.insertPageBreak({ story, paraId: at('ef'), offset: 0 });
          else session.deleteRange({ story, start: { paraId: at('cd'), offset: 0 }, end: { paraId: at('cd'), offset: 1 } });
          if (bold) session.formatRange({ story: 'body', start: { paraId: at('e'), offset: 0 }, end: { paraId: at('e'), offset: 1 } }, { bold: true });
          wider(session);
          for (const _ of ['a save', 'the next one']) {
            const file = await saved(session);
            expect(file.match(/#/g) ?? []).toHaveLength(came ? 2 : 0);
            const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false }), xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
            expect(xml).toContain('w:w="15000"');
            if (bold) expect(xml).toMatch(/<w:b\/>(?:(?!<w:t[ >]).)*<w:t[^>]*>e</);
          }
        });
      }
});

describe('somebody who opened another version of the file', () => {
  const lines = [t('cat') + PAGE + t('dog'), t('one'), t('ab') + PAGE + t('cd'), t('two')];
  /** Somebody in the same document whose own file has `other` lines. */
  async function guest(session: YrsSession, other: readonly string[]): Promise<YrsSession> {
    const peer = await createYrsSession({ clientId: (clientId += 1) });
    sessions.push(peer);
    peer.openDocx(docx(other), false);
    peer.applyUpdate(session.encodeState());
    return peer;
  }
  for (const [name, other] of [
    ['one line more', [...lines, t('more')]],
    ['two lines in another order', [lines[0]!, lines[2]!, lines[1]!, lines[3]!]],
  ] as const) {
    it(`does not get a deleted break back: ${name}`, async () => {
      const session = await opened(lines);
      removeBreak(session, 2);
      const [first] = (await saved(await guest(session, other))).split('|');
      expect(first).toBe('catdog');
    });

    it(`saves as many breaks as there are after an edit: ${name}`, async () => {
      const session = await opened(lines);
      session.insertText({ story: 'body', paraId: id(2), offset: 1 }, 'q');
      expect((await saved(await guest(session, other))).match(/#/g)).toHaveLength(2);
    });
  }
});

describe('a line that ends a section and takes the break of the line behind it', () => {
  const SETTINGS = {
    width: { pageWidth: 15000 }, height: { pageHeight: 15000 }, margins: { margins: { left: 2000 } }, orientation: { orientation: 'landscape' },
  } as const;
  const size = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
  for (const type of ['nextPage', 'continuous', 'evenPage', 'oddPage']) {
    for (const [setting, patch] of Object.entries(SETTINGS)) {
      it(`keeps it when the ${setting} of a ${type} section changes`, async () => {
        const ends = `<w:pPr><w:sectPr><w:type w:val="${type}"/>${size}</w:sectPr></w:pPr>`;
        const acts = [(session: YrsSession) => session.mergeParagraphs('body', id(1)), (session: YrsSession) => session.setSectionProperties(1, patch)];
        for (const order of [acts, [...acts].reverse()]) {
          const session = await opened([ends + t('Intro'), PAGE, t('Next'), t('Last')]);
          for (const act of order) act(session);
          expect(await saved(session)).toBe('Intro#|Next|Last|');
          const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
          const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
          expect(xml).toContain(setting === 'margins' ? 'w:left="2000"' : setting === 'orientation' ? 'w:orient="landscape"' : '"15000"');
          expect(xml).toContain(`<w:type w:val="${type}"/>`);
        }
      });
    }
  }
});

describe('beside a break of the body, one in a table or a control', () => {
  const body = [t('a'), t('ab') + PAGE + t('cd'), t('e')];
  for (const [name, around] of AROUND) {
    const within = async (first: string, second: string) => {
      const session = await opened(body, around(paragraph('00000051', first) + paragraph('00000052', second)));
      const story = session.storyIds().find((id) => id !== 'body' && session.paragraphs(id).some(({ text }) => text.includes('bbb')))!;
      return { session, story };
    };

    it(`is saved when it is new in front of a line: ${name}`, async () => {
      const { session, story } = await within(t('aaa'), t('bbb'));
      session.insertPageBreak({ story, paraId: '00000052', offset: 0 });
      expect(await saved(session)).toBe('a|aaa|#bbb|ab#cd|e|');
    });

    it(`is there when its line is written anew: ${name}`, async () => {
      const { session, story } = await within(t('x') + SOFT + t('cat') + PAGE, t('bbb'));
      session.insertText({ story, paraId: '00000051', offset: 3 }, 'q');
      expect((await saved(session)).match(/#/g)).toHaveLength(2);
    });

    // The document does not hold a break that a cell of the file has.
    if (name === 'cell') continue;

    it(`is gone when it is deleted and its line edited: ${name}`, async () => {
      const { session, story } = await within(t('aaa') + PAGE, t('bbb'));
      session.deleteRange({ story, start: { paraId: '00000052', offset: 0 }, end: { paraId: '00000052', offset: 1 } });
      session.insertText({ story, paraId: '00000051', offset: 0 }, 'q');
      expect(await saved(session)).toBe('a|qaaa|bbb|ab#cd|e|');
    });

    it(`is there once when a line is put behind the last, which it closes: ${name}`, async () => {
      const { session, story } = await within(t('aaa'), t('bbb') + PAGE);
      session.insertText({ story, paraId: '00000051', offset: 0 }, 'q');
      session.splitParagraph({ story, paraId: '00000052', offset: 3 });
      session.insertText({ story, paraId: session.paragraphs(story)[2]!.paraId, offset: 0 }, 'z');
      expect(await saved(session)).toBe('a|qaaa|bbb|z#|ab#cd|e|');
    });
  }
});

for (const [has, inBody, own] of [['one of its own', t('ab') + PAGE + t('cd'), 'ab#cd'], ['none', t('abcd'), 'abcd']] as const) {
  describe(`a break of a control in a text that has ${has}`, () => {
    const control = async (...inner: string[]) => {
      const session = await opened([t('a'), inBody, t('e')], AROUND[1][1](inner.map((line, at) => paragraph(`0000005${at + 1}`, line)).join('')));
      const story = session.storyIds().find((id) => id !== 'body' && session.paragraphs(id).some(({ text }) => text === 'aaa'))!;
      const at = (line: number, offset: number) => ({ paraId: `0000005${line}`, offset });
      return { session, story, at, removed: (line: number) => session.deleteRange({ story, start: at(line, 0), end: at(line, 1) }) };
    };

    it('is gone when nothing but it is deleted', async () => {
      const { session, removed } = await control(t('aaa') + PAGE, t('bbb'));
      removed(2);
      expect(await saved(session)).toBe(`a|aaa|bbb|${own}|e|`);
    });

    it('is gone from between the words of its line', async () => {
      const { session, story } = await control(t('x') + SOFT + t('cat') + PAGE + t('dog'), t('aaa'));
      session.deleteRange({ story, start: { paraId: '00000052', offset: 0 }, end: { paraId: '00000052', offset: 1 } });
      expect(await saved(session)).toBe(`a|x~catdog|aaa|${own}|e|`);
    });

    it('goes with the line behind it', async () => {
      const { session, story, at } = await control(t('aaa') + PAGE, t('bbb'), t('ccc'));
      session.deleteRange({ story, start: at(1, 3), end: at(2, 4) });
      session.insertText({ story, paraId: '00000053', offset: 0 }, 'q');
      expect(await saved(session)).toBe(`a|aaa|qccc|${own}|e|`);
    });

    it('stands behind a line put behind its own', async () => {
      const { session, story, at } = await control(t('aaa') + PAGE, t('bbb'));
      session.splitParagraph({ story, ...at(1, 3) });
      session.insertText({ story, paraId: session.paragraphs(story)[1]!.paraId, offset: 0 }, 'z');
      expect(await saved(session)).toBe(`a|aaa|z#|bbb|${own}|e|`);
    });

    it('stays where only the one before it is deleted', async () => {
      const { session, removed } = await control(t('aaa') + PAGE, t('bbb') + PAGE, t('ccc') + PAGE, t('ddd'));
      removed(2);
      expect(await saved(session)).toBe(`a|aaa|bbb#|ccc#|ddd|${own}|e|`);
    });

    for (const recorded of [false, true]) it(`is gone beside a letter replaced by the same one${recorded ? ', saved with the edits as they were recorded' : ''}`, async () => {
      const { session, story, at, removed } = await control(t('aaa') + PAGE, t('bbb'));
      session.deleteRange({ story, start: at(1, 1), end: at(1, 2) });
      session.insertText({ story, ...at(1, 1) }, 'a');
      removed(2);
      expect(await saved(session, recorded)).toBe(`a|aaa|bbb|${own}|e|`);
    });

    it('is gone from a line with an XML comment', async () => {
      const { session, removed } = await control(t('aaa') + '<!-- note -->' + PAGE, t('bbb'));
      removed(2);
      expect(await saved(session)).toBe(`a|aaa|bbb|${own}|e|`);
    });

    it('comes back with an undo, and the file is as it was', async () => {
      const { session, removed } = await control(t('aaa') + PAGE, t('bbb'));
      const before = await saved(session);
      removed(2);
      session.undo();
      expect(await saved(session)).toBe(before);
    });
  });
}

const MATH = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
const mark = (type: string) => run(`<w:fldChar w:fldCharType="${type}"/>`);
/** What a line can hold that is lost when it is written anew. `ID` is another number in each line. */
const KEPT_IN_SOURCE = Object.entries({
  'an XML comment': '<!-- note -->', 'a processing instruction': '<?app keep?>', 'a CDATA section': '<w:r><w:t><![CDATA[cd]]></w:t></w:r>',
  'an element of another namespace': '<x:note xmlns:x="urn:example" x:id="1"/>', 'a smart tag': TAG,
  'a text fill': '<w:r><w:rPr><w14:textFill><w14:solidFill><w14:srgbClr w14:val="FF0000"/></w14:solidFill></w14:textFill></w:rPr><w:t>red</w:t></w:r>',
  'an equation in a change': `<w:ins w:id="ID" w:author="A"><m:oMath ${MATH}><m:r><m:t>x</m:t></m:r></m:oMath></w:ins>`,
  'a changed formatting': '<w:r><w:rPr><w:b/><w:rPrChange w:id="ID" w:author="A"><w:rPr/></w:rPrChange></w:rPr><w:t>bold</w:t></w:r>',
  'a field put in as a change': `<w:ins w:id="ID" w:author="A">${mark('begin')}${run('<w:instrText xml:space="preserve"> PAGE </w:instrText>')}</w:ins>${mark('separate')}<w:ins w:id="1ID" w:author="A">${t('1')}${mark('end')}</w:ins>`,
});
/** The third line of a control, `00000053`, stands behind no break. */
const LINES = ['00000051', '00000052', '00000053'];
const withoutIds = (block: string, ids: string) => block.replace(/ w14:paraId="(\d+)"/g, (own, id) => (ids === 'without ids' || (ids === 'the first line without one' && id === LINES[0]) ? '' : own));
const documentXml = async (session: YrsSession) =>
  new TextDecoder().decode(unzipContainer((await saveYrsDocx(session, { updateModifiedDate: false })).bytes)['word/document.xml']);
const nestedStory = (session: YrsSession) => session.storyIds().find((id) => id !== 'body' && session.paragraphs(id).length === 3)!;
const deleteAhead = (session: YrsSession, story: string, place: number) => {
  const { paraId } = session.paragraphs(story)[place]!;
  session.deleteRange({ story, start: { paraId, offset: 0 }, end: { paraId, offset: 1 } });
};

describe('beside a break of a control that goes, a line keeps its source', () => {
  for (const [name, held] of KEPT_IN_SOURCE) for (const [kind, sign] of [['page', PAGE], ['column', COLUMN]] as const) for (const ids of ['with ids', 'without ids', 'the first line without one'] as const) {
    it(`with ${name}, a ${kind} break, ${ids}`, async () => {
      const holds = (line: number) => held.replaceAll('ID', `${line}7`);
      const before = [`${t('aaa')}${holds(1)}`, `${holds(2)}${t('bbb')}`, `${t('ccc')}${holds(3)}`];
      const inner = before.map((line, at) => paragraph(LINES[at]!, at === 0 ? line + sign : line)).join('');
      const session = await opened([t('a'), t('e')], withoutIds(AROUND[1][1](inner), ids));
      deleteAhead(session, nestedStory(session), 1);
      const xml = await documentXml(session);
      expect(xml).not.toContain(`w:type="${kind}"`);
      expect(before.map((line) => xml.includes(line))).toEqual([true, true, true]);
    });
  }
});

describe('a break deleted from a control is gone, and no other line changes', () => {
  const inner = [t('aaa') + PAGE, t('bbb') + TAG, t('ccc') + TAG];
  const lines = inner.map((line, at) => paragraph(LINES[at]!, line)).join('');
  const control = AROUND[1][1];
  for (const [where, block] of [['a control', control(lines)], ['a control in a control', control(control(lines))]] as const) {
    it(`in ${where}, and a second save is the same`, async () => {
      const session = await opened([t('a'), t('e')], block);
      const before = await documentXml(session);
      deleteAhead(session, nestedStory(session), 1);
      const after = await documentXml(session);
      expect(after).toBe(before.replace('<w:br w:type="page"/>', ''));
      expect(await documentXml(session)).toBe(after);
    });

    it(`in ${where}, and is there once when it is put in again`, async () => {
      const session = await opened([t('a'), t('e')], block);
      const story = nestedStory(session);
      deleteAhead(session, story, 1);
      session.insertPageBreak({ story, paraId: session.paragraphs(story)[1]!.paraId, offset: 0 });
      const after = await documentXml(session);
      expect(after.split('w:type="page"').length - 1).toBe(1);
      expect(after.slice(after.indexOf('aaa'), after.indexOf('bbb'))).toContain('w:type="page"');
    });
  }

  it('that opens a control', async () => {
    const session = await opened([t('a'), t('e')], control(lines.replace(t('aaa') + PAGE, COLUMN + t('aaa') + TAG)));
    const before = await documentXml(session);
    deleteAhead(session, nestedStory(session), 0);
    expect(await documentXml(session)).toBe(before.replace('<w:br w:type="column"/>', ''));
  });

  // The document holds no break of a cell or a header.
  it('but one in a cell stays when the letter behind it is deleted', async () => {
    const session = await opened([t('a'), t('e')], AROUND[0][1](control(lines) + paragraph('00000054', '')));
    const before = await documentXml(session);
    deleteAhead(session, nestedStory(session), 1);
    expect(await documentXml(session)).toBe(before.replace('bbb', 'bb'));
  });

  it('but one in a header stays when the letter behind it is deleted', async () => {
    const files = unzipContainer(docx([t('a')]));
    const text = (name: string) => new TextDecoder().decode(files[name]);
    const header = (content: string) => `<w:hdr xmlns:w="${W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">${content}</w:hdr>`;
    files['word/header1.xml'] = toBytes(header(lines));
    files['word/_rels/document.xml.rels'] = toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="h" Type="${R}/header" Target="header1.xml"/></Relationships>`);
    files['[Content_Types].xml'] = toBytes(text('[Content_Types].xml').replace('</Types>', '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>'));
    files['word/document.xml'] = toBytes(text('word/document.xml').replace('<w:document ', `<w:document xmlns:r="${R}" `).replace('<w:sectPr/>', '<w:sectPr><w:headerReference w:type="default" r:id="h"/></w:sectPr>'));
    const session = await createYrsSession({ clientId: (clientId += 1) });
    sessions.push(session);
    session.openDocx(new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(files)))), true);
    deleteAhead(session, nestedStory(session), 1);
    const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
    expect(new TextDecoder().decode(unzipContainer(bytes)['word/header1.xml'])).toBe(header(lines.replace('bbb', 'bb')));
  });
});

const NOTE = '<!-- note -->';

/** Where the break stands in the second of four lines of a control, whatever is done beside it. */
describe('a break of a control stays where it is in its line', () => {
  const HOLDS = { 'between words': t('ab') + PAGE + t('cd') + TAG, 'behind words': t('abcd') + TAG + PAGE, 'in both places': t('ab') + PAGE + t('cd') + TAG + PAGE };
  type Lines = { session: YrsSession; story: string; id: (line: number) => string };
  const type = ({ session, story, id }: Lines, line: number, offset: number) => session.insertText({ story, paraId: id(line), offset }, 'x');
  const split = ({ session, story, id }: Lines, line: number, offset: number) => session.splitParagraph({ story, paraId: id(line), offset });
  const cut = ({ session, story, id }: Lines, line: number, offset: number, to: number, end: number) =>
    session.deleteRange({ story, start: { paraId: id(line), offset }, end: { paraId: id(to), offset: end } });
  const ACTS: Array<[name: string, act: (lines: Lines, breaks: number) => void, files: [string, string, string], kept: number[]]> = [
    ['a letter in the line ahead', (on) => type(on, 0, 1), ['oxne|ab#cd|two|tre', 'oxne|abcd#|two|tre', 'oxne|ab#cd#|two|tre'], [1, 2, 3]],
    ['a letter in its own line', (on) => type(on, 1, 4), ['one|ab#cdx|two|tre', 'one|abcdx#|two|tre', 'one|ab#cdx#|two|tre'], [0, 2, 3]],
    ['a letter in the line behind', (on, breaks) => type(on, 2, breaks + 1), ['one|ab#cd|txwo|tre', 'one|abcd#|txwo|tre', 'one|ab#cd#|txwo|tre'], [0, 1, 3]],
    ['Enter in the line ahead', (on) => split(on, 0, 1), ['o|ne|ab#cd|two|tre', 'o|ne|abcd#|two|tre', 'o|ne|ab#cd#|two|tre'], [1, 2, 3]],
    ['Enter in its own line', (on) => split(on, 1, 1), ['one|a|b#cd|two|tre', 'one|a|bcd#|two|tre', 'one|a|b#cd#|two|tre'], [0, 2, 3]],
    ['its line joined to the one ahead', (on) => cut(on, 0, 6, 1, 0), ['oneab#cd|two|tre', 'oneabcd|#two|tre', 'oneab#cd|#two|tre'], [2, 3]],
    ['the line ahead deleted', (on) => cut(on, 0, 0, 1, 0), ['ab#cd|two|tre', 'abcd|#two|tre', 'ab#cd|#two|tre'], [2, 3]],
    ['the first break deleted', (on) => cut(on, 2, 0, 2, 1), ['one|abcd|two|tre', 'one|abcd|two|tre', 'one|abcd#|two|tre'], [0, 2, 3]],
    ['the line behind deleted with the breaks', (on) => cut(on, 2, 0, 3, 0), ['one|abcd|tre', 'one|abcd|tre', 'one|abcd|tre'], [0, 3]],
  ];
  for (const [name, act, files, kept] of ACTS) for (const [at, [place, held]] of Object.entries(HOLDS).entries()) for (const last of ['', PAGE]) {
    it(`${place}: ${name}${last ? ', in a control that ends in a break' : ''}`, async () => {
      const inner = [t('one') + TAG, held, t('two') + TAG, t('tre') + TAG + last];
      const session = await opened([t('a') + TAG, t('e') + TAG], AROUND[1][1](inner.map((line, n) => paragraph(`0000005${n + 1}`, line)).join('')));
      const story = session.storyIds().find((id) => id !== 'body')!;
      act({ session, story, id: (line) => session.paragraphs(story)[line]!.paraId }, at === 2 ? 2 : 1);
      expect((await saved(session)).replaceAll(/\[|tag/g, '')).toBe(`a|${files[at]}${last ? '#' : ''}|e|`);
      // In a control that ends in a break these two have the whole text written anew.
      if (last && ['Enter in its own line', 'the line behind deleted with the breaks'].includes(name)) return;
      const xml = await documentXml(session);
      expect(kept.map((line) => xml.includes(inner[line]!))).toEqual(kept.map(() => true));
      if (name.includes('deleted')) expect(xml).toContain(name.includes('first') ? held.replace('<w:br w:type="page"/>', '') : t('a') + TAG);
    });
  }

  for (const last of ['', PAGE]) for (const [where, offset, typed] of [['end', 4, 'abcdx'], ['start', 0, 'xabcd'], ['middle', 2, 'abxcd']] as const) for (const text of ['', 'new']) {
    it(`and stands behind a new line${text ? ' with words' : ''}, when its own line is edited at the ${where}${last ? ', in a control that ends in a break' : ''}`, async () => {
      const lines = [t('one') + NOTE, t('abcd') + PAGE, NOTE + t('two') + last];
      const session = await opened([t('a'), t('e')], AROUND[1][1](lines.map((line, n) => paragraph(LINES[n]!, line)).join('')));
      const story = nestedStory(session);
      session.insertText({ story, paraId: LINES[1]!, offset }, 'x');
      session.splitParagraph({ story, paraId: LINES[1]!, offset: 5 });
      if (text) session.insertText({ story, paraId: session.paragraphs(story)[2]!.paraId, offset: 0 }, text);
      expect(await saved(session)).toBe(`a|one|${typed}|${text}#|two${last ? '#' : ''}|e|`);
      const xml = await documentXml(session);
      expect([lines[0], lines[2]].map((line) => xml.includes(line!))).toEqual([true, true]);
    });
  }

  // Enter at the end of a line has the whole text written anew.
  for (const ids of ['with ids', 'without ids', 'the first line without one'] as const) for (const [kind, sign, shown] of [['page', PAGE, '#'], ['column', COLUMN, '%']] as const) {
    it(`and a ${kind} break stands behind the new line after Enter, and what nobody is shown in the other lines stays, ${ids}`, async () => {
      const held = Object.fromEntries(KEPT_IN_SOURCE)['an equation in a change']!, holds = (line: number) => held.replace('ID', `${line}7`);
      const inner = [t('aaa') + sign, t('bbb') + holds(2), t('ccc') + holds(3)].map((line, n) => paragraph(LINES[n]!, line)).join('');
      const session = await opened([t('a') + holds(1), t('e')], withoutIds(AROUND[1][1](inner), ids));
      const story = nestedStory(session);
      session.splitParagraph({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 3 });
      expect(await saved(session)).toBe(`a|aaa|${shown}|bbb|ccc|e|`);
      const xml = await documentXml(session);
      expect(xml.split('<m:oMath').length - 1).toBe(3);
      expect(xml.split('<w:ins ').length - 1).toBe(3);
    });
  }

  it('and is kept when its line is joined to the one ahead while another stands between words', async () => {
    const inner = [t('ab') + PAGE + t('cd'), t('bb'), t('cc'), t('dd') + PAGE, t('ee')].map((line, n) => paragraph(`0000005${n + 1}`, line)).join('');
    const session = await opened([t('a'), t('e')], AROUND[1][1](inner));
    const story = session.storyIds().find((id) => id !== 'body')!;
    session.splitParagraph({ story, paraId: LINES[0]!, offset: 4 });
    const [, , , cc, dd] = session.paragraphs(story);
    session.deleteRange({ story, start: { paraId: cc!.paraId, offset: 2 }, end: { paraId: dd!.paraId, offset: 0 } });
    expect(await saved(session)).toBe('a|ab#cd||bb|ccdd#|ee|e|');
  });

  for (const last of ['', PAGE]) it(`and stands behind a new line put between its line and it, when another line is edited too${last ? ', in a control that ends in a break' : ''}`, async () => {
    const inner = [t('one'), t('abcd') + PAGE, t('two') + last].map((line, n) => paragraph(`0000005${n + 1}`, line)).join('');
    const session = await opened([t('a'), t('e')], AROUND[1][1](inner));
    const story = nestedStory(session);
    session.splitParagraph({ story, paraId: LINES[1]!, offset: 4 });
    session.insertText({ story: 'body', paraId: line(session, 2), offset: 1 }, 'x');
    expect(await saved(session)).toBe(`a|one|abcd|#|two${last ? '#' : ''}|xe|`);
  });

  it('and the one of a line that held nothing else stays when words are typed there and another is deleted', async () => {
    const inner = [t('ab') + PAGE + t('cd') + PAGE, t('two') + PAGE, PAGE, t('ef') + PAGE + t('gh')].map((line, n) => paragraph(`0000005${n + 1}`, line)).join('');
    const session = await opened([t('a'), t('e')], AROUND[1][1](inner));
    const story = session.storyIds().find((id) => id !== 'body')!;
    deleteAhead(session, story, 2);
    session.insertText({ story, paraId: LINES[2]!, offset: 0 }, 'x');
    expect(await saved(session)).toBe('a|ab#cd#|two|x#|ef#gh|e|');
  });

  for (const [next, sign, shown] of [['page', PAGE, '#'], ['column', COLUMN, '%']] as const) for (const [name, act] of [
    ['and its break in one', (on: Lines) => cut(on, 1, 0, 2, 1)],
    ['and then its break', (on: Lines) => { cut(on, 1, 0, 2, 0); cut(on, 1, 0, 1, 1); }],
    ['behind its break', (on: Lines) => { cut(on, 2, 0, 2, 1); cut(on, 1, 0, 2, 0); }],
  ] as const) it(`and the ${next} break of the next line stays when a line is deleted ${name}`, async () => {
    const inner = [t('one'), t('two') + PAGE, t('three') + sign, t('four')].map((line, n) => paragraph(`0000005${n + 1}`, line)).join('');
    const session = await opened([t('a'), t('e')], AROUND[1][1](inner));
    const story = session.storyIds().find((id) => id !== 'body')!;
    act({ session, story, id: (line) => session.paragraphs(story)[line]!.paraId });
    expect(await saved(session)).toBe(`a|one|three${shown}|four|e|`);
  });

  it('and the break of a line stays when that line is joined to one that held nothing but a break, and another is deleted', async () => {
    const inner = [PAGE, t('be') + COLUMN + t('ta') + PAGE, t('ga') + PAGE + t('ma')].map((line, n) => paragraph(LINES[n]!, line)).join('');
    const session = await opened([t('a'), t('e')], AROUND[1][1](inner));
    const story = nestedStory(session), on: Lines = { session, story, id: (line) => session.paragraphs(story)[line]!.paraId };
    deleteAhead(session, story, 2);
    cut(on, 0, 0, 1, 1);
    expect(await saved(session)).toBe('a|beta#|ga#ma|e|');
  });

  it('and a line behind two that are joined keeps what it holds, when they end in breaks of two kinds', async () => {
    const inner = [t('one') + COLUMN, t('two') + PAGE, t('ten') + '<!-- note -->'];
    const session = await opened([t('a'), t('e')], AROUND[1][1](inner.map((line, n) => paragraph(LINES[n]!, line)).join('')));
    const story = nestedStory(session);
    cut({ session, story, id: (line) => LINES[line]! }, 0, 3, 1, 1);
    expect(await saved(session)).toBe('a|onetwo#|ten|e|');
    expect(await documentXml(session)).toContain(inner[2]!);
  });

  for (const [name, offset, lines] of [['at the end of its line', 4, 'ga#ma|'], ['behind it in its line', 3, 'ga#m|a']] as const) it(`and one between words is there once after Enter ${name}, when another is deleted`, async () => {
    const inner = [t('one') + PAGE, t('two'), t('ga') + PAGE + t('ma')].map((line, n) => paragraph(LINES[n]!, line)).join('');
    const session = await opened([t('a'), t('e')], AROUND[1][1](inner));
    const story = nestedStory(session);
    deleteAhead(session, story, 1);
    session.splitParagraph({ story, paraId: LINES[2]!, offset });
    expect(await saved(session)).toBe(`a|one|two|${lines}|e|`);
  });

  it('and a line behind two that are joined keeps what it holds, when a break between them is deleted', async () => {
    const inner = [t('one') + PAGE, t('two') + PAGE, t('ten') + '<!-- note -->'];
    const session = await opened([t('a'), t('e')], AROUND[1][1](inner.map((line, n) => paragraph(LINES[n]!, line)).join('')));
    const story = nestedStory(session);
    session.deleteRange({ story, start: { paraId: LINES[0]!, offset: 3 }, end: { paraId: LINES[1]!, offset: 1 } });
    expect(await saved(session)).toBe('a|onetwo#|ten|e|');
    expect(await documentXml(session)).toContain(inner[2]!);
  });

  const BESIDE = { 'an XML comment': '<!-- note -->', 'a smart tag': TAG, 'custom XML': `<w:customXml w:element="part">${t('own')}</w:customXml>` };
  // By the line each new one stands in front of.
  const MOVES: Array<[name: string, held: number[], gone: number[], put: number[], file: string]> = [
    ['up', [3], [4], [1], 'one|#two|three|four|five|six'],
    ['down', [1], [2], [5], 'one|two|three|four|five|#six'],
    ['into the next line', [1], [2], [3], 'one|two|three|#four|five|six'],
    ['to the line ahead', [2], [3], [2], 'one|two|#three|four|five|six'],
    ['and another too', [1, 3], [2, 4], [3, 5], 'one|two|three|#four|five|#six'],
    ['while another stays', [0, 2], [3], [5], 'one#|two|three|four|five|#six'],
  ];
  for (const [beside, held] of Object.entries(BESIDE)) for (const [kind, sign] of [['page', PAGE], ['column', COLUMN]] as const) for (const [name, holds, gone, put, file] of MOVES) {
    it(`and one that is moved ${name}, a ${kind} break, leaves its line and the others as they are, with ${beside}`, async () => {
      const inner = ['one', 'two', 'three', 'four', 'five', 'six'].map((word, n) => t(word) + held + (holds.includes(n) ? (gone.includes(n + 1) ? sign : PAGE) : ''));
      const session = await opened([t('a'), t('e')], AROUND[1][1](inner.map((line, n) => paragraph(`0000005${n + 1}`, line)).join('')));
      const story = session.storyIds().find((id) => id !== 'body')!;
      for (const line of gone) deleteAhead(session, story, line);
      for (const line of put) session.insertPageBreak({ story, paraId: session.paragraphs(story)[line]!.paraId, offset: 0 });
      const xml = await documentXml(session);
      expect((await saved(session)).replaceAll(/\[|tag|own/g, '')).toBe(`a|${file}|e|`);
      const without = inner.map((line, n) => (gone.includes(n + 1) ? line.replace(/<w:br w:type="\w+"\/>/, '') : line));
      expect(without.map((line) => xml.includes(line))).toEqual(without.map(() => true));
    });
  }

  // Two lines one behind the other that each hold a break, or two breaks between the same lines.
  const NEIGHBOURS: Array<[name: string, lines: string[], act: (on: Lines) => void, file: string]> = [
    ['a letter is typed in a line of a break alone', [PAGE, t('be') + PAGE + t('ta'), t('gama')], (on) => type(on, 0, 0), 'x#|be#ta|gama'],
    ['a line is deleted ahead of two that end in one', [t('alfa'), t('beta') + PAGE, t('gama') + PAGE, t('dora')], (on) => cut(on, 0, 0, 1, 0), 'beta#|gama#|dora'],
    ['a line is joined to two that end in one', [t('alfa'), t('beta') + COLUMN, t('gama') + PAGE, t('dora')], (on) => cut(on, 0, 4, 1, 0), 'alfabeta%|gama#|dora'],
    ['Enter comes behind one between words', [t('al') + PAGE + t('fa'), t('beta') + PAGE, t('gama')], (on) => split(on, 0, 3), 'al#f|a|beta#|gama'],
    ['one of two of a kind goes and another comes behind', [t('alfa') + COLUMN, COLUMN + t('beta'), t('gama')], (on) => { cut(on, 1, 0, 1, 1); on.session.insertPageBreak({ story: on.story, paraId: on.id(2), offset: 0 }); }, 'alfa|%beta|#gama'],
    ['one of two goes, comes back, and the next one goes', [t('alfa') + PAGE + PAGE, t('beta') + PAGE, t('gama')], (on) => { cut(on, 1, 0, 1, 1); on.session.undo(); cut(on, 2, 0, 2, 1); }, 'alfa##|beta|gama'],
    ['one goes and one of the other kind comes in its place', [t('al') + COLUMN + t('fa'), t('beta'), t('gama')], (on) => { cut(on, 1, 0, 1, 1); on.session.insertPageBreak({ story: on.story, paraId: on.id(1), offset: 0 }); }, 'alfa|#beta|gama'],
    ['two come where one went', [t('al') + PAGE + t('fa'), t('beta') + PAGE, t('gama')], (on) => { cut(on, 1, 0, 1, 1); for (const _ of 'ab') on.session.insertPageBreak({ story: on.story, paraId: on.id(1), offset: 0 }); }, 'alfa|##beta#|gama'],
  ];
  for (const [name, lines, act, file] of NEIGHBOURS) it(`and each stays at its line when ${name}`, async () => {
    const inner = lines.map((line, n) => paragraph(`0000005${n + 1}`, line)).join('');
    const session = await opened([t('a'), t('e')], AROUND[1][1](inner));
    const story = session.storyIds().find((id) => id !== 'body')!;
    act({ session, story, id: (line) => session.paragraphs(story)[line]!.paraId });
    expect(await saved(session)).toBe(`a|${file}|e|`);
  });

  it('in two controls that are both edited', async () => {
    const block = (id: number, lines: string[]) => AROUND[1][1](lines.map((line, n) => paragraph(`000000${id}${n}`, line)).join('')) + paragraph(`000000${id}9`, t('between'));
    const session = await opened([t('a') + PAGE, t('e')], block(5, [t('ab') + PAGE + t('cd'), t('bb')]) + block(6, [t('cc'), t('dd') + PAGE, t('ee')]));
    const [first, second] = ['abcd', 'cc'].map((words) => session.storyIds().find((id) => session.paragraphs(id)[0]?.text === words)!);
    session.splitParagraph({ story: first!, paraId: '00000050', offset: 4 });
    session.deleteRange({ story: second!, start: { paraId: '00000060', offset: 2 }, end: { paraId: '00000061', offset: 0 } });
    expect(await saved(session)).toBe('a#|ab#cd||bb|between|ccdd#|ee|between|e|');
  });

  it('and one that somebody else deleted is gone for both', async () => {
    const block = AROUND[1][1](Object.values(HOLDS).map((line, n) => paragraph(`0000005${n + 1}`, line)).join('') + paragraph('00000054', t('end')));
    const session = await opened([t('a'), t('e')], block);
    const other = await colleague(session, [t('a'), t('e')], block);
    deleteAhead(other, other.storyIds().find((id) => id !== 'body')!, 1);
    session.applyUpdate(other.encodeStateAsUpdate());
    const before = await documentXml(session);
    expect(before.split('<w:br w:type="page"/>').length - 1).toBe(3);
    expect(before).toContain(HOLDS['between words'].replace('<w:br w:type="page"/>', ''));
    expect(await documentXml(other)).toBe(before);
  });
});

for (const act of ['one of a control goes', 'a line comes in front of one of a control']) {
  it(`a break a cell was opened with stays when ${act}`, async () => {
    const inner = AROUND[0][1](paragraph('00000051', t('ab') + PAGE + t('cd'))) + paragraph('00000053', '') + AROUND[1][1](paragraph('00000061', t('aaa') + PAGE) + paragraph('00000062', t('bbb')));
    const session = await opened([t('a'), t('e')], inner);
    const story = (words: string) => session.storyIds().find((id) => id !== 'body' && session.paragraphs(id)[0]?.text === words)!;
    session.insertText({ story: story('abcd'), paraId: '00000051', offset: 0 }, 'q');
    if (act.startsWith('one')) session.deleteRange({ story: story('aaa'), start: { paraId: '00000062', offset: 0 }, end: { paraId: '00000062', offset: 1 } });
    else session.splitParagraph({ story: story('aaa'), paraId: '00000061', offset: 3 });
    expect(await saved(session)).toBe(act.startsWith('one') ? 'a|qab#cd||aaa|bbb|e|' : 'a|qab#cd||aaa|#|bbb|e|');
  });
}

// The document holds no break of a cell, nor of a control in one, so nothing is told of them.
describe('a control in a cell was opened with none of its breaks', () => {
  const [cell, control] = AROUND.map(([, around]) => around) as [(inner: string) => string, (inner: string) => string];
  const WHERE = { 'a cell': cell, 'a cell of a table in a control': (inner: string) => control(paragraph('00000071', t('out')) + cell(inner) + paragraph('00000072', t('end'))) };
  const ACTS: Array<[name: string, act: (session: YrsSession, story: string, id: string[]) => void, file: string, kept: number[]]> = [
    ['a letter in the line of the break', (session, story, id) => session.insertText({ story, paraId: id[0]!, offset: 3 }, 'x'), 'al#fxa|beta|gama', [1, 2]],
    ['a letter in the line behind', (session, story, id) => session.insertText({ story, paraId: id[1]!, offset: 1 }, 'x'), 'al#fa|bxeta|gama', [0, 2]],
  ];
  for (const [where, around] of Object.entries(WHERE)) for (const ids of ['with ids', 'without ids'] as const) for (const [name, act, file, kept] of ACTS) it(`in ${where}, ${ids}: ${name}`, async () => {
    const lines = [t('al') + PAGE + t('fa') + NOTE, t('beta') + NOTE, t('gama') + NOTE];
    const block = around(control(lines.map((line, n) => paragraph(LINES[n]!, line)).join('')) + paragraph('00000073', t('cell')));
    const session = await opened([t('a'), t('e')], withoutIds(block, ids));
    const story = nestedStory(session);
    expect(session.storySegments(story).filter(({ kind }) => kind === 'embed')).toEqual([]);
    act(session, story, session.paragraphs(story).map(({ paraId }) => paraId));
    for (const _ of ['a save', 'the next one']) {
      expect(await saved(session)).toContain(`|${file}|`);
      const xml = await documentXml(session);
      expect(kept.map((line) => xml.includes(lines[line]!))).toEqual(kept.map(() => true));
    }
  });
});

describe('a break is all that was deleted', () => {
  const PARTS = { body: 'word/document.xml', header: 'word/header1.xml' };
  const files = (bytes: Uint8Array) => unzipContainer(bytes);
  const text = (held: Uint8Array | undefined) => new TextDecoder().decode(held);
  const headed = (body: Uint8Array): Uint8Array => {
    const parts = files(body);
    parts[PARTS.header] = toBytes(`<w:hdr xmlns:w="${W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">${paragraph('00000081', t('top') + PAGE + t('end') + NOTE)}${paragraph('00000082', t('next'))}</w:hdr>`);
    parts['word/_rels/document.xml.rels'] = toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="h" Type="${R}/header" Target="header1.xml"/></Relationships>`);
    parts['[Content_Types].xml'] = toBytes(text(parts['[Content_Types].xml']).replace('</Types>', '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>'));
    parts[PARTS.body] = toBytes(text(parts[PARTS.body]).replace('<w:document ', `<w:document xmlns:r="${R}" `).replace('<w:sectPr/>', '<w:sectPr><w:headerReference w:type="default" r:id="h"/></w:sectPr>'));
    return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts))));
  };
  for (const [where, around] of [['a control', AROUND[1][1]], ['the text', (inner: string) => inner]] as const) for (const people of [1, 2]) it(`from ${where}, by ${people}: it is gone, and every other byte stays, also of a header with a break`, async () => {
    const [session, other] = [await createYrsSession({ clientId: (clientId += 1) }), await createYrsSession({ clientId: (clientId += 1) })];
    sessions.push(session, other);
    const bytes = headed(docx([t('a'), t('e') + NOTE], around([t('aaa') + PAGE, NOTE + t('bbb')].map((line, n) => paragraph(LINES[n]!, line)).join(''))));
    session.openDocx(bytes, true);
    other.openDocx(bytes, false);
    other.applyUpdate(session.encodeState());
    const before = files((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
    const by = people === 1 ? session : other, story = by.storyIds().find((id) => by.paragraphs(id).some(({ text }) => text === 'bbb'))!;
    const { paraId } = by.paragraphs(story).find(({ text }) => text === 'bbb')!;
    by.deleteRange({ story, start: { paraId, offset: 0 }, end: { paraId, offset: 1 } });
    session.applyUpdate(other.encodeState());
    for (const _ of ['a save', 'the next one']) for (const saves of people === 1 ? [session] : [session, other]) {
      const after = files((await saveYrsDocx(saves, { updateModifiedDate: false })).bytes);
      expect(text(after[PARTS.body])).toBe(text(before[PARTS.body]).replace('<w:br w:type="page"/>', ''));
      expect(text(after[PARTS.header])).toBe(text(files(bytes)[PARTS.header]));
    }
  });
});

// Where a file is not read just as it is written, formatting alone that would cost it something is left out.
describe('a break is gone from a file that is not read as it is written, and formatting elsewhere is there', () => {
  const STRICT: Array<[string, string]> = [[W, 'http://purl.oclc.org/ooxml/wordprocessingml/main'], [R, 'http://purl.oclc.org/ooxml/officeDocument/relationships']];
  const strict = (bytes: Uint8Array) => {
    const parts = Object.entries(unzipContainer(bytes)).map(([path, held]): [string, Uint8Array] =>
      [path, path === '[Content_Types].xml' ? held : toBytes(STRICT.reduce((xml, [from, to]) => xml.replaceAll(from, to), new TextDecoder().decode(held)))]);
    return new Uint8Array(rezipPartsToArrayBuffer(new Map(parts)));
  };
  const FILES: Array<[name: string, line: string, file: (bytes: Uint8Array) => Uint8Array]> = [['with a raw &', 'A & B', (bytes) => bytes], ['in the Strict form', 'A', strict]];
  for (const [name, last, file] of FILES) for (const [where, around] of [['a control', AROUND[1][1]], ['the text', (inner: string) => inner]] as const) for (const people of [1, 2]) it(`${where}, ${name}, by ${people}`, async () => {
    const [session, other] = [await createYrsSession({ clientId: (clientId += 1) }), await createYrsSession({ clientId: (clientId += 1) })];
    sessions.push(session, other);
    const bytes = file(docx([t('a'), t('mid'), t('e') + NOTE, t(last)], around([t('aaa') + PAGE, t('bbb')].map((line, n) => paragraph(LINES[n]!, line)).join(''))));
    session.openDocx(bytes, true);
    other.openDocx(bytes, false);
    other.applyUpdate(session.encodeState());
    const story = where === 'the text' ? 'body' : session.storyIds().find((id) => id !== 'body')!;
    const [bbb, e] = ['bbb', 'e'].map((words) => session.storyIds().flatMap((id) => session.paragraphs(id)).find(({ text }) => text === words)!.paraId);
    session.deleteRange({ story, start: { paraId: bbb!, offset: 0 }, end: { paraId: bbb!, offset: 1 } });
    (people === 1 ? session : other).formatRange({ story: 'body', start: { paraId: e!, offset: 0 }, end: { paraId: e!, offset: 1 } }, { bold: true });
    session.applyUpdate(other.encodeState());
    other.applyUpdate(session.encodeState());
    for (const saves of [session, other]) {
      const xml = await documentXml(saves);
      expect(xml).not.toContain('<w:br');
      expect(xml).toMatch(/<w:b\/>(?:(?!<w:t[ >]).)*<w:t[^>]*>e</);
    }
  });
});

it('what is told of a line is read for its own story alone', () => {
  const reads = (controls: number) => {
    let count = 0;
    const counted = <T extends object>(told: T): T => new Proxy(told, { get: (held, key) => { count += 1; return Reflect.get(held, key); } });
    const breakPlaces = Array.from({ length: controls }, (_, n) => counted(['page', `L${n}`, [1, 1, 1]]));
    const content = breakPlaces.map((_, n) => ({
      type: 'blockSdt', properties: {}, content: [{ type: 'paragraph', paraId: `L${n}`, content: [{ type: 'run', content: [{ type: 'text', text: 'a' }, { type: 'break', breakType: 'page' }] }] }],
    }));
    breaksInTheirPlaces({ package: { document: { content } } } as never, { breakPlaces } as never);
    return count;
  };
  expect(reads(20)).toBeGreaterThan(0);
  expect(reads(40)).toBe(2 * reads(20));
});

describe('beside a field that ends in a line with a break', () => {
  const sign = (type: string) => run(`<w:fldChar w:fldCharType="${type}"/>`);
  const contents = (last: string) =>
    [sign('begin') + run('<w:instrText xml:space="preserve"> TOC </w:instrText>') + sign('separate') + t('One'), t('Two'), last + sign('end') + PAGE, t('ab') + PAGE + t('cd'), t('e')];
  for (const last of ['', t('Three')]) {
    const words = last && 'Three';

    it(`one goes from a later line: ${words || 'no words'}`, async () => {
      const session = await opened(contents(last));
      removeBreak(session, 5);
      expect(await saved(session)).toBe(`One|Two|${words}#|abcd|e|`);
    });

    it(`the one behind the field goes: ${words || 'no words'}`, async () => {
      const session = await opened(contents(last));
      removeBreak(session, 4);
      expect(await saved(session)).toBe(`One|Two|${words}|ab#cd|e|`);
    });
  }
});

describe('a line that is joined to one with a break alone', () => {
  const edit = (session: YrsSession, width: number) => {
    session.mergeParagraphs('body', id(1));
    session.formatRange({ story: 'body', start: { paraId: id(1), offset: 0 }, end: { paraId: id(1), offset: width } }, { bold: true });
  };

  it('holds it behind its words', async () => {
    const session = await opened([t('Title'), PAGE, t('Third')]);
    edit(session, 5);
    expect(await saved(session)).toBe('Title#|Third|');
  });

  it('keeps its smart tag, and the break stands in front of the next line', async () => {
    const session = await opened([TAG + t('Title'), PAGE, t('Third')]);
    edit(session, 8);
    expect(await saved(session)).toBe('[tagTitle|#Third|');
  });
});
