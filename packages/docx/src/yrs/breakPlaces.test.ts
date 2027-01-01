import { afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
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
async function colleague(session: YrsSession, lines: readonly string[]): Promise<YrsSession> {
  const other = await createYrsSession({ clientId: (clientId += 1) });
  sessions.push(other);
  other.openDocx(docx(lines), false);
  other.applyUpdate(session.encodeState());
  return other;
}

/** The saved lines: `|` ends one, `#` is a page break, `%` a column break, `~` a line break, `[` opens a smart tag. */
async function saved(session: YrsSession): Promise<string> {
  const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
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
