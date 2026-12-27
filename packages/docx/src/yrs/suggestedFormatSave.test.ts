import { afterEach, beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseDocx } from '../docx';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { saveEditorDocument } from './editorSave';
import { createYrsSession, type YrsAuthor } from './index';
import { applyListToggle } from './listCommands';
import { createResidentEngineSession, type ResidentEngineSession } from './residentEngineSession';
import { yrsToDocument } from './yrsToDocument';

const MAIN = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WORD = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const ADA = { name: 'Ada', date: '2026-01-02T00:00:00Z' };
const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const PLAIN = text('Hello  world');
const SUGGESTED = `${text('Hello ')}<w:ins w:id="80" w:author="Ada" w:date="2026-01-01T00:00:00Z">${text('new')}</w:ins>${text(' world')}`;
const owned: ResidentEngineSession[] = [];

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);

afterEach(() => {
  for (const session of owned.splice(0)) session.destroy();
});

function docx(first: string, rest = 1): Uint8Array {
  const parts = {
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${WORD}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${WORD}.styles+xml"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="${R}/styles" Target="styles.xml"/></Relationships>`,
    'word/styles.xml': `<w:styles xmlns:w="${MAIN}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Big"><w:name w:val="Big"/><w:rPr><w:sz w:val="40"/></w:rPr></w:style></w:styles>`,
    'word/document.xml': `<w:document xmlns:w="${MAIN}"><w:body><w:p>${first}</w:p>${`<w:p>${text('Last')}</w:p>`.repeat(rest)}<w:sectPr/></w:body></w:document>`,
  };
  return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts).map(([name, xml]) => [name, toBytes(xml)]))));
}

interface Opened {
  session: ResidentEngineSession;
  save(): Promise<Uint8Array>;
}

const opens: Record<string, (bytes: Uint8Array) => Promise<Opened>> = {
  'a document buffer': async (bytes) => {
    const session = await createResidentEngineSession();
    owned.push(session);
    const host = session.openSourceDocx(bytes.slice(), {});
    return { session, save: async () => new Uint8Array(await session.save(bytes.slice(), host, undefined, [], { full: false })) };
  },
  'a parsed document': async (bytes) => {
    const session = await createResidentEngineSession();
    owned.push(session);
    session.openDocument(await parseDocx(bytes.slice().buffer, { preloadFonts: false }), {});
    return { session, save: async () => new Uint8Array(await session.saveDocument(undefined, [], { full: false })) };
  },
};

function first(session: ResidentEngineSession) {
  const { paraId } = session.paragraphs('body')[0]!;
  const at = { story: 'body', paraId, offset: 6 };
  return { paraId, at, range: { story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 5 } } };
}

const formats: Record<string, (session: ResidentEngineSession, author: YrsAuthor) => void> = {
  centering: (session, author) => session.setParagraphAttrs(first(session).range, { alignment: 'center' }, author),
  'a style': (session, author) => session.applyParagraphStyle(first(session).range, 'Big', author),
  'a list': (session, author) => applyListToggle(session as Parameters<typeof applyListToggle>[0], first(session).range, 'bullet', author),
};

/** Each tracked change of the saved file as `element#id author`. */
function changes(bytes: Uint8Array): string[] {
  const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  return [...xml.matchAll(/<w:(ins|pPrChange)\b[^>]*>/g)].map(([tag, name]) =>
    `${name}#${/w:id="([^"]*)"/.exec(tag)?.[1]} ${/w:author="([^"]*)"/.exec(tag)?.[1]}`);
}

describe.each(Object.keys(opens))('%s with an insertion Ada suggested saves', (from) => {
  const open = opens[from]!;
  const suggest = ({ session }: Opened) => session.insertText(first(session).at, 'new', ADA);

  test.each(Object.keys(formats))('after Ada suggests %s for that paragraph', async (format) => {
    const fromFile = await open(docx(SUGGESTED));
    formats[format]!(fromFile.session, ADA);
    expect(changes(await fromFile.save())).toEqual(['pPrChange#80 Ada', 'ins#80 Ada']);

    const earlier = await open(docx(PLAIN));
    suggest(earlier);
    const reopened = await open(await earlier.save());
    formats[format]!(reopened.session, ADA);
    expect(changes(await reopened.save())).toEqual(['pPrChange#1 Ada', 'ins#1 Ada']);

    const same = await open(docx(PLAIN));
    suggest(same);
    formats[format]!(same.session, ADA);
    expect(changes(await same.save())).toEqual(['pPrChange#1 Ada', 'ins#1 Ada']);
  });

  test('after Ada suggests a style where the file holds an alignment Ada suggested', async () => {
    const aligned = '<w:pPr><w:jc w:val="center"/><w:pPrChange w:id="80" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:pPr><w:jc w:val="right"/></w:pPr></w:pPrChange></w:pPr>';
    const opened = await open(docx(aligned + SUGGESTED));
    formats['a style']!(opened.session, ADA);
    const saved = await opened.save();
    expect(changes(saved)).toEqual(['pPrChange#80 Ada', 'ins#80 Ada']);
    expect(new TextDecoder().decode(unzipContainer(saved)['word/document.xml'])).toMatch(/<w:pPrChange\b[^>]*><w:pPr><w:jc w:val="right"\/><\/w:pPr><\/w:pPrChange>/);
  });

  test('after another author suggests centering', async () => {
    const opened = await open(docx(SUGGESTED));
    formats.centering!(opened.session, { ...ADA, name: 'Grace' });
    expect(changes(await opened.save())).toEqual(['pPrChange#81 Grace', 'ins#80 Ada']);
  });
});

test('ids that only read like the number of another change get their own', async () => {
  const ids = ['80', '080', '9007199254740993', '9007199254740992'];
  const session = await createYrsSession({ clientId: 7100 });
  try {
    session.openDocx(docx(SUGGESTED, ids.length - 1), true);
    const base = session.materializeDocx()!;
    session.paragraphs('body').forEach(({ paraId }, index) => session.setParagraphAttr(paraId, 'pPrChange', [{
      type: 'paragraphPropertyChange', info: { id: ids[index], author: 'Ada', date: ADA.date }, previousFormatting: { alignment: 'center' },
    }]));
    const bytes = new Uint8Array(await saveEditorDocument(session, yrsToDocument(session, base), []));
    const saved = changes(bytes).filter((entry) => entry.startsWith('pPrChange')).map((entry) => Number(/#(\d+)/.exec(entry)![1]));
    expect(saved[0]).toBe(80);
    expect(new Set(saved).size).toBe(ids.length);
    expect(Math.max(...saved)).toBeLessThan(2 ** 31);
  } finally {
    session.destroy();
  }
});
