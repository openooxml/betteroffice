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
const ADA = { name: 'Ada', date: '2026-07-14T12:00:00Z' };
const OWN = '1A2B3C02';
const NEXT = '1A2B3C03';

const run = (inner: string) => `<w:r>${inner}</w:r>`;
const t = (text: string) => run(`<w:t xml:space="preserve">${text}</w:t>`);
const PAGE = run('<w:br w:type="page"/>');
const COLUMN = run('<w:br w:type="column"/>');
const line = (id: string, inner: string) => `<w:p w14:paraId="${id}" w14:textId="77777777">${inner}</w:p>`;

/** A document with `own` and a line behind it. */
function docx(own: string): Uint8Array {
  const type = '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>';
  const body = line('1A2B3C01', t('First')) + line(OWN, own) + line(NEXT, t('Next')) + line('1A2B3C09', t('Last'));
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${type}</Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="d" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>${body}<w:sectPr/></w:body></w:document>`)],
  ])));
}

const sessions: YrsSession[] = [];
let clientId = 91300;

async function opened(bytes: Uint8Array): Promise<YrsSession> {
  const session = await createYrsSession({ clientId: (clientId += 1) });
  sessions.push(session);
  session.openDocx(bytes, true);
  return session;
}

/** The saved lines: `|` ends a line, `#` is a page break, `%` a column break, `i(` a suggestion. */
async function saved(session: YrsSession): Promise<string> {
  const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
  const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  const tokens = /<w:t(?: [^>]*)?>([^<]*)<|(<\/w:p>|<w:br w:type="page"\/>|<w:br w:type="column"\/>|<w:ins [^>]*>|<\/w:ins>)/g;
  const signs: Record<string, string> = {
    '</w:p>': '|', '<w:br w:type="page"/>': '#', '<w:br w:type="column"/>': '%', '</w:ins>': ')',
  };
  return [...xml.matchAll(tokens)].map((token) => token[1] ?? signs[token[2]!] ?? 'i(').join('')
    .replace(/^First\|/, '').replace(/Last\|$/, '');
}

const typeAt = (session: YrsSession, paraId: string, offset: number, text: string, author?: typeof ADA) =>
  session.insertText({ story: 'body', paraId, offset }, text, author);

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(`${WASM}/edit/docx_edit_bg.wasm`)));
  await preloadOpcWasm(new Uint8Array(readFileSync(`${WASM}/opc/ooxml_opc_bg.wasm`)));
}, 60_000);

afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

describe('a break that closes its line', () => {
  for (const [name, own, want] of [
    ['a page break', t('Own') + PAGE, 'Own more#|Next|'],
    ['a page break in the same run', run('<w:t>Own</w:t><w:br w:type="page"/>'), 'Own more#|Next|'],
    ['two page breaks', t('Own') + PAGE + PAGE, 'Own more##|Next|'],
    ['a column break', t('Own') + COLUMN, 'Own more%|Next|'],
    ['a page break behind one that opens the line', PAGE + t('Own') + PAGE, '#Own more#|Next|'],
  ] as const) {
    it(`stands behind words typed at the end: ${name}`, async () => {
      const session = await opened(docx(own));
      typeAt(session, OWN, 3, ' more');
      expect(await saved(session)).toBe(want);
      typeAt(session, OWN, 8, '!');
      expect(await saved(session)).toBe(want.replace('more', 'more!'));
    });
  }

  it('stands behind a suggestion typed at the end, also once that is rejected', async () => {
    const session = await opened(docx(t('Own') + PAGE));
    typeAt(session, OWN, 3, ' more', ADA);
    expect(await saved(session)).toBe('Owni( more)#|Next|');
    session.rejectChange({ revisionId: session.listRevisions()[0]!.revisionId });
    expect(await saved(session)).toBe('Own#|Next|');
  });

  it('is gone once it is deleted', async () => {
    const session = await opened(docx(t('Own') + PAGE));
    session.deleteRange({ story: 'body', start: { paraId: NEXT, offset: 0 }, end: { paraId: NEXT, offset: 1 } });
    typeAt(session, OWN, 3, ' more');
    expect(await saved(session)).toBe('Own more|Next|');
  });
});
