import { afterEach, beforeAll, expect, test } from 'bun:test';
import { createYrsSession, type YrsSession } from '@betteroffice/docx/yrs';
import JSZip from 'jszip';
import { createResidentEngineSession, type ResidentEngineSession } from '../../docx/src/yrs/residentEngineSession';
import { openCommandEngine } from '../../docx/src/yrs/residentCommandTestSupport';
import { attachDocx, openDocx, type DocxAgentDocument, type DocxAgentEdit } from '../src';
import { commentFixture } from './fixture';

const closing: (() => void)[] = [];
const closes = <T>(opened: T, close: (opened: T) => void): T => { closing.push(() => close(opened)); return opened; };
beforeAll(async () => {
  const back = process.cwd();
  process.chdir(`${import.meta.dir}/../../..`);
  try { await openCommandEngine(); } finally { process.chdir(back); }
});
afterEach(() => { closing.splice(0).reverse().forEach(close => close()); });

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const PARTS = ['word/header1.xml', 'word/footer1.xml'];

/** The document with one comment, a header and a footer. */
async function fixture(): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await commentFixture());
  const change = async (name: string, from: string, to: string) => {
    const xml = await zip.file(name)!.async('string');
    expect(xml).toContain(from);
    zip.file(name, xml.replace(from, to));
  };
  await change('[Content_Types].xml', '</Types>', `${['header', 'footer'].map(kind => `<Override PartName="/word/${kind}1.xml" ContentType="${TYPE}.${kind}+xml"/>`).join('')}</Types>`);
  await change('word/_rels/document.xml.rels', '</Relationships>', `${['header', 'footer'].map(kind => `<Relationship Id="${kind}" Type="${REL}/${kind}" Target="${kind}1.xml"/>`).join('')}</Relationships>`);
  await change('word/document.xml', '<w:sectPr>', `<w:sectPr>${['header', 'footer'].map(kind => `<w:${kind}Reference w:type="default" r:id="${kind}"/>`).join('')}`);
  for (const [local, kind] of [['hdr', 'header'], ['ftr', 'footer']]) {
    zip.file(`word/${kind}1.xml`, `<w:${local} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>The ${kind}</w:t></w:r></w:p></w:${local}>`);
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** Takes the header and the footer out as the page does. */
function removeParts(engine: ResidentEngineSession): void {
  const document = engine.partDocument(), { document: body, relationships } = document.package;
  const without = <T>(map?: ReadonlyMap<string, T>) => new Map([...map ?? []].filter(([id]) => id !== 'header' && id !== 'footer'));
  expect(engine.setPartDocument({ ...document, package: { ...document.package, headers: new Map(), footers: new Map(), relationships: without(relationships),
    document: { ...body, sections: body.sections?.map(section => ({ ...section, properties: { ...section.properties, headerReferences: [], footerReferences: [] } })),
      finalSectionProperties: { ...body.finalSectionProperties, headerReferences: [], footerReferences: [] } } } }, ['hf:header', 'hf:footer'])).toBe(true);
}

/** An agent beside a person who took the header and the footer out. */
async function besideAPerson(): Promise<DocxAgentDocument> {
  const bytes = await fixture(), session: YrsSession = closes(await createYrsSession({ clientId: 9290 }), opened => opened.destroy());
  session.openDocx(bytes.slice(), true);
  const page = closes(await createResidentEngineSession(undefined, 9400), opened => opened.destroy());
  page.openSourceDocx(bytes.slice(), { initialUpdate: session.encodeState().slice() });
  removeParts(page);
  session.applyUpdate(page.encodeStateAsUpdate(session.encodeStateVector()).slice());
  return closes(attachDocx(session), opened => opened.close());
}

async function partsOf(bytes: Uint8Array) {
  const zip = await JSZip.loadAsync(bytes), text = (name: string) => zip.file(name)?.async('string');
  return { held: PARTS.filter(name => zip.file(name)), named: /(?:header|footer)(?:1\.xml|Reference)/.test([await text('[Content_Types].xml'), await text('word/_rels/document.xml.rels'), await text('word/document.xml')].join()),
    comments: await text('word/comments.xml') ?? '' };
}

const NOTE = { author: 'Editor', date: '2026-10-01T00:00:00Z' };
const EDITS: Record<string, (doc: DocxAgentDocument) => DocxAgentEdit> = {
  add_comment: doc => ({ op: 'add_comment', match: doc.grep({ query: 'Revenue grew strongly' }).matches[0]!.match, text: 'New note', ...NOTE }),
  reply_comment: () => ({ op: 'reply_comment', comment: '0', text: 'Follow up', ...NOTE }),
  resolve_comment: () => ({ op: 'resolve_comment', comment: '0' }),
  replace_comment_text: () => ({ op: 'replace_comment_text', comment: '0', find: 'Keep', replace: 'Mind' }),
  delete_comment: () => ({ op: 'delete_comment', comment: '0' }),
};
const GONE = { held: [], named: false };

for (const [op, edit] of Object.entries(EDITS)) test(`${op} is taken after somebody removed a header and a footer, and both stay out of the file`, async () => {
  const doc = await besideAPerson(), before = await partsOf(await doc.export());
  expect(before).toMatchObject(GONE);
  expect((await doc.edit({ version: doc.list().version, edits: [edit(doc)] })).applied).toBe(true);
  const after = await doc.export();
  expect(await partsOf(after)).toMatchObject(GONE);
  if (op !== 'resolve_comment') expect((await partsOf(after)).comments).not.toBe(before.comments);
  expect((await doc.verify()).structure).toMatchObject({ ok: true, lost: [] });
  const reopened = closes(await openDocx(after), opened => opened.close()), comments = reopened.list({ story: 'comments', limit: 100 }).items;
  expect(comments.length).toBe({ add_comment: 2, reply_comment: 2, delete_comment: 0 }[op] ?? 1);
  if (op === 'resolve_comment') expect(comments[0]!.done).toBe(true);
}, 60_000);

test('comments go on being added, deleted and added again after somebody removed a header and a footer', async () => {
  const doc = await besideAPerson();
  const apply = async (...edits: DocxAgentEdit[]) => {
    const receipt = await doc.edit({ version: doc.list().version, edits });
    expect(receipt.applied).toBe(true);
    expect(await partsOf(await doc.export())).toMatchObject(GONE);
    return receipt;
  };
  const added = await apply(EDITS.add_comment!(doc));
  await apply({ op: 'delete_comment', comment: (added.results[0] as { comment: string }).comment });
  await apply(EDITS.reply_comment!(doc));
  await apply({ op: 'format_text', match: doc.grep({ query: 'Revenue grew strongly' }).matches[0]!.match, bold: true }, { op: 'delete_comment', comment: '0' });
  await apply(EDITS.add_comment!(doc));
  expect(doc.list({ story: 'comments', limit: 100 }).items).toHaveLength(1);
}, 60_000);
