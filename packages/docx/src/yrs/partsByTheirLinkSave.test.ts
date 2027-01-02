import { afterEach, beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { permissionRangesDroppedWarning } from '../docx/modelSave';
import { parseDocx } from '../docx/parser';
import { repackDocxWithWarnings } from '../docx/rezip';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { NAMES, partNamesDocx as file, heldByParts as held, PARTS, SEPARATORS } from './__fixtures__/partNames';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { closeCommandEngines, command, execute, openCommandEngine, selection, TIMEOUT } from './residentCommandTestSupport';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';

let start: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await openCommandEngine();
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
  start = await residentWorkerFactory({ transferBuffers: true });
}, 30_000);
afterEach(closeCommandEngines);

const at = (session: Pick<YrsSession, 'paragraphs'>, text: string) => session.paragraphs('body').find((paragraph) => paragraph.text.startsWith(text))!.paraId;
const ACTS: Record<string, (session: YrsSession) => void> = {
  'a letter': (session) => void session.insertText({ story: 'body', paraId: at(session, 'Text'), offset: 1 }, 'x'),
  'a comment': (session) => void session.addComment([{ story: 'body', start: { paraId: at(session, 'Heading'), offset: 0 }, end: { paraId: at(session, 'Heading'), offset: 4 } }], 'Ben', '2026-01-02T00:00:00Z',
    [{ type: 'paragraph', content: [{ type: 'run', content: [{ type: 'text', text: 'new' }] }] }]),
  'a style': (session) => session.applyParagraphStyle({ story: 'body', start: { paraId: at(session, 'Text'), offset: 0 }, end: { paraId: at(session, 'Text'), offset: 1 } }, 'Heading1'),
};

const DATA = (held: string) => `<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"><w:fldData xml:space="preserve">${btoa(held)}</w:fldData></w:fldChar></w:r>` +
  '<w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>(Ann)</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
const NOTES = (held: string[]) => `<w:footnotes ${NAMES}>${SEPARATORS}<w:footnote w:id="1">${held.map(DATA).join('')}</w:footnote></w:footnotes>`;

describe('a document whose parts have other names than Word gives them', () => {
  test.each(Object.keys(ACTS))('is saved by the library as one with the usual names after %s', async (act) => {
    const saved = await Promise.all([false, true].map(async (other) => {
      const session = await createYrsSession({ clientId: 31 });
      try {
        session.openDocx(file(other), true);
        ACTS[act]!(session);
        return held((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
      } finally { session.destroy(); }
    }));
    expect(saved[1]).toEqual(saved[0]!);
    for (const kind of Object.keys(PARTS)) expect([kind, saved[1]!.kinds[kind]!.slice(0, 2)]).toEqual([kind, [1, 1]]);
  }, TIMEOUT);

  test('is shown by the editor as one with the usual names, and takes a list and a footnote', async () => {
    const seen: unknown[] = [];
    for (const other of [false, true]) {
      const arm = await openCommandEngine(undefined, { bytes: file(other), clientId: 7601 });
      const before = ['body', 'fn:1'].map((story) => arm.engine.paragraphs(story).map(({ text }) => text));
      const point = selection(at(arm.engine, 'Point'), 2);
      const done = [execute(arm, command(arm, 'insertFootnote', { selection: point })).status, execute(arm, command(arm, 'toggleList', { kind: 'numbered' })).status];
      const { document, settings, footnotes } = arm.engine.partDocument().package;
      seen.push([before, done, document.comments?.length, JSON.stringify(settings), footnotes?.length]);
    }
    expect(seen[1]).toEqual(seen[0]!);
    expect(JSON.stringify(seen[1])).toContain('The note');
  }, TIMEOUT);

  test('is saved by the worker as one with the usual names', async () => {
    const saved = await Promise.all([false, true].map(async (other) => {
      const worker = start(9721), client = new DocxSourceWorkerClient(worker);
      try {
        await client.openSource({ bytes: file(other), collaboration: { clientId: 9721 } });
        const engine = worker.sessions[0]!, comments = structuredClone(engine.partDocument().package.document.comments ?? []);
        engine.insertText({ story: 'body', paraId: at(engine, 'Text'), offset: 1 }, 'x');
        return [comments.length, held(new Uint8Array((await client.save({ comments })).bytes))];
      } finally { client.destroy(); }
    }));
    expect(saved[1]).toEqual(saved[0]!);
    expect(saved[1]![0]).toBe(1);
  }, TIMEOUT);

  test('is read by the parser as one with the usual names', async () => {
    const [usual, other] = await Promise.all([false, true].map(async (names) => (await parseDocx(file(names), { preloadFonts: false })).package));
    for (const key of ['styles', 'numbering', 'theme', 'settings', 'footnotes'] as const) expect([key, JSON.stringify(other![key])]).toEqual([key, JSON.stringify(usual![key])]);
  }, TIMEOUT);

  test.each([false, true])('keeps what the fields of a note hold over two saves, with an unlinked part under the usual name: %p', async (left) => {
    const worker = start(9722), client = new DocxSourceWorkerClient(worker);
    try {
      await client.openSource({ bytes: file(true, { 'word/footnotes7.xml': NOTES(['first', 'second']), ...(left && { 'word/footnotes.xml': NOTES(['left over']) }) }), collaboration: { clientId: 9722 } });
      const engine = worker.sessions[0]!, comments = structuredClone(engine.partDocument().package.document.comments ?? []);
      for (const line of [0, 1]) {
        engine.insertText({ story: 'fn:1', paraId: engine.paragraphs('fn:1')[line]!.paraId, offset: 1 }, 'x');
        const [links, , notes] = held(new Uint8Array((await client.save({ comments })).bytes)).kinds.footnotes!;
        expect([...notes.matchAll(/<w:fldData[^>]*>([^<]*)</g)].map(([, data]) => atob(data!))).toEqual(['first', 'second']);
        expect(links).toBe(1);
      }
    } finally { client.destroy(); }
  }, TIMEOUT);

  test('comes back byte for byte when nobody edits it', async () => {
    const bytes = file(true), session = await createYrsSession();
    try {
      session.openDocx(bytes.slice(), true);
      expect(Buffer.from((await saveYrsDocx(session, { updateModifiedDate: false })).bytes).equals(bytes)).toBe(true);
    } finally { session.destroy(); }
  }, TIMEOUT);

  test('comes back byte for byte from the model save when nobody edits it', async () => {
    const bytes = file(true), model = await parseDocx(bytes.slice(), { preloadFonts: false });
    const { buffer, warnings } = await repackDocxWithWarnings(model);
    expect(Buffer.from(buffer).equals(bytes)).toBe(true);
    expect(warnings).toEqual([]);
  }, TIMEOUT);

  test('keeps the permission ranges of its notes without a warning that they are lost', async () => {
    const range = (text: string) => `<w:footnotes ${NAMES}>${SEPARATORS}<w:footnote w:id="1"><w:p><w:permStart w:id="7" w:edGrp="everyone"/><w:r><w:t>${text}</w:t></w:r><w:permEnd w:id="7"/></w:p></w:footnote></w:footnotes>`;
    const bytes = file(true, { 'word/footnotes7.xml': range('The note') }), session = await createYrsSession();
    try {
      session.openDocx(bytes.slice(), true);
      ACTS['a letter']!(session);
      const saved = (await saveYrsDocx(session, { updateModifiedDate: false })).bytes;
      expect(held(saved).kinds.footnotes).toEqual([1, 1, range('The note')]);
      expect(permissionRangesDroppedWarning(bytes.slice().buffer, saved.slice().buffer)).toBeUndefined();
    } finally { session.destroy(); }
  }, TIMEOUT);

  test('keeps a part that has the usual name and that nothing links', async () => {
    const LEFT = `<w:styles ${NAMES}><w:docDefaults/></w:styles>`, session = await createYrsSession();
    try {
      session.openDocx(file(true, { 'word/styles.xml': LEFT }), true);
      ACTS['a letter']!(session);
      const parts = unzipContainer((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
      const styles = Object.keys(parts).filter((name) => /^word\/styles\d*\.xml$/.test(name)).map((name) => new TextDecoder().decode(parts[name]));
      expect(styles.sort()).toEqual([LEFT, PARTS.styles![2]].sort());
    } finally { session.destroy(); }
  }, TIMEOUT);
});
