import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { textRunFixture } from './__fixtures__/textRuns';
import type { DocxEditRequest, DocxParagraphTarget } from './edits';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import type { DocxCommandEnvelope } from './residentCommandProtocol';
import { closeCommandEngines, command, execute, openCommandEngine, snapshot, texts, TIMEOUT } from './residentCommandTestSupport';
import { ResidentEngineWorkerClient } from './residentEngineWorkerClient';
import { preloadEditWasm } from './wasm/index';

const load = (path: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, path)));

beforeAll(async () => {
  await Promise.all([
    preloadEditWasm(load('../wasm/generated/edit/docx_edit_bg.wasm')),
    preloadOpcWasm(load('../wasm/generated/opc/ooxml_opc_bg.wasm')),
  ]);
}, TIMEOUT);

afterEach(closeCommandEngines);

function legacyPageBreak(session: YrsSession, target: DocxParagraphTarget): boolean {
  if (target.story !== 'body') return false;
  const span = session.locateParagraph(target.story, target.paraId);
  session.insertPageBreak({ ...target, offset: span.end - span.start });
  return true;
}

async function savedPageBreakXml(session: YrsSession): Promise<string> {
  const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
  const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  let nextId = 0;
  return xml.replace(/w14:paraId="[0-9a-f]{8}"/gi, () => `w14:paraId="minted-${++nextId}"`);
}

const textParagraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const pageBreak = '<w:br w:type="page"/>';
const table = `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${textParagraph('Cell')}</w:tc></w:tr></w:tbl>`;

test.each([
  ['an empty paragraph', '<w:p/>', true],
  ['a non-empty paragraph', textParagraph('Target'), true],
  ['the last paragraph', textParagraph('Target'), false],
  ['an empty paragraph after a table', `${table}<w:p/>`, true],
  ['a non-final paragraph ending in a page break', `<w:p><w:r><w:t>Target</w:t>${pageBreak}</w:r></w:p>`, true],
] as const)('a page break batch saves the same XML as direct insertion at %s', async (_name, content, followed) => {
  const bytes = makeDocx(`${textParagraph('Before')}${content}${followed ? textParagraph('After') : ''}`);
  const legacy = await createYrsSession();
  const batch = await createYrsSession();
  try {
    legacy.openDocx(bytes, true);
    batch.openDocx(bytes, true);
    const target = { story: 'body', paraId: legacy.paragraphs('body')[1]!.paraId };
    expect(legacyPageBreak(legacy, target)).toBe(true);
    expect(batch.applyEdits({
      expectVersion: batch.version(), steps: [{ op: 'insertPageBreakAfter', target }],
    })).toMatchObject({ ok: true, applied: true });
    const xml = await savedPageBreakXml(batch);
    expect(xml).toContain(pageBreak);
    expect(xml).toBe(await savedPageBreakXml(legacy));
  } finally {
    legacy.destroy();
    batch.destroy();
  }
}, TIMEOUT);

test('a page break at a table cell refuses in both APIs', async () => {
  const bytes = makeDocx(`${textParagraph('Before')}${table}${textParagraph('After')}`);
  const legacy = await createYrsSession();
  const batch = await createYrsSession();
  try {
    legacy.openDocx(bytes, true);
    batch.openDocx(bytes, true);
    const story = 'body:t0:r0c0';
    const target = { story, paraId: legacy.paragraphs(story)[0]!.paraId };
    const legacyVersion = legacy.version();
    const batchVersion = batch.version();
    expect(legacyPageBreak(legacy, target)).toBe(false);
    expect(batch.applyEdits({
      expectVersion: batchVersion, steps: [{ op: 'insertPageBreakAfter', target }],
    })).toMatchObject({ ok: false, failure: { code: 'unsupported' } });
    expect(legacy.version()).toBe(legacyVersion);
    expect(batch.version()).toBe(batchVersion);
  } finally {
    legacy.destroy();
    batch.destroy();
  }
}, TIMEOUT);

test('ordered_batches_return_receipts_and_preserve_atomicity_history_and_readonly', async () => {
  const arm = await openCommandEngine(['Seed']);
  const paraId = arm.state.selection!.focus.paraId;
  const request = () => ({ expectVersion: arm.engine.proposalEngine.version(), steps: [{ op: 'insertText' as const, target: { kind: 'paragraph' as const, story: 'body', paraId }, at: 'end' as const, text: ' tail' }] });
  const applied = execute(arm, command(arm, 'applyEdits', { request: request() }));
  expect(applied).toMatchObject({ status: 'applied', editState: { batch: { result: { ok: true, applied: true, receipts: [{ changed: true }] } } } });
  expect(texts(arm)).toEqual(['Seed tail']);
  expect(execute(arm, command(arm, 'undo', {}))).toMatchObject({ status: 'applied' });
  expect(texts(arm)).toEqual(['Seed']);
  const before = snapshot(arm);
  expect(execute(arm, command(arm, 'applyEdits', { request: { ...request(), expectVersion: 'stale' } }))).toMatchObject({ status: 'refused', reason: 'stale-version' });
  expect(snapshot(arm)).toEqual(before);
  arm.state.readOnly = true;
  const readonly = snapshot(arm);
  expect(execute(arm, command(arm, 'applyEdits', { request: request() }))).toMatchObject({ status: 'refused', reason: 'read-only' });
  expect(snapshot(arm)).toEqual(readonly);
}, TIMEOUT);

test('a worker page break batch matches legacy insertion at the end of the paragraph', async () => {
  const bytes = await textRunFixture();
  const worker = (await residentWorkerFactory())(8301);
  const client = new ResidentEngineWorkerClient(worker);
  const legacy = await createYrsSession();
  const session = 'page-break-batch';
  const target = { story: 'body', paraId: '00000003' };
  const send = (seq: number, version: number, kind: string, payload: DocxCommandEnvelope['payload']) =>
    client.edit({ session, incarnation: 1, seq, basis: { epoch: 1, version }, kind, payload });
  try {
    legacy.openDocx(bytes, true);
    expect(legacyPageBreak(legacy, target)).toBe(true);

    await client.open(bytes, { generation: session });
    const engine = worker.sessions[0]!;
    const before = engine.paragraphs('body');
    const font = load('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf');
    const fontId = engine.registerFont(font);
    const caret = { ...target, offset: 0 };
    const initial = await client.commandInit({
      session, incarnation: 1, epoch: 1, readOnly: false, fonts: [font],
      selection: { anchor: caret, focus: caret },
      layoutWithRegions: true, layoutRevision: 1, extras: '{}',
      layoutInput: JSON.stringify({
        bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
        measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' }, fontChains: { 'liberation sans|0|0': [fontId] } },
        renderEnv: {},
      }),
    });
    const request: DocxEditRequest = {
      expectVersion: engine.proposalEngine.version(), steps: [{ op: 'insertPageBreakAfter', target }],
    };
    const preview = await client.documentRead({ kind: 'validateEdits', request });
    expect(preview.value).toMatchObject({ ok: true, wouldApply: true, previews: [{ newParagraphCount: 1 }] });
    const refused = await send(1, initial.version, 'applyEdits', { request, suggesting: { name: 'Ann', date: '2026-11-10T12:00:00Z' } });
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'unsupported' });
    expect(engine.paragraphs('body')).toEqual(before);

    const applied = await send(2, refused.version, 'applyEdits', { request });
    expect(applied.outcomes[0]).toMatchObject({ status: 'applied' });
    expect(applied.editState?.batch?.result).toMatchObject({
      ok: true, applied: true, receipts: [{ changed: true, newParagraphs: [{ story: 'body' }] }],
    });
    const paragraphs = (document: typeof before) => document.map(({ text, properties }) => ({ text, properties }));
    expect(paragraphs(engine.paragraphs('body'))).toEqual(paragraphs(legacy.paragraphs('body')));
    const saved = await client.save({ comments: [] });
    const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(saved.bytes))['word/document.xml']);
    expect(xml).toMatch(/Title[\s\S]*<w:br w:type="page"\/>[\s\S]*Strong run/);
    expect((await send(3, applied.version, 'undo', {})).outcomes[0]).toMatchObject({ status: 'applied' });
    expect(engine.paragraphs('body')).toEqual(before);
  } finally {
    legacy.destroy();
    client.destroy();
  }
}, TIMEOUT);

test('a refused formatText step is a coded batch refusal in the worker and the session keeps working', async () => {
  const arm = await openCommandEngine([], {
    bodyXml: '<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p><w:p><w:r><w:t>Plain</w:t></w:r></w:p>',
  });
  const [field, plain] = arm.engine.paragraphs('body').map((paragraph) => paragraph.paraId);
  const paragraph = (paraId: string) => ({ kind: 'paragraph' as const, story: 'body', paraId });
  const batch = (steps: unknown[]) => command(arm, 'applyEdits', { request: { expectVersion: arm.engine.proposalEngine.version(), steps } as never });
  const refused = [
    [{ op: 'formatText', target: paragraph(field!), set: { bold: true }, suggest: { author: 'Ann', date: '2026-11-10T12:00:00Z' } }],
    [{ op: 'formatText', target: paragraph(plain!), set: { link: 'x' } }],
    [{ op: 'formatText', target: { kind: 'range', story: 'body', view: 'accepted', start: { paraId: plain!, offset: 2 }, end: { paraId: plain!, offset: 2 } }, set: { bold: true } }],
  ];
  for (const steps of refused) {
    const before = snapshot(arm);
    const outcome = execute(arm, batch(steps));
    expect(outcome.status, JSON.stringify(steps)).toBe('refused');
    expect(typeof (outcome as { reason?: unknown }).reason).toBe('string');
    expect(snapshot(arm)).toEqual(before);
  }
  expect(execute(arm, batch([{ op: 'formatText', target: paragraph(plain!), set: { bold: true } }])).status).toBe('applied');
  expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
}, TIMEOUT);
