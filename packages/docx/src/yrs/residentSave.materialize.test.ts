import { afterAll, afterEach, beforeAll, expect, it, setSystemTime, spyOn } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { decodeS9Envelope } from '../docx/rustParseFacade';
import type { Document } from '../types/document';
import { createEditSession, preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { DirtyProjectionStories, mergeDocxHostMetadata, saveEditorDocument } from './editorSave';
import { createYrsSession } from './index';
import { createResidentEngineSession } from './residentEngineSession';
import * as residentEngineSession from './residentEngineSession';
import { saveResidentDocument, type ResidentSaveRecord } from './residentSave';
import { warmResidentSave } from './residentSaveWarmup';
import { captureSessionSave, saveYrsDocx, writeSessionSave } from './saveYrsDocx';
import * as parseWasm from '../docx/parseWasm';
import { sectionPackage } from './sectionTestPackage';
import { sessionInternals } from './sessionInternals';
import { structuralFixture, W, W14 } from './structuralSaveTestSupport';
import * as editWasm from './wasm/index';
import * as sessionFacade from './yrsSessionFacade';
import { wrapOpenedEditSession } from './yrsSessionFacade';
import { yrsToDocument } from './yrsToDocument';

const owned: Array<{ destroy(): void }> = [];
beforeAll(async () => {
  setSystemTime(new Date('2026-10-02T12:00:00Z'));
  await preloadEditWasm(new Uint8Array(readFileSync(
    resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm')
  )));
  await preloadOpcWasm(new Uint8Array(readFileSync(
    resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm')
  )));
}, 30_000);
afterEach(() => {
  for (const session of owned.splice(0)) session.destroy();
});
afterAll(() => setSystemTime());

function open(source: Uint8Array) {
  const raw = createEditSession(411);
  const hostJson = raw.open_docx(source, true);
  const opened = wrapOpenedEditSession(raw, 411, source, hostJson);
  owned.push(opened.session);
  return { raw, hostJson, ...opened };
}

function fixture(text = 'before table'): Uint8Array<ArrayBuffer> {
  const source = structuralFixture(`<w:document xmlns:w="${W}" xmlns:w14="${W14}">`);
  const parts = new Map(Object.entries(unzipContainer(source)));
  const xml = new TextDecoder().decode(parts.get('word/document.xml'));
  parts.set('word/document.xml', toBytes(xml.replace('before table', text)));
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

it('keeps worker and main-thread peer editor saves on base alignment after a recorded save', async () => {
  const parts = new Map(Object.entries(unzipContainer(fixture())));
  parts.set('word/document.xml', toBytes(
    `<w:document xmlns:w="${W}" xmlns:w14="${W14}"><w:body>` +
    '<w:p w14:paraId="00000001"><w:r><w:rPr><w14:cntxtAlts w14:val="false"/></w:rPr><w:t>fi ti</w:t></w:r></w:p>' +
    '<w:p w14:paraId="00000002"><w:r><w:t>left</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>right</w:t></w:r></w:p>' +
    '<w:p w14:paraId="00000003"><w:r><w:t>restyle</w:t></w:r></w:p>' +
    '<w:p w14:paraId="00000004"><w:r><w:t>delete this text</w:t></w:r></w:p>' +
    '<w:sectPr/></w:body></w:document>'
  ));
  const source = new Uint8Array(rezipPartsToArrayBuffer(parts));
  const { raw, hostJson, host, session } = open(source);
  const peer = await createYrsSession({ clientId: 412 });
  owned.push(peer);
  const range = (paraId: string, from: number, to: number) => ({
    story: 'body', start: { paraId, offset: from }, end: { paraId, offset: to },
  });
  session.insertText({ story: 'body', paraId: '00000001', offset: 1 }, 'i');
  session.replaceRange(range('00000002', 2, 7), 'X');
  session.formatRange(range('00000003', 0, 3), { bold: true });
  session.deleteRange(range('00000004', 0, 7));

  const state = session.encodeState();
  const sidecar = session.encodeEditProvenanceForTransfer(state);
  peer.bootstrapPeerWithProvenance(state, session.encodePeerMetadata(), source, host, sidecar);
  const projected = yrsToDocument(peer, mergeDocxHostMetadata(peer.materializeDocx()!, host.document));
  const capture = captureSessionSave(peer);
  const bodyPart = (plan: typeof capture.plan) => plan.splicedParts!.find(({ part }) => part === 'word/document.xml')!;
  expect(bodyPart(capture.plan).paragraphPatches?.map(({ ordinal }) => ordinal)).toContain(0);
  expect(peer.paragraphSavePlan()).toEqual(capture.plan);
  for (const replica of [session, peer]) {
    expect(bodyPart(replica.paragraphSavePlanWithLocalProvenance()).paragraphPatches?.map(({ ordinal }) => ordinal)).toContain(0);
  }
  const base = await writeSessionSave(peer, projected, capture, source.buffer, {}, () => true, true);
  const saveWorker = async () => {
    const dirty = new DirtyProjectionStories();
    dirty.add('body');
    return new Uint8Array(await saveResidentDocument(raw, 411, source, hostJson, host.document, [], { full: false }, dirty));
  };
  const savePeer = async () => new Uint8Array(await saveEditorDocument(peer, projected, [], { full: false }));
  expect(await saveWorker()).toEqual(new Uint8Array(base.bytes));
  expect(await savePeer()).toEqual(new Uint8Array(base.bytes));

  const recorded = await saveYrsDocx(session, { useLocalProvenance: true });
  expect(unzipContainer(recorded.bytes)['word/document.xml']).toEqual(unzipContainer(base.bytes)['word/document.xml']);
  expect(await saveWorker()).toEqual(new Uint8Array(base.bytes));
  expect(await savePeer()).toEqual(new Uint8Array(base.bytes));
});

it('warms the resident writer with a separate edited document and preserves the opened session', async () => {
  const opened = open(fixture());
  const paragraph = opened.session.paragraphs('body')[0]!;
  const point = { story: 'body', paraId: paragraph.paraId, offset: 0 };
  opened.session.insertText(point, 'first');
  opened.session.addUndoBoundary();
  opened.session.insertText(point, 'second');
  opened.session.undo();
  const state = opened.raw.encode_state();
  const vector = opened.raw.encode_state_vector();
  const identities = toBytes(opened.raw.paragraph_identities());
  const history = toBytes(JSON.stringify({ undo: opened.raw.can_undo(), redo: opened.raw.can_redo() }));
  const materialize = spyOn(opened.raw, 'materialize_docx');
  const recordIds = spyOn(opened.raw, 'record_saved_paragraph_ids');
  const writer = spyOn(parseWasm, 'writeDocxS13MessageWire');
  const create = spyOn(editWasm, 'createEditSession');
  const heapLimit = spyOn(editWasm, 'setEditWasmHeapLimit');
  const mutations = spyOn(opened.session, 'insertText');
  let phases = 0;
  try {
    await warmResidentSave(async () => { phases += 1; });
    expect(phases).toBeGreaterThan(8);
    expect(create).toHaveBeenCalledTimes(1);
    expect(heapLimit).not.toHaveBeenCalled();
    expect(writer).toHaveBeenCalledTimes(1);
    expect(new TextDecoder().decode(writer.mock.calls[0]![0])).toContain('warm');
    expect(opened.raw.encode_state()).toEqual(state);
    expect(opened.raw.encode_state_vector()).toEqual(vector);
    expect(toBytes(opened.raw.paragraph_identities())).toEqual(identities);
    expect(toBytes(JSON.stringify({ undo: opened.raw.can_undo(), redo: opened.raw.can_redo() }))).toEqual(history);
    expect(materialize).not.toHaveBeenCalled();
    expect(recordIds).not.toHaveBeenCalled();
    expect(mutations).not.toHaveBeenCalled();
    expect(opened.session.redo()).toBe(true);
    expect(opened.session.undo()).toBe(true);
    expect(opened.session.undo()).toBe(true);
    expect(opened.session.paragraphs('body')[0]!.text).toBe(paragraph.text);
  } finally {
    materialize.mockRestore();
    recordIds.mockRestore();
    writer.mockRestore();
    create.mockRestore();
    heapLimit.mockRestore();
    mutations.mockRestore();
  }
});

it('disposes the synthetic session when a save warmup phase is cancelled', async () => {
  const original = editWasm.createEditSession;
  const create = spyOn(editWasm, 'createEditSession');
  const writer = spyOn(parseWasm, 'writeDocxS13MessageWire');
  let restoreFree: (() => void) | undefined;
  let frees = 0;
  let phases = 0;
  try {
    create.mockImplementation((clientId) => {
      const raw = original(clientId);
      const originalFree = raw.free.bind(raw);
      const free = spyOn(raw, 'free').mockImplementation(() => { frees += 1; originalFree(); });
      restoreFree = () => free.mockRestore();
      return raw;
    });
    await expect(warmResidentSave(async () => {
      phases += 1;
      if (phases === 5) throw new Error('cancelled');
    })).rejects.toThrow('cancelled');
    expect(create).toHaveBeenCalledTimes(1);
    expect(frees).toBe(1);
    expect(writer).not.toHaveBeenCalled();
  } finally {
    create.mockRestore();
    writer.mockRestore();
    restoreFree?.();
  }
});

it('preserves a save warmup runtime error without entering scratch cleanup', async () => {
  const synthetic = residentEngineSession.createResidentSaveWarmupSession();
  const failure = new WebAssembly.RuntimeError('warmup unreachable');
  const create = spyOn(residentEngineSession, 'createResidentSaveWarmupSession').mockReturnValue(synthetic);
  const save = spyOn(synthetic, 'save').mockRejectedValueOnce(failure);
  const destroy = spyOn(synthetic, 'destroy').mockImplementation(() => { throw new Error('unsafe cleanup'); });
  try {
    await expect(warmResidentSave(async () => {})).rejects.toBe(failure);
    expect(save).toHaveBeenCalledTimes(1);
    expect(destroy).not.toHaveBeenCalled();
  } finally {
    create.mockRestore();
    save.mockRestore();
    destroy.mockRestore();
    synthetic.destroy();
  }
});

for (const edit of ['text', 'section', 'no-section-change'] as const) {
  it(`materializes once on the first resident save and never on the second or third ${edit} save`, async () => {
    const source = edit === 'section' ? await sectionPackage() : fixture();
    const opened = open(source);
    const referenceSource = source.slice();
    const reference = open(referenceSource);
    reference.session.materializeDocx = () => decodeS9Envelope(
      reference.raw.materialize_docx()!, referenceSource.buffer as ArrayBuffer
    ).document;
    const materialize = spyOn(opened.raw, 'materialize_docx');
    const track = (session: typeof opened.session) => ({
      materializeDocx: spyOn(session, 'materializeDocx'),
      materializedSource: spyOn(sessionInternals(session), 'materializedSource'),
    });
    const consumers: ReturnType<typeof track>[] = [];
    const wrap = sessionFacade.wrapOpenedEditSession;
    const wrapping = spyOn(sessionFacade, 'wrapOpenedEditSession').mockImplementation((...args) => {
      const result = wrap(...args);
      consumers.push(track(result.session));
      return result;
    });
    const record: ResidentSaveRecord = { full: false };
    const dirty = new DirtyProjectionStories();
    let referenceBase: Document | undefined;
    try {
      for (let save = 0; save < 3; save += 1) {
        for (const session of [opened.session, reference.session]) {
          if (edit === 'section') {
            session.setSectionProperties('final', { margins: { left: 1800 + save * 120 } });
          } else if (edit === 'no-section-change') {
            const cell = { story: 'body', tableIndex: 0, row: 0, column: 0 };
            session.setCellShading({ anchor: cell, head: cell }, ['112233', '445566', '778899'][save]!);
          } else {
            const paraId = session.paragraphs('body')[0]!.paraId;
            session.insertText({ story: 'body', paraId, offset: 0 }, ['first', 'second', 'third'][save]!);
          }
        }
        dirty.add('body');
        const saved = await saveResidentDocument(
          opened.raw, 411, new Uint8Array(source.buffer), opened.hostJson,
          opened.host.document, [], record, dirty
        );
        const count = materialize.mock.calls.length;
        expect(consumers).toHaveLength(save + 1);
        const consumer = consumers[save]!;
        expect(consumer.materializedSource).toHaveBeenCalledTimes(1);
        if (save === 0) expect(consumer.materializeDocx).toHaveBeenCalledTimes(1);
        else expect(consumer.materializeDocx).not.toHaveBeenCalled();
        const base = referenceBase ?? reference.session.materializeDocx()!;
        const projected = yrsToDocument(
          reference.session, mergeDocxHostMetadata(base, reference.host.document),
          { storyIds: new Set(['body']) }
        );
        const expected = await saveEditorDocument(reference.session, projected, []);
        projected.originalBuffer = expected;
        referenceBase = projected;
        expect(new Uint8Array(saved)).toEqual(new Uint8Array(expected));
        if (save === 0) expect(count).toBeLessThanOrEqual(1);
        else expect(count).toBe(0);
        materialize.mockClear();
      }
    } finally {
      wrapping.mockRestore();
      for (const consumer of consumers) {
        consumer.materializeDocx.mockRestore();
        consumer.materializedSource.mockRestore();
      }
      materialize.mockRestore();
    }
  });
}

for (const edit of ['text', 'section', 'no-section-change'] as const) {
  for (const saves of [1, 3] as const) {
    it(`preserves the cached materialized source across ${saves} edited resident ${edit} saves`, async () => {
      const source = edit === 'section' ? await sectionPackage() : fixture();
      const { raw, hostJson, session, host } = open(source);
      const before = structuredClone(sessionInternals(session).materializedSource());
      const cached = sessionInternals(session).materializedSource();
      expect(cached).not.toBeNull();
      const materialize = spyOn(raw, 'materialize_docx');
      const record: ResidentSaveRecord = { full: false };
      const dirty = new DirtyProjectionStories();
      try {
        for (let save = 0; save < saves; save += 1) {
          if (edit === 'section') {
            session.setSectionProperties('final', { margins: { left: 1800 + save * 120 } });
          } else if (edit === 'no-section-change') {
            const cell = { story: 'body', tableIndex: 0, row: 0, column: 0 };
            session.setCellShading({ anchor: cell, head: cell }, ['112233', '445566', '778899'][save]!);
          } else {
            const paraId = session.paragraphs('body')[0]!.paraId;
            session.insertText({ story: 'body', paraId, offset: 0 }, ['first', 'second', 'third'][save]!);
          }
          dirty.add('body');
          await saveResidentDocument(
            raw, 411, new Uint8Array(source.buffer), hostJson, host.document, [], record, dirty
          );
          expect(sessionInternals(session).materializedSource()).toEqual(before);
          expect(sessionInternals(session).materializedSource()).toBe(cached);
          expect(materialize).not.toHaveBeenCalled();
        }
      } finally {
        materialize.mockRestore();
      }
    });
  }
}

it('isolates materialized source documents and invalidates them when the source changes', () => {
  const source = fixture();
  const opened = open(source);
  const materialize = spyOn(opened.raw, 'materialize_docx');
  const materializeDocx = spyOn(opened.session, 'materializeDocx');
  try {
    const internals = sessionInternals(opened.session);
    const separators = internals.sourceNoteSeparators();
    expect(separators).not.toBeNull();
    expect(internals.sourceNoteSeparators()).toEqual(separators);
    expect(materializeDocx).not.toHaveBeenCalled();
    const sourceDocument = internals.materializedSource()!;
    expect(internals.materializedSource()).toBe(sourceDocument);
    expect(sourceDocument.originalBuffer).toBe(source.buffer);
    const first = opened.session.materializeDocx()!;
    const expected = structuredClone(first);
    first.package.document.content.length = 0;
    first.package.media?.clear();
    const second = opened.session.materializeDocx()!;
    expect(second).toEqual(expected);
    expect(second).not.toBe(first);
    expect(second.package).not.toBe(first.package);
    expect(sourceDocument).toEqual(expected);
    expect(first.originalBuffer).toBe(source.buffer);
    expect(second.originalBuffer).toBe(first.originalBuffer);
    expect(materialize).toHaveBeenCalledTimes(1);
    const replacement = fixture('replacement text');
    for (const story of opened.session.storyIds()) opened.session.deleteStory(story);
    opened.session.openDocx(replacement, true);
    const replaced = opened.session.materializeDocx()!;
    expect(internals.materializedSource()).not.toBe(sourceDocument);
    expect(internals.materializedSource()).toEqual(replaced);
    expect(replaced).toEqual(decodeS9Envelope(
      opened.raw.materialize_docx()!, replacement.buffer as ArrayBuffer
    ).document);
    expect(replaced.package.document.content).not.toEqual(expected.package.document.content);
    expect(materialize).toHaveBeenCalledTimes(3);
  } finally {
    materializeDocx.mockRestore();
    materialize.mockRestore();
  }
});

for (const change of ['compareDocx', 'openDocx', 'resident raw open_docx'] as const) {
  it(`re-materializes after ${change} replaces the source between resident saves`, async () => {
    const source = await sectionPackage();
    const create = spyOn(editWasm, 'createEditSession');
    let resident: Awaited<ReturnType<typeof createResidentEngineSession>>;
    let raw: ReturnType<typeof createEditSession>;
    try {
      resident = await createResidentEngineSession(undefined, 411);
      raw = create.mock.results[0]!.value as ReturnType<typeof createEditSession>;
    } finally {
      create.mockRestore();
    }
    owned.push(resident);
    const hostJson = resident.openDocx(source, undefined, undefined, true);
    const opened = wrapOpenedEditSession(raw, 411, source, hostJson);
    const original = decodeS9Envelope(raw.materialize_docx()!, source.buffer as ArrayBuffer).document;
    const paraId = opened.session.paragraphs('body')[0]!.paraId;
    opened.session.insertText({ story: 'body', paraId, offset: 0 }, 'edited ');
    const record: ResidentSaveRecord = { full: false };
    const dirty = new DirtyProjectionStories();
    dirty.add('body');
    await saveResidentDocument(
      raw, 411, new Uint8Array(source.buffer), hostJson, opened.host.document, [], record, dirty
    );
    const parts = new Map(Object.entries(unzipContainer(source)));
    const xml = new TextDecoder().decode(parts.get('word/document.xml'));
    parts.set('word/document.xml', toBytes(xml.replace('First', 'Replacement')));
    const replacement = new Uint8Array(rezipPartsToArrayBuffer(parts));
    const second = wrapOpenedEditSession(raw, 411, source, hostJson);
    if (change === 'compareDocx') {
      for (const story of second.session.storyIds()) second.session.deleteStory(story);
      parts.set('word/document.xml', toBytes(xml.replace('First', 'Revised replacement')));
      const revised = new Uint8Array(rezipPartsToArrayBuffer(parts));
      const compared = JSON.parse(sessionInternals(second.session).compareDocx(
        replacement, revised, JSON.stringify({ author: 'QA', date: '2026-10-02T12:00:00Z' })
      ));
      expect(compared).toMatchObject({ ok: true, noop: false });
    } else if (change === 'openDocx') {
      second.session.openDocx(replacement, false);
    } else {
      resident.openDocx(replacement, undefined, undefined, false);
    }
    const materialize = spyOn(raw, 'materialize_docx');
    const track = (session: typeof opened.session) => spyOn(sessionInternals(session), 'materializedSource');
    const consumers: ReturnType<typeof track>[] = [];
    const wrap = sessionFacade.wrapOpenedEditSession;
    try {
      const saveSource = change === 'compareDocx' ? source : replacement;
      const reference = wrapOpenedEditSession(raw, 411, saveSource, hostJson);
      reference.session.materializeDocx = () => decodeS9Envelope(
        raw.materialize_docx()!, saveSource.buffer as ArrayBuffer
      ).document;
      expect(reference.session.materializeDocx()!.package.document.content).not.toEqual(
        original.package.document.content
      );
      const referenceRecord = { ...record };
      const projected = yrsToDocument(
        reference.session,
        mergeDocxHostMetadata(referenceRecord.base ?? reference.session.materializeDocx()!, opened.host.document),
        { storyIds: new Set(['body']) }
      );
      const expected = await saveEditorDocument(reference.session, projected, [], referenceRecord);
      const wrapping = spyOn(sessionFacade, 'wrapOpenedEditSession').mockImplementation((...args) => {
        const result = wrap(...args);
        consumers.push(track(result.session));
        return result;
      });
      try {
        dirty.add('body');
        const saved = await saveResidentDocument(
          raw, 411, new Uint8Array(saveSource.buffer), hostJson, opened.host.document, [], record, dirty
        );
        expect(materialize.mock.calls.length).toBeGreaterThanOrEqual(1);
        expect(consumers).toHaveLength(1);
        expect(consumers[0]!).toHaveBeenCalledTimes(1);
        expect(consumers[0]!.mock.results[0]!.value).toEqual(decodeS9Envelope(
          raw.materialize_docx()!, saveSource.buffer as ArrayBuffer
        ).document);
        expect(new Uint8Array(saved)).toEqual(new Uint8Array(expected));
      } finally {
        wrapping.mockRestore();
      }
    } finally {
      for (const consumer of consumers) consumer.mockRestore();
      materialize.mockRestore();
    }
  });
}
