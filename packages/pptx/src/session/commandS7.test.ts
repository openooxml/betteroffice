import { expect, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { createSessionClient } from '@betteroffice/shared/office-session/client';
import { createSessionHost } from '@betteroffice/shared/office-session/host';
import { createInProcessPair } from '@betteroffice/shared/office-session/testing/inProcessTransport';
import * as wasm from '../wasm/loader';
import type { SlideDisplayList } from '../types';
import { registerPresentationCommandHandlers } from './commandHost';
import { PRESENTATION_COMMAND_METHODS, type PresentationCommandAck, type PresentationCommandEnvelope,
  type PresentationCommandEvents, type PresentationCommandIntent, type PresentationCommandMethods } from './commandProtocol';

const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const ns = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

function xml(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

async function deck(texts = ['alpha', 'beta', 'gamma']): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>${texts.map((_, index) => `<Override PartName="/ppt/slides/slide${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('')}</Types>`);
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
  zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst>${texts.map((_, index) => `<p:sldId id="${256 + index}" r:id="rId${index + 1}"/>`).join('')}</p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${texts.map((_, index) => `<Relationship Id="rId${index + 1}" Type="${rel}/slide" Target="slides/slide${index + 1}.xml"/>`).join('')}</Relationships>`);
  for (const [index, text] of texts.entries()) {
    const paragraphs = text.split('\n').map((paragraph) => `<a:p><a:r><a:rPr lang="en-US" sz="2400"><a:latin typeface="Liberation Sans"/></a:rPr><a:t>${xml(paragraph)}</a:t></a:r></a:p>`).join('');
    zip.file(`ppt/slides/slide${index + 1}.xml`, `<p:sld ${ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="100000" y="100000"/><a:ext cx="6000000" cy="1200000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${paragraphs}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
  }
  return zip.generateAsync({ type: 'uint8array' });
}

const identity = { session: 'insert-session', incarnation: 'insert-worker' };
const input = { inputTime: 1, undoGroup: 'insert-session' };
const rect = { x: 200000, y: 200000, width: 1500000, height: 900000 };

test('command_host_does_not_import_react_source', async () => {
  const source = await readFile(new URL('./commandHost.ts', import.meta.url), 'utf8');
  expect(source).not.toMatch(/from ['"][^'"]*pptx-react/);
});

test('unsupported proposal edits are refused without closing the command connection', async () => {
  const session = await open();
  try {
    let state: PresentationCommandAck = session.state;
    let seq = 0;
    for (const edit of [{ type: 'insertSlide', index: 1 }, { type: 'deleteSlide', slideId: 'missing' }]) {
      state = await session.command(state, ++seq, { kind: 'invoke', payload: {
        ...input, method: 'propose', args: ['Writer', null, [edit]] } });
      expect(state.outcomes).toEqual([{ seq, status: 'refused', reason: 'invalid-payload', committed: false }]);
      expect(state.version).toBe(session.state.version);
      expect(state.editState.canUndo).toBe(false);
      expect(session.handle().listProposals()).toEqual([]);
      expect(session.rpc.failure).toBeUndefined();
    }
    state = await session.command(state, ++seq, { kind: 'invoke', payload: {
      ...input, method: 'setSlideNotes', args: [session.story.slideId, 'Still connected'] } });
    expect(state.outcomes).toEqual([{ seq, status: 'applied', committed: true }]);
    expect(session.handle().snapshot().slides[0]!.notes).toBe('Still connected');
    expect(session.rpc.failure).toBeUndefined();
  } finally { await session.dispose(); }
});

const selfReferencingNotes: unknown[] & { loop?: unknown } = [];
selfReferencingNotes.loop = selfReferencingNotes;

test.each([
  ['self-referencing slide notes', 'setSlideNotes', { text: selfReferencingNotes }],
  ['lone surrogate in slide notes', 'setSlideNotes', { text: '\ud800' }],
  ['lone surrogate in replacement text', 'replaceText', { text: '\udc00' }],
  ['lone surrogate in slide id', 'setSlideNotes', { slideId: '\ud800', text: 'Notes' }],
  ['lone surrogate in shape id', 'setShapeRect', { shapeId: '\ud800', rect }],
  ['lone surrogate in story id', 'replaceText', { storyId: '\ud800' }],
  ['lone surrogate in adjustment key', 'setShapeAdjust', { adjustments: { ['\ud800']: 1 } }],
  ['NaN rectangle x', 'setShapeRect', { rect: { ...rect, x: Number.NaN } }],
  ['infinite rectangle height', 'setShapeRect', { rect: { ...rect, height: Number.NEGATIVE_INFINITY } }],
  ['infinite stroke width', 'setShapeStroke', { stroke: { widthPt: Number.POSITIVE_INFINITY } }],
  ['NaN adjustment value', 'setShapeAdjust', { adjustments: { adj: Number.NaN } }],
  ['NaN rotation', 'setShapeRotation', { degrees: Number.NaN }],
  ['non-finite range start', 'replaceText', { start: Number.POSITIVE_INFINITY }],
  ['non-finite range end', 'replaceText', { end: Number.NaN }],
])('%s is refused without closing the command connection', async (_, type, fields) => {
  const session = await open();
  const validation = spyOn(session.handle(), 'validateEdits');
  try {
    const edit = type === 'replaceText'
      ? { type, storyId: session.story.storyId, start: 0, end: 0, text: 'x', ...fields }
      : { type, slideId: session.story.slideId, ...(type === 'setSlideNotes' ? {} : { shapeId: session.story.shapeId }), ...fields };
    const state = await session.command(session.state, 1, { kind: 'invoke', payload: {
      ...input, method: 'propose', args: ['Writer', null, [edit]] } });
    expect(state.outcomes).toEqual([{ seq: 1, status: 'refused', reason: 'invalid-payload', committed: false }]);
    expect(validation).not.toHaveBeenCalled();
    expect(state.version).toBe(session.state.version);
    expect(state.editState.canUndo).toBe(false);
    expect(session.handle().listProposals()).toEqual([]);
    expect(session.rpc.failure).toBeUndefined();
    const next = await session.command(state, 2, { kind: 'invoke', payload: {
      ...input, method: 'setSlideNotes', args: [session.story.slideId, 'Still connected'] } });
    expect(next.outcomes).toEqual([{ seq: 2, status: 'applied', committed: true }]);
    expect(session.handle().snapshot().slides[0]!.notes).toBe('Still connected');
    expect(session.rpc.failure).toBeUndefined();
  } finally { validation.mockRestore(); await session.dispose(); }
});

test.each([
  ['invalid replacement style', { style: 'bad' }],
  ['invalid replacement style field', { style: { bold: 'bad' } }],
  ['unknown replacement key', { extra: true }],
])('%s is refused before a legitimate proposal', async (_, fields) => {
  const session = await open();
  try {
    const edit = { type: 'replaceText', storyId: session.story.storyId, start: 0, end: 0, text: 'x' };
    const state = await session.command(session.state, 1, { kind: 'invoke', payload: {
      ...input, method: 'propose', args: ['Writer', null, [{ ...edit, ...fields }]] } });
    expect(state.outcomes).toEqual([{ seq: 1, status: 'refused', reason: 'invalid-payload', committed: false }]);
    expect(state.version).toBe(session.state.version);
    expect(session.handle().listProposals()).toEqual([]);
    const next = await session.command(state, 2, { kind: 'invoke', payload: {
      ...input, method: 'propose', args: ['Writer', null, [{ ...edit, style: { bold: true } }]] } });
    expect(next.outcomes).toEqual([{ seq: 2, status: 'applied', committed: false }]);
    expect(session.handle().listProposals()).toHaveLength(1);
    expect(session.handle().listProposals()[0]!.edits[0]).toMatchObject({ style: { bold: true } });
    expect(session.rpc.failure).toBeUndefined();
  } finally { await session.dispose(); }
});

test.each([
  ['whitespace agent', '   ', null],
  ['invalid agent text', 'Writer\u0000', null],
  ['invalid note text', 'Writer', '\u0000'],
  ['oversized note', 'Writer', 'x'.repeat(1e6 + 1)],
])('%s is refused before a legitimate proposal', async (_, agent, note) => {
  const session = await open();
  try {
    const edits = [{ type: 'setSlideNotes', slideId: session.story.slideId, text: 'Proposed notes' }];
    const state = await session.command(session.state, 1, { kind: 'invoke', payload: {
      ...input, method: 'propose', args: [agent, note, edits] } });
    expect(state.outcomes).toEqual([{ seq: 1, status: 'refused', reason: 'invalid-payload', committed: false }]);
    expect(session.handle().listProposals()).toEqual([]);
    const next = await session.command(state, 2, { kind: 'invoke', payload: {
      ...input, method: 'propose', args: ['Writer', null, edits] } });
    expect(next.outcomes).toEqual([{ seq: 2, status: 'applied', committed: false }]);
    expect(session.handle().listProposals()).toHaveLength(1);
    expect(session.rpc.failure).toBeUndefined();
  } finally { await session.dispose(); }
});

test('pending proposal limit refuses before a legitimate proposal', async () => {
  const session = await open();
  try {
    const edit = { type: 'setSlideNotes' as const, slideId: session.story.slideId, text: 'Proposed notes' };
    const proposals = Array.from({ length: 64 }, () => session.handle().propose('Writer', null, [edit]));
    const state = await session.command(session.state, 1, { kind: 'invoke', payload: {
      ...input, method: 'propose', args: ['Writer', null, [edit]] } });
    expect(state.outcomes).toEqual([{ seq: 1, status: 'refused', reason: 'invalid-payload', committed: false }]);
    expect(session.handle().listProposals()).toHaveLength(64);
    for (const proposal of proposals) session.handle().rejectProposal(proposal.id);
    const next = await session.command(state, 2, { kind: 'invoke', payload: {
      ...input, method: 'propose', args: ['Writer', null, [edit]] } });
    expect(next.outcomes).toEqual([{ seq: 2, status: 'applied', committed: false }]);
    expect(session.handle().listProposals()).toHaveLength(1);
    expect(session.rpc.failure).toBeUndefined();
  } finally { await session.dispose(); }
});

test('internal proposal reads during preparation surface as fatal failures', async () => {
  const session = await open();
  const listing = spyOn(session.handle(), 'listProposals').mockImplementationOnce(() => {
    throw new WebAssembly.RuntimeError('Internal proposal read failed');
  });
  try {
    await expect(session.command(session.state, 1, { kind: 'invoke', payload: {
      ...input, method: 'rejectProposal', args: ['missing'] } })).rejects.toThrow('Internal proposal read failed');
    expect(listing).toHaveBeenCalledTimes(1);
    expect(session.rpc.failure).toMatchObject({ code: 'trap' });
  } finally { listing.mockRestore(); await session.dispose(); }
});

test('proposal validation deserialization exceptions are refused without closing the command connection', async () => {
  const session = await open();
  try {
    const validation = spyOn(session.handle(), 'validateEdits').mockImplementationOnce(() => {
      throw Object.assign(new Error('Request could not be decoded'), { name: 'PptxEditDecodeError' });
    });
    let state: PresentationCommandAck;
    try {
      state = await session.command(session.state, 1, { kind: 'invoke', payload: {
        ...input, method: 'propose', args: ['Writer', null, [
          { type: 'setSlideNotes', slideId: session.story.slideId, text: 'Proposed notes' }]] } });
      expect(validation).toHaveBeenCalledTimes(1);
    } finally { validation.mockRestore(); }
    expect(state.outcomes).toEqual([{ seq: 1, status: 'refused', reason: 'invalid-payload', committed: false }]);
    expect(state.version).toBe(session.state.version);
    expect(session.handle().listProposals()).toEqual([]);
    expect(session.rpc.failure).toBeUndefined();
    const next = await session.command(state, 2, { kind: 'invoke', payload: {
      ...input, method: 'setSlideNotes', args: [session.story.slideId, 'Still connected'] } });
    expect(next.outcomes).toEqual([{ seq: 2, status: 'applied', committed: true }]);
    expect(session.handle().snapshot().slides[0]!.notes).toBe('Still connected');
    expect(session.rpc.failure).toBeUndefined();
  } finally { await session.dispose(); }
});

test.each([
  ['trap', new WebAssembly.RuntimeError('invalid type: string "a", expected f64 at line 1 column 142')],
  ['Rust error string', 'Internal proposal validation failed'],
  ['Rust error string matching a decode message', 'invalid type: string "a", expected f64 at line 1 column 142'],
  ['JavaScript error', new Error('invalid type: string "a", expected f64 at line 1 column 142')],
])('internal proposal validation %s is not refused', async (_, error) => {
  const session = await open();
  const validation = spyOn(session.handle(), 'validateEdits').mockImplementationOnce(() => { throw error; });
  try {
    await expect(session.command(session.state, 1, { kind: 'invoke', payload: {
      ...input, method: 'propose', args: ['Writer', null, [
        { type: 'setSlideNotes', slideId: session.story.slideId, text: 'Proposed notes' }]] } })).rejects.toThrow(
      typeof error === 'string' ? error : error.message);
    expect(validation).toHaveBeenCalledTimes(1);
    if (error instanceof WebAssembly.RuntimeError) expect(session.rpc.failure).toMatchObject({ code: 'trap' });
    else expect(session.rpc.failure).toBeUndefined();
  } finally { validation.mockRestore(); await session.dispose(); }
});

test('proposal with a wrong field type is refused without closing the command connection', async () => {
  const session = await open();
  try {
    const state = await session.command(session.state, 1, { kind: 'invoke', payload: {
      ...input, method: 'propose', args: ['Writer', null, [{ type: 'setShapeRect',
        slideId: session.story.slideId, shapeId: session.story.shapeId, rect: { ...rect, x: 'a' } }]] } });
    expect(state.outcomes).toEqual([{ seq: 1, status: 'refused', reason: 'invalid-payload', committed: false }]);
    expect(state.version).toBe(session.state.version);
    expect(session.handle().listProposals()).toEqual([]);
    expect(session.rpc.failure).toBeUndefined();
    const next = await session.command(state, 2, { kind: 'invoke', payload: {
      ...input, method: 'setSlideNotes', args: [session.story.slideId, 'Still connected'] } });
    expect(next.outcomes).toEqual([{ seq: 2, status: 'applied', committed: true }]);
    expect(session.handle().snapshot().slides[0]!.notes).toBe('Still connected');
    expect(session.rpc.failure).toBeUndefined();
  } finally { await session.dispose(); }
});

test('comment payload validation refuses without poisoning the session', async () => {
  const session = await open();
  try {
    let state: PresentationCommandAck = session.state;
    let seq = 0;
    const draft = { author: 'Writer', text: 'Discuss', created: '2026-01-01T00:00:00Z' };
    for (const fields of [{ text: '' }, { text: '\u0000' }, { author: '\u0001' }, { initials: '\ud800' }]) {
      state = await session.command(state, ++seq, { kind: 'invoke', payload: {
        ...input, method: 'addComment', args: [session.story.slideId, { ...draft, ...fields }] } });
      expect(state.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload', committed: false });
      expect(state.version).toBe(session.state.version);
    }
    state = await session.command(state, ++seq, { kind: 'invoke', payload: {
      ...input, method: 'setCommentFlavor', args: ['modern'] } });
    state = await session.command(state, ++seq, { kind: 'invoke', payload: {
      ...input, method: 'addComment', args: [session.story.slideId, draft] } });
    expect(state.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    const commentId = (state.mutationResult as { commentId: string }).commentId;
    state = await session.command(state, ++seq, { kind: 'invoke', payload: {
      ...input, method: 'replyToComment', args: [commentId, { ...draft, text: '' }] } });
    expect(state.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload', committed: false });
    state = await session.command(state, ++seq, { kind: 'invoke', payload: {
      ...input, method: 'replyToComment', args: [commentId, draft] } });
    expect(state.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
  } finally { await session.dispose(); }
});

test('a new slide size repaints every slide and reports the size', async () => {
  const session = await open(await deck());
  try {
    const slideIds = session.handle().snapshot().slides.map((slide) => slide.id).sort();
    let state: PresentationCommandAck = session.state;
    for (const args of [[914_399, 6_858_000], [9_144_000], [9_144_000.5, 6_858_000]]) {
      state = await session.command(state, state.throughSeq + 1, { kind: 'invoke', payload: { ...input, method: 'setSlideSize', args } });
      expect(state.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    }
    state = await session.command(state, state.throughSeq + 1, { kind: 'invoke', payload: {
      ...input, method: 'setSlideSize', args: [9_144_000, 9_144_000] } });
    expect(state.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(state.size).toEqual({ width: 9_144_000, height: 9_144_000 });
    expect([...state.dirtySlideIds].sort()).toEqual(slideIds);
    const painted = () => JSON.parse(new TextDecoder().decode(state.frame!.displayList)) as SlideDisplayList;
    expect(painted().width).toBe(painted().height);
    state = await session.command(state, state.throughSeq + 1, { kind: 'applyEdits', payload: { ...input, request: {
      expectVersion: state.version, steps: [{ op: 'setSlideSize', size: { width: 9_906_000, height: 6_858_000 } }] } } });
    expect(state.editResult).toMatchObject({ ok: true, applied: true, receipts: [{ target: { kind: 'deck' } }] });
    expect(state.size).toEqual({ width: 9_906_000, height: 6_858_000 });
    expect([...state.dirtySlideIds].sort()).toEqual(slideIds);
    expect(painted().width).toBeGreaterThan(painted().height);
    state = await session.command(state, state.throughSeq + 1, { kind: 'undo', payload: input });
    expect(state.size).toEqual({ width: 9_144_000, height: 9_144_000 });
    expect(painted().width).toBe(painted().height);
    const batch = async (...before: object[]) => {
      const notes = { op: 'setSlideNotes', target: { slideId: slideIds[0]! }, text: `${before.length} steps before` };
      state = await session.command(state, state.throughSeq + 1, { kind: 'applyEdits', payload: { ...input,
        request: { expectVersion: state.version, steps: [...before, notes] } } } as Parameters<typeof session.command>[2]);
      expect(state.editResult).toMatchObject({ ok: true, applied: true });
      return state.dirtySlideIds;
    };
    const alone = await batch();
    expect(await batch({ op: 'setSlideSize', size: { width: 9_144_000, height: 9_144_000 } })).toEqual(alone);
    expect(state.size).toBeUndefined();
    expect((await batch({ op: 'setSlideSize', size: { width: 9_906_000, height: 6_858_000 } })).length).toBe(slideIds.length);
    expect(state.size).toEqual({ width: 9_906_000, height: 6_858_000 });
  } finally { await session.dispose(); }
});

async function open(bytes?: Uint8Array) {
  const pair = createInProcessPair();
  const registration = registerPresentationCommandHandlers({ initWasm: async () => {
    await wasm.initWasm(await readFile(new URL('../wasm/generated/pptx_wasm_bg.wasm', import.meta.url)));
  } });
  let handle: wasm.PresentationHandle;
  const original = wasm.openPresentation;
  const opened = spyOn(wasm, 'openPresentation').mockImplementation((...args) => {
    handle = original(...args);
    return handle;
  });
  createSessionHost<PresentationCommandMethods, PresentationCommandEvents, null>(pair.host, {
    handlers: registration.handlers, policies: registration.policies, context: null, onDispose: registration.dispose,
  });
  const rpc = createSessionClient<PresentationCommandMethods, PresentationCommandEvents>(pair.client,
    { methods: PRESENTATION_COMMAND_METHODS });
  try {
    const font = await readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
    const state = await bounded(rpc.call.openCommandEditor(new Uint8Array(bytes ?? await bounded(deck(['alpha']))).buffer,
      { ...identity, fonts: [{ family: 'Liberation Sans', bytes: new Uint8Array(font).buffer }] }));
    const result = (await bounded(rpc.call.readEditor({ ...identity, seq: 0 }))).result;
    if (!result.ok) throw new Error(result.failure.message);
    return { state, rpc, story: result.stories[0]!, handle: () => handle!,
      command(state: PresentationCommandAck, seq: number, intent: unknown, afterSeq?: number) {
        return bounded(rpc.call.command({ ...identity, seq, basis: { epoch: state.epoch, version: state.version },
          ...(afterSeq === undefined ? {} : { afterSeq }), ...(intent as PresentationCommandIntent) } as PresentationCommandEnvelope));
      },
      async dispose() { try { await bounded(rpc.dispose()); } finally { opened.mockRestore(); registration.dispose(); pair.client.close(); } },
    };
  } catch (error) {
    opened.mockRestore();
    registration.dispose();
    pair.client.close();
    throw error;
  }
}

function bounded<T>(promise: Promise<T>): Promise<T> {
  let timer: ReturnType<typeof setTimeout>;
  return Promise.race([promise, new Promise<never>((_, reject) => {
    timer = setTimeout(() => reject(new Error('Command timed out')), 5000);
  })]).finally(() => clearTimeout(timer));
}

const png = Uint8Array.from(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a7N8AAAAASUVORK5CYII=', 'base64'));

test('image_roundtrip_and_creation_receipt', async () => {
  const session = await open();
  try {
    const ack = await session.command(session.state, 1, { kind: 'insertPicture', payload: {
      ...input, slideId: session.story.slideId, name: 'picture', rect, contentType: 'image/png', bytes: png.buffer } });
    expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(ack.creation).toMatchObject({ slideId: session.story.slideId, shapeId: ack.selection?.shapeId });
    expect(ack.selection?.kind).toBe('object');
    const saved = session.handle().save();
    const font = await readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
    const reopened = wasm.openPresentation(saved, { fonts: [{ family: 'Liberation Sans', bytes: new Uint8Array(font) }] });
    try { expect(reopened.snapshot().slides[0]!.shapes).toHaveLength(2);
      expect(reopened.layoutSlide(0).primitives.some((primitive) => primitive.kind === 'image')).toBe(true);
    } finally { reopened.dispose(); }
  } finally { await session.dispose(); }
});

test('insert_picture_reply_delivers_media_after_discarded_geometry_frames', async () => {
  const session = await open();
  try {
    const ack = await session.command(session.state, 1, { kind: 'insertPicture', payload: {
      ...input, slideId: session.story.slideId, name: 'picture', rect, contentType: 'image/png', bytes: png.slice().buffer } });
    expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(ack.selection?.kind).toBe('object');
    expect(ack.frame).not.toBeNull();
    const list = JSON.parse(new TextDecoder().decode(ack.frame!.displayList)) as SlideDisplayList;
    const picture = list.primitives.find((primitive) => primitive.kind === 'image');
    expect(picture?.kind).toBe('image');
    if (picture?.kind !== 'image' || !picture.assetId) throw new Error('Expected an inserted picture');
    expect(ack.frame!.media).toEqual([{ assetId: picture.assetId, bytes: png.buffer }]);
    const flushed = await session.rpc.call.flushCommandEditor({ ...identity, seq: 1 });
    expect(flushed.frame!.media).toEqual([]);
    const thumbnail = await session.rpc.call.thumbnailFrame({ ...identity, slideId: session.story.slideId });
    expect(thumbnail.status).toBe('frame');
    if (thumbnail.status !== 'frame') throw new Error('Expected a thumbnail frame');
    expect(thumbnail.frame.media).toEqual([]);
    const undone = await session.command(ack, 2, { kind: 'undo', payload: input });
    const redone = await session.command(undone, 3, { kind: 'redo', payload: input });
    expect(redone.frame!.media).toEqual([]);
    const restored = JSON.parse(new TextDecoder().decode(redone.frame!.displayList)) as SlideDisplayList;
    expect(restored.primitives.find((primitive) => primitive.kind === 'image')).toMatchObject({ assetId: picture.assetId });
  } finally { await session.dispose(); }
});

test('insertion_preflight_refuses_without_mutation', async () => {
  const session = await open();
  try {
    let state: PresentationCommandAck = session.state;
    let seq = 0;
    for (const overrides of [{ slideId: 'deleted' }, { contentType: 'text/plain' }, { bytes: new ArrayBuffer(0) },
      { bytes: new ArrayBuffer(8 * 1024 * 1024 + 1) }, { rect: { ...rect, width: 0 } }]) {
      state = await session.command(state, ++seq, { kind: 'insertPicture', payload: {
        ...input, slideId: session.story.slideId, name: 'picture', rect, contentType: 'image/png', bytes: png.buffer,
        ...overrides } });
      expect(state.outcomes[0]).toMatchObject({ status: 'refused', committed: false });
      expect(state.version).toBe(session.state.version);
    }
    for (const draft of [
      { name: 'box', rect, text: 'hi', style: {}, textInsets: { left: 1_000_000_000_000_001 } },
      { name: 'box', rect, text: 'hi', style: {}, textInsets: { left: -1 } },
      { name: 'box', rect, text: 'hi', style: {}, autofit: 'invalid' as never },
      { name: 'box', rect, text: 'hi', style: {}, textAnchor: 'middle' as never },
    ]) {
      state = await session.command(state, ++seq, { kind: 'insertTextBox', payload: { ...input, slideId: session.story.slideId, draft } });
      expect(state.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload', committed: false });
      expect(state.version).toBe(session.state.version);
    }
    for (const fields of [
      { textAnchor: 'ctr' as const },
      { style: { bold: true } },
      { text: 'ok', textAnchor: 'middle' as never },
      { text: 'ok', style: { bold: 1 } as never },
    ]) {
      state = await session.command(state, ++seq, { kind: 'insertShape', payload: { ...input, slideId: session.story.slideId,
        draft: { name: 'shape', geometry: 'roundRect', rect, ...fields } } });
      expect(state.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload', committed: false });
      expect(state.version).toBe(session.state.version);
    }
    state = await session.command(state, ++seq, { kind: 'insertTextBox', payload: { ...input, slideId: session.story.slideId,
      draft: { name: 'box', rect, text: 'ok', style: {}, autofit: 'normal', textInsets: { left: 0, top: 0, right: 0, bottom: 0 } } } });
    expect(state.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    state = await session.command(state, ++seq, { kind: 'insertShape', payload: { ...input, slideId: session.story.slideId,
      draft: { name: 'card', geometry: 'roundRect', rect, text: 'Node', style: { fontSizePt: 14 }, textAnchor: 'ctr' } } });
    expect(state.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    state = await session.command(state, ++seq, { kind: 'insertShape', payload: { ...input, slideId: session.story.slideId,
      draft: { name: 'empty card', geometry: 'roundRect', rect, text: '', style: { bold: true, fontSizePt: 20 } } } });
    expect(state.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(state.editState.toolbar.formatting).toMatchObject({ bold: true, fontSizePt: 20 });
    state = await session.command(state, ++seq, { kind: 'setReadOnly', payload: { ...input, readOnly: true } });
    state = await session.command(state, ++seq, { kind: 'insertTextBox', payload: { ...input, slideId: session.story.slideId,
      draft: { name: 'box', rect, text: '', style: {} } } });
    expect(state.outcomes[0]).toMatchObject({ reason: 'read-only', committed: false });
  } finally { await session.dispose(); }
});

test('text box insertion treats null autofit and insets as omitted', async () => {
  const session = await open();
  try {
    let state: PresentationCommandAck = session.state;
    let seq = 0;
    for (const fields of [{ autofit: null }, { textInsets: null }, { textInsets: { left: null, right: 0 } }]) {
      state = await session.command(state, ++seq, { kind: 'insertTextBox', payload: {
        ...input, slideId: session.story.slideId, draft: { name: 'Box', rect, text: 'Hi', style: {}, ...fields },
      } });
      expect(state.outcomes).toEqual([{ seq, status: 'applied', committed: true }]);
      const shapes = session.handle().snapshot().slides[0]!.shapes;
      const shape = shapes[shapes.length - 1]!;
      expect(shape.autofit).toBeUndefined();
      expect(shape.textInsets).toEqual(seq === 3 ? { right: 0 } : undefined);
    }
  } finally { await session.dispose(); }
});

test('text box insertion refuses non-record insets and stays writable', async () => {
  const session = await open();
  try {
    const payload = { ...input, slideId: session.story.slideId, draft: { name: 'Box', rect, text: 'Hi', style: {} } };
    const result = session.command(session.state, 1, { kind: 'insertTextBox', payload: {
      ...payload, draft: { ...payload.draft, textInsets: new Date(0) },
    } });
    await expect(result).resolves.toMatchObject({
      outcomes: [{ seq: 1, status: 'refused', reason: 'invalid-payload', committed: false }],
      version: session.state.version,
      editState: { readOnly: false },
    });
    const next = await session.command(await result, 2, { kind: 'insertTextBox', payload });
    expect(next.outcomes).toEqual([{ seq: 2, status: 'applied', committed: true }]);
  } finally { await session.dispose(); }
});

test('picture_conversion_stays_in_worker', async () => {
  const session = await open();
  try {
    const zip = await JSZip.loadAsync(await readFile(new URL('../render/fixtures/tiff-image.pptx', import.meta.url)));
    const path = Object.keys(zip.files).find((name) => /\.tiff?$/i.test(name));
    if (!path) throw new Error('TIFF fixture required');
    const bytes = await zip.file(path)!.async('uint8array');
    const result = await session.rpc.call.prepareCommandPicture({ ...identity, seq: 0 }, bytes.slice().buffer);
    expect([...new Uint8Array(result).slice(0, 4)]).toEqual([137, 80, 78, 71]);
    expect(session.handle().version()).toBe(session.state.version);
  } finally { await session.dispose(); }
});

test('worker proposal reads preserve slide refs and structural previews', async () => {
  const session = await open();
  try {
    const ack = await session.command(session.state, 1, { kind: 'invoke', payload: {
      ...input, method: 'propose', args: ['Writer', null, [
        { type: 'insertSlide', ref: 'draft', afterSlideId: null },
        { type: 'setSlideNotes', slideId: '@draft', text: 'Review me' },
      ]],
    } });
    expect(ack.outcomes[0]!.status).toBe('applied');
    const proposal = session.handle().listProposals()[0]!;
    const fence = { ...identity, seq: 1 };
    const strip = await session.rpc.call.accessCommandEditor(fence, 'proposalSlideStrip', [proposal.id]);
    const entries = strip as import('../proposals').ProposalStripEntry[];
    expect(entries[0]).toMatchObject({ slideId: proposal.refs!.draft, status: 'inserted', liveIndex: null });
    const diff = await session.rpc.call.accessCommandEditor(fence, 'layoutProposalDiffSlideById', [proposal.id, entries[0]!.slideId]);
    expect((diff as import('../proposals').ProposalDiffSlide).snapshot.slides[0]!.notes).toBe('Review me');
  } finally { await session.dispose(); }
});

test('worker shape proposals resolve story refs and return inserted and deleted diff entries', async () => {
  const session = await open();
  try {
    const before = session.handle().snapshot();
    const ack = await session.command(session.state, 1, { kind: 'invoke', payload: {
      ...input, method: 'propose', args: ['Writer', null, [
        { type: 'addTextBox', ref: 'box', slideId: session.story.slideId, draft: { name: 'Box', rect, text: '', style: {} } },
        { type: 'replaceText', storyId: '@box', start: 0, end: 0, text: 'Filled' },
        { type: 'addShape', slideId: session.story.slideId, draft: { name: 'Card', rect, geometry: 'rect' } },
        { type: 'addPicture', slideId: session.story.slideId, draft: { name: 'Pixel', rect, contentType: 'image/png', mediaBase64: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=' } },
        { type: 'removeShape', slideId: session.story.slideId, shapeId: session.story.shapeId },
      ]],
    } });
    expect(ack.outcomes[0]!.status).toBe('applied');
    const proposal = session.handle().listProposals()[0]!;
    const diff = await session.rpc.call.accessCommandEditor({ ...identity, seq: 1 }, 'layoutProposalDiffSlideById', [proposal.id, session.story.slideId]) as import('../proposals').ProposalDiffSlide;
    expect(diff.shapeChanges).toContainEqual({ shapeId: proposal.refs!.box, kind: 'inserted' });
    expect(diff.shapeChanges).toContainEqual({ shapeId: session.story.shapeId, kind: 'deleted' });
    expect(diff.snapshot.slides[0]!.shapes.some(shape => shape.id === session.story.shapeId)).toBe(true);
    expect(session.handle().snapshot()).toEqual(before);
  } finally { await session.dispose(); }
});

test('worker proposal admission caps decoded picture totals without the text payload limit', async () => {
  const session = await open();
  try {
    const picture = (size: number) => ({ type: 'addPicture', slideId: session.story.slideId, draft: {
      name: 'Picture', rect, contentType: 'image/png', mediaBase64: Buffer.alloc(size).toString('base64'),
    } });
    const refused = await session.command(session.state, 1, { kind: 'invoke', payload: {
      ...input, method: 'propose', args: ['Writer', null, [picture(4 * 1024 * 1024), picture(4 * 1024 * 1024 + 1)]],
    } });
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    expect(session.handle().listProposals()).toHaveLength(0);
    const admitted = await session.command(refused, 2, { kind: 'invoke', payload: {
      ...input, method: 'propose', args: ['Writer', null, [picture(1024 * 1024)]],
    } });
    expect(admitted.outcomes[0]!.status).toBe('applied');
  } finally { await session.dispose(); }
});

test('worker paragraph proposals validate drafts, preview rewrites, accept and undo', async () => {
  const session = await open();
  try {
    const before = session.handle().snapshot();
    let state = await session.command(session.state, 1, { kind: 'invoke', payload: {
      ...input, method: 'propose', args: ['Writer', null, [
        { type: 'setStoryParagraphs', storyId: session.story.storyId, paragraphs: [
          { alignment: 'ctr', bullet: true, runs: [{ text: 'First point', style: { bold: true } }] },
          { alignment: 'r', bullet: false, runs: [{ text: 'Second point', style: {} }] },
        ] },
      ]],
    } });
    expect(state.outcomes[0]!.status).toBe('applied');
    const proposal = session.handle().listProposals()[0]!;
    const diff = await session.rpc.call.accessCommandEditor({ ...identity, seq: 1 }, 'layoutProposalDiffSlide', [proposal.id, 0]) as import('../proposals').ProposalDiffSlide;
    expect(diff.textChanges.some(change => change.kind === 'insertion')).toBe(true);
    expect(diff.textChanges.some(change => change.kind === 'deletion')).toBe(true);
    expect(diff.shapeChanges).toContainEqual({ shapeId: session.story.shapeId, kind: 'changed' });
    expect(proposal.changes[0]!.newText).toBe('First point\nSecond point');
    expect(session.handle().snapshot()).toEqual(before);
    state = await session.command(state, 2, { kind: 'invoke', payload: {
      ...input, method: 'acceptProposal', args: [proposal.id],
    } });
    expect(state.outcomes[0]!.status).toBe('applied');
    expect(session.handle().story(session.story.storyId).paragraphs).toHaveLength(2);
    state = await session.command(state, 3, { kind: 'undo', payload: input });
    expect(state.outcomes[0]!.status).toBe('applied');
    expect(session.handle().snapshot()).toEqual(before);
    let seq = 3;
    for (const paragraphs of [
      [],
      [{ alignment: 'bad', runs: [] }],
      [{ runs: [{ text: 'x', style: { fontSizePt: 0 } }] }],
      [{ runs: [{ text: '😀'.repeat(8001), style: {} }] }],
    ]) {
      state = await session.command(state, ++seq, { kind: 'invoke', payload: {
        ...input, method: 'propose', args: ['Writer', null, [{ type: 'setStoryParagraphs', storyId: session.story.storyId, paragraphs }]],
      } });
      expect(state.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
      expect(session.handle().listProposals()).toHaveLength(0);
      expect(session.handle().snapshot()).toEqual(before);
      expect(session.rpc.failure).toBeUndefined();
    }
    state = await session.command(state, ++seq, { kind: 'invoke', payload: {
      ...input, method: 'propose', args: ['Writer', null, [
        { type: 'addTextBox', ref: 'box', slideId: session.story.slideId, draft: { name: 'Box', rect, text: '', style: {} } },
        { type: 'setStoryParagraphs', storyId: '@box', paragraphs: [{ bullet: true, runs: [{ text: 'Ref bullet', style: {} }] }] },
      ]],
    } });
    expect(state.outcomes[0]!.status).toBe('applied');
    const created = session.handle().listProposals()[0]!;
    expect(created.changes[0]!.newText).toBe('Ref bullet');
    state = await session.command(state, ++seq, { kind: 'invoke', payload: { ...input, method: 'rejectProposal', args: [created.id] } });
    expect(state.outcomes[0]!.status).toBe('noop');
    expect(session.handle().listProposals()).toHaveLength(0);
    expect(session.handle().snapshot()).toEqual(before);
  } finally { await session.dispose(); }
});

test.each(['setSlideLayout', 'setSlideBackground'] as const)('worker %s proposals validate, render inherited media, accept, reject and undo', async type => {
  const bytes = await readFile(new URL('../../../../crates/pptx-edit/tests/fixtures/proposal-slide-props.pptx', import.meta.url));
  const session = await open(bytes);
  try {
    const before = session.handle().snapshot();
    const slide = before.slides[0]!;
    const edit = type === 'setSlideLayout'
      ? { type, slideId: slide.id, layoutPartPath: 'ppt/slideLayouts/slideLayout2.xml', mapping: [[slide.shapes[0]!.id, 8]] }
      : { type, slideId: slide.id, background: { type: 'solid', color: { rgb: '123456' } } };
    let seq = 0;
    let state = await session.command(session.state, ++seq, { kind: 'invoke', payload: { ...input, method: 'propose', args: ['Writer', null, [edit]] } });
    expect(state.outcomes[0]!.status).toBe('applied');
    const proposal = session.handle().listProposals()[0]!;
    const diff = await session.rpc.call.accessCommandEditor({ ...identity, seq }, 'layoutProposalDiffSlideById', [proposal.id, slide.id]) as import('../proposals').ProposalDiffSlide;
    const indexed = await session.rpc.call.accessCommandEditor({ ...identity, seq }, 'layoutProposalDiffSlide', [proposal.id, 0]) as import('../proposals').ProposalDiffSlide;
    expect(diff.frame).toEqual(indexed.frame);
    expect(JSON.stringify(diff.frame)).toContain('#123456');
    if (type === 'setSlideLayout') expect(diff.media).toContainEqual({ assetId: 'ppt/media/proposal-pixel.png', bytes: session.handle().mediaBytes('ppt/media/proposal-pixel.png').slice().buffer });
    expect(session.handle().proposalSlideStrip(proposal.id)[0]!.status).toBe('changed');
    expect(session.handle().snapshot()).toEqual(before);
    state = await session.command(state, ++seq, { kind: 'invoke', payload: { ...input, method: 'acceptProposal', args: [proposal.id] } });
    expect(state.outcomes[0]!.status).toBe('applied');
    expect(session.handle().snapshot()).toEqual(diff.snapshot);
    state = await session.command(state, ++seq, { kind: 'undo', payload: input });
    expect(state.outcomes[0]!.status).toBe('applied');
    expect(session.handle().snapshot()).toEqual(before);
    state = await session.command(state, ++seq, { kind: 'invoke', payload: { ...input, method: 'propose', args: ['Writer', null, [edit]] } });
    expect(state.outcomes[0]!.status).toBe('applied');
    const rejected = session.handle().listProposals()[0]!;
    state = await session.command(state, ++seq, { kind: 'invoke', payload: { ...input, method: 'rejectProposal', args: [rejected.id] } });
    expect(state.outcomes[0]).toMatchObject({ status: 'noop', committed: false });
    expect(session.handle().listProposals()).toHaveLength(0);
    expect(session.handle().snapshot()).toEqual(before);
    for (const invalid of [
      { type: 'setSlideLayout', slideId: slide.id, layoutPartPath: 'unknown.xml' },
      { type: 'setSlideBackground', slideId: slide.id, background: { type: 'solid', color: { rgb: 'bad' } } },
    ]) {
      state = await session.command(state, ++seq, { kind: 'invoke', payload: { ...input, method: 'propose', args: ['Writer', null, [invalid]] } });
      expect(state.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
      expect(session.handle().listProposals()).toHaveLength(0);
      expect(session.handle().snapshot()).toEqual(before);
      expect(session.rpc.failure).toBeUndefined();
    }
    state = await session.command(state, ++seq, { kind: 'invoke', payload: { ...input, method: 'propose', args: ['Writer', null, [
      { type: 'insertSlide', ref: 'new', afterSlideId: null },
      { type: 'setSlideBackground', slideId: '@new', background: null },
    ]] } });
    expect(state.outcomes[0]!.status).toBe('applied');
  } finally { await session.dispose(); }
});

test('a cached table proposal is refused at admission after joining collaboration and text stays writable', async () => {
  const zip = await JSZip.loadAsync(await readFile(new URL('../../../../crates/pptx-render/tests/fixtures/table-basic.pptx', import.meta.url)));
  const path = 'ppt/slides/slide1.xml';
  zip.file(path, (await zip.file(path)!.async('string')).replace(/ (gridSpan|rowSpan|hMerge|vMerge)="[^"]*"/gu, ''));
  const session = await open(await zip.generateAsync({ type: 'uint8array' }));
  const acceptance = spyOn(session.handle(), 'acceptProposal');
  try {
    const before = session.handle().snapshot();
    const slide = before.slides[0]!;
    const shape = slide.shapes[0]!;
    let state = await session.command(session.state, 1, { kind: 'invoke', payload: {
      ...input, method: 'propose', args: ['Writer', null, [{
        type: 'insertTableRow', slideId: slide.id, shapeId: shape.id, index: 0, position: 'after', cells: ['Worker cell'],
      }]] } });
    expect(state.outcomes).toEqual([{ seq: 1, status: 'applied', committed: false }]);
    const proposal = session.handle().listProposals()[0]!;
    session.handle().previewProposal(proposal.id);
    session.handle().setCollaborative();
    const refused = await session.command(state, 2, { kind: 'invoke', payload: {
      ...input, method: 'acceptProposal', args: [proposal.id] } });
    expect(refused.outcomes).toEqual([{ seq: 2, status: 'refused', reason: 'invalid-payload', committed: false }]);
    expect(acceptance).not.toHaveBeenCalled();
    expect(refused.version).toBe(state.version);
    expect(refused.editState.readOnly).toBe(false);
    expect(session.handle().snapshot()).toEqual(before);
    expect(session.handle().listProposals()).toHaveLength(1);
    expect(session.rpc.failure).toBeUndefined();
    state = await session.command(refused, 3, { kind: 'insertText', payload: {
      ...input, at: { source: 'confirmed', selection: {
        slideId: session.story.slideId, shapeId: session.story.shapeId, storyId: session.story.storyId,
        anchor: 0, focus: 0, affinity: 'downstream',
      } }, text: 'Still writable ' } });
    expect(state.outcomes).toEqual([{ seq: 3, status: 'applied', committed: true }]);
    expect(state.editState.readOnly).toBe(false);
    const text = session.handle().story(session.story.storyId).paragraphs[0]!.runs.map(run => run.text).join('');
    expect(text.startsWith('Still writable ')).toBe(true);
    expect(session.rpc.failure).toBeUndefined();
  } finally { acceptance.mockRestore(); await session.dispose(); }
});

test.each(['insertTableRow', 'deleteTableRow', 'insertTableColumn', 'deleteTableColumn'] as const)('worker %s proposals validate, preview, accept, reject and undo', async type => {
  const zip = await JSZip.loadAsync(await readFile(new URL('../../../../crates/pptx-render/tests/fixtures/table-basic.pptx', import.meta.url)));
  const path = 'ppt/slides/slide1.xml';
  zip.file(path, (await zip.file(path)!.async('string')).replace(/ (gridSpan|rowSpan|hMerge|vMerge)="[^"]*"/gu, ''));
  const session = await open(await zip.generateAsync({ type: 'uint8array' }));
  try {
    const before = session.handle().snapshot();
    const slide = before.slides[0]!;
    const shape = slide.shapes[0]!;
    const edit = type === 'insertTableRow' || type === 'insertTableColumn'
      ? { type, slideId: slide.id, shapeId: shape.id, index: 0, position: 'before', cells: ['Worker cell'] }
      : { type, slideId: slide.id, shapeId: shape.id, index: 0 };
    let seq = 0;
    let state = await session.command(session.state, ++seq, { kind: 'invoke', payload: { ...input, method: 'propose', args: ['Writer', null, [edit]] } });
    expect(state.outcomes[0]!.status).toBe('applied');
    const proposal = session.handle().listProposals()[0]!;
    const diff = await session.rpc.call.accessCommandEditor({ ...identity, seq }, 'layoutProposalDiffSlideById', [proposal.id, slide.id]) as import('../proposals').ProposalDiffSlide;
    const indexed = await session.rpc.call.accessCommandEditor({ ...identity, seq }, 'layoutProposalDiffSlide', [proposal.id, 0]) as import('../proposals').ProposalDiffSlide;
    expect(diff.frame).toEqual(indexed.frame);
    expect(diff.shapeChanges).toEqual([{ shapeId: shape.id, kind: 'changed' }]);
    const table = diff.snapshot.slides[0]!.shapes[0]!.graphic as { rows: unknown[]; grid: number[] };
    expect(table.rows.length).toBe(type === 'insertTableRow' ? 4 : type === 'deleteTableRow' ? 2 : 3);
    expect(table.grid.length).toBe(type === 'insertTableColumn' ? 4 : type === 'deleteTableColumn' ? 2 : 3);
    expect(session.handle().snapshot()).toEqual(before);
    state = await session.command(state, ++seq, { kind: 'invoke', payload: { ...input, method: 'acceptProposal', args: [proposal.id] } });
    expect(state.outcomes[0]!.status).toBe('applied');
    expect(session.handle().snapshot()).toEqual(diff.snapshot);
    state = await session.command(state, ++seq, { kind: 'undo', payload: input });
    expect(state.outcomes[0]!.status).toBe('applied');
    expect(session.handle().snapshot()).toEqual(before);
    state = await session.command(state, ++seq, { kind: 'invoke', payload: { ...input, method: 'propose', args: ['Writer', null, [edit]] } });
    expect(state.outcomes[0]!.status).toBe('applied');
    const rejected = session.handle().listProposals()[0]!;
    state = await session.command(state, ++seq, { kind: 'invoke', payload: { ...input, method: 'rejectProposal', args: [rejected.id] } });
    expect(state.outcomes[0]).toMatchObject({ status: 'noop', committed: false });
    expect(session.handle().listProposals()).toHaveLength(0);
    expect(session.handle().snapshot()).toEqual(before);
    for (const invalid of [{ ...edit, index: 99 }, { ...edit, extra: true }, { ...edit, index: -1 }]) {
      state = await session.command(state, ++seq, { kind: 'invoke', payload: { ...input, method: 'propose', args: ['Writer', null, [invalid]] } });
      expect(state.outcomes[0]!.status).toBe('refused');
      expect(session.handle().snapshot()).toEqual(before);
      expect(session.handle().listProposals()).toHaveLength(0);
    }
  } finally { await session.dispose(); }
});

test.each(['front', 'back', 'forward', 'backward'] as const)('worker reorderShape %s proposals validate, preview, accept, reject and undo', async to => {
  const session = await open(await readFile(new URL('../../../../crates/pptx-edit/tests/fixtures/proposal-shapes.pptx', import.meta.url)));
  try {
    const before = session.handle().snapshot();
    const slide = before.slides[0]!;
    const from = to === 'back' || to === 'backward' ? 1 : 0;
    const shape = slide.shapes[from]!;
    const edit = { type: 'reorderShape', slideId: slide.id, shapeId: shape.id, to } as const;
    let seq = 0;
    let state = await session.command(session.state, ++seq, { kind: 'invoke', payload: { ...input, method: 'propose', args: ['Writer', null, [edit]] } });
    expect(state.outcomes[0]).toMatchObject({ status: 'applied', committed: false });
    const proposal = session.handle().listProposals()[0]!;
    const diff = await session.rpc.call.accessCommandEditor({ ...identity, seq }, 'layoutProposalDiffSlideById', [proposal.id, slide.id]) as import('../proposals').ProposalDiffSlide;
    const indexed = await session.rpc.call.accessCommandEditor({ ...identity, seq }, 'layoutProposalDiffSlide', [proposal.id, 0]) as import('../proposals').ProposalDiffSlide;
    expect(diff).toEqual(indexed);
    expect(diff.snapshot.slides[0]!.shapes.map(shape => shape.id)).toEqual(slide.shapes.map(shape => shape.id).reverse());
    expect(diff.shapeChanges).toEqual([{ shapeId: shape.id, kind: 'reordered' }]);
    expect(session.handle().snapshot()).toEqual(before);
    state = await session.command(state, ++seq, { kind: 'invoke', payload: { ...input, method: 'acceptProposal', args: [proposal.id] } });
    expect(state.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(session.handle().snapshot()).toEqual(diff.snapshot);
    state = await session.command(state, ++seq, { kind: 'undo', payload: input });
    expect(session.handle().snapshot()).toEqual(before);
    expect(session.handle().canUndo()).toBe(false);
    state = await session.command(state, ++seq, { kind: 'invoke', payload: { ...input, method: 'propose', args: ['Writer', null, [edit]] } });
    const rejected = session.handle().listProposals()[0]!;
    state = await session.command(state, ++seq, { kind: 'invoke', payload: { ...input, method: 'rejectProposal', args: [rejected.id] } });
    expect(session.handle().listProposals()).toHaveLength(0);
    for (const invalid of [{ ...edit, to: 'up' }, { ...edit, extra: true }, { ...edit, slideId: 'missing' }, { ...edit, shapeId: 'missing' }]) {
      state = await session.command(state, ++seq, { kind: 'invoke', payload: { ...input, method: 'propose', args: ['Writer', null, [invalid]] } });
      expect(state.outcomes[0]!.status).toBe('refused');
      expect(session.handle().snapshot()).toEqual(before);
      expect(session.handle().listProposals()).toHaveLength(0);
      expect(session.rpc.failure).toBeUndefined();
    }
  } finally { await session.dispose(); }
});

test('worker reorderShape resolves slide and shape refs created in the same proposal', async () => {
  const session = await open(await readFile(new URL('../../../../crates/pptx-edit/tests/fixtures/proposal-shapes.pptx', import.meta.url)));
  try {
    const before = session.handle().snapshot();
    const edits: import('../proposals').ProposalEdit[] = [
      { type: 'insertSlide', ref: 'slide', afterSlideId: null },
      { type: 'addShape', ref: 'first', slideId: '@slide', draft: { name: 'First', geometry: 'rect', rect } },
      { type: 'addShape', ref: 'second', slideId: '@slide', draft: { name: 'Second', geometry: 'rect', rect } },
      { type: 'reorderShape', slideId: '@slide', shapeId: '@first', to: 'front' },
    ];
    let state = await session.command(session.state, 1, { kind: 'invoke', payload: { ...input, method: 'propose', args: ['Writer', null, edits] } });
    expect(state.outcomes[0]!.status).toBe('applied');
    const proposal = session.handle().listProposals()[0]!;
    const preview = session.handle().previewProposal(proposal.id).snapshot;
    expect(preview.slides[0]!.id).toBe(proposal.refs!.slide);
    expect(preview.slides[0]!.shapes.map(shape => shape.id)).toEqual([proposal.refs!.second, proposal.refs!.first]);
    expect(session.handle().snapshot()).toEqual(before);
    state = await session.command(state, 2, { kind: 'invoke', payload: { ...input, method: 'acceptProposal', args: [proposal.id] } });
    expect(state.outcomes[0]!.status).toBe('applied');
    expect(session.handle().snapshot()).toEqual(preview);
    await session.command(state, 3, { kind: 'undo', payload: input });
    expect(session.handle().snapshot()).toEqual(before);
    expect(session.handle().canUndo()).toBe(false);
  } finally { await session.dispose(); }
});

test('worker transitions reach the listed slides, with undo and proposals', async () => {
  const bytes = await readFile(new URL('../../../../crates/pptx-edit/tests/fixtures/proposal-slide-props.pptx', import.meta.url));
  const session = await open(bytes);
  try {
    const before = session.handle().snapshot();
    const ids = before.slides.map((slide) => slide.id);
    const transition = { effect: { type: 'wipe', direction: 'down' }, speed: 'fast' };
    let seq = 0;
    let state = await session.command(session.state, ++seq, { kind: 'invoke', payload: { ...input, method: 'setSlideTransition', args: [ids, transition] } });
    expect(state.outcomes[0]!.status).toBe('applied');
    const after = { ...transition, advanceOnClick: true };
    expect(session.handle().snapshot().slides.map((slide) => slide.transition)).toEqual(ids.map(() => after) as never);
    state = await session.command(state, ++seq, { kind: 'undo', payload: input });
    expect(session.handle().snapshot()).toEqual(before);
    const edit = { type: 'setSlideTransition', slideId: ids[0]!, transition };
    state = await session.command(state, ++seq, { kind: 'invoke', payload: { ...input, method: 'propose', args: ['Writer', null, [edit]] } });
    expect(state.outcomes[0]!.status).toBe('applied');
    state = await session.command(state, ++seq, { kind: 'invoke', payload: { ...input, method: 'acceptProposal', args: [session.handle().listProposals()[0]!.id] } });
    expect(session.handle().snapshot().slides[0]!.transition).toEqual(after as never);
    state = await session.command(state, ++seq, { kind: 'invoke', payload: { ...input, method: 'propose', args: ['Writer', null, [{ ...edit, transition: { effect: { type: 'other', name: 'vortex' } } }]] } });
    expect(state.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
  } finally { await session.dispose(); }
});
