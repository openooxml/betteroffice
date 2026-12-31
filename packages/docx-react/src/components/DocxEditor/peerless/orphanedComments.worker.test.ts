import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseDocx } from '@betteroffice/docx/docx';
import type { Comment } from '@betteroffice/docx/types/content';
import { preloadOpcWasm } from '@betteroffice/docx/wasm/opc';
import { createYrsSession } from '@betteroffice/docx/yrs';
import { residentWorkerFactory } from '@betteroffice/docx/yrs/__fixtures__/residentWorker';
import { makeDocx } from '@betteroffice/docx/yrs/__fixtures__/structureKeptDocx';
import { preloadEditWasm } from '@betteroffice/docx/yrs/wasm/index';
import { createDocxCommandConnection, createDocxWorkerEditSession, discardCommandPresentation, DocxSourceWorkerClient, SessionFailure, type DocxCommandFrame } from '@betteroffice/docx/worker';
import { orphanedCommentDocument } from '../__fixtures__/orphanedCommentDocument';
import { createPeerlessCommandBinding } from './commandBinding';
import { createEchoPainter, type PeerlessEchoIntent } from './echoPainter';
import { createInputAdmission } from './inputAdmission';
import { createPeerlessShellController, WorkerReadSupersededError } from './shellController';
import { createPeerlessViewStore } from './viewStore';

const generated = resolve(import.meta.dir, '../../../../../docx/src/wasm/generated');
let startWorker: Awaited<ReturnType<typeof residentWorkerFactory>>;
let clientId = 9400;
beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(generated, 'edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(generated, 'opc/ooxml_opc_bg.wasm'))));
  startWorker = await residentWorkerFactory();
}, 30_000);

const ids = (comments: Comment[]) => comments.map(comment => comment.id);
const kept = (comments: Comment[]) => comments.filter(comment => comment.id !== 0 && comment.parentId !== 0);
const sleep = (ms: number) => new Promise(resolve => setTimeout(resolve, ms));
const waitFor = async (condition: () => boolean) => {
  for (let attempt = 0; !condition() && attempt < 150; attempt++) await sleep(20);
  expect(condition()).toBe(true);
};

async function open({ controlled = false, collaboration = false, listed = true, multiRange = false, joined = undefined as { source: Uint8Array; initialUpdate: Uint8Array } | undefined } = {}) {
  const id = ++clientId;
  const worker = startWorker(id);
  const client = new DocxSourceWorkerClient(worker);
  try {
    const source = joined?.source.slice() ?? new Uint8Array(orphanedCommentDocument({ reply: true, bodyComment: true, multiRange }));
    const opened = await client.openSource({ bytes: source, ...(collaboration ? { collaboration: { clientId: id, initialUpdate: joined?.initialUpdate } } : {}) });
    const comments = opened.document.package.document.comments!;
    expect(comments.find(comment => comment.id === 1)?.parentId).toBe(joined ? undefined : 0);
    const engine = worker.sessions[0]!;
    const body = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 0 };
    const cellStory = engine.geometryReader.storyIds().find(story => story.startsWith('body:')) ?? 'body';
    const cell = { story: cellStory, paraId: engine.paragraphs(cellStory)[0]!.paraId, offset: 1 };
    const fonts = [new Uint8Array(readFileSync(resolve(import.meta.dir, '../../../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf')))];
    const connection = await createDocxCommandConnection(client, {
      session: `orphaned-comments-${id}`, incarnation: 1, epoch: 1, readOnly: false, selection: { anchor: body, focus: body },
      fonts, layoutWithRegions: true, layoutRevision: 1, extras: '{}',
      layoutInput: JSON.stringify({ bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
        measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' }, fontChains: { 'liberation sans|0|0': [0] } }, renderEnv: {} }),
    });
    const { initial } = connection;
    const present = (frame: DocxCommandFrame) => { discardCommandPresentation(frame); return true; };
    const echo = { paint() {}, drop() {}, present };
    const session = createDocxWorkerEditSession<Uint8Array, PeerlessEchoIntent>({ source, connection, echo,
      maxRecoveryAttempts: 0, recovery: { reopen: async () => { throw new Error('Unexpected reopen'); } },
    });
    const identity = { session: initial.session, incarnation: initial.incarnation, epoch: initial.epoch };
    const viewStore = createPeerlessViewStore({ identity, ...session.state, workerSelection: session.state.selection, anchors: null, geometry: null });
    const unsubscribe = session.subscribe(state => viewStore.acceptWorkerState(identity, state));
    const echoPainter = createEchoPainter({ canvasForPage: () => null });
    const admission = createInputAdmission({ session, viewStore, echoPainter });
    const commands = createPeerlessCommandBinding(admission);
    const events: unknown[] = [];
    const errors: Error[] = [];
    const reads: boolean[] = [];
    const lists: Comment[][] = [];
    let hostComments = controlled ? comments : undefined;
    const intercept = { liveness: undefined as ((version: string) => string | Promise<string>) | undefined,
      target: undefined as (() => Promise<void>) | undefined };
    const options: Parameters<typeof createPeerlessShellController>[0] = {
      read: async request => {
        const reply = await client.documentRead(request);
        if (request.kind === 'commentLiveness') {
          reads.push('includeComments' in request && request.includeComments === true);
          if (intercept.liveness) reply.version = await intercept.liveness(reply.version);
        }
        return reply;
      },
      readAt: async (request, version) => {
        if (request.kind === 'reviewTarget') await intercept.target?.();
        if (request.kind === 'reviewSnapshot') return { status: 'ok', version, value: { uiComments: comments } } as never;
        return client.documentReadAt(request, version);
      },
      focus() {}, zoom: 1, comments: () => hostComments ?? (listed ? comments : []), hostComments,
      onCommentDelete: (comment: Comment) => events.push(['delete', comment.id]),
      onCommentAdd: (comment: Comment) => events.push(['add', comment.id]),
      onCommentResolve: (comment: Comment) => events.push(['resolve', comment.id, comment.done]),
      onCommentsChange: (next: Comment[]) => {
        events.push(['change', ids(next)]);
        lists.push(next);
        if (controlled && hostComments) {
          hostComments = next;
          controller.update({ ...options, hostComments });
        }
      },
      onError: (error: Error) => errors.push(error),
      save: async () => (await client.save({
        comments: hostComments ?? comments, ...(hostComments ? { commentsSource: 'host' as const } : {}),
      })).bytes,
    };
    const controller = createPeerlessShellController(options);
    controller.attach({ session, viewStore, admission, commands, echoPainter,
      presentation: { hooks: echo, present, invalidate() {}, dispose() {} } });
    const select = async (anchor = body, focus = anchor) => {
      expect((await controller.submit({ kind: 'select', payload: { selection: { anchor, focus } } })).ok).toBe(true);
    };
    return {
      controller, commands, engine, comments, events, errors, reads, lists, intercept, viewStore, body, cell, select,
      async deleteAnchor() {
        await select(cell);
        expect(await controller.submit({ kind: 'deleteTable', payload: {} })).toEqual({ ok: true, status: 'executed' });
      },
      release() {
        hostComments = undefined;
        controller.update({ ...options, hostComments });
      },
      async history(kind: 'undo' | 'redo') {
        expect(await controller.submit({ kind, payload: {} })).toEqual({ ok: true, status: 'executed' });
      },
      async merge(peer: Awaited<ReturnType<typeof createYrsSession>>) {
        const update = Uint8Array.from(peer.encodeStateAsUpdate(engine.encodeStateVector())).buffer;
        const ticket = session.submit('applyRemoteUpdate', { update }, { lane: 'collab', fence: true });
        expect((await ticket.ack).status).toBe('applied');
      },
      async waitForEvents(count: number) {
        await waitFor(() => events.length >= count);
        expect(errors).toEqual([]);
        expect(events).toHaveLength(count);
      },
      async savedIds() {
        const bytes = await controller.ref.save();
        expect(bytes).not.toBeNull();
        return ids((await parseDocx(bytes!, { preloadFonts: false })).package.document.comments ?? []).sort();
      },
      async dispose() {
        controller.dispose(); unsubscribe(); admission.dispose(); echoPainter.dispose(); viewStore.dispose();
        try { await session.dispose(); } finally { client.destroy(); }
      },
    };
  } catch (error) {
    client.destroy();
    throw error;
  }
}

test('worker keeps the body range and delists the two-cell comment across delete, undo and redo', async () => {
  const editor = await open({ multiRange: true });
  const { engine, controller, comments, events } = editor;
  try {
    const cells = engine.geometryReader.storyIds().filter(story => story.startsWith('body:')).sort();
    expect(cells).toHaveLength(2);
    expect(engine.resolveComment('0').map(a => a.story).sort()).toEqual(cells);
    const anchors = engine.resolveComment('3');
    expect(anchors).toHaveLength(2);
    expect(anchors.every(a => a.end > a.start)).toBe(true);
    expect(anchors).toContainEqual({ story: 'body', start: 0, end: 'Head seed tail'.length });
    expect(anchors.some(a => cells.includes(a.story))).toBe(true);
    expect(ids(controller.ref.getComments())).toEqual(ids(comments));
    await editor.deleteAnchor();
    await editor.waitForEvents(2);
    expect(events).toEqual([['delete', 0], ['change', [3]]]);
    expect(ids(controller.ref.getComments())).toEqual([3]);
    expect(() => engine.resolveComment('3')).toThrow();
    await editor.history('undo');
    await editor.waitForEvents(3);
    expect(events[2]).toEqual(['change', ids(comments)]);
    expect(ids(controller.ref.getComments())).toEqual(ids(comments));
    expect(engine.resolveComment('3')).toEqual(anchors);
    await editor.history('redo');
    await editor.waitForEvents(5);
    expect(events.slice(3)).toEqual([['delete', 0], ['change', [3]]]);
    expect(ids(controller.ref.getComments())).toEqual([3]);
  } finally { await editor.dispose(); }
}, 20_000);

test('worker keeps a comment when one range is in a tracked deletion', async () => {
  const editor = await open({ multiRange: true });
  const { body, controller, engine, reads } = editor;
  try {
    await waitFor(() => reads.length === 1);
    const selection = { anchor: body, focus: { ...body, offset: 'Head seed tail'.length } };
    expect(await controller.submit({ kind: 'deleteBackward', payload: {
      selection, suggesting: { name: 'Ada', date: '2026-01-01T00:00:00Z' },
    } })).toEqual({ ok: true, status: 'executed' });
    await waitFor(() => reads.length >= 2);
    expect(engine.geometryReader.listRevisions()).toMatchObject([{ kind: 'deletion', story: 'body', preview: 'Head seed tail' }]);
    expect(ids(controller.ref.getComments())).toEqual(ids(editor.comments));
    expect(editor.events).toEqual([]);
    expect(editor.errors).toEqual([]);
    await editor.deleteAnchor();
    await editor.waitForEvents(2);
    expect(editor.events).toEqual([['delete', 0], ['change', [3]]]);
    expect(ids(controller.ref.getComments())).toEqual([3]);
  } finally { await editor.dispose(); }
}, 20_000);

test('worker keeps the body range after a peer deletes the table', async () => {
  const editor = await open({ collaboration: true, multiRange: true });
  const peer = await createYrsSession({ clientId: ++clientId });
  try {
    peer.loadState(editor.engine.encodeState());
    peer.deleteTable({ story: 'body', tableIndex: 0 });
    await editor.merge(peer);
    await editor.waitForEvents(2);
    expect(editor.events).toEqual([['delete', 0], ['change', [3]]]);
    expect(ids(editor.controller.ref.getComments())).toEqual([3]);
  } finally { peer.destroy(); await editor.dispose(); }
}, 20_000);

test('worker delists and restores a whole thread without changing review or save', async () => {
  const editor = await open();
  try {
    const { controller, comments, events, engine } = editor;
    const expected = ids(comments);
    const survivors = ids(kept(comments));
    expect(ids(controller.ref.getComments())).toEqual(expected);
    expect(events).toEqual([]);
    await editor.deleteAnchor();
    await editor.waitForEvents(2);
    expect(events).toEqual([['delete', 0], ['change', survivors]]);
    expect(ids(controller.ref.getComments())).toEqual(survivors);
    const displayed = controller.displayComments();
    expect(ids(displayed)).toEqual(survivors);
    expect(controller.displayComments()).toBe(displayed);
    expect(engine.listComments().some(comment => comment.id === '0')).toBe(true);
    const review = await controller.ref.readReview();
    expect(review.comments.map(comment => comment.id)).toEqual(expected);
    for (const id of [0, 1, 2]) expect(review.comments).toContainEqual(expect.objectContaining({ id, anchors: [] }));
    expect(await editor.savedIds()).toEqual([...expected].sort());
    await editor.history('undo');
    await editor.waitForEvents(3);
    expect(events[2]).toEqual(['change', expected]);
    expect(ids(controller.ref.getComments())).toEqual(expected);
    expect(await editor.savedIds()).toEqual([...expected].sort());
    await editor.history('redo');
    await editor.waitForEvents(5);
    expect(events.slice(3)).toEqual([['delete', 0], ['change', survivors]]);
    expect(ids(controller.ref.getComments())).toEqual(survivors);
    expect(await editor.savedIds()).toEqual([...expected].sort());
  } finally { await editor.dispose(); }
}, 20_000);

test('controlled comments keep their list and save behavior through anchor edits and comment commands', async () => {
  const editor = await open({ controlled: true });
  const { controller, comments, events, errors, reads } = editor;
  const expected = ids(comments);
  const remaining = expected.filter(id => id !== 3);
  try {
    await editor.deleteAnchor();
    await sleep(500);
    expect(events).toEqual([]);
    expect(controller.ref.getComments()).toEqual(comments);
    expect(await editor.savedIds()).toEqual([...expected].sort());
    await editor.history('undo');
    await sleep(500);
    expect(events).toEqual([]);
    expect(controller.ref.getComments()).toEqual(comments);
    expect(await editor.savedIds()).toEqual([...expected].sort());
    expect(await controller.comment({ kind: 'resolve', id: 3 })).toEqual({ ok: true, status: 'executed' });
    expect(controller.ref.getComments()).toEqual(comments.map(comment => comment.id === 3 ? { ...comment, done: true } : comment));
    expect(await controller.comment({ kind: 'delete', id: 3 })).toEqual({ ok: true, status: 'executed' });
    await sleep(500);
    expect(events).toEqual([['change', expected], ['resolve', 3, true], ['change', remaining], ['delete', 3]]);
    expect(controller.ref.getComments()).toEqual(comments.filter(comment => comment.id !== 3));
    expect(await editor.savedIds()).toEqual([...remaining].sort());
    expect(reads).toEqual([]);
    expect(errors).toEqual([]);
  } finally { await editor.dispose(); }
}, 20_000);

test('worker waits for the composer and leaves quick undo, selection changes and a text cut and paste alone', async () => {
  const editor = await open();
  try {
    const { controller, body, comments, events, engine } = editor;
    await editor.deleteAnchor();
    await editor.history('undo');
    await sleep(500);
    expect(events).toEqual([]);
    const selection = { anchor: { ...body, offset: 5 }, focus: { ...body, offset: 9 } };
    await editor.select(selection.anchor, selection.focus);
    await sleep(450);
    expect(events).toEqual([]);
    const { text, fragment } = await controller.read({ kind: 'clipboardSlice', selection });
    expect(text).toBe('seed');
    expect(fragment).not.toBeNull();
    expect((await controller.submit({ kind: 'replaceSelection', payload: { text: '', selection } })).ok).toBe(true);
    await sleep(450);
    expect(engine.paragraphs('body')[0]?.text).toBe('Head  tail');
    expect(events).toEqual([]);
    expect((await controller.submit({ kind: 'pasteFragment', payload: { fragment: fragment! } })).ok).toBe(true);
    await sleep(450);
    expect(engine.paragraphs('body')[0]?.text).toBe('Head seed tail');
    expect(ids(controller.ref.getComments())).toEqual(ids(comments));
    expect(events).toEqual([]);
    controller.commentComposer(true);
    await editor.deleteAnchor();
    await sleep(500);
    expect(events).toEqual([]);
    controller.commentComposer(false);
    await editor.waitForEvents(2);
    expect(events).toEqual([['delete', 0], ['change', ids(kept(comments))]]);
    expect(await controller.setCommentDone(2, true)).toEqual({ ok: true, status: 'executed' });
    await sleep(450);
    expect(events.slice(2)).toEqual([['change', ids(kept(comments))]]);
  } finally { await editor.dispose(); }
}, 20_000);

test('worker prunes a thread after remote deletion and respects explicit deletion before remote undo', async () => {
  const editor = await open({ collaboration: true });
  const peer = await createYrsSession({ clientId: ++clientId });
  try {
    peer.loadState(editor.engine.encodeState());
    peer.beginUndoCapture();
    peer.deleteTable({ story: 'body', tableIndex: 0 });
    await editor.merge(peer);
    await editor.waitForEvents(2);
    expect(editor.events).toEqual([['delete', 0], ['change', ids(kept(editor.comments))]]);
    expect(ids(editor.controller.ref.getComments())).toEqual(ids(kept(editor.comments)));
    expect(await editor.controller.comment({ kind: 'delete', id: 0 })).toEqual({ ok: true, status: 'executed' });
    editor.events.length = 0;
    expect(peer.undo()).toBe(true);
    await editor.merge(peer);
    await sleep(500);
    expect(editor.events).toEqual([]);
    expect(ids(editor.controller.ref.getComments())).toEqual(ids(kept(editor.comments)));
  } finally { peer.destroy(); await editor.dispose(); }
}, 20_000);

/** Lets a second person edit the document, and waits until the page has the edit but not yet a new list of comments. */
async function editElsewhere(editor: Awaited<ReturnType<typeof open>>, edit: (peer: Awaited<ReturnType<typeof createYrsSession>>) => void) {
  const peer = await createYrsSession({ clientId: ++clientId });
  try {
    const { version } = editor.viewStore.getSnapshot();
    peer.loadState(editor.engine.encodeState());
    edit(peer);
    await editor.merge(peer);
    await waitFor(() => editor.viewStore.getSnapshot().version > version);
  } finally { peer.destroy(); }
}
const otherWords = [{ type: 'paragraph', formatting: {}, content: [{ type: 'run', formatting: {}, content: [{ type: 'text', text: 'Somebody else' }] }] }];

test.each(['delete', 'resolve'] as const)('a press to %s a comment that somebody has just changed is about the new version', async kind => {
  const editor = await open({ collaboration: true });
  const { controller, engine, events, reads } = editor;
  try {
    await waitFor(() => reads.length === 1);
    const before = engine.listComments().length;
    await editElsewhere(editor, peer => peer.updateComment('0', { body: otherWords }));
    expect(await controller.comment({ kind, id: 0 })).toMatchObject({ ok: false, failure: { code: 'target-changed' } });
    expect(engine.listComments()).toHaveLength(before);
    expect(events).toEqual([]);
    expect(controller.displayComments().find(({ id }) => id === 0)!.content).toMatchObject(otherWords);
    expect(await controller.comment({ kind, id: 0 })).toEqual({ ok: true, status: 'executed' });
  } finally { await editor.dispose(); }
}, 20_000);

test('typing by somebody else stops no press on a comment, and a quiet document reads no list for one', async () => {
  for (const typed of [true, false]) {
    const editor = await open({ collaboration: true });
    const { controller, body, reads } = editor;
    try {
      await waitFor(() => reads.length === 1);
      if (typed) await editElsewhere(editor, peer => peer.insertText(body, 'x'));
      expect({ typed, ...await controller.comment({ kind: 'resolve', id: 0 }) }).toEqual({ typed, ok: true, status: 'executed' });
      expect({ typed, reads: reads.length }).toEqual({ typed, reads: typed ? 2 : 1 });
    } finally { await editor.dispose(); }
  }
}, 20_000);

test('a thread whose first comment somebody changes while its replies go keeps it, and an app gets the comments as they stand', async () => {
  const editor = await open({ collaboration: true });
  const { controller, engine, reads, lists, intercept } = editor;
  let targets = 0;
  try {
    await waitFor(() => reads.length === 1);
    intercept.target = async () => { if (++targets === 2) await editElsewhere(editor, peer => peer.updateComment('0', { body: otherWords })); };
    expect(await controller.comment({ kind: 'delete', id: 0 })).toMatchObject({ ok: false, failure: { code: 'target-changed' } });
    expect(engine.listComments().map(({ id }) => id)).not.toContain('1');
    expect(lists).toHaveLength(1);
    expect(lists[0]!.find(({ id }) => id === 0)!.content).toMatchObject(otherWords);
    expect(lists[0]!).toEqual(controller.ref.getComments());
  } finally { await editor.dispose(); }
}, 20_000);

test('an answer that undo brings back from the keyboard is on the page before its thread is decided', async () => {
  const editor = await open();
  const { controller, commands, engine, reads, viewStore } = editor;
  const held = () => engine.listComments().map(({ id }) => id);
  try {
    await waitFor(() => reads.length === 1);
    expect(await controller.comment({ kind: 'delete', id: 1 })).toEqual({ ok: true, status: 'executed' });
    expect(held()).not.toContain('1');
    const { version } = viewStore.getSnapshot();
    expect(commands.submit({ kind: 'undo', payload: {} })).toMatchObject({ status: 'submitted' });
    await waitFor(() => viewStore.getSnapshot().version > version);
    expect(held()).toContain('1');
    expect(await controller.comment({ kind: 'delete', id: 0 })).toMatchObject({ ok: false, failure: { code: 'target-changed' } });
    expect(ids(controller.displayComments())).toContain(1);
    expect(await controller.comment({ kind: 'delete', id: 0 })).toEqual({ ok: true, status: 'executed' });
    expect(held()).toEqual(['2', '3']);
  } finally { await editor.dispose(); }
}, 20_000);

test('a comment somebody changed meanwhile stays, though another one is decided in the same go', async () => {
  const editor = await open({ collaboration: true });
  const { controller, engine, reads } = editor;
  try {
    await waitFor(() => reads.length === 1);
    await editElsewhere(editor, peer => peer.updateComment('2', { body: otherWords }));
    const [first, second] = await Promise.all([controller.comment({ kind: 'resolve', id: 0 }), controller.comment({ kind: 'delete', id: 2 })]);
    expect(first).toEqual({ ok: true, status: 'executed' });
    expect(second).toMatchObject({ ok: false, failure: { code: 'target-changed' } });
    expect(engine.listComments().map(({ id }) => id)).toContain('2');
  } finally { await editor.dispose(); }
}, 20_000);

test('words the page showed before are new again when somebody goes back to them', async () => {
  const editor = await open({ collaboration: true });
  const { controller, engine, reads } = editor;
  const write = (body: unknown) => editElsewhere(editor, peer => peer.updateComment('0', { body }));
  try {
    await waitFor(() => reads.length === 1);
    const { body } = engine.listComments().find(({ id }) => id === '0')!;
    await write(otherWords);
    await waitFor(() => reads.length > 1);
    await waitFor(() => JSON.stringify(controller.displayComments()).includes('Somebody else'));
    await write(body);
    expect(await controller.comment({ kind: 'resolve', id: 0 })).toMatchObject({ ok: false, failure: { code: 'target-changed' } });
    expect(await controller.comment({ kind: 'resolve', id: 0 })).toEqual({ ok: true, status: 'executed' });
  } finally { await editor.dispose(); }
}, 20_000);

test('a thread to which an undo just brought an answer back goes whole or not at all', async () => {
  const editor = await open();
  const { controller, commands, engine, reads, viewStore } = editor;
  const held = () => engine.listComments().map(({ id }) => id).sort();
  try {
    await waitFor(() => reads.length === 1);
    expect(await controller.comment({ kind: 'reply', id: 0, text: 'More' })).toEqual({ ok: true, status: 'executed' });
    const before = held();
    expect(await controller.comment({ kind: 'delete', id: 1 })).toEqual({ ok: true, status: 'executed' });
    const { version } = viewStore.getSnapshot();
    expect(commands.submit({ kind: 'undo', payload: {} })).toMatchObject({ status: 'submitted' });
    await waitFor(() => viewStore.getSnapshot().version > version);
    expect(held()).toEqual(before);
    expect(await controller.comment({ kind: 'delete', id: 0 })).toMatchObject({ ok: false, failure: { code: 'target-changed' } });
    expect(held()).toEqual(before);
    expect(await controller.comment({ kind: 'delete', id: 0 })).toEqual({ ok: true, status: 'executed' });
    expect(held()).toEqual(['2', '3']);
  } finally { await editor.dispose(); }
}, 20_000);

test('an app that stops holding the comments itself decides no comment somebody has just changed', async () => {
  const editor = await open({ controlled: true, collaboration: true });
  const { controller, engine } = editor;
  try {
    await controller.query({ kind: 'reviewSnapshot' });
    editor.release();
    await editElsewhere(editor, peer => peer.updateComment('0', { body: otherWords }));
    expect(await controller.comment({ kind: 'delete', id: 0 })).toMatchObject({ ok: false, failure: { code: 'target-changed' } });
    expect(engine.listComments().map(({ id }) => id).sort()).toEqual(['0', '1', '2', '3']);
    expect(await controller.comment({ kind: 'delete', id: 0 })).toEqual({ ok: true, status: 'executed' });
  } finally { await editor.dispose(); }
}, 20_000);

test('an answer the app alone holds and the comments of two people never share a number', async () => {
  const source = makeDocx('<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r><w:ins w:id="70" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:r><w:t xml:space="preserve">new </w:t></w:r><w:commentRangeStart w:id="1"/><w:r><w:t>noted</w:t></w:r></w:ins><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r><w:r><w:t xml:space="preserve"> words</w:t></w:r></w:p>',
    '<w:comment w:id="1" w:author="Lin" w:date="2026-01-01T00:00:00Z"><w:p><w:r><w:t>Remark</w:t></w:r></w:p></w:comment>');
  const join = async (source: Uint8Array) => {
    const opener = await createYrsSession({ clientId: ++clientId });
    try { opener.openDocx(source.slice(), true); return { source, initialUpdate: opener.encodeState() }; } finally { opener.destroy(); }
  };
  const joined = await join(source);
  const ada = await open({ controlled: true, collaboration: true, joined });
  const ben = await open({ controlled: true, collaboration: true, joined });
  try {
    const answers = [await ada.controller.ref.insertCommentReply(1, 'Answer', 'Ada'), await ben.controller.ref.insertCommentReply(1, 'Another', 'Ben')];
    expect(answers.map(id => typeof id)).toEqual(['number', 'number']);
    expect(new Set([1, ...answers]).size).toBe(3);
    expect(await ada.controller.ref.insertComment({ paraId: ada.body.paraId, search: 'See', text: 'Own', author: 'Ada' })).toBe(2);
    expect(ids(ada.lists.at(-1)!)).toEqual([1, answers[0]!, 2]);
    const saved = await ada.controller.ref.save();
    const again = await open({ controlled: true, collaboration: true, joined: await join(new Uint8Array(saved!)) });
    try { expect(await again.savedIds()).toEqual([1, 2, answers[0]!].sort()); } finally { await again.dispose(); }
    const { version } = ben.viewStore.getSnapshot();
    await ben.merge(ada.engine as never);
    await waitFor(() => ben.viewStore.getSnapshot().version > version);
    expect(ben.engine.commentProjection()!.ids).toEqual(ada.engine.commentProjection()!.ids);
    expect(await ada.controller.comment({ kind: 'delete', id: 1 })).toEqual({ ok: true, status: 'executed' });
    expect(ids(ada.lists.at(-1)!)).toEqual([2]);
    expect(await ada.savedIds()).toEqual([2]);
    expect([...ada.errors, ...ben.errors]).toEqual([]);
  } finally { await ada.dispose(); await ben.dispose(); }
}, 20_000);

test('comments first learned from a review snapshot lose and regain their place with their anchor', async () => {
  const editor = await open({ collaboration: true, listed: false });
  const { controller, comments, events, reads } = editor;
  try {
    expect(controller.ref.getComments()).toEqual([]);
    await sleep(500);
    expect(reads).toEqual([]);
    await controller.query({ kind: 'reviewSnapshot' });
    await waitFor(() => reads.length === 1);
    await sleep(20);
    expect(events).toEqual([]);
    await editor.deleteAnchor();
    await editor.waitForEvents(2);
    expect(events).toEqual([['delete', 0], ['change', ids(kept(comments))]]);
    await editor.history('undo');
    await editor.waitForEvents(3);
    expect(events[2]).toEqual(['change', ids(comments)]);
  } finally { await editor.dispose(); }
}, 20_000);

test('a newly acknowledged comment can lose its anchor before the first cleanup', async () => {
  const editor = await open();
  const { controller, cell, comments, events, reads } = editor;
  try {
    const id = await controller.ref.insertComment({ paraId: cell.paraId, author: 'Ada', text: 'New comment' });
    expect(id).not.toBeNull();
    expect(reads).toEqual([false]);
    expect(events.splice(0)).toEqual([['change', [...ids(comments), id]]]);
    await editor.deleteAnchor();
    await editor.waitForEvents(3);
    expect(events).toEqual([['delete', 0], ['delete', id], ['change', ids(kept(comments))]]);
  } finally { await editor.dispose(); }
}, 20_000);

test('an explicit delete emits once when cleanup returns while the delete is pending', async () => {
  const editor = await open();
  const { controller, comments, events, reads, intercept } = editor;
  const cleanup = Promise.withResolvers<void>();
  const deletion = Promise.withResolvers<void>();
  try {
    await waitFor(() => reads.length === 1);
    intercept.liveness = async version => { await cleanup.promise; return version; };
    await editor.deleteAnchor();
    await waitFor(() => reads.length === 2);
    intercept.target = () => deletion.promise;
    const pending = controller.comment({ kind: 'delete', id: 0 });
    cleanup.resolve();
    await sleep(500);
    expect(events).toEqual([]);
    deletion.resolve();
    expect(await pending).toEqual({ ok: true, status: 'executed' });
    await sleep(500);
    expect(events).toEqual([['change', ids(kept(comments))], ['delete', 0]]);
  } finally {
    cleanup.resolve(); deletion.resolve();
    await editor.dispose();
  }
}, 20_000);

for (const action of ['document replacement', 'editor disposal'] as const) {
  test(`an in-flight cleanup stays silent after ${action}`, async () => {
    const editor = await open();
    const { controller, events, errors, reads, intercept } = editor;
    const held = Promise.withResolvers<void>();
    try {
      await waitFor(() => reads.length === 1);
      intercept.liveness = async version => { await held.promise; return version; };
      await editor.deleteAnchor();
      await waitFor(() => reads.length === 2);
      if (action === 'document replacement') controller.opening('replacement');
      else controller.dispose();
      held.resolve();
      await sleep(500);
      expect(events).toEqual([]);
      expect(errors).toEqual([]);
    } finally { held.resolve(); await editor.dispose(); }
  }, 20_000);
}

test('cleanup retries after save advances the native version without a view version change', async () => {
  const editor = await open();
  const { controller, events, reads, intercept, viewStore } = editor;
  try {
    await waitFor(() => reads.length === 1);
    intercept.liveness = () => 'saved-version';
    await editor.deleteAnchor();
    await waitFor(() => reads.length === 2);
    expect(events).toEqual([]);
    const view = viewStore.getSnapshot();
    expect(view.editState?.documentVersion).toBeDefined();
    viewStore.installFrameGeometry({ identity: view.identity, documentVersion: 'saved-version',
      coversThroughSeq: view.throughSeq, frameEpoch: 1, layoutRevision: 1, pages: [], caret: null, selectionRects: [] });
    expect(viewStore.getSnapshot().version).toBe(view.version);
    await editor.waitForEvents(2);
    expect(reads).toHaveLength(3);
    expect(ids(controller.ref.getComments())).toEqual(ids(kept(editor.comments)));
  } finally { await editor.dispose(); }
}, 20_000);

test('superseded and recovering liveness reads retry silently after recovery', async () => {
  const editor = await open();
  const { events, errors, reads, intercept, viewStore } = editor;
  try {
    await waitFor(() => reads.length === 1);
    intercept.liveness = version => {
      if (reads.length === 2) throw new WorkerReadSupersededError('Worker read was superseded');
      if (reads.length === 3) {
        viewStore.setRecovering?.(true);
        throw new SessionFailure('disposed', 'Worker command document was replaced');
      }
      return version;
    };
    await editor.deleteAnchor();
    await waitFor(() => reads.length === 3);
    await sleep(500);
    expect(errors).toEqual([]);
    expect(events).toEqual([]);
    expect(reads).toHaveLength(3);
    viewStore.setRecovering?.(false);
    await editor.waitForEvents(2);
    expect(reads).toHaveLength(4);
  } finally { await editor.dispose(); }
}, 20_000);

test('cleanup reports an engine trap', async () => {
  const editor = await open();
  const { events, errors, reads, intercept } = editor;
  const trap = new SessionFailure('trap', 'unreachable');
  try {
    await waitFor(() => reads.length === 1);
    intercept.liveness = () => { throw trap; };
    await editor.deleteAnchor();
    await waitFor(() => errors.length > 0);
    expect(errors).toEqual([trap]);
    expect(events).toEqual([]);
  } finally { await editor.dispose(); }
}, 20_000);

test('a collapsed anchor stays listed', async () => {
  const editor = await open();
  const { body, controller, engine, comments, events, reads, errors } = editor;
  try {
    const selection = { anchor: body, focus: { ...body, offset: 'Head seed tail'.length } };
    expect((await controller.submit({ kind: 'replaceSelection', payload: { text: '', selection } })).ok).toBe(true);
    await waitFor(() => reads.length >= 2);
    expect(engine.resolveComment('3')).toEqual([{ story: 'body', start: 0, end: 0 }]);
    expect(ids(controller.ref.getComments())).toEqual(ids(comments));
    expect(events).toEqual([]);
    expect(errors).toEqual([]);
  } finally { await editor.dispose(); }
}, 20_000);
