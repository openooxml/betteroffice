import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseDocx } from '@betteroffice/docx/docx';
import type { Comment } from '@betteroffice/docx/types/content';
import { preloadOpcWasm } from '@betteroffice/docx/wasm/opc';
import { createYrsSession } from '@betteroffice/docx/yrs';
import { residentWorkerFactory } from '@betteroffice/docx/yrs/__fixtures__/residentWorker';
import { preloadEditWasm } from '@betteroffice/docx/yrs/wasm/index';
import { createDocxCommandConnection, createDocxWorkerEditSession, discardCommandPresentation, DocxSourceWorkerClient, type DocxCommandFrame } from '@betteroffice/docx/worker';
import { orphanedCommentDocument } from '../__fixtures__/orphanedCommentDocument';
import { createPeerlessCommandBinding } from './commandBinding';
import { createEchoPainter, type PeerlessEchoIntent } from './echoPainter';
import { createInputAdmission } from './inputAdmission';
import { createPeerlessShellController } from './shellController';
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

async function open(controlled = false, collaboration = false) {
  const id = ++clientId;
  const worker = startWorker(id);
  const client = new DocxSourceWorkerClient(worker);
  try {
    const source = new Uint8Array(orphanedCommentDocument({ reply: true, bodyComment: true }));
    const opened = await client.openSource({ bytes: source, ...(collaboration ? { collaboration: { clientId: id } } : {}) });
    const comments = opened.document.package.document.comments!;
    expect(comments.find(comment => comment.id === 1)?.parentId).toBe(0);
    const engine = worker.sessions[0]!;
    const body = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 0 };
    const cellStory = engine.geometryReader.storyIds().find(story => story.startsWith('body:'))!;
    const cell = { story: cellStory, paraId: engine.paragraphs(cellStory)[0]!.paraId, offset: 1 };
    const fonts = [new Uint8Array(readFileSync(resolve(import.meta.dir, '../../../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf')))];
    const connection = await createDocxCommandConnection(client, {
      session: 'orphaned-comments', incarnation: 1, epoch: 1, readOnly: false, selection: { anchor: body, focus: body },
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
    const options: Parameters<typeof createPeerlessShellController>[0] = {
      read: client.documentRead.bind(client), readAt: client.documentReadAt.bind(client), focus() {}, zoom: 1,
      comments: () => comments, hostComments: controlled ? comments : undefined,
      onCommentDelete: (comment: Comment) => events.push(['delete', comment.id]),
      onCommentAdd: (comment: Comment) => events.push(['add', comment.id]),
      onCommentsChange: (next: Comment[]) => {
        events.push(['change', ids(next)]);
        if (controlled) controller.update({ ...options, hostComments: next });
      },
      onError: (error: Error) => errors.push(error),
      save: async (_report: unknown, host?: Comment[]) => (await client.save({
        comments: host ?? comments, ...(host ? { commentsSource: 'host' as const } : {}),
      })).bytes,
    };
    const controller = createPeerlessShellController(options);
    controller.attach({ session, viewStore, admission, commands, echoPainter,
      presentation: { hooks: echo, present, invalidate() {}, dispose() {} } });
    const select = async (anchor = body, focus = anchor) => {
      expect((await controller.submit({ kind: 'select', payload: { selection: { anchor, focus } } })).ok).toBe(true);
    };
    return {
      controller, engine, comments, events, body, select,
      async deleteAnchor() {
        await select(cell);
        expect(await controller.submit({ kind: 'deleteTable', payload: {} })).toEqual({ ok: true, status: 'executed' });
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
        for (let attempt = 0; events.length < count && attempt < 150; attempt++) await sleep(20);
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

for (const controlled of [false, true]) {
  test(`worker prunes, restores and saves a whole thread with controlled comments=${controlled}`, async () => {
    const editor = await open(controlled);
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
      expect(controller.displayComments().map(comment => comment.id)).toEqual(survivors);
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
}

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
  const editor = await open(false, true);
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
