import { expect, mock, spyOn, test } from 'bun:test';
import type { DocxReviewSnapshot } from '@betteroffice/docx/yrs';
import type { DocxWorkerEditSession } from '@betteroffice/docx/worker';
import type { CommandTicket, TicketOutcome } from '../../../../../../shared/office-session/commands/types';
import { toolbarFixture } from './toolbarCommands.testing';
import { admitIntent, createInputAdmission } from './inputAdmission';
import type { PeerlessInputIntent } from './inputEvents';
import { createPeerlessCommandBinding } from './commandBinding';
import type { PeerlessEchoIntent, PeerlessEchoPainter } from './echoPainter';

const site = (revisionId: string, paraId: string, start: number, end: number) => ({ revisionId, kind: 'insertion', author: 'Editor',
  date: '2026-10-01T00:00:00Z', preview: 'Typed', range: { story: 'body', start: { paraId, offset: start }, end: { paraId, offset: end } } });
const entry = (revisionId: number, from: number) => ({ revisionId, type: 'insertion', text: 'Typed', author: 'Editor', from, to: from + 4 });

/** What a read was asked for the change beside a selection. */
const requests = (read: { mock: { calls: unknown[][] } }): unknown[] =>
  read.mock.calls.map(([request]) => request).filter(request => (request as { kind: string }).kind === 'adjacentRevision');

function reviewFixture() {
  const fixture = toolbarFixture();
  const review = { version: 'native', previewVersion: 0, layoutRevision: 1, frameEpoch: 1, comments: [],
    revisions: [site('9', 'p2', 0, 3), site('7', 'p1', 2, 6), site('11', 'p3', 0, 2)],
    proposals: { version: 'native', previewVersion: 0, proposals: [{ id: 'host', revisionIds: ['11'] }] },
    revisionGeometry: { 7: [{ pageIndex: 0, x: 1, y: 2, width: 3, height: 4 }] },
    proposalGeometry: {}, commentGeometry: {}, proposalHighlights: {} } as unknown as DocxReviewSnapshot;
  const sidebar = { comments: [], revisions: [{ key: 'revision-9', start: { story: 'body', position: 20 } },
    { key: 'revision-7', start: { story: 'body', position: 4 } }, { key: 'revision-11', start: { story: 'body', position: 30 } }],
  trackedChanges: { entries: [entry(9, 20), entry(7, 4), entry(11, 30)], commentToRevision: [] } };
  const adjacent: { value: { revisionId: string } | null } = { value: null };
  const readAt = mock(async (request: { kind: string } & Record<string, unknown>) => ({ status: 'ok', version: 'native',
    value: request.kind === 'sidebar' ? sidebar : request.kind === 'adjacentRevision' ? adjacent.value
      : request.kind === 'stickyAnchors' ? (request.locs as { story: string; offset: number }[]).map(({ story, offset }) => ({ story, encoded: Uint8Array.of(offset) })) : review }));
  const answer = fixture.read.getMockImplementation() as unknown as (request: { kind: string }) => Promise<unknown>;
  const reviewRead = async (request: { kind: string; target?: { revisionId: string } }) => request.kind === 'adjacentRevision' ? { version: 'native', value: adjacent.value }
    : request.kind === 'reviewTarget' ? { version: 'native', value: { id: request.target!.revisionId, ranges: review.revisions.filter(place => place.revisionId === request.target!.revisionId).map(place => place.range) } }
    : answer(request);
  fixture.read.mockImplementation(reviewRead as never);
  const view = fixture.viewStore.getSnapshot();
  fixture.viewStore.acceptWorkerState(view.identity, { ...view, epoch: 1, selection: fixture.selection,
    editState: { ...view.editState!, documentVersion: 'native', currentRevisionId: '7' } });
  const reveal = mock(async (_target: { kind: 'revision'; revisionId: string } | { kind: 'comment'; id: number }) => true);
  fixture.controller.update({ read: fixture.read as never, readAt: readAt as never, focus() {}, zoom: 1, scrollToReviewTarget: reveal });
  const feed = async () => {
    const reviewRead = await fixture.controller.query({ kind: 'reviewSnapshot' });
    fixture.controller.revisions(reviewRead, await fixture.controller.query({ kind: 'sidebar', commentIds: [], expectVersion: reviewRead.version }));
  };
  return { ...fixture, feed, reveal, readAt, adjacent };
}

test('worker review commands target the tracked change the worker reports at the selection', async () => {
  const { controller, submit, parity, viewStore, feed } = reviewFixture();
  await feed();
  const env = controller.environment();
  expect(env.revisions).toEqual([{ revisionId: '7', position: 4 }, { revisionId: '9', position: 20 }]);
  expect([...env.revisionIds].sort()).toEqual(['11', '7', '9']);
  expect(env.currentRevisionId).toBe('7');
  parity('reviewAccept');
  parity('reviewReject', { revisionId: '9' });
  expect(controller.commands.store.getState('reviewAccept')).toMatchObject({ enabled: true });
  expect(controller.commands.store.getState('reviewReject', { revisionId: '12' }))
    .toMatchObject({ enabled: false, disabledReason: { code: 'revision-not-found' } });
  expect(await controller.commands.store.execute('reviewAccept', null)).toMatchObject({ ok: true });
  expect(submit).toHaveBeenLastCalledWith({ kind: 'acceptRevision', payload: { expectVersion: 'native' } }, { fence: true });
  expect(await controller.commands.store.execute('reviewReject', { revisionId: '9' })).toMatchObject({ ok: true });
  expect(submit).toHaveBeenLastCalledWith({ kind: 'rejectRevision', payload: { revisionId: '9', expectVersion: 'native' } }, { fence: true });
  const view = viewStore.getSnapshot();
  const outside = { anchor: { story: 'body', paraId: 'p1', offset: 7 }, focus: { story: 'body', paraId: 'p1', offset: 7 } };
  viewStore.acceptWorkerState(view.identity, { ...view, epoch: 1, selection: outside, editState: { ...view.editState!, currentRevisionId: undefined } });
  expect(controller.environment().currentRevisionId).toBeNull();
  expect(controller.commands.store.getState('reviewAccept')).toMatchObject({ enabled: false, disabledReason: { code: 'revision-required' } });
});

test('a decision names the list it was pressed on, and a program the one it read last', async () => {
  const { controller, binding, read, submit, viewStore, feed, readAt } = reviewFixture();
  let version = 'first';
  const { revisions } = (await readAt({ kind: 'reviewSnapshot' })).value as unknown as { revisions: ReturnType<typeof site>[] };
  read.mockImplementation((async (request: { kind: string }) => ({ version,
    value: request.kind === 'readRevisions' ? revisions : { version, paragraphs: [] } })) as never);
  const answer = readAt.getMockImplementation()!;
  readAt.mockImplementation(async request => ({ ...await answer(request), version }));
  const move = (to: string) => {
    version = to;
    const view = viewStore.getSnapshot();
    viewStore.acceptWorkerState(view.identity, { ...view, epoch: view.identity.epoch, version: view.version + 1, selection: view.workerSelection });
  };
  const sent = async (args: { revisionId: string } | null, send: (run: () => Promise<unknown>) => Promise<unknown> = run => run()) => {
    await send(() => controller.commands.store.execute('reviewAccept', args));
    return (submit.mock.lastCall as unknown as [{ payload: unknown }])[0].payload;
  };
  expect(await sent(null)).toEqual({});
  move('second');
  await feed();
  const asPressed = controller.pressTrackedChanges();
  move('third');
  expect(await sent({ revisionId: '9' })).toEqual({ revisionId: '9', expectVersion: 'second' });
  await feed();
  expect(await sent({ revisionId: '9' })).toEqual({ revisionId: '9', expectVersion: 'third' });
  // Somebody who pressed at the caret before puts it down again: one press decides one change.
  Object.assign(binding, { admission: {} });
  expect(await sent(null)).toEqual({ expectVersion: 'third' });
  expect(await sent({ revisionId: '9' }, asPressed)).toEqual({ revisionId: '9', expectVersion: 'second' });
  move('fourth');
  await controller.ref.readRevisions();
  expect(await sent({ revisionId: '9' })).toEqual({ revisionId: '9', expectVersion: 'fourth' });
  expect(await sent({ revisionId: '9' }, controller.pressTrackedChanges())).toEqual({ revisionId: '9', expectVersion: 'third' });
});

test('worker tracked changes skip host proposals and survive until a newer read replaces them', async () => {
  const { controller, viewStore, feed } = reviewFixture();
  await feed();
  const changes = controller.trackedChanges()!;
  expect(changes.entries.map(change => change.revisionId)).toEqual([9, 7]);
  expect([...changes.anchors.keys()]).toEqual(['revision-7']);
  const view = viewStore.getSnapshot();
  viewStore.acceptWorkerState(view.identity, { ...view, epoch: 1, version: view.version + 1, selection: null });
  controller.revisions(null, null);
  expect(controller.trackedChanges()).toBe(changes);
  expect([...controller.environment().revisionIds].sort()).toEqual(['11', '7', '9']);
  controller.empty();
  expect(controller.trackedChanges()).toBeNull();
  expect(controller.environment().revisions).toEqual([]);
});

test.each(['read', 'later'])('a projection at the %s version retires a resolved read id', async (projectionVersion) => {
  const { controller, read, submit, viewStore } = toolbarFixture();
  let version = 'older';
  read.mockImplementation((async (request: { kind: string }) => ({ version,
    value: request.kind === 'readRevisions' ? [site('13', 'p1', 0, 3)] : { version, paragraphs: [] } })) as never);
  const readAt = async (_request: unknown, expectVersion: string) => expectVersion === version
    ? { status: 'ok', version, value: { version, revisions: [], proposals: { proposals: [] } } }
    : { status: 'superseded' };
  controller.update({ read: read as never, readAt: readAt as never, focus() {}, zoom: 1 });
  const older = await controller.query({ kind: 'reviewSnapshot' });

  version = 'read';
  const { revisions: [revision] } = await controller.ref.readRevisions();
  const args = { revisionId: revision!.id };
  const { commands } = controller.ref;
  controller.revisions(older, null);
  expect(commands.getState('reviewAccept', args)).toMatchObject({ enabled: true });
  expect(await commands.execute('reviewAccept', args)).toEqual({ ok: true, status: 'executed' });
  expect(submit).toHaveBeenCalledWith({ kind: 'acceptRevision', payload: { ...args, expectVersion: 'read' } }, { fence: true });
  submit.mockClear();

  version = projectionVersion;
  if (version === 'later') {
    const view = viewStore.getSnapshot();
    viewStore.acceptWorkerState(view.identity, { ...view, epoch: view.identity.epoch, version: view.version + 1, selection: null });
  }
  controller.revisions(await controller.query({ kind: 'reviewSnapshot' }), null);
  expect(commands.getState('reviewAccept', args)).toMatchObject({ enabled: false, disabledReason: { code: 'revision-not-found' } });
  expect(await commands.execute('reviewAccept', args)).toMatchObject({ ok: false, failure: { code: 'revision-not-found' } });
  expect(submit).not.toHaveBeenCalled();
});

test('readRevisions resolves when a command subscriber throws', async () => {
  const { controller, read } = toolbarFixture();
  read.mockImplementationOnce((async () => ({ version: 'native', value: [site('13', 'p1', 0, 3)] })) as never);
  const { commands } = controller.ref;
  expect(commands.getState('reviewAccept', { revisionId: '13' })).toMatchObject({ enabled: false });
  const listener = mock(() => { throw new Error('Subscriber failed'); });
  const unsubscribe = commands.subscribe(listener);
  try {
    expect(await controller.ref.readRevisions()).toMatchObject({ revisions: [{ id: '13' }] });
    expect(listener).toHaveBeenCalledTimes(1);
  } finally { unsubscribe(); }
});

test('worker next and previous reveal the change the worker finds from the selection', async () => {
  const { controller, viewStore, parity, reveal, feed, read, adjacent, selection } = reviewFixture();
  expect(controller.commands.store.getState('reviewNext')).toMatchObject({ enabled: false, disabledReason: { code: 'no-revisions' } });
  await feed();
  parity('reviewNext');
  parity('reviewPrevious');
  const step = async (id: 'reviewNext' | 'reviewPrevious', revisionId: string) => {
    adjacent.value = { revisionId };
    expect(await controller.commands.store.execute(id, null)).toMatchObject({ ok: true, status: 'executed' });
    expect(reveal.mock.calls.at(-1)![0]).toEqual({ kind: 'revision', revisionId });
    return requests(read).at(-1);
  };
  expect(await step('reviewNext', '9')).toEqual({ kind: 'adjacentRevision', selection, direction: 'next' });
  const view = viewStore.getSnapshot();
  const outside = { anchor: { story: 'body', paraId: 'p9', offset: 0 }, focus: { story: 'body', paraId: 'p9', offset: 0 } };
  viewStore.acceptWorkerState(view.identity, { ...view, epoch: 1, selection: outside });
  expect(await step('reviewPrevious', '7')).toEqual({ kind: 'adjacentRevision', selection: outside, direction: 'previous' });
  adjacent.value = null;
  const reveals = reveal.mock.calls.length;
  expect(await controller.commands.store.execute('reviewNext', null)).toMatchObject({ ok: false, failure: { code: 'command-failed' } });
  expect(reveal.mock.calls.length).toBe(reveals);
  adjacent.value = { revisionId: '9' };
  reveal.mockImplementationOnce(async () => false);
  expect(await controller.commands.store.execute('reviewNext', null)).toMatchObject({ ok: false, failure: { code: 'command-failed' } });
  expect(reveal.mock.calls.length).toBe(reveals + 1);
});

/** The way to the next change, with somebody else's edit during each of the first `edits` tries. */
function walk(edits: number) {
  const fixture = reviewFixture();
  const { viewStore, read, readAt, adjacent, reveal, selection } = fixture;
  const places: Record<string, ReturnType<typeof site> | undefined> = { 9: site('9', 'p2', 0, 3), 7: site('7', 'p3', 2, 6) };
  const move = (to = viewStore.getSnapshot().workerSelection) => {
    const view = viewStore.getSnapshot();
    viewStore.acceptWorkerState(view.identity, { ...view, epoch: 1, version: view.version + 1, selection: to });
  };
  adjacent.value = { revisionId: '9' };
  read.mockImplementation((async (request: { kind: string; target?: { revisionId: string } }) => ({ version: 'native',
    value: request.kind === 'reviewTarget' ? (place => place && { id: place.revisionId, ranges: [place.range] })(places[request.target!.revisionId])
      : request.kind === 'adjacentRevision' ? adjacent.value : { version: 'native', paragraphs: [] } })) as never);
  let tries = 0;
  const during: ((tries: number) => void)[] = [];
  reveal.mockImplementation(async () => {
    if (++tries > edits) return true;
    move();
    during.forEach(run => run(tries));
    return false;
  });
  const asked = () => [...requests(readAt), ...requests(read)];
  return { ...fixture, places, move, during, asked, selection, revealed: () => reveal.mock.calls.map(([target]) => (target as unknown as { revisionId: string }).revisionId) };
}

test.each([['reviewNext', 'next'], ['reviewPrevious', 'previous']] as const)('%s reaches the change although somebody else edits on the way', async (id, direction) => {
  const { controller, feed, asked, revealed, selection } = walk(4);
  await feed();
  expect(await controller.commands.store.execute(id, null)).toEqual({ ok: true, status: 'executed' });
  expect(revealed()).toEqual(['9', '9', '9', '9', '9']);
  expect(asked()).toEqual([{ kind: 'adjacentRevision', selection, direction }]);
});

test('the way leads to the change behind the old place when somebody else decides its target', async () => {
  const { controller, feed, places, adjacent, asked, revealed, during, move, selection } = walk(1);
  await feed();
  during.push(() => {
    places[9] = undefined;
    adjacent.value = { revisionId: '7' };
    move({ anchor: { story: 'body', paraId: 'p2', offset: 3 }, focus: { story: 'body', paraId: 'p2', offset: 0 } } as never);
  });
  expect(await controller.commands.store.execute('reviewNext', null)).toEqual({ ok: true, status: 'executed' });
  expect(revealed()).toEqual(['9', '7']);
  expect(asked().at(-1)).toEqual({ kind: 'adjacentRevision', selection, direction: 'next' });
});

test('a place that somebody else moves before it is held is read again', async () => {
  const { controller, feed, places, readAt, reveal } = walk(0);
  await feed();
  const answer = readAt.getMockImplementation()!;
  readAt.mockImplementation(async request => {
    if (request.kind !== 'stickyAnchors' || places[9]!.range.start.offset === 1) return answer(request);
    places[9] = site('9', 'p2', 1, 4);
    return { status: 'superseded' } as never;
  });
  expect(await controller.commands.store.execute('reviewNext', null)).toEqual({ ok: true, status: 'executed' });
  expect(reveal.mock.calls as unknown[][]).toEqual([[{ kind: 'revision', revisionId: '9' }, { story: 'body',
    start: { paraId: 'p2', offset: 1, sticky: Uint8Array.of(1) }, end: { paraId: 'p2', offset: 4, sticky: Uint8Array.of(4) } }]]);
});

test('a place that cannot be held before the time is over is not handed on', async () => {
  const { controller, feed, readAt, reveal } = walk(0);
  await feed();
  const answer = readAt.getMockImplementation()!;
  readAt.mockImplementation(async request => request.kind === 'stickyAnchors' ? { status: 'superseded' } as never : answer(request));
  expect(await controller.commands.store.execute('reviewNext', null)).toMatchObject({ ok: false, failure: { code: 'command-failed' } });
  expect(reveal).not.toHaveBeenCalled();
}, 10_000);

test('a way that somebody else always overtakes ends and says so', async () => {
  const { controller, feed } = walk(Infinity);
  await feed();
  expect(await controller.commands.store.execute('reviewNext', null)).toMatchObject({ ok: false, failure: { code: 'command-failed' } });
}, 10_000);

test('a queued review command settles as replaced instead of reaching the next document', async () => {
  const { controller, submit, feed } = reviewFixture();
  await feed();
  let release!: () => void;
  submit.mockImplementationOnce(() => ({ status: 'submitted', ticket: { ack: new Promise(resolve => { release = () => resolve({ status: 'applied' }); }) } }));
  const first = controller.commands.store.execute('reviewAccept', { revisionId: '7' });
  const second = controller.commands.store.execute('reviewAccept', { revisionId: '9' });
  while (!submit.mock.calls.length) await Promise.resolve();
  const next = toolbarFixture();
  controller.attach(next.binding);
  release();
  expect(await first).toMatchObject({ ok: false, failure: { code: 'document-replaced' } });
  expect(await second).toMatchObject({ ok: false, failure: { code: 'document-replaced' } });
  expect(next.submit).not.toHaveBeenCalled();
});

function workerAdmission({ binding, viewStore }: ReturnType<typeof reviewFixture>,
  { onSuggestedInsert, refuseFirstEdit = false }: { onSuggestedInsert?: (text: string) => void; refuseFirstEdit?: boolean } = {}) {
  const applied: string[] = [];
  const decided = new Set<string>();
  const listed = viewStore.getSnapshot().editState!.documentVersion;
  const revisionAt: Record<string, string | undefined> = { p1: '7', p2: '9' };
  const tickets: CommandTicket[] = [];
  let release!: () => void;
  const gate = new Promise<void>(resolve => { release = resolve; });
  const session = {
    state: { epoch: 1, version: 0, throughSeq: 0, presentedThroughSeq: 0, selection: null, editState: viewStore.getSnapshot().editState },
    submit(kind, payload, options) {
      const seq = tickets.length + 1;
      const ack: Promise<TicketOutcome> = Promise.all([options?.after?.ack, seq === 1 ? gate : undefined]).then(([previous]) => {
        if (previous?.status === 'refused' || previous?.status === 'cancelled') return { seq, status: 'cancelled', reason: 'dependency-refused' };
        if (seq === 1 && refuseFirstEdit) return { seq, status: 'refused', reason: 'invalid-payload' };
        if ('expectVersion' in payload && ![listed, session.state.editState?.documentVersion].includes(payload.expectVersion)) return { seq, status: 'refused', reason: 'stale-version' };
        const revisionId = (payload as { revisionId?: string }).revisionId;
        if (revisionId !== undefined && decided.has(revisionId)) return { seq, status: 'refused', reason: 'unknown-revision' };
        if (revisionId !== undefined) decided.add(revisionId);
        if (kind === 'insertText') {
          const { text, suggesting } = payload as Extract<PeerlessInputIntent, { kind: 'insertText' }>['payload'];
          if (suggesting) onSuggestedInsert?.(text);
          applied.push(text);
        } else {
          applied.push(revisionId ? `${kind} ${revisionId}` : kind);
        }
        const editState = { ...session.state.editState!, documentVersion: `v${seq}`,
          ...(kind === 'select' ? { currentRevisionId: revisionAt[(payload as { selection: { anchor: { paraId: string } } }).selection.anchor.paraId] } : {}) };
        session.state = { ...session.state, throughSeq: seq, editState };
        viewStore.acceptWorkerState(viewStore.getSnapshot().identity, { ...session.state, selection: viewStore.getSnapshot().workerSelection });
        return { seq, status: 'applied' };
      });
      const ticket = { id: seq, seq, ack, presented: Promise.resolve('presented' as const) };
      tickets.push(ticket);
      return ticket;
    },
    flush: async () => { await Promise.all(tickets.map(ticket => ticket.ack)); },
  } satisfies Pick<DocxWorkerEditSession<PeerlessEchoIntent>, 'state' | 'submit' | 'flush'>;
  binding.session = session as unknown as DocxWorkerEditSession<PeerlessEchoIntent>;
  binding.admission = createInputAdmission({ session: binding.session, viewStore,
    echoPainter: { disable() {}, preview: () => undefined } as unknown as PeerlessEchoPainter });
  binding.commands = createPeerlessCommandBinding(binding.admission);
  const admit = (intent: PeerlessInputIntent) => { const admitted = admitIntent(binding.admission, intent); if (admitted.status !== 'submitted') throw new Error('not admitted'); return admitted.ticket.ack; };
  const type = (text: string) => admit({ kind: 'insertText', payload: { text } });
  const select = (paraId: string) => admit({ kind: 'select', payload: { selection: { anchor: { story: 'body', paraId, offset: 1 }, focus: { story: 'body', paraId, offset: 1 } } } });
  return { applied, release, type, select };
}

test.each([
  ['reviewAccept', 'acceptRevision'],
  ['reviewReject', 'rejectRevision'],
] as const)('%s uses a freshly read id after a suggested edit while the review projection is stale', async (command, intent) => {
  const fixture = reviewFixture();
  const { binding, controller, viewStore, read } = fixture;
  await fixture.feed();
  const changes = controller.trackedChanges();
  const sites: ReturnType<typeof site>[] = [];
  const { applied, release, type } = workerAdmission(fixture, { onSuggestedInsert(text) {
    sites.push({ ...site('13', 'p1', 0, text.length), preview: text });
  } });
  read.mockImplementation((async () => ({ status: 'ok', version: viewStore.getSnapshot().editState!.documentVersion, value: sites })) as never);
  try {
    expect(await controller.ref.commands.execute('editingMode', { mode: 'suggesting' })).toEqual({ ok: true, status: 'executed' });
    const edit = type('New');
    release();
    expect(await edit).toMatchObject({ status: 'applied' });
    const args = { revisionId: '13' };
    expect(controller.ref.commands.getState(command, args)).toMatchObject({ enabled: false, disabledReason: { code: 'revision-not-found' } });
    const { revisions: [revision] } = await controller.ref.readRevisions();
    expect(revision).toMatchObject({ id: '13', preview: 'New' });
    expect(controller.trackedChanges()).toBe(changes);
    expect(controller.ref.commands.getState(command, args)).toMatchObject({ enabled: true });
    expect(await controller.ref.commands.execute(command, { revisionId: revision!.id })).toEqual({ ok: true, status: 'executed' });
    expect(applied).toEqual(['New', `${intent} 13`]);
  } finally { binding.admission.dispose(); }
});

test('review commands take their admission place between keystrokes', async () => {
  const fixture = reviewFixture();
  await fixture.feed();
  const { controller, binding } = fixture;
  const { applied, release, type } = workerAdmission(fixture);
  const keys = [type('a')];
  const first = controller.commands.store.execute('reviewAccept', { revisionId: '7' });
  keys.push(type('b'));
  const second = controller.commands.store.execute('reviewReject', { revisionId: '9' });
  keys.push(type('c'));
  release();
  expect(await first).toEqual({ ok: true, status: 'executed' });
  expect(await second).toEqual({ ok: true, status: 'executed' });
  expect((await Promise.all(keys)).map(outcome => outcome.status)).toEqual(['applied', 'applied', 'applied']);
  expect(applied).toEqual(['a', 'acceptRevision 7', 'b', 'rejectRevision 9', 'c']);
  binding.admission.dispose();
});

test('a review decision the engine refuses leaves later typing and decisions to run from the unchanged document', async () => {
  const fixture = reviewFixture();
  await fixture.feed();
  const { controller, binding } = fixture;
  const { applied, release, type } = workerAdmission(fixture);
  const first = controller.commands.store.execute('reviewAccept', { revisionId: '7' });
  const second = controller.commands.store.execute('reviewAccept', { revisionId: '7' });
  const typed = type('x');
  const rejected = controller.commands.store.execute('reviewReject', { revisionId: '9' });
  release();
  expect(await first).toEqual({ ok: true, status: 'executed' });
  expect(await second).toMatchObject({ ok: false, failure: { code: 'revision-not-found' } });
  expect((await typed).status).toBe('applied');
  expect(await rejected).toEqual({ ok: true, status: 'executed' });
  expect(applied).toEqual(['acceptRevision 7', 'x', 'rejectRevision 9']);
  binding.admission.dispose();
});

test('an implicit review decision targets the change at the selection its admitted predecessor leaves', async () => {
  const fixture = reviewFixture();
  await fixture.feed();
  const { controller, binding } = fixture;
  const { applied, release, type, select } = workerAdmission(fixture);
  const moves = [select('p2')];
  const rejected = controller.commands.store.execute('reviewReject', null);
  moves.push(select('p9'));
  const accepted = controller.commands.store.execute('reviewAccept', null);
  const typed = type('x');
  release();
  expect(await rejected).toEqual({ ok: true, status: 'executed' });
  expect(await accepted).toMatchObject({ ok: false, failure: { code: 'revision-required' } });
  expect((await Promise.all([...moves, typed])).map(outcome => outcome.status)).toEqual(['applied', 'applied', 'applied']);
  expect(applied).toEqual(['select', 'rejectRevision 9', 'select', 'x']);
  binding.admission.dispose();
});

test.each([
  ['read-only document', '7', 'read-only', 'read-only'],
  ['stale expected version', '7', 'stale-version', 'command-failed'],
  ['host proposal revision', '11', 'tracked-revision-conflict', 'command-failed'],
  ['unknown revision', '12', 'unknown-revision', 'revision-not-found'],
  ['lone surrogate revision id', '\uD800', 'invalid-payload', 'revision-not-found'],
] as const)('explicit worker revision decisions preserve the failure code for %s', async (_title, revisionId, reason, code) => {
  const { controller, submit, feed, read } = reviewFixture();
  await feed();
  const unknown = code === 'revision-not-found';
  expect(controller.environment().revisionIds.has(revisionId)).toBe(!unknown);
  if (reason === 'read-only') controller.update({ read: read as never, focus() {}, zoom: 1, readOnly: true });
  submit.mockImplementation(() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'refused', reason }) } }) as never);
  for (const command of ['reviewAccept', 'reviewReject'] as const) {
    expect(await controller.ref.commands.execute(command, { revisionId })).toMatchObject({ ok: false, failure: { code } });
  }
  if (unknown || reason === 'read-only') expect(submit).not.toHaveBeenCalled();
});

test('a scoped review decision without a gesture refuses an unknown revision before checking gesture policy', async () => {
  const { controller, submit, feed } = reviewFixture();
  await feed();
  const scoped = controller.commands.scoped({ gesture: () => false, deny: () => null, subscribe: () => () => {} });
  expect(await scoped.execute('reviewReject', { revisionId: 'missing' }))
    .toMatchObject({ ok: false, failure: { code: 'revision-not-found' } });
  expect(submit).not.toHaveBeenCalled();
});

test('a scoped review decision checks the grant before revision membership', async () => {
  const { controller, submit } = reviewFixture();
  const scoped = controller.commands.scoped({ gesture: () => false, deny: () => 'permission-denied', subscribe: () => () => {} });
  expect(controller.environment().revisionIds.size).toBe(0);
  const results = await Promise.all(['missing', '7'].map(revisionId => scoped.execute('reviewReject', { revisionId })));
  for (const result of results) {
    expect(result).toMatchObject({ ok: false, failure: { code: 'permission-denied' } });
  }
  expect(submit).not.toHaveBeenCalled();
});

test('an unknown revision is refused without admission behind a pending edit the worker refuses', async () => {
  const fixture = reviewFixture();
  await fixture.feed();
  const { controller, binding } = fixture;
  const { release, type } = workerAdmission(fixture, { refuseFirstEdit: true });
  const submit = spyOn(binding.commands, 'submit');
  try {
    const edit = type('x');
    const decision = controller.ref.commands.execute('reviewAccept', { revisionId: 'missing' });
    release();
    expect(await edit).toMatchObject({ status: 'refused' });
    expect(await decision).toMatchObject({ ok: false, failure: { code: 'revision-not-found' } });
    expect(submit).not.toHaveBeenCalled();
  } finally { binding.admission.dispose(); }
});
