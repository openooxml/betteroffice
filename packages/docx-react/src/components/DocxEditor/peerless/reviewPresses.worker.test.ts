import { beforeAll, describe, expect, mock, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '@betteroffice/docx/docx/rezip/parts';
import { preloadOpcWasm } from '@betteroffice/docx/wasm/opc';
import { createYrsSession, type YrsSession } from '@betteroffice/docx/yrs';
import { residentWorkerFactory } from '@betteroffice/docx/yrs/__fixtures__/residentWorker';
import { preloadEditWasm } from '@betteroffice/docx/yrs/wasm/index';
import { createDocxCommandConnection, createDocxWorkerEditSession, discardCommandPresentation, DocxSourceWorkerClient, type DocxCommandFrame } from '@betteroffice/docx/worker';
import type { DocxCommandResult } from '../../../commands/types';
import { createPeerlessCommandBinding } from './commandBinding';
import { createEchoPainter, type PeerlessEchoIntent } from './echoPainter';
import { admitIntent, createInputAdmission } from './inputAdmission';
import { createPeerlessShellController } from './shellController';
import { createPeerlessViewStore } from './viewStore';
import { workerRevisionCallbacks } from './workerRevisions';
import { decideReviewChange } from '../../sidebar/trackedChanges';

const generated = resolve(import.meta.dir, '../../../../../docx/src/wasm/generated');
let startWorker: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(generated, 'edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(generated, 'opc/ooxml_opc_bg.wasm'))));
  startWorker = await residentWorkerFactory();
}, 30_000);

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const inserted = (content: string) => `<w:ins w:id="7" w:author="Ada">${content}</w:ins>`;
const line = (content: string) => `<w:p>${run('Before ')}${content}</w:p>`;
/** `body` behind one paragraph without suggestions. */
const reviewBytes = (body: string) => new Uint8Array(rezipPartsToArrayBuffer(new Map([
  ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
  ['_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
  ['word/document.xml', toBytes(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>${run('Elsewhere')}</w:p>${body}<w:p>${run('Last')}</w:p><w:sectPr/></w:body></w:document>`)],
])));

/** Returns false for edits that do not arrive with this command. */
type Meanwhile = (other: YrsSession, command: number) => void | false;
/** The state of a document that somebody else opened. */
async function stateOf(source: Uint8Array) {
  const worker = startWorker(9513);
  const client = new DocxSourceWorkerClient(worker);
  try {
    await client.openSource({ bytes: source });
    return worker.sessions[0]!.encodeState();
  } finally { client.destroy(); }
}
/** The editor's own way to a real worker, its list read as the editor reads it; `meanwhile` edits in the document of somebody else, whose edits arrive right before each decision. */
async function openPage(way: 'opened' | 'joined', body: string, meanwhile: Meanwhile) {
  const worker = startWorker(9511);
  const client = new DocxSourceWorkerClient(worker);
  const source = reviewBytes(body);
  await client.openSource({ bytes: source, collaboration: { clientId: 9511, ...(way === 'joined' && { initialUpdate: await stateOf(source) }) } });
  const engine = worker.sessions[0]!;
  const other = await createYrsSession({ clientId: 9512 });
  other.loadState(engine.encodeState());
  const at = { story: 'body', paraId: other.paragraphs('body')[0]!.paraId, offset: 0 };
  const connection = await createDocxCommandConnection(client, {
    session: 'review-press', incarnation: 1, epoch: 1, readOnly: false, selection: { anchor: at, focus: at },
    fonts: [new Uint8Array(readFileSync(resolve(import.meta.dir, '../../../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf')))],
    layoutInput: JSON.stringify({ bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
      measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' }, fontChains: { 'liberation sans|0|0': [0] } }, renderEnv: {} }),
    layoutWithRegions: true, layoutRevision: 1, extras: '{}',
  });
  const { initial } = connection;
  const sent: string[] = [];
  const receive = () => { engine.applyUpdate(other.encodeStateAsUpdate(engine.encodeStateVector())); };
  let behind = () => {};
  const { edit } = connection.client.call;
  connection.client.call.edit = async envelope => {
    if (!envelope.kind.endsWith('Revision')) return edit(envelope);
    sent.push(envelope.kind);
    if (meanwhile(other, sent.length) !== false) receive();
    const answer = edit(envelope);
    behind();
    behind = () => {};
    return answer;
  };
  let shown: DocxCommandFrame | undefined;
  const present = (frame: DocxCommandFrame) => { shown = frame; discardCommandPresentation(frame); return true; };
  const echo = { paint() {}, drop() {}, present };
  const session = createDocxWorkerEditSession<Uint8Array, PeerlessEchoIntent>({ source, connection, echo,
    maxRecoveryAttempts: 0, recovery: { reopen: async () => { throw new Error('Unexpected reopen'); } } });
  const identity = { session: initial.session, incarnation: initial.incarnation, epoch: initial.epoch };
  const viewStore = createPeerlessViewStore({ identity, ...session.state, workerSelection: session.state.selection, anchors: null, geometry: null });
  const unsubscribe = session.subscribe(state => viewStore.acceptWorkerState(identity, state));
  const echoPainter = createEchoPainter({ canvasForPage: () => null });
  const admission = createInputAdmission({ session, viewStore, echoPainter });
  let look = () => {};
  const read: typeof client.documentRead = (...request) => { look(); return client.documentRead(...request); };
  const options = { read, readAt: client.documentReadAt.bind(client), focus() {}, zoom: 1, author: 'Me' };
  const controller = createPeerlessShellController(options);
  controller.attach({ session, viewStore, admission, commands: createPeerlessCommandBinding(admission), echoPainter,
    presentation: { hooks: echo, present, invalidate() {}, dispose() {} } });
  const list = async () => {
    const review = await controller.query<'reviewSnapshot'>({ kind: 'reviewSnapshot' });
    controller.revisions(review, await controller.query<'sidebar'>({ kind: 'sidebar', commentIds: [], expectVersion: review.version }));
    return [...controller.trackedChanges()!.ids];
  };
  /** Somebody else's edits as a page gets them, a command of their own in the worker. */
  const merge = () => session.submit('applyRemoteUpdate', { update: other.encodeStateAsUpdate(engine.encodeStateVector()).slice().buffer }).ack;
  return { controller, sent, other, receive, merge, ids: await list(),
    left: async () => (await client.documentRead({ kind: 'readRevisions' })).value,
    reveal: (scrollToReviewTarget: NonNullable<Parameters<typeof controller.update>[0]['scrollToReviewTarget']>) => controller.update({ ...options, scrollToReviewTarget }),
    selected: () => viewStore.getSnapshot(),
    list,
    /** The person types a letter; answers what the worker did with it. */
    type: async (text: string) => {
      const typed = admitIntent(admission, { kind: 'insertText', payload: { text } });
      return typed.status === 'submitted' ? (await typed.ticket.ack).status : typed.status;
    },
    text: (paragraph: number) => engine.paragraphs('body')[paragraph]!.text,
    /** Runs once, right behind the next decision that leaves for the worker. */
    after: (run: () => void) => { behind = run; },
    /** Settles while the page's next read is on its way. */
    looking: () => new Promise<void>(resolve => { look = resolve; }),
    /** The person puts the caret into a paragraph. */
    caret: (paragraph: number, offset: number) => {
      const place = { story: 'body', paraId: other.paragraphs('body')[paragraph]!.paraId, offset };
      return controller.submit({ kind: 'select', payload: { selection: { anchor: place, focus: place } } });
    },
    /** Where the caret stands on the page, for a click there. */
    place: () => shown!.payload.caret.caretRect!,
    /** The person clicks there: the page shows the caret at once, the worker answers. */
    click: (place: NonNullable<DocxCommandFrame['payload']['caret']['caretRect']>) => {
      const { pageId, pageIndex, x, y, height } = place;
      const pressed = admitIntent(admission, { kind: 'selectPoint', payload: { page: { pageId, pageIndex }, x, y: y + height / 2, clickCount: 1,
        layoutRevision: shown!.payload.layoutRevision, frameEpoch: shown!.revision, modifiers: { shift: false, alt: false, ctrl: false, meta: false } } },
      { source: 'selection', fence: true });
      if (pressed.status !== 'submitted') throw new Error(pressed.status);
      const { ticket } = pressed;
      viewStore.setProvisionalCaret({ source: 'click', get throughSeq() { return ticket.seq; }, pageIndex, rect: { x, y, width: 0, height } });
      return ticket.ack;
    },
    async close() {
      controller.dispose(); unsubscribe(); admission.dispose(); echoPainter.dispose(); viewStore.dispose();
      await session.dispose(); client.destroy(); other.destroy();
    } };
}
const settled = async (done: () => boolean) => {
  for (let turn = 0; turn < 500 && !done(); turn += 1) await new Promise(resolve => setTimeout(resolve, 5));
  expect(done()).toBe(true);
};
const typesIn = (other: YrsSession, paragraph: number, offset = 0) => {
  other.insertText({ story: 'body', paraId: other.paragraphs('body')[paragraph]!.paraId, offset }, 'x');
};
const first = line(inserted(run('First')));

describe.each(['opened', 'joined'] as const)('whoever decides %s the document', (way) => {
  const openReview = (body: string, meanwhile: Meanwhile) => openPage(way, body, meanwhile);

  test.each([
    ['an insertion', first],
    ['a deletion', line('<w:del w:id="7" w:author="Ada"><w:r><w:delText>Gone</w:delText></w:r></w:del>')],
    ['90 letters', line(inserted(run('abcdefghij'.repeat(9))))],
    ['a content control', line(inserted(`<w:sdt><w:sdtPr/><w:sdtContent>${run('Held')}</w:sdtContent></w:sdt>`))],
    ['a changed look', line('<w:r><w:rPr><w:b/><w:rPrChange w:id="7" w:author="Ada"><w:rPr/></w:rPrChange></w:rPr><w:t>Bold</w:t></w:r>')],
    ['a paragraph end', `<w:p><w:pPr><w:rPr><w:ins w:id="7" w:author="Ada"/></w:rPr></w:pPr>${inserted(run('One'))}</w:p><w:p>${inserted(run('Two'))}</w:p>`],
    ['a table row', `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:trPr><w:ins w:id="7" w:author="Ada"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p>${run('Cell')}</w:p></w:tc></w:tr></w:tbl>`],
  ])('one press decides %s while somebody types elsewhere', async (_what, body) => {
    for (const id of ['reviewAccept', 'reviewReject'] as const) {
      const review = await openReview(body, other => typesIn(other, 0));
      try {
        expect(await review.controller.commands.store.execute(id, { revisionId: '7' })).toEqual({ ok: true, status: 'executed' });
        expect(review.sent).toHaveLength(1);
        expect(await review.left()).toEqual([]);
      } finally { await review.close(); }
    }
  }, 30_000);

  test('the listed changes are accepted one after the other, as "Accept all" does, while somebody types', async () => {
    const review = await openReview([1, 2, 3, 4].map(id => line(inserted(run(`Change ${id}`)).replace('w:id="7"', `w:id="${id}"`))).join(''), other => typesIn(other, 0));
    try {
      for (const revisionId of review.ids) {
        expect(await review.controller.commands.store.execute('reviewAccept', { revisionId })).toEqual({ ok: true, status: 'executed' });
      }
      expect(review.sent).toHaveLength(4);
      expect(await review.left()).toEqual([]);
    } finally { await review.close(); }
  }, 30_000);

  test.each<[string, Meanwhile, string]>([
    ['somebody types into', other => typesIn(other, 1, 9), 'target-changed'],
    ['somebody decides', other => { other.acceptChange({ revisionId: '7' }); }, 'revision-not-found'],
  ])('a change that %s right before the press is not decided and says why', async (_what, meanwhile, code) => {
    const review = await openReview(first, meanwhile);
    try {
      expect(await review.controller.commands.store.execute('reviewAccept', { revisionId: '7' })).toMatchObject({ ok: false, failure: { code } });
      expect(review.sent).toHaveLength(1);
      expect((await review.left()).length).toBe(code === 'target-changed' ? 2 : 0);
    } finally { await review.close(); }
  }, 20_000);

  test('the change at the caret is decided while somebody types elsewhere', async () => {
    const review = await openReview(first, other => typesIn(other, 0));
    try {
      const at = { story: 'body', paraId: review.other.paragraphs('body')[1]!.paraId, offset: 9 };
      expect(await review.controller.submit({ kind: 'select', payload: { selection: { anchor: at, focus: at } } })).toMatchObject({ ok: true });
      expect(await review.controller.commands.store.execute('reviewAccept', null)).toEqual({ ok: true, status: 'executed' });
      expect(await review.left()).toEqual([]);
    } finally { await review.close(); }
  }, 20_000);

  test('the next change is selected where it stands when somebody else types in front of it on the way', async () => {
    const review = await openReview(first, () => {});
    try {
      const tries: number[][] = [];
      review.reveal(async (_target, found) => {
        const { story, start, end } = found!;
        tries.push([start.offset, end.offset]);
        typesIn(review.other, 1);
        const merged = review.merge();
        const selected = await review.controller.submit({ kind: 'select', payload: { selection: { anchor: { story, ...start }, focus: { story, ...end } } } });
        expect(await merged).toMatchObject({ status: 'applied' });
        return selected.ok;
      });
      expect(await review.controller.commands.store.execute('reviewNext', null)).toEqual({ ok: true, status: 'executed' });
      expect(tries).toEqual([[7, 12]]);
      const { workerSelection, editState } = review.selected();
      expect([workerSelection!.anchor.offset, workerSelection!.focus.offset]).toEqual([8, 13]);
      expect(editState!.currentRevisionId).toBe('7');
    } finally { await review.close(); }
  }, 20_000);

  const altered: DocxCommandResult = { ok: false, failure: { code: 'target-changed', message: 'changed-revision' } };
  test.each([
    ['nobody else edits', undefined, undefined, { ok: true, status: 'executed' }],
    ['somebody typed elsewhere', 0, undefined, { ok: true, status: 'executed' }],
    ['somebody types elsewhere meanwhile', undefined, 0, { ok: true, status: 'executed' }],
    ['somebody typed into the change', 1, undefined, altered],
    ['somebody types into the change meanwhile', undefined, 1, altered],
  ] as const)('an app that names no version when %s', async (_when, before, meanwhile, answer) => {
    for (const id of ['reviewAccept', 'reviewReject'] as const) {
      const type = (other: YrsSession, paragraph?: 0 | 1) => { if (paragraph !== undefined) typesIn(other, paragraph, paragraph * 9); };
      const review = await openReview(first, other => type(other, meanwhile));
      try {
        type(review.other, before);
        await review.merge();
        expect(await review.controller.ref.commands.execute(id, { revisionId: '7' })).toEqual(answer);
      } finally { await review.close(); }
    }
  }, 20_000);

  const replacement = `<w:p>${run('Before ')}<w:del w:id="7" w:author="Ada"><w:r><w:delText>Gone</w:delText></w:r></w:del><w:ins w:id="8" w:author="Ada">${run('New')}</w:ins></w:p>`;
  /** A click on the card that shows both halves; `refused` holds what the page tells. */
  const pressCard = (review: Awaited<ReturnType<typeof openPage>>) => {
    const refused: unknown[] = [];
    const card = review.controller.trackedChanges()!.entries[0]!;
    expect(card.type).toBe('replacement');
    decideReviewChange(card, workerRevisionCallbacks(review.controller, result => { refused.push(result); }).onAcceptChangeById);
    return refused;
  };

  test('a card with old and new words stays whole when somebody types into the new ones just before the click', async () => {
    const review = await openReview(replacement, (other, command) => { if (command === 1) typesIn(other, 1, 12); });
    try {
      const refused = pressCard(review);
      await settled(() => refused.length === 2);
      expect(new Set((await review.left()).map(({ revisionId }) => revisionId))).toEqual(new Set(['7', '8']));
    } finally { await review.close(); }
  }, 20_000);

  test('both halves of a card are decided before what somebody else types behind the click', async () => {
    const review = await openReview(replacement, () => false);
    try {
      let merged: Promise<unknown> | undefined;
      review.after(() => { typesIn(review.other, 1, 12); merged = review.merge(); });
      const refused = pressCard(review);
      await settled(() => review.sent.length === 2 && merged !== undefined);
      await merged;
      await review.controller.submit({ kind: 'refreshPageNumbers', payload: {} });
      expect(refused).toEqual([]);
      expect((await review.left()).map(({ kind }) => kind)).not.toContain('deletion');
    } finally { await review.close(); }
  }, 20_000);

  test.each([['decided', false], ['refused', true]] as const)('what is typed right behind the click on a card that is %s stays while somebody else types too', async (_answer, altered) => {
    const review = await openReview(replacement, (other, command) => { if (altered && command === 1) typesIn(other, 1, 12); });
    try {
      await review.caret(2, 4);
      const refused = pressCard(review);
      const typed: Promise<string>[] = [];
      for (const letter of 'abc') {
        typed.push(review.type(letter));
        typesIn(review.other, 0);
        void review.merge();
        await new Promise(resolve => setTimeout(resolve, 5));
      }
      expect(await Promise.all(typed)).toEqual(['applied', 'applied', 'applied']);
      await review.merge();
      expect(review.text(2)).toBe('Lastabc');
      expect(review.text(0)).toBe('xxxElsewhere');
      expect([...new Set((await review.left()).map(({ revisionId }) => revisionId))]).toEqual(altered ? ['7', '8'] : []);
      expect(refused).toHaveLength(altered ? 2 : 0);
    } finally { await review.close(); }
  }, 20_000);

  const by = (id: number, author: string) => `w:id="${id}" w:author="${author}" w:date="2026-01-0${id}T00:00:00Z"`;
  const added = (id: number, text: string, author = 'Ada') => `<w:ins ${by(id, author)}>${run(text)}</w:ins>`;
  const struck = (id: number, text: string, author = 'Ada') => `<w:del ${by(id, author)}><w:r><w:delText>${text}</w:delText></w:r></w:del>`;
  const beside = [
    ['two insertions by two people', line(added(1, 'one') + added(2, 'two', 'Bob') + run(' end')), ['1', '2']],
    ['a word replaced by somebody else', line(struck(1, 'old') + added(2, 'new', 'Bob') + run(' end')), ['1', '2']],
    ['three in a row', line(added(1, 'one') + struck(2, 'two', 'Bob') + added(3, 'three')), ['1', '2', '3']],
    ['at the start of a line', `<w:p>${added(1, 'one')}${added(2, 'two', 'Bob')}${run(' end')}</w:p>`, ['1', '2']],
    ['across two lines', line(added(1, 'one')) + `<w:p>${added(2, 'two', 'Bob')}${run(' end')}</w:p>`, ['1', '2']],
    ['three rows of one table', `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${[1, 2, 3].map(id => `<w:tr><w:trPr><w:ins ${by(id, id === 2 ? 'Bob' : 'Ada')}/></w:trPr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p>${run('Cell')}</w:p></w:tc></w:tr>`).join('')}<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p>${run('Kept')}</w:p></w:tc></w:tr></w:tbl>`, ['1', '2', '3']],
    ['the ends of empty lines', [1, 2, 3].map(id => `<w:p><w:pPr><w:rPr><w:ins ${by(id, 'Ada')}/></w:rPr></w:pPr></w:p>`).join(''), ['1', '2', '3']],
    ['new text that somebody else gave another look', line(`<w:ins ${by(1, 'Ada')}><w:r><w:rPr><w:b/><w:rPrChange ${by(2, 'Bob')}><w:rPr/></w:rPrChange></w:rPr><w:t>Same</w:t></w:r></w:ins>`), ['2', '1']],
    ['one alone', line(added(1, 'one') + run(' end')), ['1']],
  ] as const;
  test.each(beside.flatMap(([shape, body, ids]) => [[shape, 'alone', body, ids], [shape, 'while somebody types elsewhere', body, ids]] as const))(
    'the toolbar stops at every change and decides the one it stopped at (%s, %s)', async (_shape, together, body, ids) => {
    const typing = together !== 'alone';
    for (const [step, order] of [['reviewNext', ids], ['reviewPrevious', [...ids].reverse()]] as const) {
      for (const [at, id] of order.entries()) {
        const review = await openReview(body, other => { if (typing) typesIn(other, 0); });
        const { store } = review.controller.commands;
        try {
          review.reveal(async (_target, found) => {
            const { story, start, end } = found!;
            return (await review.controller.submit({ kind: 'select', payload: { selection: { anchor: { story, ...end }, focus: { story, ...start } } } })).ok;
          });
          for (let press = 0; press <= at; press += 1) {
            if (typing) { typesIn(review.other, 0); await review.merge(); }
            expect(await store.execute(step, null)).toEqual({ ok: true, status: 'executed' });
          }
          expect(review.controller.markedRevision()).toBe(id);
          expect(review.controller.environment().currentRevisionId).toBe(id);
          expect(await store.execute('reviewAccept', null)).toEqual({ ok: true, status: 'executed' });
          const left = new Set((await review.left()).map(({ revisionId }) => revisionId));
          expect(left).toEqual(new Set(ids.filter(other => other !== id)));
          // A second press decides no neighbour, and the way goes on from there.
          expect(await store.execute('reviewAccept', null)).toMatchObject({ ok: false, failure: { code: 'revision-required' } });
          expect(new Set((await review.left()).map(({ revisionId }) => revisionId))).toEqual(left);
          if (left.size) {
            expect(await store.execute(step, null)).toEqual({ ok: true, status: 'executed' });
            expect(review.controller.markedRevision()).toBe(order[(at + 1) % order.length]);
          }
        } finally { await review.close(); }
      }
    }
  }, 60_000);

  test.each([['the toolbar stopped at', true], ['the caret stands in, where the click lands again', false]] as const)(
    'once the change %s is accepted, the answer to a click into what is left gives Accept and Reject back', async (_which, walked) => {
    const review = await openReview(line(`<w:ins ${by(1, 'Ada')}><w:r><w:rPr><w:b/><w:rPrChange ${by(2, 'Bob')}><w:rPr/></w:rPrChange></w:rPr><w:t>inserted</w:t></w:r></w:ins>`) +
      line(added(3, 'other')), () => {});
    const { store } = review.controller.commands;
    const offered = () => (['reviewAccept', 'reviewReject'] as const).map(id => store.getState(id).enabled);
    try {
      await review.caret(1, 11);
      const place = review.place();
      walks(review);
      for (let step = 0; walked && step < 3 && review.controller.markedRevision() !== '2'; step += 1) {
        expect(await store.execute('reviewNext', null)).toEqual({ ok: true, status: 'executed' });
      }
      const accepted = review.controller.environment().currentRevisionId!;
      expect(walked ? ['2'] : ['1', '2']).toContain(accepted);
      expect(await store.execute('reviewAccept', null)).toEqual({ ok: true, status: 'executed' });
      const left = accepted === '1' ? '2' : '1';
      expect(offered()).toEqual([false, false]);
      const before = review.selected().workerSelection!;
      expect(before.anchor.offset === 11 && before.focus.offset === 11).toBe(!walked);
      expect((await review.click(place)).status).toBe('noop');
      expect(review.selected().workerSelection!.focus.offset).toBe(11);
      expect(review.controller.environment().currentRevisionId).toBe(left);
      expect(offered()).toEqual([true, true]);
      expect(await store.execute('reviewAccept', null)).toEqual({ ok: true, status: 'executed' });
      expect(await names(review)).toEqual(['3']);
    } finally { await review.close(); }
  }, 20_000);

  /** The toolbar's way to a change as the page takes it. */
  const walks = (review: Awaited<ReturnType<typeof openPage>>) => review.reveal(async (_target, found) => {
    const { story, start, end } = found!;
    return (await review.controller.submit({ kind: 'select', payload: { selection: { anchor: { story, ...end }, focus: { story, ...start } } } })).ok;
  });
  const names = async (review: Awaited<ReturnType<typeof openPage>>) => [...new Set((await review.left()).map(({ revisionId }) => revisionId))];
  const two = line(added(1, 'one') + added(2, 'two', 'Bob') + run(' end'));

  test('accept pressed right behind next takes the change that next leads to, or nothing when it does not get there', async () => {
    for (const arrives of [true, false]) {
      const review = await openReview(two, () => {});
      const { store } = review.controller.commands;
      try {
        walks(review);
        expect(await store.execute('reviewNext', null)).toEqual({ ok: true, status: 'executed' });
        expect(review.controller.markedRevision()).toBe('1');
        if (!arrives) review.reveal(async () => false);
        const [next, accepted] = await Promise.all([store.execute('reviewNext', null), store.execute('reviewAccept', null)]);
        expect([next.ok, accepted.ok]).toEqual([arrives, arrives]);
        expect(await names(review)).toEqual(arrives ? ['1'] : ['1', '2']);
      } finally { await review.close(); }
    }
  }, 30_000);

  test('after a decision the caret goes to the next change, which stays whole when the person types, and stays where they went meanwhile', async () => {
    for (const types of [false, true]) {
      const review = await openReview(line(added(1, 'one') + run(' and ') + added(2, 'two', 'Bob') + run(' end')), () => {});
      const { commands } = review.controller;
      try {
        walks(review);
        await commands.store.execute('reviewNext', null);
        expect(await commands.store.execute('reviewAccept', null)).toEqual({ ok: true, status: 'executed' });
        if (types) {
          expect(await review.type('x')).toBe('applied');
          const { focus } = review.selected().workerSelection!;
          commands.goOnReview();
          await new Promise(resolve => setTimeout(resolve, 200));
          expect(review.controller.markedRevision()).toBeUndefined();
          expect(review.selected().workerSelection!.focus).toEqual(focus);
          continue;
        }
        commands.goOnReview();
        await settled(() => review.controller.markedRevision() === '2');
        const { anchor, focus } = review.selected().workerSelection!;
        expect(anchor).toEqual(focus);
        expect(review.controller.environment().currentRevisionId).toBe('2');
        expect(await review.type('x')).toBe('applied');
        expect(await names(review)).toEqual(['2']);
        expect((await review.left()).map(({ preview }) => preview).join('')).toContain('two');
      } finally { await review.close(); }
    }
  }, 30_000);

  test('previous pressed while the editor goes on by itself leads to the change before', async () => {
    for (const wait of [0, 2, 5, 15, 60]) {
      const review = await openReview(line(added(1, 'one') + run(' and ') + added(2, 'two', 'Bob') + run(' and ') + added(3, 'three')), () => {});
      const { commands } = review.controller;
      const pause = (ms: number) => new Promise(resolve => setTimeout(resolve, ms));
      try {
        walks(review);
        for (const at of ['1', '2']) {
          await commands.store.execute('reviewNext', null);
          expect(review.controller.markedRevision()).toBe(at);
        }
        expect(await commands.store.execute('reviewAccept', null)).toEqual({ ok: true, status: 'executed' });
        commands.goOnReview();
        if (wait) await pause(wait);
        expect(await commands.store.execute('reviewPrevious', null)).toEqual({ ok: true, status: 'executed' });
        await pause(100);
        expect([wait, review.controller.markedRevision()]).toEqual([wait, '1']);
      } finally { await review.close(); }
    }
  }, 30_000);

  test('a click into the text ends the way that waits for the editor to go on by itself', async () => {
    const review = await openReview(line(added(1, 'one') + run(' and ') + added(2, 'two', 'Bob') + run(' and ') + added(3, 'three')), () => {});
    const { commands } = review.controller;
    const select = async (range: { story: string; start: object; end: object }) =>
      (await review.controller.submit({ kind: 'select', payload: { selection: { anchor: { story: range.story, ...range.end }, focus: { story: range.story, ...range.start } } } } as Parameters<typeof review.controller.submit>[0])).ok;
    try {
      const { focus: before } = review.selected().workerSelection!;
      walks(review);
      for (let turn = 0; turn < 2; turn += 1) await commands.store.execute('reviewNext', null);
      expect(await commands.store.execute('reviewAccept', null)).toEqual({ ok: true, status: 'executed' });
      let selected = false;
      let goOn = () => {};
      const gate = new Promise<void>(resolve => { goOn = resolve; });
      review.reveal(async (_target, found) => {
        const reached = await select(found!);
        selected = true;
        await gate;
        return reached;
      });
      commands.goOnReview();
      await settled(() => selected);
      const previous = commands.store.execute('reviewPrevious', null);
      await new Promise(resolve => setTimeout(resolve, 50));
      const { story, ...place } = before;
      expect(await select({ story, start: place, end: place })).toBe(true);
      goOn();
      expect(await previous).toEqual({ ok: true, status: 'noop' });
      expect(review.selected().workerSelection!.focus).toEqual(before);
    } finally { await review.close(); }
  }, 30_000);

  test('after a decision the way passes over a change that somebody else decided meanwhile, and ends when none is left', async () => {
    const review = await openReview(line(added(1, 'one') + added(2, 'two', 'Bob') + added(3, 'three', 'Cid')), () => {});
    const { commands } = review.controller;
    try {
      walks(review);
      await commands.store.execute('reviewNext', null);
      expect(await commands.store.execute('reviewAccept', null)).toEqual({ ok: true, status: 'executed' });
      review.other.acceptChange({ revisionId: '2' });
      await review.merge();
      await review.list();
      commands.goOnReview();
      await settled(() => review.controller.markedRevision() === '3');
      expect(await commands.store.execute('reviewReject', null)).toEqual({ ok: true, status: 'executed' });
      expect(await names(review)).toEqual([]);
      await review.list();
      commands.goOnReview();
      await new Promise(resolve => setTimeout(resolve, 200));
      expect(review.controller.markedRevision()).toBeNull();
    } finally { await review.close(); }
  }, 30_000);

  test('a change that somebody altered is not decided in the toolbar because a program has read it since', async () => {
    const review = await openReview(two, () => false);
    try {
      walks(review);
      await review.controller.commands.store.execute('reviewNext', null);
      typesIn(review.other, 1, 8);
      await review.merge();
      await review.controller.ref.readRevisions();
      expect(await review.controller.commands.store.execute('reviewAccept', null)).toEqual(altered);
      expect(await names(review)).toEqual(['1', '2']);
    } finally { await review.close(); }
  }, 20_000);

  test('next finds a change that somebody suggests after the only one was decided', async () => {
    const review = await openReview(line(added(1, 'one') + run(' end')), () => {});
    const { store } = review.controller.commands;
    try {
      walks(review);
      for (const id of ['reviewNext', 'reviewAccept'] as const) expect(await store.execute(id, null)).toEqual({ ok: true, status: 'executed' });
      const { paraId } = review.other.paragraphs('body')[0]!;
      review.other.insertText({ story: 'body', paraId, offset: 3 }, 'new', { name: 'Bob', date: '2026-01-03T00:00:00Z' });
      await review.merge();
      const [suggested] = await review.list();
      expect(await store.execute('reviewNext', null)).toEqual({ ok: true, status: 'executed' });
      expect(review.controller.markedRevision()).toBe(suggested!);
    } finally { await review.close(); }
  }, 20_000);

  test('a change that somebody else decided is not meant any more, nor the one beside it, also when they take that back', async () => {
    const review = await openReview(two, () => {});
    const { store } = review.controller.commands;
    try {
      walks(review);
      await store.execute('reviewNext', null);
      review.other.acceptChange({ revisionId: '1' });
      await review.merge();
      expect(await store.execute('reviewAccept', null)).toMatchObject({ ok: false });
      await review.list();
      expect([review.controller.markedRevision(), review.controller.environment().currentRevisionId]).toEqual([null, null]);
      expect(await store.execute('reviewAccept', null)).toMatchObject({ ok: false, failure: { code: 'revision-required' } });
      expect(await names(review)).toEqual(['2']);
      expect(await store.execute('reviewNext', null)).toEqual({ ok: true, status: 'executed' });
      expect(review.controller.markedRevision()).toBe('2');
    } finally { await review.close(); }
  }, 20_000);

  test("a new look is not meant any more once somebody rejects the text it stands on by that text's card", async () => {
    const review = await openReview(line(`<w:ins ${by(1, 'Ada')}><w:r><w:rPr><w:b/><w:rPrChange ${by(2, 'Bob')}><w:rPr/></w:rPrChange></w:rPr><w:t>Same</w:t></w:r></w:ins>`) + `<w:p>${added(3, 'three')}</w:p>`, () => {});
    const { store } = review.controller.commands;
    try {
      walks(review);
      await store.execute('reviewNext', null);
      expect(review.controller.markedRevision()).toBe('2');
      expect(await store.execute('reviewReject', { revisionId: '1' })).toEqual({ ok: true, status: 'executed' });
      await review.list();
      expect(review.controller.markedRevision()).toBeNull();
      expect(await names(review)).toEqual(['3']);
    } finally { await review.close(); }
  }, 20_000);

  test("a decision on a card while the toolbar is on its way to that change stands", async () => {
    const review = await openReview(two, () => {});
    const { store } = review.controller.commands;
    try {
      let press: Promise<unknown> | undefined;
      review.reveal(async (_target, found) => {
        const { story, start, end } = found!;
        const { ok } = await review.controller.submit({ kind: 'select', payload: { selection: { anchor: { story, ...end }, focus: { story, ...start } } } });
        press = store.execute('reviewAccept', { revisionId: '1' });
        await press;
        return ok;
      });
      await store.execute('reviewNext', null);
      expect(await press).toEqual({ ok: true, status: 'executed' });
      expect(review.controller.markedRevision()).toBeNull();
      review.reveal(async () => { throw new Error('gone'); });
      await store.execute('reviewNext', null).catch(() => {});
      expect(review.controller.markedRevision()).not.toBe('2');
      expect(await names(review)).toEqual(['2']);
    } finally { await review.close(); }
  }, 20_000);

  test('a change that a program or a dot leads to is meant until the person moves, however little', async () => {
    for (const moves of [false, true]) {
      const review = await openReview(two, () => {});
      try {
        review.reveal(async (_target, found) => {
          const { story, start, end } = found!;
          const { ok } = await review.controller.submit({ kind: 'select', payload: { selection: { anchor: { story, ...end }, focus: { story, ...start } } } });
          if (moves) await review.caret(1, 8);
          return ok;
        });
        await review.controller.ref.scrollToChange('2');
        await new Promise(resolve => setTimeout(resolve, 0));
        expect(review.controller.markedRevision()).toBe(moves ? undefined : '2');
        expect(await review.controller.commands.store.execute('reviewAccept', null)).toEqual({ ok: true, status: 'executed' });
        expect(await names(review)).toEqual([moves ? '2' : '1']);
      } finally { await review.close(); }
    }
  }, 20_000);

  test('next does not pass over a change that somebody suggests right behind the one that was decided', async () => {
    const review = await openReview(line(added(1, 'one') + run(' and more ') + added(2, 'two', 'Bob')), () => {});
    const { store } = review.controller.commands;
    try {
      walks(review);
      for (const id of ['reviewNext', 'reviewAccept'] as const) expect(await store.execute(id, null)).toEqual({ ok: true, status: 'executed' });
      const { paraId } = review.other.paragraphs('body')[1]!;
      review.other.insertText({ story: 'body', paraId, offset: 15 }, 'new', { name: 'Cid', date: '2026-01-03T00:00:00Z' });
      await review.merge();
      const suggested = (await review.list()).find(id => id !== '2')!;
      expect(await store.execute('reviewNext', null)).toEqual({ ok: true, status: 'executed' });
      expect(review.controller.markedRevision()).toBe(suggested);
      expect(await store.execute('reviewNext', null)).toEqual({ ok: true, status: 'executed' });
      expect(review.controller.markedRevision()).toBe('2');
    } finally { await review.close(); }
  }, 20_000);

  test("a card's own button leaves the toolbar at the change the caret stands in", async () => {
    const review = await openReview(line(added(1, 'one') + run(' and ') + added(2, 'two', 'Bob')), () => {});
    const { store } = review.controller.commands;
    try {
      walks(review);
      await store.execute('reviewNext', null);
      await review.caret(1, 16);
      expect(await store.execute('reviewAccept', { revisionId: '1' })).toEqual({ ok: true, status: 'executed' });
      expect(review.controller.environment().currentRevisionId).toBe('2');
      expect(await store.execute('reviewAccept', null)).toEqual({ ok: true, status: 'executed' });
      expect(await names(review)).toEqual([]);
    } finally { await review.close(); }
  }, 20_000);

  test.each(beside)('a card and a program decide the change they name (%s)', async (_shape, body, ids) => {
    for (const id of ids) for (const way of ['card', 'program'] as const) {
      const review = await openReview(body, () => {});
      const { store } = review.controller.commands;
      try {
        if (way === 'program') expect(await store.execute('reviewAccept', { revisionId: id })).toEqual({ ok: true, status: 'executed' });
        else {
          const refused: unknown[] = [];
          await workerRevisionCallbacks(review.controller, result => { refused.push(result); }).onAcceptChangeById!(Number(id));
          expect(refused).toEqual([]);
        }
        expect(new Set((await review.left()).map(({ revisionId }) => revisionId))).toEqual(new Set(ids.filter(other => other !== id)));
      } finally { await review.close(); }
    }
  }, 60_000);

  test('the next change is the one behind the caret where somebody else moved it', async () => {
    const review = await openReview(first + `<w:p><w:ins w:id="9" w:author="Ada">${run('Later')}</w:ins></w:p>`, () => {});
    try {
      await review.caret(1, 8);
      const reached: string[] = [];
      review.reveal(async target => { reached.push(String((target as { revisionId: string }).revisionId)); return true; });
      for (let letter = 0; letter < 3; letter += 1) typesIn(review.other, 1);
      review.receive();
      expect(await review.controller.commands.store.execute('reviewNext', null)).toEqual({ ok: true, status: 'executed' });
      expect(reached).toEqual(['9']);
    } finally { await review.close(); }
  }, 20_000);

  test.each([['once', 1, 2, 1], ['all the time', Infinity, 0, 3]] as const)('the way to the next change leaves out what somebody else types right behind it %s', async (_how, letters, selected, atLeast) => {
    const review = await openReview(line(inserted(run('BC')) + run('d')), () => {});
    try {
      let tries = 0;
      review.reveal(async (_target, found) => {
        const { story, start, end } = found!;
        const behind = review.other.paragraphs('body')[1]!.text.indexOf('BC') + 2;
        if (++tries <= letters) typesIn(review.other, 1, behind);
        const merged = review.merge();
        const { ok } = await review.controller.submit({ kind: 'select', payload: { selection: { anchor: { story, ...end }, focus: { story, ...start } } } });
        await merged;
        const { anchor, focus } = review.selected().workerSelection!;
        return ok && anchor.offset - focus.offset === end.offset - start.offset;
      });
      expect(await review.controller.commands.store.execute('reviewNext', null)).toEqual({ ok: true, status: 'executed' });
      const { anchor, focus } = review.selected().workerSelection!;
      expect(anchor.offset - focus.offset).toBe(selected);
      expect(focus.offset).toBe(7);
      expect(tries).toBeGreaterThan(atLeast);
      expect(review.selected().editState!.currentRevisionId).toBe('7');
    } finally { await review.close(); }
  }, 20_000);

  test('a suggestion of one\'s own that no list shows yet is decided at the caret although somebody types elsewhere', async () => {
    const review = await openReview(first, () => {});
    try {
      typesIn(review.other, 0);
      await review.merge();
      await review.caret(2, 4);
      expect(await review.controller.submit({ kind: 'insertText', payload: { text: '!', suggesting: { name: 'Me', date: '2026-01-02T00:00:00Z' } } })).toMatchObject({ ok: true });
      const own = review.selected().editState!.currentRevisionId;
      expect(own).toBeDefined();
      expect(own).not.toBe('7');
      expect(await review.controller.commands.store.execute('reviewAccept', null)).toEqual({ ok: true, status: 'executed' });
      expect((await review.left()).map(({ revisionId }) => revisionId)).toEqual(['7']);
    } finally { await review.close(); }
  }, 20_000);

  test('a decision at the caret waits for the one before it to say which change stands there', async () => {
    const review = await openReview(line(inserted(run('BC')) + `<w:ins w:id="8" w:author="Bob">${run('DE')}</w:ins>`), () => {});
    try {
      await review.caret(1, 9);
      const { store } = review.controller.commands;
      const [accepted, rejected] = await Promise.all([store.execute('reviewAccept', { revisionId: '7' }), store.execute('reviewReject', null)]);
      expect([accepted, rejected]).toEqual([{ ok: true, status: 'executed' }, { ok: true, status: 'executed' }]);
      expect(await review.left()).toEqual([]);
    } finally { await review.close(); }
  }, 20_000);

  test('a person who puts the caret elsewhere right behind the click on next change stays there', async () => {
    const review = await openReview(first, () => {});
    try {
      const reached: unknown[] = [];
      review.reveal(async target => { reached.push(target); return true; });
      const walked = review.controller.commands.store.execute('reviewNext', null);
      const placed = review.looking().then(() => review.caret(2, 1));
      expect(await walked).toEqual({ ok: true, status: 'noop' });
      await placed;
      expect(reached).toEqual([]);
      expect(review.selected().workerSelection!.focus).toMatchObject({ paraId: review.other.paragraphs('body')[2]!.paraId, offset: 1 });
    } finally { await review.close(); }
  }, 20_000);

  test('a person who moves in the same paragraph on the way to the next change is not taken back', async () => {
    const review = await openReview(first, () => {});
    try {
      await review.caret(1, 2);
      let tries = 0;
      review.reveal(async (_target, found) => {
        tries += 1;
        const { story, start, end } = found!;
        await review.controller.submit({ kind: 'select', payload: { selection: { anchor: { story, ...start }, focus: { story, ...end } } } });
        typesIn(review.other, 0);
        await review.merge();
        await review.caret(1, 4);
        return false;
      });
      expect(await review.controller.commands.store.execute('reviewNext', null)).toEqual({ ok: true, status: 'noop' });
      expect(tries).toBe(1);
      expect(review.selected().workerSelection!.focus.offset).toBe(4);
    } finally { await review.close(); }
  }, 20_000);

  test('a program decides on what it read itself, after the page listed the changes', async () => {
    const review = await openReview(first, () => {});
    try {
      typesIn(review.other, 1, 9);
      review.receive();
      const { revisions } = await review.controller.ref.readRevisions();
      expect(revisions.length).toBeGreaterThan(0);
      expect(await review.controller.commands.store.execute('reviewAccept', { revisionId: '7' })).toEqual({ ok: true, status: 'executed' });
    } finally { await review.close(); }
  }, 20_000);
});

test('a second press on a card is part of the first, and one after an undo is a press of its own', async () => {
  const list = () => ({ ids: new Set(['7']) }) as never;
  let listed = list();
  let pending = true;
  const told: unknown[] = [];
  const execute = mock(async (): Promise<DocxCommandResult> => {
    if (!pending) return { ok: false, failure: { code: 'revision-not-found', message: 'unknown-revision' } };
    pending = false;
    return { ok: true, status: 'executed' };
  });
  const { onAcceptChangeById, onRejectChangeById } = workerRevisionCallbacks({ trackedChanges: () => listed, pressTrackedChanges: () => send => send(),
    commands: { store: { execute } } }, result => { told.push(result); });
  const settle = () => new Promise(resolve => setTimeout(resolve, 0));
  onAcceptChangeById!(7);
  onAcceptChangeById!(7);
  await settle();
  expect(execute).toHaveBeenCalledTimes(1);
  onAcceptChangeById!(7);
  await settle();
  expect(told).toEqual([]);
  onRejectChangeById!(7);
  await settle();
  expect(told).toHaveLength(1);
  pending = true;
  listed = list();
  onAcceptChangeById!(7);
  await settle();
  expect(pending).toBe(false);
  expect(told).toHaveLength(1);
  listed = list();
  onAcceptChangeById!(7);
  await settle();
  expect(told).toHaveLength(2);
});

test('a card whose press failed can be pressed again', async () => {
  const execute = mock(async (): Promise<DocxCommandResult> => { throw new Error('a listener of the application'); });
  const { onAcceptChangeById } = workerRevisionCallbacks({ trackedChanges: () => ({ ids: new Set(['7']) }) as never, pressTrackedChanges: () => send => send(),
    commands: { store: { execute } } }, () => {});
  for (const presses of [1, 2]) {
    await expect(Promise.resolve(onAcceptChangeById!(7))).rejects.toThrow('a listener of the application');
    expect(execute).toHaveBeenCalledTimes(presses);
  }
});
