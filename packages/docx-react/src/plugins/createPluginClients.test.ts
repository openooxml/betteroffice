import { afterEach, beforeAll, describe, expect, mock, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '@betteroffice/docx/docx/rezip/parts';
import type { DisplayListQueries } from '@betteroffice/docx/layout/render';
import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import {
  createYrsPositionProjection,
  createYrsSession,
  computeProposalGeometryMirror,
  proposalSetIdentity,
  type DocxEditRequest,
  type ResidentProposalReply,
  type YrsSession,
} from '@betteroffice/docx/yrs';
import type { PluginInvocation } from '@betteroffice/shared/plugin-host/runtime';
import {
  createDocxCommandController,
  DocxCommandAdmissionError,
  UNAVAILABLE_DOCX_COMMANDS,
} from '../commands/createDocxCommandStore';
import { testBinding } from '../commands/testing';
import * as editorBatches from '../components/DocxEditor/editorBatches';
import { DocxWorkerError } from '../components/DocxEditor/internals/docxWorkerError';
import type { EditorMode } from '../components/DocxEditor/internals/editing-modes';
import { stampRevisionPreviewKey, stampSourceVersion } from '../components/DocxEditor/internals/layoutProvenance';
import * as workerOpenReplica from '../components/DocxEditor/internals/workerOpenReplica';
import * as workerProposals from '../components/DocxEditor/internals/workerProposalAuthority';
import type { PagedEditorRef } from '../components/DocxEditor/PagedEditor';
import { createDocxPluginHost } from './createDocxPluginHost';
import { createPluginClients, resolveParagraph } from './createPluginClients';
import { defineDocxPlugin } from './defineDocxPlugin';
import { currentPreviewKey } from './proposalPreview';
import type { DocxPluginContext, DocxPluginGrant, DocxPluginSnapshot } from './types';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = `xmlns:w="${W}" xmlns:r="${R}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"`;
const WORD = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (id: string, text: string) => `<w:p w14:paraId="${id}">${run(text)}</w:p>`;

function fixture(extraBody = '', numberedHeading = false): Uint8Array {
  const parts = new Map<string, Uint8Array>();
  parts.set(
    '[Content_Types].xml',
    toBytes(
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${WORD}.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="${WORD}.header+xml"/>${numberedHeading ? `<Override PartName="/word/styles.xml" ContentType="${WORD}.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="${WORD}.numbering+xml"/>` : ''}</Types>`
    )
  );
  parts.set(
    '_rels/.rels',
    toBytes(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
    )
  );
  parts.set(
    'word/_rels/document.xml.rels',
    toBytes(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdHeader" Type="${R}/header" Target="header1.xml"/>${numberedHeading ? `<Relationship Id="styles" Type="${R}/styles" Target="styles.xml"/><Relationship Id="numbering" Type="${R}/numbering" Target="numbering.xml"/>` : ''}</Relationships>`
    )
  );
  parts.set(
    'word/document.xml',
    toBytes(
      `<w:document ${NS}><w:body>${numberedHeading ? `<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${run('Alpha')}</w:p>` : paragraph('00000001', 'Alpha')}${paragraph(
        '00000002',
        'Tail'
      )}<w:sdt><w:sdtPr><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent>${paragraph(
        '0000A001',
        'Locked'
      )}</w:sdtContent></w:sdt>${extraBody}<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr></w:body></w:document>`
    )
  );
  if (numberedHeading) {
    parts.set('word/styles.xml', toBytes(`<w:styles ${NS}><w:style w:type="paragraph" w:styleId="Heading1"><w:pPr><w:outlineLvl w:val="0"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style></w:styles>`));
    parts.set('word/numbering.xml', toBytes(`<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading1"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`));
  }
  parts.set('word/header1.xml', toBytes(`<w:hdr ${NS}>${paragraph('0000E001', 'Header')}</w:hdr>`));
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

beforeAll(() =>
  preloadEditWasm(
    new Uint8Array(
      readFileSync(
        resolve(import.meta.dir, '../../../docx/src/wasm/generated/edit/docx_edit_bg.wasm')
      )
    )
  ),
  30_000
);
const sessions: YrsSession[] = [];
const restoreClocks: Array<() => void> = [];
const restoreWorkers: Array<() => void> = [];
afterEach(() => {
  for (const restore of restoreWorkers.splice(0)) restore();
  for (const restore of restoreClocks.splice(0)) restore();
  for (const session of sessions.splice(0)) session.destroy();
});

function navigationClock() {
  let now = 0;
  let nextTimer = 0;
  const timers = new Map<number, { at: number; callback: () => void }>();
  const timeout = spyOn(globalThis, 'setTimeout').mockImplementation(
    ((callback: () => void, delay = 0) => {
      const id = ++nextTimer;
      timers.set(id, { at: now + delay, callback });
      return id;
    }) as unknown as typeof setTimeout
  );
  const clear = spyOn(globalThis, 'clearTimeout').mockImplementation((id) => {
    timers.delete(id as unknown as number);
  });
  restoreClocks.push(() => {
    timeout.mockRestore();
    clear.mockRestore();
  });
  return {
    timers,
    advance(ms: number) {
      now += ms;
      for (const [id, timer] of timers) {
        if (timer.at > now) continue;
        timers.delete(id);
        timer.callback();
      }
    },
  };
}

async function setup(
  options: { grant?: DocxPluginGrant; flush?: () => void | Promise<void>; extraBody?: string; numberedHeading?: boolean } = {}
) {
  const session = await createYrsSession();
  sessions.push(session);
  session.openDocx(fixture(options.extraBody, options.numberedHeading), true);
  const events: string[] = [];
  const editor = {
    getYrsSession: () => session,
    flushPendingInput: async () => {
      events.push('flush');
      await options.flush?.();
    },
    syncYrsInputState: (docChanged: boolean, stories?: readonly string[], options?: { keepInPlace?: boolean }) => {
      events.push(`sync:${docChanged}:${stories?.join(',') ?? '*'}${options?.keepInPlace ? ':in-place' : ''}`);
      return true;
    },
    revealDisplayPosition: (position: number, _signal?: AbortSignal, alignment?: object) => {
      events.push(`scroll:${position}${alignment ? `:${JSON.stringify(alignment)}` : ''}`);
      return state.anchorReady ? state.reveal : 'unsupported';
    },
    focus: () => events.push('focus'),
    setSelection: (anchor: number) => events.push(`select:${anchor}`),
  } as unknown as PagedEditorRef;
  const pagedEditorRef = { current: editor as PagedEditorRef | null };
  const state = {
    mode: 'editing' as EditorMode,
    grant: options.grant ?? ({ document: 'write', editBatches: true } as DocxPluginGrant),
    layoutReady: true,
    partial: false,
    anchorReady: true,
    layoutFailed: false,
    queryState: 'ready' as 'loading' | 'ready' | 'error',
    reveal: 'scrolled' as 'scrolled' | 'layout-unavailable' | 'unsupported',
    ended: null as 'plugin-unavailable' | 'document-replaced' | null,
    viewer: false,
  };
  const controller = new AbortController();
  const lifetimeController = new AbortController();
  const invocation: PluginInvocation<DocxPluginSnapshot> = {
    pluginId: 'acme.review',
    activation: {},
    snapshot: {} as DocxPluginSnapshot,
    signal: controller.signal,
    lifetimeSignal: lifetimeController.signal,
    state: () => null,
    setState: () => false,
    onCleanup: () => {},
    run: async () => {},
    commit: (write) => write(),
    refusal: () => state.ended ?? (controller.signal.aborted ? 'aborted' : null),
  };
  const queries = {
    sourceState: () => ({ status: state.queryState }),
    anchorRect: () =>
      state.anchorReady ? { pageIndex: 0, x: 0, y: 0, width: 1, height: 1 } : null,
  } as unknown as DisplayListQueries;
  stampSourceVersion(queries, session.version());
  const layoutListeners = new Set<() => void>();
  let layoutStarted!: () => void;
  const waiting = new Promise<void>((resolve) => (layoutStarted = resolve));
  const access = {
    pagedEditorRef,
    writeMode: () => state.mode,
    viewer: () => state.viewer,
    commands: () => null,
    layout: () => ({
      queries: state.layoutReady ? queries : null,
      complete: !state.partial,
      failed: state.layoutFailed,
    }),
    subscribeLayout(listener: () => void) {
      layoutListeners.add(listener);
      const unsubscribe = session.onUpdate(listener);
      layoutStarted();
      return () => {
        layoutListeners.delete(listener);
        unsubscribe();
      };
    },
  };
  const createClients = () =>
    createPluginClients(invocation, access, () => state.grant, UNAVAILABLE_DOCX_COMMANDS);
  return {
    session,
    events,
    pagedEditorRef,
    editor,
    state,
    controller,
    lifetimeController,
    queries,
    access,
    invocation,
    clients: createClients(),
    createClients,
    waiting,
    layoutListeners,
    publishLayout: () => {
      for (const listener of layoutListeners) listener();
    },
  };
}

function replace(version: string, paraId: string, text: string, story = 'body'): DocxEditRequest {
  return {
    expectVersion: version,
    steps: [{ op: 'replaceText', target: { kind: 'paragraph', story, paraId }, text }],
  };
}

function texts(session: YrsSession): string[] {
  return session.paragraphs('body').map((candidate) => candidate.text);
}

function routeWorker(env: Awaited<ReturnType<typeof setup>>) {
  const authority: Pick<
    workerProposals.WorkerProposalAuthority,
    'initialized' | 'navigationTarget' | 'readParagraphs' | 'findText' | 'listStories' | 'readStories'
  > = {
    initialized: true,
    async navigationTarget(story: string, paraId: string) {
      return {
        version: env.session.version(),
        target: { loc: { story, paraId, offset: 0 }, position: 42 },
      };
    },
    async findText() {
      return { ok: true as const, version: env.session.version(), matches: [], truncated: false };
    },
    listStories: (main) => main(),
    readStories: (_request, main) => main(),
    async readParagraphs(request) {
      return {
        ok: true as const,
        version: env.session.version(),
        view: request.view,
        paragraphs: [{ story: 'body', paraId: 'worker', text: 'Worker text', atoms: [] }],
      };
    },
  };
  const lookup = workerProposals.workerProposalAuthority;
  const routing = spyOn(workerProposals, 'workerProposalAuthority').mockImplementation((session) =>
    session === env.session
      ? (authority as workerProposals.WorkerProposalAuthority)
      : lookup(session)
  );
  const navigation = spyOn(authority, 'navigationTarget');
  const read = spyOn(authority, 'readParagraphs');
  const findText = spyOn(authority, 'findText');
  const flush = spyOn(editorBatches, 'flushEditorInput');
  const replica = spyOn(workerOpenReplica, 'requestWorkerOpenReplica');
  const ready = spyOn(workerOpenReplica, 'awaitWorkerOpenReplica');
  restoreWorkers.push(() => {
    ready.mockRestore();
    replica.mockRestore();
    flush.mockRestore();
    read.mockRestore();
    findText.mockRestore();
    navigation.mockRestore();
    routing.mockRestore();
  });
  return { authority, navigation, read, findText, flush, replica, routing, ready };
}

function pendingPluginReplica(env: Awaited<ReturnType<typeof setup>>) {
  let release!: () => void;
  const held = new Promise<void>((resolve) => { release = resolve; });
  const hydrate = mock(async () => {
    await held;
    return () => {};
  });
  const fallback = mock(() => { throw new Error('unexpected replica fallback'); });
  const replica = workerOpenReplica.deferWorkerOpenReplica(env.session, hydrate, fallback, () => {});
  const start = spyOn(replica, 'start');
  const ensure = spyOn(replica, 'ensure');
  const requestReady = spyOn(replica, 'requestReady');
  restoreWorkers.push(() => {
    start.mockRestore();
    ensure.mockRestore();
    requestReady.mockRestore();
    replica.cancel();
  });
  return { replica, hydrate, fallback, release, start, ensure, requestReady };
}

async function expectPluginPending(result: Promise<unknown>, pending: ReturnType<typeof pendingPluginReplica>) {
  let settled = false;
  void result.then(() => { settled = true; }, () => { settled = true; });
  for (let turn = 0; turn < 12; turn += 1) await Promise.resolve();
  expect(settled).toBe(false);
  expect(pending.replica.pending).toBe(true);
  expect(pending.replica.started).toBe(false);
  expect(pending.start).not.toHaveBeenCalled();
  expect(pending.ensure).not.toHaveBeenCalled();
  expect(pending.requestReady).not.toHaveBeenCalled();
}

async function expectPluginPeerOutcome(
  env: Awaited<ReturnType<typeof setup>>,
  worker: ReturnType<typeof routeWorker>,
  calls: () => readonly Promise<unknown>[],
  complete: (values: readonly unknown[]) => void,
  expectNoEffects: () => void = () => {}
) {
  const clock = navigationClock();
  for (const openFails of [true, false]) {
    const pending = pendingPluginReplica(env);
    const readinessCalls = worker.ready.mock.calls.length;
    const results = calls();
    const outcomes = results.map((result) => {
      const outcome = { settled: false, value: undefined as unknown };
      void result.then(
        (value) => { outcome.settled = true; outcome.value = value; },
        (error: unknown) => { outcome.settled = true; outcome.value = error; }
      );
      return outcome;
    });
    for (const result of results) await expectPluginPending(result, pending);
    expect(worker.ready).toHaveBeenCalledTimes(readinessCalls + results.length);
    expect(worker.ready).toHaveBeenCalledWith(env.session);
    expect(pending.hydrate).not.toHaveBeenCalled();
    expect(pending.fallback).not.toHaveBeenCalled();
    expect(worker.replica).not.toHaveBeenCalled();
    clock.advance(29_999);
    for (const result of results) await expectPluginPending(result, pending);
    for (const outcome of outcomes) expect(outcome.settled).toBe(false);
    if (!openFails) {
      clock.advance(60_002);
      for (const result of results) await expectPluginPending(result, pending);
      for (const outcome of outcomes) expect(outcome.settled).toBe(false);
      expect(pending.hydrate).not.toHaveBeenCalled();
      expect(pending.fallback).not.toHaveBeenCalled();
      expect(worker.replica).not.toHaveBeenCalled();
      expect(worker.ready).toHaveBeenCalledTimes(readinessCalls + results.length);
      expectNoEffects();
      pending.start();
      for (const outcome of outcomes) expect(outcome.settled).toBe(false);
      expect(pending.replica.pending).toBe(true);
      expect(pending.hydrate).toHaveBeenCalledTimes(1);
      pending.release();
      for (let turn = 0; turn < 12; turn += 1) await Promise.resolve();
      for (const outcome of outcomes) expect(outcome.settled).toBe(true);
      expect(pending.replica.pending).toBe(false);
      expect(pending.start).toHaveBeenCalledTimes(1);
      expect(pending.hydrate).toHaveBeenCalledTimes(1);
      expect(pending.ensure).not.toHaveBeenCalled();
      expect(pending.requestReady).not.toHaveBeenCalled();
      expect(pending.fallback).not.toHaveBeenCalled();
      expect(worker.replica).not.toHaveBeenCalled();
      expect(worker.ready).toHaveBeenCalledTimes(readinessCalls + results.length);
      complete(outcomes.map((outcome) => outcome.value));
      continue;
    }
    if (openFails) {
      workerOpenReplica.failWorkerOpenReplica(
        env.session,
        new DocxWorkerError('open', new Error('The editor peer could not open'))
      );
    }
    clock.advance(2);
    for (let turn = 0; turn < 12; turn += 1) await Promise.resolve();
    expect(pending.start).not.toHaveBeenCalled();
    expect(pending.ensure).not.toHaveBeenCalled();
    expect(pending.requestReady).not.toHaveBeenCalled();
    expect(pending.hydrate).not.toHaveBeenCalled();
    expect(pending.fallback).not.toHaveBeenCalled();
    expect(worker.replica).not.toHaveBeenCalled();
    expect(worker.ready).toHaveBeenCalledTimes(readinessCalls + results.length);
    for (const outcome of outcomes) {
      expect(outcome.settled).toBe(true);
      expect(outcome.value).toMatchObject({ ok: false, failure: { code: 'input-failed' } });
    }
    expectNoEffects();
  }
}

describe('plugin edit client', () => {
  test('applies with the expected version and refuses one that flushed typing made stale', async () => {
    let session!: YrsSession;
    const typing = { active: false };
    const env = await setup({
      flush: () => {
        if (typing.active)
          session.insertText({ story: 'body', paraId: '00000002', offset: 4 }, ' typed');
      },
    });
    session = env.session;
    const version = session.version();
    typing.active = true;
    expect(await env.clients.edits!.applyEdits(replace(version, '00000001', 'Beta'))).toMatchObject(
      {
        ok: false,
        failure: { code: 'stale-version' },
      }
    );
    expect(texts(session)[1]).toBe('Tail typed');
    typing.active = false;
    const applied = await env.clients.edits!.applyEdits(
      replace(session.version(), '00000001', 'Beta')
    );
    expect(applied).toMatchObject({ ok: true, applied: true, changedStories: ['body'] });
    expect(env.events.filter((event) => event.startsWith('sync'))).toEqual(['sync:true:body']);
  });

  test('revocation, viewing mode, cancellation and replacement during the flush refuse', async () => {
    const cases: Array<[string, (env: Awaited<ReturnType<typeof setup>>) => void, unknown]> = [
      ['revoked', (env) => (env.state.grant = {}), { failure: { code: 'permission-denied' } }],
      ['viewing', (env) => (env.state.mode = 'viewing'), { failure: { code: 'read-only' } }],
      ['aborted', (env) => env.controller.abort(), { failure: { code: 'aborted' } }],
      [
        'replaced',
        (env) =>
          (env.pagedEditorRef.current = {
            ...env.editor,
            getYrsSession: () => null,
          } as unknown as PagedEditorRef),
        { failure: { code: 'document-replaced' } },
      ],
    ];
    for (const [, during, expected] of cases) {
      let env!: Awaited<ReturnType<typeof setup>>;
      env = await setup({ flush: () => during(env) });
      const version = env.session.version();
      expect(
        await env.clients.edits!.applyEdits(replace(version, '00000001', 'Beta'))
      ).toMatchObject({
        ok: false,
        ...(expected as object),
      });
      expect(env.session.version()).toBe(version);
    }
  });

  test('document policy refusals come back from the engine unchanged', async () => {
    const env = await setup();
    expect(
      await env.clients.edits!.applyEdits(
        replace(env.session.version(), '0000A001', 'x', 'body:sdt0')
      )
    ).toMatchObject({ ok: false, failure: { code: 'locked-target' } });
  });

  test('untracked history needs its own grant; no grant means no edit client', async () => {
    const env = await setup();
    const request = {
      ...replace(env.session.version(), '00000001', 'Beta'),
      history: 'none' as const,
    };
    expect(await env.clients.edits!.applyEdits(request)).toMatchObject({
      ok: false,
      failure: { code: 'permission-denied' },
    });
    env.state.grant = { document: 'write', editBatches: true, untrackedHistory: true };
    expect(await env.clients.edits!.applyEdits(request)).toMatchObject({ ok: true, applied: true });
    expect(env.session.canUndo()).toBe(false);
    expect((await setup({ grant: { document: 'write' } })).clients.edits).toBeNull();
  });
});

describe('plugin read and navigation clients', () => {
  test('reads and versions waiting for the editor peer refuse with input-failed when the open fails and complete after the owner starts the peer, without starting it', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    worker.routing.mockReturnValue(null);
    const flush = spyOn(env.editor, 'flushPendingInput').mockImplementation(async () => {
      await workerOpenReplica.awaitWorkerOpenReplica(env.session);
    });
    restoreWorkers.push(() => flush.mockRestore());
    await expectPluginPeerOutcome(env, worker, () => [
      env.clients.read.version(),
      env.clients.read.readParagraphs({ view: 'accepted' }),
      env.clients.read.validateEdits(replace(env.session.version(), '00000001', 'Beta')),
    ], (values) => {
      expect(values[0]).toEqual({ ok: true, version: env.session.version() });
      expect(values[1]).toEqual(env.session.readParagraphs({ view: 'accepted' }));
      expect(values[1]).toMatchObject({ paragraphs: [
        expect.objectContaining({ text: 'Alpha' }),
        expect.objectContaining({ text: 'Tail' }),
        { story: 'body', paraId: 'body:p2', text: '', outlineLevel: null, list: null, atoms: [] },
      ] });
      expect(env.session.readParagraphs({ story: 'body:sdt0', view: 'accepted' })).toMatchObject({
        ok: true, paragraphs: [expect.objectContaining({ text: 'Locked' })],
      });
      expect(values[2]).toEqual(env.session.validateEdits(replace(env.session.version(), '00000001', 'Beta')));
      expect(values[2]).toMatchObject({ ok: true, wouldApply: true });
    });
  });

  test('text search waiting for the editor peer refuses with input-failed when the open fails and completes after the owner starts the peer, without starting it', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    await expectPluginPeerOutcome(env, worker, () => [
      env.clients.read.findText({
        text: 'Tail', within: { kind: 'story', story: 'body' }, view: 'accepted',
      }),
    ], (values) => {
      expect(values[0]).toEqual(env.session.findText({
        text: 'Tail', within: { kind: 'story', story: 'body' }, view: 'accepted',
      }));
      expect(values[0]).toMatchObject({ ok: true, matches: [expect.objectContaining({ text: 'Tail' })] });
      expect(worker.flush).toHaveBeenCalledTimes(1);
      expect(env.events).toEqual(['flush']);
    }, () => {
      expect(worker.flush).not.toHaveBeenCalled();
      expect(env.events).toEqual([]);
    });
  });

  test('navigation passes the alignment on and keeps the caret from scrolling after it', async () => {
    const env = await setup();
    routeWorker(env);
    const target = { story: 'body', paraId: '00000002' };
    const options = { expectVersion: env.session.version(), focus: true, block: 'start' as const, offset: 12 };
    const jump = env.clients.navigation.scrollToParagraph(target, options);
    options.offset = 99;
    expect(await jump).toEqual({ ok: true });
    expect(env.events).toEqual(['scroll:42:{"block":"start","offset":12}', 'sync:false:*:in-place', 'focus']);
  });

  test('navigation with focus waiting for the editor peer refuses with input-failed when the open fails and completes after the owner starts the peer, without starting it', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    await expectPluginPeerOutcome(env, worker, () => [
      env.clients.navigation.scrollToParagraph(
        { story: 'body', paraId: '00000002' },
        { expectVersion: env.session.version(), focus: true }
      ),
    ], (values) => {
      expect(values).toEqual([{ ok: true }]);
      expect(env.events).toEqual(['scroll:42', 'sync:false:*', 'focus']);
      expect(env.session.selection()?.head).toMatchObject({ story: 'body', paraId: '00000002', offset: 0 });
      expect(worker.flush).not.toHaveBeenCalled();
    }, () => {
      expect(worker.flush).not.toHaveBeenCalled();
      expect(env.events).toEqual([]);
    });
  });

  test('mutations and commands waiting for the editor peer refuse with input-failed when the open fails and complete after the owner starts the peer, without starting it', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    worker.routing.mockReturnValue(null);
    const flush = spyOn(env.editor, 'flushPendingInput').mockImplementation(async () => {
      await workerOpenReplica.awaitWorkerOpenReplica(env.session);
    });
    restoreWorkers.push(() => flush.mockRestore());
    const binding = testBinding();
    binding.state.admission = async () => {
      const flushed = await editorBatches.flushEditorInput(env.pagedEditorRef);
      if (!flushed.ok) throw new DocxCommandAdmissionError(flushed.code);
    };
    const controller = createDocxCommandController();
    controller.attach(binding.binding);
    const invocation: PluginInvocation<DocxPluginSnapshot> = {
      pluginId: 'acme.review',
      activation: {},
      snapshot: {} as DocxPluginSnapshot,
      signal: env.controller.signal,
      lifetimeSignal: env.lifetimeController.signal,
      state: () => null,
      setState: () => false,
      onCleanup: () => {},
      run: async () => {},
      commit: (write) => write(),
      refusal: () => env.state.ended ?? (env.controller.signal.aborted ? 'aborted' : null),
    };
    const clients = createPluginClients(
      invocation, env.access, () => env.state.grant, controller.store
    );
    const version = env.session.version();
    const apply = spyOn(env.session, 'applyEdits');
    restoreWorkers.push(() => apply.mockRestore());
    await expectPluginPeerOutcome(env, worker, () => [
      clients.edits!.applyEdits(replace(version, '00000001', 'Beta')),
      clients.commands.execute('reviewNext', null),
    ], (values) => {
      expect(values[0]).toMatchObject({ ok: true, applied: true, changedStories: ['body'] });
      expect(values[1]).toEqual({ ok: true, status: 'executed' });
      expect(apply).toHaveBeenCalledTimes(1);
      expect(binding.calls).toEqual([{ id: 'reviewNext', args: null, ordered: true }]);
      expect(texts(env.session)[0]).toBe('Beta');
      expect(env.session.version()).not.toBe(version);
    }, () => {
      expect(apply).not.toHaveBeenCalled();
      expect(binding.calls).toEqual([]);
      expect(env.session.version()).toBe(version);
    });
  });

  test('worker navigation waits for the current preview at the same document version', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    const proposed = env.session.proposeChanges({
      expectVersion: env.session.version(),
      proposals: [{
        id: 'preview-proposal',
        paragraph: { kind: 'session', sessionId: env.session.paragraphIdentities().sessionId, story: 'body', paraId: '00000001' },
        suggest: { author: 'Host', date: '2026-09-29T00:00:00Z' },
        op: 'insertText', at: 'start', text: 'Added ',
      }],
    });
    expect(proposed).toMatchObject({ ok: true });
    const snapshot = env.session.getProposals();
    stampSourceVersion(env.queries, snapshot.version);
    stampRevisionPreviewKey(env.queries, currentPreviewKey(env.session));
    expect(env.session.setProposalStates({
      expectVersion: snapshot.version,
      expectPreviewVersion: snapshot.previewVersion,
      changes: [{ id: 'preview-proposal', state: 'rejected' }],
    })).toMatchObject({ ok: true });
    expect(env.session.version()).toBe(snapshot.version);
    expect(currentPreviewKey(env.session)).not.toBe('');
    const scroll = env.clients.navigation.scrollToParagraph(
      { story: 'body', paraId: '00000002' }, { expectVersion: snapshot.version }
    );
    await env.waiting;
    expect(env.layoutListeners.size).toBe(1);
    env.publishLayout();
    expect(env.events).toEqual([]);
    stampRevisionPreviewKey(env.queries, currentPreviewKey(env.session));
    env.publishLayout();
    expect(await scroll).toEqual({ ok: true });
    expect(worker.navigation).toHaveBeenCalledTimes(1);
    expect(env.events).toEqual(['scroll:42']);
    expect(worker.replica).not.toHaveBeenCalled();
  });

  test('worker navigation resolves once and reveals without flushing or requesting the replica', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    const target = { story: 'body', paraId: '00000002' };
    const selection = JSON.stringify(env.session.selection());
    expect(
      await env.clients.navigation.scrollToParagraph(target, {
        expectVersion: env.session.version(),
      })
    ).toEqual({ ok: true });
    expect(worker.navigation).toHaveBeenCalledTimes(1);
    expect(worker.navigation.mock.calls[0]?.slice(0, 2)).toEqual(['body', '00000002']);
    expect(worker.flush).not.toHaveBeenCalled();
    expect(worker.replica).not.toHaveBeenCalled();
    expect(env.events).toEqual(['scroll:42']);
    expect(JSON.stringify(env.session.selection())).toBe(selection);
  });

  for (const toggleOnly of [true, false]) {
    test(`worker navigation uses ${toggleOnly ? 'zero reads after a toggle' : 'one read after a version-changing proposal'} and matches repeated resolution`, async () => {
      const env = await setup();
      const paragraph = env.session.paragraphIdentities().paragraphs[1]!.session!;
      const target = { story: paragraph.story, paraId: paragraph.paraId };
      const before = env.session.version();
      expect(env.session.proposeChanges({
        expectVersion: env.session.version(),
        proposals: [{
          id: 'jump', paragraph, op: 'insertText', at: 'start', text: 'Proposed ',
          suggest: { author: 'Host', date: '2026-09-30T00:00:00Z' },
        }],
      }).ok).toBe(true);
      expect(env.session.version()).not.toBe(before);
      const proposed = env.session.getProposals();
      const proposedGeometry = computeProposalGeometryMirror(env.session, proposed, false);
      expect(proposedGeometry.navigationTargets).toBeUndefined();
      if (toggleOnly) {
        expect(env.session.setProposalStates({
          expectVersion: proposed.version,
          expectPreviewVersion: proposed.previewVersion,
          changes: [{ id: 'jump', state: 'rejected' }],
        }).ok).toBe(true);
        expect(env.session.version()).toBe(proposed.version);
        expect(env.session.getProposals().previewVersion).toBe(proposed.previewVersion + 1);
      }
      const first = resolveParagraph(env.session, target);
      const second = resolveParagraph(env.session, target);
      expect(first).toEqual(second);
      if (typeof second === 'string') throw new Error('expected a navigation target');
      const version = 'worker-1';
      const proposals = env.session.getProposals();
      const geometry = toggleOnly ? computeProposalGeometryMirror(env.session, proposals) : proposedGeometry;
      if (toggleOnly) expect(geometry.navigationTargets?.jump).toEqual(second);
      const snapshot: ResidentProposalReply = {
        mirror: {
          version,
          proposals: {
            previewVersion: proposals.previewVersion,
            entries: proposals.proposals.map((record) => ({
              record, key: 'jump', suggest: { author: 'Host', date: '2026-09-30T00:00:00Z' },
            })),
          },
        },
        geometry: { ...geometry, version },
        changedStories: toggleOnly ? [] : ['body'], updates: [], stateVector: new Uint8Array(),
      };
      const documentRead = mock(async () => ({ version, value: second }) as never);
      const replica = workerOpenReplica.deferWorkerOpenReplica(env.session, async () => {
        throw new Error('navigation must not hydrate the replica');
      }, () => { throw new Error('unexpected fallback'); }, () => {});
      restoreWorkers.push(() => replica.cancel());
      const authority = workerProposals.registerWorkerProposalAuthority(env.session, {
        proposal: async () => snapshot,
        documentRead,
        handOver: async () => { throw new Error('unexpected hand-over'); },
      }, {
        laidOut: async () => {}, current: () => true, relayout: () => {}, contentChanged: () => {},
        adopted: () => {}, handedOver: () => {},
      });
      await authority.initialize();
      stampSourceVersion(env.queries, version);
      stampRevisionPreviewKey(env.queries, currentPreviewKey(env.session));
      const count = spyOn(env.session, 'paragraphIdCount').mockImplementation(() => {
        throw new Error('navigation must not read the unhydrated replica');
      });
      const flush = spyOn(editorBatches, 'flushEditorInput');
      restoreWorkers.push(() => { count.mockRestore(); flush.mockRestore(); });
      env.state.layoutReady = false;
      const scroll = env.clients.navigation.scrollToParagraph(target, { expectVersion: version });
      await env.waiting;
      expect(documentRead).toHaveBeenCalledTimes(toggleOnly ? 0 : 1);
      expect(env.events).toEqual([]);
      env.state.layoutReady = true;
      env.publishLayout();
      expect(await scroll).toEqual({ ok: true });
      expect(documentRead).toHaveBeenCalledTimes(toggleOnly ? 0 : 1);
      expect(env.events).toEqual([`scroll:${second.position}`]);
      expect(flush).not.toHaveBeenCalled();
      expect(replica.started).toBe(false);
      expect(env.layoutListeners.size).toBe(0);
    });
  }

  test('worker navigation checks the session and reply versions around each resolution', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    const target = { story: 'body', paraId: '00000002' };
    const version = env.session.version();
    const stale = {
      ok: false,
      failure: { code: 'stale-version', message: 'The document changed after that version' },
    } as const;
    expect(
      await env.clients.navigation.scrollToParagraph(target, { expectVersion: 'older' })
    ).toEqual(stale);
    expect(worker.navigation).not.toHaveBeenCalled();
    worker.navigation.mockResolvedValueOnce({
      version: 'older',
      target: { loc: { ...target, offset: 0 }, position: 42 },
    });
    expect(
      await env.clients.navigation.scrollToParagraph(target, { expectVersion: version })
    ).toEqual(stale);
    let release!: () => void;
    const waiting = new Promise<void>((resolve) => (release = resolve));
    worker.navigation.mockImplementationOnce(async () => {
      await waiting;
      return { version, target: { loc: { ...target, offset: 0 }, position: 42 } };
    });
    const scroll = env.clients.navigation.scrollToParagraph(target, { expectVersion: version });
    env.session.insertText({ story: 'body', paraId: '00000001', offset: 5 }, '!');
    release();
    expect(await scroll).toEqual(stale);
    expect(worker.flush).not.toHaveBeenCalled();
    expect(worker.replica).not.toHaveBeenCalled();
    expect(env.events).toEqual([]);
  });

  test('worker navigation rechecks the version after layout settles without reading again', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    const target = { story: 'body', paraId: '00000002' };
    const version = env.session.version();
    const layout = spyOn(env.access, 'layout').mockImplementationOnce(() => {
      queueMicrotask(() => {
        env.session.insertText({ story: 'body', paraId: '00000001', offset: 5 }, '!');
      });
      return { queries: env.queries, complete: true, failed: false };
    });
    restoreWorkers.push(() => layout.mockRestore());
    expect(
      await env.clients.navigation.scrollToParagraph(target, { expectVersion: version })
    ).toMatchObject({
      ok: false,
      failure: { code: 'stale-version' },
    });
    expect(worker.navigation).toHaveBeenCalledTimes(1);
    expect(env.events).toEqual([]);
  });

  test('worker navigation preserves target failures and waits for the rendered layout', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    const version = env.session.version();
    const target = { story: 'body', paraId: '00000002' };
    worker.navigation.mockResolvedValueOnce({ version, target: 'missing-target' });
    expect(
      await env.clients.navigation.scrollToParagraph(target, { expectVersion: version })
    ).toEqual({
      ok: false,
      failure: { code: 'missing-target', message: 'The paragraph cannot be shown (missing-target)' },
    });
    env.state.layoutReady = false;
    const scroll = env.clients.navigation.scrollToParagraph(target, { expectVersion: version });
    await env.waiting;
    expect(env.events).toEqual([]);
    env.state.layoutReady = true;
    env.publishLayout();
    expect(await scroll).toEqual({ ok: true });
    expect(env.events).toEqual(['scroll:42']);
    expect(worker.flush).not.toHaveBeenCalled();
    expect(worker.replica).not.toHaveBeenCalled();
  });

  test('worker navigation with focus waits without starting the replica and checks replacement', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    const target = { story: 'body', paraId: '00000002' };
    const version = env.session.version();
    const pending = pendingPluginReplica(env);
    let observed!: () => void;
    const waiting = new Promise<void>((resolve) => (observed = resolve));
    worker.ready.mockImplementation(() => {
      observed();
      return pending.replica.ready;
    });
    const scroll = env.clients.navigation.scrollToParagraph(target, {
      expectVersion: version,
      focus: true,
    });
    await waiting;
    expect(worker.ready).toHaveBeenCalledWith(env.session);
    expect(worker.replica).not.toHaveBeenCalled();
    expect(pending.replica.started).toBe(false);
    expect(pending.hydrate).not.toHaveBeenCalled();
    expect(pending.fallback).not.toHaveBeenCalled();
    expect(env.events).toEqual([]);
    await expectPluginPending(scroll, pending);
    expect(env.session.selection()?.head).not.toEqual(expect.objectContaining(target));
    pending.replica.start();
    pending.release();
    expect(await scroll).toEqual({ ok: true });
    expect(pending.replica.pending).toBe(false);
    expect(pending.start).toHaveBeenCalledTimes(1);
    expect(env.events).toEqual(['scroll:42', 'sync:false:*', 'focus']);
    expect(env.session.selection()?.head).toMatchObject({ ...target, offset: 0 });
    expect(pending.hydrate).toHaveBeenCalledTimes(1);
    expect(pending.fallback).not.toHaveBeenCalled();
    worker.ready.mockImplementation(async () => {
      env.pagedEditorRef.current = null;
    });
    expect(
      await env.clients.navigation.scrollToParagraph(target, {
        expectVersion: version,
        focus: true,
      })
    ).toMatchObject({
      ok: false,
      failure: { code: 'document-replaced' },
    });
    expect(env.events).toEqual(['scroll:42', 'sync:false:*', 'focus']);
    expect(worker.flush).not.toHaveBeenCalled();
    expect(worker.replica).not.toHaveBeenCalled();
  });

  test('viewer navigation with focus selects in the viewer input without the replica', async () => {
    const env = await setup();
    env.state.viewer = true;
    const worker = routeWorker(env);
    const before = env.session.selection();
    expect(
      await env.clients.navigation.scrollToParagraph(
        { story: 'body', paraId: '00000002' },
        { expectVersion: env.session.version(), focus: true }
      )
    ).toEqual({ ok: true });
    expect(env.events).toEqual(['scroll:42', 'select:42', 'focus']);
    expect(worker.replica).not.toHaveBeenCalled();
    expect(env.session.selection()).toEqual(before);
  });

  for (const during of ['target read', 'layout wait'] as const) {
    test(`navigation accepts an equivalent worker version after hand-over during ${during}`, async () => {
      const env = await setup();
      env.state.layoutReady = false;
      const version = 'worker-1';
      const snapshot: ResidentProposalReply = {
        mirror: { version, proposals: { previewVersion: 0, entries: [] } },
        geometry: {
          version, previewVersion: 0, proposals: proposalSetIdentity(env.session.getProposals()),
          targets: {}, hidden: [],
        },
        changedStories: [], updates: [], stateVector: new Uint8Array(),
      };
      let release!: () => void;
      const transfer = new Promise<void>((resolve) => { release = resolve; });
      workerOpenReplica.deferWorkerOpenReplica(env.session, async () => {
        const handover = await workerProposals.beginWorkerProposalHandover(env.session)!;
        return () => { handover.complete(); };
      }, () => { throw new Error('unexpected fallback'); }, () => {});
      const authority = workerProposals.registerWorkerProposalAuthority(env.session, {
        proposal: async () => snapshot,
        documentRead: async () => { throw new Error('unexpected worker read'); },
        handOver: async () => {
          await transfer;
          return { version, state: new Uint8Array(), proposals: snapshot.mirror.proposals };
        },
      }, {
        laidOut: () => Promise.resolve(), current: () => true, relayout: () => {}, contentChanged: () => {},
        adopted: (token) => workerOpenReplica.adoptWorkerOpenMirrorVersion(env.session, token),
        handedOver: (token) => workerOpenReplica.adoptWorkerOpenHandoverVersion(env.session, token),
      });
      await authority.initialize();
      stampSourceVersion(env.queries, version);
      const target = { story: 'body', paraId: '00000002' };
      const navigation = spyOn(authority, 'navigationTarget');
      restoreWorkers.push(() => navigation.mockRestore());
      if (during === 'layout wait') {
        navigation.mockImplementationOnce(async () => ({
          version, target: resolveParagraph(env.session, target),
        }));
      }
      const ready = during === 'target read'
        ? workerOpenReplica.requestWorkerOpenReplica(env.session)!
        : null;
      const scroll = env.clients.navigation.scrollToParagraph(target, { expectVersion: version });
      if (during === 'layout wait') await env.waiting;
      const hydrated = ready ?? workerOpenReplica.requestWorkerOpenReplica(env.session)!;
      release();
      await hydrated;
      await env.waiting;
      expect(env.session.version()).not.toBe(version);
      expect(env.events).toEqual([]);
      env.state.layoutReady = true;
      env.publishLayout();
      expect(await scroll).toEqual({ ok: true });
      expect(env.events.filter((event) => event.startsWith('scroll'))).toHaveLength(1);
      expect(env.layoutListeners.size).toBe(0);

      env.session.insertText({ story: 'body', paraId: '00000001', offset: 5 }, '!');
      expect(await env.clients.navigation.scrollToParagraph(target, { expectVersion: version })).toMatchObject({
        ok: false, failure: { code: 'stale-version' },
      });
    });
  }

  test('worker navigation keeps supersession and invocation aborts across awaited resolutions', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    const version = env.session.version();
    const target = { story: 'body', paraId: '00000002' };
    let release!: () => void;
    const waiting = new Promise<void>((resolve) => (release = resolve));
    worker.navigation.mockImplementationOnce(async () => {
      await waiting;
      return { version, target: { loc: { ...target, offset: 0 }, position: 99 } };
    });
    const older = env.clients.navigation.scrollToParagraph(target, { expectVersion: version });
    expect(
      await env.createClients().navigation.scrollToParagraph(target, { expectVersion: version })
    ).toEqual({ ok: true });
    release();
    expect(await older).toEqual({
      ok: false,
      failure: {
        code: 'layout-unavailable',
        message: 'A newer paragraph navigation superseded this request',
      },
    });
    expect(env.events).toEqual(['scroll:42']);
    worker.navigation.mockImplementationOnce(async () => {
      await Promise.resolve();
      env.controller.abort();
      return { version, target: { loc: { ...target, offset: 0 }, position: 99 } };
    });
    expect(
      await env.clients.navigation.scrollToParagraph(target, { expectVersion: version })
    ).toMatchObject({ ok: false, failure: { code: 'aborted' } });
    expect(env.events).toEqual(['scroll:42']);
    expect(worker.flush).not.toHaveBeenCalled();
    expect(worker.replica).not.toHaveBeenCalled();
  });

  test('worker reads and versions skip flushing, while text searches wait without starting the replica', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    expect(await env.clients.read.version()).toEqual({ ok: true, version: env.session.version() });
    const read = await env.clients.read.readParagraphs({ view: 'accepted' });
    expect(read.ok && read.paragraphs.map((paragraph) => paragraph.text)).toEqual(['Worker text']);
    expect(worker.read).toHaveBeenCalledTimes(1);
    expect(worker.flush).not.toHaveBeenCalled();
    expect(worker.replica).not.toHaveBeenCalled();
    const pending = pendingPluginReplica(env);
    const found = env.clients.read.findText({
      text: 'Tail',
      within: { kind: 'story', story: 'body' },
      view: 'accepted',
    });
    expect(worker.ready).toHaveBeenCalledWith(env.session);
    await Promise.resolve();
    expect(worker.replica).not.toHaveBeenCalled();
    expect(worker.flush).not.toHaveBeenCalled();
    expect(pending.replica.started).toBe(false);
    expect(pending.hydrate).not.toHaveBeenCalled();
    expect(pending.fallback).not.toHaveBeenCalled();
    await expectPluginPending(found, pending);
    expect(env.events).toEqual([]);
    pending.replica.start();
    pending.release();
    expect(await found).toMatchObject({ ok: true });
    expect(await found).toEqual(env.session.findText({
      text: 'Tail', within: { kind: 'story', story: 'body' }, view: 'accepted',
    }));
    expect(await found).toMatchObject({ matches: [expect.objectContaining({ text: 'Tail' })] });
    expect(pending.replica.pending).toBe(false);
    expect(pending.start).toHaveBeenCalledTimes(1);
    expect(worker.replica).not.toHaveBeenCalled();
    expect(pending.hydrate).toHaveBeenCalledTimes(1);
    expect(pending.fallback).not.toHaveBeenCalled();
    expect(worker.flush).toHaveBeenCalledTimes(1);
    expect(env.events).toEqual(['flush']);
  });

  test('worker reads use the flushed fallback and keep plugin refusals during hand-over', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    worker.read.mockImplementation((request, main) => main(request));
    const read = await env.clients.read.readParagraphs({ view: 'accepted' });
    expect(read.ok && read.paragraphs[0]?.text).toBe('Alpha');
    expect(env.events).toEqual(['flush']);
    const pending = spyOn(env.editor, 'flushPendingInput').mockImplementationOnce(async () => {
      env.state.ended = 'document-replaced';
    });
    restoreWorkers.push(() => pending.mockRestore());
    expect(await env.clients.read.readParagraphs({ view: 'accepted' })).toMatchObject({
      ok: false,
      failure: { code: 'document-replaced' },
    });
  });

  test('worker reads refuse if the invocation ends during the read and never flush', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    worker.read.mockImplementationOnce(async (request) => {
      await Promise.resolve();
      env.state.ended = 'document-replaced';
      return { ok: true, version: env.session.version(), view: request.view, paragraphs: [] };
    });
    expect(await env.clients.read.readParagraphs({ view: 'accepted' })).toMatchObject({
      ok: false,
      failure: { code: 'document-replaced' },
    });
    expect(await env.clients.read.version()).toMatchObject({
      ok: false,
      failure: { code: 'document-replaced' },
    });
    expect(await env.clients.read.readParagraphs({ view: 'accepted' })).toMatchObject({
      ok: false,
      failure: { code: 'document-replaced' },
    });
    expect(worker.read).toHaveBeenCalledTimes(1);
    expect(worker.flush).not.toHaveBeenCalled();
    expect(worker.replica).not.toHaveBeenCalled();
  });

  for (const held of [true, false]) {
    test(`viewer text search reads ${held ? 'the worker with a held document' : 'the main copy already present'}`, async () => {
      const env = await setup();
      const worker = routeWorker(env);
      if (!held) worker.routing.mockReturnValue(null);
      env.state.viewer = !held;
      const release = mock(() => { throw new Error('unexpected viewer release'); });
      if (held) workerOpenReplica.holdWorkerOpenDocument(env.session, release);
      const awaitReplica = spyOn(workerOpenReplica, 'awaitWorkerOpenReplica');
      const ensureReplica = spyOn(workerOpenReplica, 'ensureWorkerOpenReplica');
      const mainFind = spyOn(env.session, 'findText');
      restoreWorkers.push(() => { awaitReplica.mockRestore(); ensureReplica.mockRestore(); mainFind.mockRestore(); });
      const request = { text: 'Tail', within: { kind: 'story', story: 'body' }, view: 'accepted' } as const;
      expect(await env.clients.read.findText(request)).toEqual({
        ok: true, version: env.session.version(), matches: held ? [] : expect.any(Array), truncated: false,
      });
      if (held) {
        expect(worker.findText).toHaveBeenCalledWith(request, expect.any(Function));
        expect(mainFind).not.toHaveBeenCalled();
        expect(worker.flush).not.toHaveBeenCalled();
        expect(worker.replica).not.toHaveBeenCalled();
      } else {
        expect(worker.findText).not.toHaveBeenCalled();
        expect(mainFind).toHaveBeenCalledWith(request);
        expect(worker.flush).toHaveBeenCalledTimes(1);
        expect(worker.replica).not.toHaveBeenCalled();
      }
      expect(awaitReplica).not.toHaveBeenCalled();
      expect(ensureReplica).not.toHaveBeenCalled();
      expect(release).not.toHaveBeenCalled();
    });
  }

  test('viewer text search preserves document replacement refusals during the worker read', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    env.state.viewer = true;
    workerOpenReplica.holdWorkerOpenDocument(env.session, () => { throw new Error('unexpected viewer release'); });
    worker.findText.mockImplementationOnce(async () => {
      env.pagedEditorRef.current = null;
      return { ok: true as const, version: env.session.version(), matches: [], truncated: false };
    });
    expect(await env.clients.read.findText({
      text: 'Tail', within: { kind: 'story', story: 'body' }, view: 'accepted',
    })).toMatchObject({ ok: false, failure: { code: 'document-replaced' } });
    expect(worker.flush).not.toHaveBeenCalled();
    expect(worker.replica).not.toHaveBeenCalled();
  });

  test('viewer text search refuses an authority main fallback without flushing or replica admission', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    env.state.viewer = true;
    workerOpenReplica.holdWorkerOpenDocument(env.session, () => { throw new Error('unexpected viewer release'); });
    worker.findText.mockImplementation((_request, main) => main());
    expect(await env.clients.read.findText({
      text: 'Tail', within: { kind: 'story', story: 'body' }, view: 'accepted',
    })).toMatchObject({ ok: false, failure: { code: 'input-failed' } });
    expect(worker.flush).not.toHaveBeenCalled();
    expect(worker.replica).not.toHaveBeenCalled();
  });

  test('text searches wait without starting hydration and refuse if the document is replaced', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    const pending = pendingPluginReplica(env);
    const found = env.clients.read.findText({
      text: 'Tail',
      within: { kind: 'story', story: 'body' },
      view: 'accepted',
    });
    expect(worker.ready).toHaveBeenCalledWith(env.session);
    expect(worker.replica).not.toHaveBeenCalled();
    expect(pending.replica.started).toBe(false);
    expect(pending.hydrate).not.toHaveBeenCalled();
    expect(worker.flush).not.toHaveBeenCalled();
    await expectPluginPending(found, pending);
    env.pagedEditorRef.current = null;
    pending.replica.start();
    pending.release();
    expect(await found).toMatchObject({ ok: false, failure: { code: 'document-replaced' } });
    expect(worker.flush).not.toHaveBeenCalled();
    expect(worker.replica).not.toHaveBeenCalled();
    expect(pending.fallback).not.toHaveBeenCalled();
    env.pagedEditorRef.current = env.editor;
    const replacement = pendingPluginReplica(env);
    const request = { text: 'Tail', within: { kind: 'story', story: 'body' }, view: 'accepted' } as const;
    const successful = env.clients.read.findText(request);
    expect(worker.ready).toHaveBeenCalledTimes(2);
    await expectPluginPending(successful, replacement);
    expect(env.events).toEqual([]);
    replacement.replica.start();
    replacement.release();
    expect(await successful).toEqual(env.session.findText(request));
    expect(await successful).toMatchObject({ ok: true, matches: [expect.objectContaining({ text: 'Tail' })] });
    expect(replacement.replica.pending).toBe(false);
    expect(replacement.start).toHaveBeenCalledTimes(1);
    expect(replacement.hydrate).toHaveBeenCalledTimes(1);
    expect(replacement.fallback).not.toHaveBeenCalled();
    expect(worker.replica).not.toHaveBeenCalled();
    expect(env.events).toEqual(['flush']);
  });

  test.each(['search', 'focus navigation'] as const)(
    '%s maps failed peer readiness to an input-failed refusal without starting hydration', async (operation) => {
      const env = await setup();
      const worker = routeWorker(env);
      const pending = pendingPluginReplica(env);
      let observed!: () => void;
      const waiting = new Promise<void>((resolve) => { observed = resolve; });
      worker.ready.mockImplementation(() => {
        observed();
        return pending.replica.ready;
      });
      const result = operation === 'search'
        ? env.clients.read.findText({ text: 'Tail', within: { kind: 'story', story: 'body' }, view: 'accepted' })
        : env.clients.navigation.scrollToParagraph(
            { story: 'body', paraId: '00000002' },
            { expectVersion: env.session.version(), focus: true }
          );
      await waiting;
      expect(pending.replica.started).toBe(false);
      pending.replica.fail(new Error('The edit peer could not load'));
      expect(await result).toMatchObject({ ok: false, failure: { code: 'input-failed' } });
      expect(worker.replica).not.toHaveBeenCalled();
      expect(pending.hydrate).not.toHaveBeenCalled();
      expect(pending.fallback).not.toHaveBeenCalled();
      expect(worker.flush).not.toHaveBeenCalled();
      expect(env.events).toEqual([]);
    }
  );

  test('without a worker authority reads and focus navigation still flush and never request a replica', async () => {
    const env = await setup();
    const replica = spyOn(workerOpenReplica, 'requestWorkerOpenReplica');
    restoreWorkers.push(() => replica.mockRestore());
    await env.clients.read.version();
    await env.clients.read.readParagraphs({ view: 'accepted' });
    await env.clients.read.findText({
      text: 'Tail',
      within: { kind: 'story', story: 'body' },
      view: 'accepted',
    });
    await env.clients.navigation.scrollToParagraph(
      { story: 'body', paraId: '00000002' },
      { expectVersion: env.session.version(), focus: true }
    );
    expect(env.events.filter((event) => event === 'flush')).toHaveLength(4);
    expect(env.events.slice(-2)).toEqual(['sync:false:*', 'focus']);
    expect(replica).not.toHaveBeenCalled();
  });

  test('reads after a flush and refuses once the invocation ends', async () => {
    const env = await setup();
    expect(await env.clients.read.version()).toEqual({ ok: true, version: env.session.version() });
    const read = await env.clients.read.readParagraphs({ view: 'accepted' });
    expect(read.ok && read.paragraphs.slice(0, 2).map((candidate) => candidate.text)).toEqual([
      'Alpha',
      'Tail',
    ]);
    env.state.ended = 'document-replaced';
    expect(
      await env.clients.read.findText({
        text: 'Tail',
        within: { kind: 'story', story: 'body' },
        view: 'accepted',
      })
    ).toMatchObject({
      ok: false,
      failure: { code: 'document-replaced' },
    });
  });

  test('scrolls to a table cell paragraph', async () => {
    const env = await setup({
      extraBody: `<w:tbl><w:tr><w:tc>${paragraph('0000C001', 'Cell')}</w:tc></w:tr></w:tbl>`,
    });
    const target = { story: 'body:t0:r0c0', paraId: '0000C001' };
    expect(
      await env.clients.navigation.scrollToParagraph(target, { expectVersion: env.session.version() })
    ).toEqual({ ok: true });
    const position = createYrsPositionProjection(env.session, 'body')!.positionForLoc({
      ...target,
      offset: 0,
    });
    expect(env.events.at(-1)).toBe(`scroll:${position}`);
  });

  test('scrolls to a unique body paragraph without moving focus unless asked', async () => {
    const env = await setup();
    const version = env.session.version();
    const target = { story: 'body', paraId: '00000002' };
    const selection = JSON.stringify(env.session.selection());
    expect(
      await env.clients.navigation.scrollToParagraph(target, { expectVersion: version })
    ).toEqual({
      ok: true,
    });
    const scrolled = env.events.filter((event) => !event.startsWith('flush'));
    expect(scrolled).toHaveLength(1);
    expect(scrolled[0]).toMatch(/^scroll:\d+$/);
    expect(JSON.stringify(env.session.selection())).toBe(selection);
    await env.clients.navigation.scrollToParagraph(target, { expectVersion: version, focus: true });
    expect(env.events.slice(-3)).toEqual([scrolled[0], 'sync:false:*', 'focus']);
    expect(env.session.selection()?.head).toMatchObject({ paraId: '00000002', offset: 0 });

    const failures = [
      [{ story: 'body', paraId: 'missing' }, version, 'missing-target'],
      [{ story: 'hf:rIdHeader', paraId: '0000E001' }, version, 'unsupported'],
      [target, 'stale', 'stale-version'],
    ] as const;
    for (const [where, expectVersion, code] of failures) {
      expect(
        await env.clients.navigation.scrollToParagraph(where, { expectVersion })
      ).toMatchObject({
        ok: false,
        failure: { code },
      });
    }
    for (const reveal of ['unsupported', 'layout-unavailable'] as const) {
      env.state.reveal = reveal;
      expect(
        await env.clients.navigation.scrollToParagraph(target, { expectVersion: version })
      ).toMatchObject({ ok: false, failure: { code: reveal } });
    }
    env.state.reveal = 'scrolled';
    env.state.layoutReady = false;
    env.state.layoutFailed = true;
    const before = env.events.length;
    expect(
      await env.clients.navigation.scrollToParagraph(target, { expectVersion: version })
    ).toMatchObject({
      ok: false,
      failure: { code: 'layout-unavailable' },
    });
    expect(env.events.slice(before).some((event) => event.startsWith('scroll'))).toBe(false);
  });

  test('scrolls when the expected layout arrives after 1.5 seconds', async () => {
    const env = await setup();
    const clock = navigationClock();
    const version = env.session.version();
    stampSourceVersion(env.queries, 'older');
    const scroll = env.clients.navigation.scrollToParagraph(
      { story: 'body', paraId: '00000002' },
      { expectVersion: version }
    );
    await env.waiting;
    clock.advance(1500);
    expect(clock.timers.size).toBe(1);
    expect(env.events.some((event) => event.startsWith('scroll'))).toBe(false);
    stampSourceVersion(env.queries, version);
    env.publishLayout();
    expect(await scroll).toEqual({ ok: true });
    expect(env.events.filter((event) => event.startsWith('scroll'))).toHaveLength(1);
    expect(clock.timers.size).toBe(0);
    expect(env.layoutListeners.size).toBe(0);
  });

  test('waits for the target page in a partial layout', async () => {
    const env = await setup();
    const clock = navigationClock();
    env.state.partial = true;
    env.state.anchorReady = false;
    const scroll = env.clients.navigation.scrollToParagraph(
      { story: 'body', paraId: '00000002' },
      { expectVersion: env.session.version(), focus: true }
    );
    await env.waiting;
    env.publishLayout();
    expect(env.events).toEqual(['flush']);
    expect(clock.timers.size).toBe(1);
    env.state.anchorReady = true;
    env.publishLayout();
    expect(await scroll).toEqual({ ok: true });
    expect(env.events.filter((event) => event.startsWith('scroll'))).toHaveLength(1);
    expect(env.events.slice(-2)).toEqual(['sync:false:*', 'focus']);
    expect(clock.timers.size).toBe(0);
  });

  test('a complete layout with no target position returns unsupported', async () => {
    const env = await setup();
    const clock = navigationClock();
    env.state.partial = true;
    env.state.anchorReady = false;
    const scroll = env.clients.navigation.scrollToParagraph(
      { story: 'body', paraId: '00000002' },
      { expectVersion: env.session.version() }
    );
    await env.waiting;
    env.state.partial = false;
    env.publishLayout();
    expect(await scroll).toMatchObject({ ok: false, failure: { code: 'unsupported' } });
    expect(clock.timers.size).toBe(0);
  });

  test('a version change during the wait returns stale-version', async () => {
    const env = await setup();
    const clock = navigationClock();
    env.state.layoutReady = false;
    const scroll = env.clients.navigation.scrollToParagraph(
      { story: 'body', paraId: '00000002' },
      { expectVersion: env.session.version() }
    );
    await env.waiting;
    env.session.insertText({ story: 'body', paraId: '00000001', offset: 5 }, '!');
    expect(await scroll).toMatchObject({ ok: false, failure: { code: 'stale-version' } });
    expect(clock.timers.size).toBe(0);
    expect(env.layoutListeners.size).toBe(0);
    expect(env.events).toEqual(['flush']);
  });

  test('closing the host aborts a wait through the plugin lifetime', async () => {
    const env = await setup();
    const host = createDocxPluginHost({
      ...env.access,
      geometry: () => null,
      translate: (key) => key,
    });
    let initialized!: (context: DocxPluginContext<null>) => void;
    const ready = new Promise<DocxPluginContext<null>>((resolve) => (initialized = resolve));
    host.setPlugins([
      defineDocxPlugin({
        id: 'acme.review',
        createState: () => null,
        initialize: (context) => initialized(context),
      }),
    ]);
    host.open(env.session);
    const context = await ready;
    const clock = navigationClock();
    try {
      env.state.layoutReady = false;
      const scroll = context.navigation.scrollToParagraph(
        { story: 'body', paraId: '00000002' },
        { expectVersion: env.session.version(), focus: true }
      );
      await env.waiting;
      expect(clock.timers.size).toBe(1);
      host.close('unmounted');
      expect(clock.timers.size).toBe(0);
      expect(env.layoutListeners.size).toBe(0);
      expect(await scroll).toMatchObject({ ok: false, failure: { code: 'plugin-unavailable' } });
      env.state.layoutReady = true;
      env.publishLayout();
      clock.advance(30_000);
      expect(env.events).toEqual(['flush']);
    } finally {
      host.close('unmounted');
    }
  });

  test('closing, unmounting and replacement cancel the wait and its timer', async () => {
    const endings = [
      ['closed', 'plugin-unavailable'],
      ['unmounted', 'plugin-unavailable'],
      ['document-replaced', 'document-replaced'],
    ] as const;
    for (const [reason, code] of endings) {
      const env = await setup();
      const clock = navigationClock();
      env.state.layoutReady = false;
      const scroll = env.clients.navigation.scrollToParagraph(
        { story: 'body', paraId: '00000002' },
        { expectVersion: env.session.version(), focus: true }
      );
      await env.waiting;
      expect(clock.timers.size).toBe(1);
      env.state.ended = code;
      if (reason === 'unmounted') env.pagedEditorRef.current = null;
      env.lifetimeController.abort();
      expect(clock.timers.size).toBe(0);
      expect(env.layoutListeners.size).toBe(0);
      expect(await scroll).toMatchObject({ ok: false, failure: { code } });
      env.state.layoutReady = true;
      env.publishLayout();
      clock.advance(30_000);
      expect(env.events).toEqual(['flush']);
      for (const restore of restoreClocks.splice(0)) restore();
    }
  });

  test('layout and query failures end the wait early', async () => {
    for (const failure of ['layout', 'queries'] as const) {
      const env = await setup();
      const clock = navigationClock();
      env.state.partial = true;
      env.state.anchorReady = false;
      const scroll = env.clients.navigation.scrollToParagraph(
        { story: 'body', paraId: '00000002' },
        { expectVersion: env.session.version() }
      );
      await env.waiting;
      if (failure === 'layout') env.state.layoutFailed = true;
      else env.state.queryState = 'error';
      env.publishLayout();
      expect(await scroll).toMatchObject({ ok: false, failure: { code: 'layout-unavailable' } });
      expect(clock.timers.size).toBe(0);
      expect(env.events).toEqual(['flush']);
      for (const restore of restoreClocks.splice(0)) restore();
    }
  });

  test('an unavailable layout reaches the 30-second safety cap', async () => {
    const env = await setup();
    const clock = navigationClock();
    env.state.layoutReady = false;
    const scroll = env.clients.navigation.scrollToParagraph(
      { story: 'body', paraId: '00000002' },
      { expectVersion: env.session.version() }
    );
    await env.waiting;
    clock.advance(29_999);
    expect(clock.timers.size).toBe(1);
    clock.advance(1);
    expect(await scroll).toMatchObject({ ok: false, failure: { code: 'layout-unavailable' } });
    expect(clock.timers.size).toBe(0);
    expect(env.layoutListeners.size).toBe(0);
    expect(env.events).toEqual(['flush']);
  });

  test('a newer call from another context supersedes the older wait for the same plugin', async () => {
    for (const layoutArrived of [false, true]) {
      const env = await setup();
      const clock = navigationClock();
      env.state.layoutReady = false;
      const version = env.session.version();
      const older = env.clients.navigation.scrollToParagraph(
        { story: 'body', paraId: '00000002' },
        { expectVersion: version, focus: true }
      );
      await env.waiting;
      env.state.layoutReady = true;
      if (layoutArrived) env.publishLayout();
      const newer = env.createClients().navigation.scrollToParagraph(
        { story: 'body', paraId: '00000001' },
        { expectVersion: version }
      );
      expect(await newer).toEqual({ ok: true });
      expect(await older).toMatchObject({ ok: false, failure: { code: 'layout-unavailable' } });
      env.publishLayout();
      const located = resolveParagraph(env.session, { story: 'body', paraId: '00000001' });
      expect(typeof located).not.toBe('string');
      expect(env.events.filter((event) => event.startsWith('scroll'))).toEqual([
        `scroll:${typeof located === 'string' ? -1 : located.position}`,
      ]);
      expect(env.events).not.toContain('focus');
      expect(clock.timers.size).toBe(0);
      expect(env.layoutListeners.size).toBe(0);
      for (const restore of restoreClocks.splice(0)) restore();
    }
  });

  test('a read never touches the session once the plugin ended, whenever that happens', async () => {
    for (let ticks = 0; ticks < 12; ticks += 1) {
      let env!: Awaited<ReturnType<typeof setup>>;
      const touched: Array<string | null> = [];
      env = await setup({
        flush: () => {
          void (async () => {
            for (let tick = 0; tick < ticks; tick += 1) await Promise.resolve();
            env.state.ended = 'document-replaced';
          })();
        },
      });
      const read = env.session.readParagraphs.bind(env.session);
      env.session.readParagraphs = (request) => {
        touched.push(env.state.ended);
        return read(request);
      };
      const result = await env.clients.read.readParagraphs({ view: 'accepted' });
      expect(touched.every((ended) => ended === null)).toBe(true);
      if (!result.ok) expect(result.failure.code).toBe('document-replaced');
    }
  });
});

describe('plugin story reads', () => {
  const headers = { stories: ['header', 'contentControl'], view: 'accepted' } as const;

  for (const workerFallback of [false, true]) {
    test.each(['readParagraphs', 'listStories', 'readStories'] as const)(
      `%s refuses a held document ${workerFallback ? 'when a worker read falls back' : 'without a worker authority'}`,
      async (method) => {
        const env = await setup();
        const worker = routeWorker(env);
        if (workerFallback) worker.read.mockImplementation((request, main) => main(request));
        else worker.routing.mockReturnValue(null);
        env.state.viewer = true;
        const release = mock(() => { throw new Error('unexpected viewer release'); });
        workerOpenReplica.holdWorkerOpenDocument(env.session, release);
        const localReads = [
          spyOn(env.session, 'readParagraphs'),
          spyOn(env.session, 'listStories'),
          spyOn(env.session, 'readStories'),
        ];
        restoreWorkers.push(() => {
          for (const read of localReads) read.mockRestore();
        });
        const result = method === 'listStories'
          ? env.clients.read.listStories()
          : method === 'readStories'
            ? env.clients.read.readStories(headers)
            : env.clients.read.readParagraphs({ view: 'accepted' });
        expect(await result).toMatchObject({ ok: false, failure: { code: 'input-failed' } });
        for (const read of localReads) expect(read).not.toHaveBeenCalled();
        expect(worker.flush).not.toHaveBeenCalled();
        expect(worker.replica).not.toHaveBeenCalled();
        expect(release).not.toHaveBeenCalled();
      }
    );
  }

  for (const invalidated of [true, false]) {
    test.each(['readParagraphs', 'listStories', 'readStories'] as const)(
      `worker-only %s ${invalidated ? 'preserves the refusal when its read rejects after invalidation' : 'rethrows a read failure while its invocation is active'}`,
      async (method) => {
        const env = await setup();
        let reject!: (error: unknown) => void;
        const pending = new Promise<never>((_resolve, no) => { reject = no; });
        const read = mock(() => pending);
        const clients = createPluginClients(
          env.invocation,
          {
            ...env.access,
            workerRead: {
              version: read,
              readParagraphs: read,
              listStories: read,
              readStories: read,
              findText: read,
            },
          },
          () => env.state.grant,
          UNAVAILABLE_DOCX_COMMANDS
        );
        const result = method === 'listStories'
          ? clients.read.listStories()
          : method === 'readStories'
            ? clients.read.readStories(headers)
            : clients.read.readParagraphs({ view: 'accepted' });
        expect(read).toHaveBeenCalledTimes(1);
        if (invalidated) env.state.ended = 'document-replaced';
        const error = new Error('The worker read failed');
        reject(error);
        if (invalidated) {
          expect(await result).toMatchObject({ ok: false, failure: { code: 'document-replaced' } });
        } else {
          await expect(result).rejects.toBe(error);
        }
        expect(env.events).toEqual([]);
      }
    );
  }

  test('list and read stories from the session after flushing input', async () => {
    const env = await setup();
    expect(await env.clients.read.listStories()).toEqual(env.session.listStories());
    expect(await env.clients.read.readStories(headers)).toEqual(env.session.readStories(headers));
    expect(await env.clients.read.readStories(headers)).toMatchObject({
      stories: [
        { story: 'hf:rIdHeader', ok: true, paragraphs: [expect.objectContaining({ text: 'Header' })] },
        { story: 'body:sdt0', ok: true, paragraphs: [expect.objectContaining({ text: 'Locked' })] },
      ],
    });
    expect(env.events).toEqual(['flush', 'flush', 'flush']);
    expect(
      await env.clients.read.readStories({ ...headers, expectVersion: 'older' })
    ).toMatchObject({ ok: false, version: env.session.version(), failure: { code: 'stale-version' } });
  });

  test('worker story reads answer as the session would in one read each, without flushing', async () => {
    const env = await setup();
    const owner = await createYrsSession();
    sessions.push(owner);
    owner.openDocx(fixture(), true);
    const local = {
      list: await env.clients.read.listStories(),
      read: await env.clients.read.readStories(headers),
    };
    const worker = routeWorker(env);
    const list = spyOn(worker.authority, 'listStories').mockImplementation(async () => ({
      ...owner.listStories(),
      version: env.session.version(),
    }));
    const read = spyOn(worker.authority, 'readStories').mockImplementation(async (request) => {
      const result = owner.readStories(request);
      return result.ok ? { ...result, version: env.session.version() } : result;
    });
    restoreWorkers.push(() => {
      list.mockRestore();
      read.mockRestore();
    });
    expect(await env.clients.read.listStories()).toEqual(local.list);
    expect(await env.clients.read.readStories(headers)).toEqual(local.read);
    expect(list).toHaveBeenCalledTimes(1);
    expect(read).toHaveBeenCalledTimes(1);
    expect(read.mock.calls[0]?.[0]).toEqual(headers);
    expect(worker.flush).not.toHaveBeenCalled();
  });

  test('worker story reads keep the refusal of a flushed fallback', async () => {
    const env = await setup();
    const worker = routeWorker(env);
    const read = spyOn(worker.authority, 'readStories').mockImplementation((_request, main) => main());
    restoreWorkers.push(() => read.mockRestore());
    const flush = spyOn(env.editor, 'flushPendingInput').mockImplementationOnce(async () => {
      env.state.ended = 'document-replaced';
    });
    restoreWorkers.push(() => flush.mockRestore());
    expect(await env.clients.read.readStories(headers)).toMatchObject({
      ok: false,
      failure: { code: 'document-replaced' },
    });
  });
});

test('a paragraph id present twice in its story is ambiguous', () => {
  const session = {
    storyIds: () => ['body'],
    hasStory: (story: string) => story === 'body',
    paragraphIdCount: () => 2,
  } as unknown as YrsSession;
  expect(resolveParagraph(session, { story: 'body', paraId: 'dup' })).toBe('ambiguous-target');
});

test('main session plugin reads expose real style-numbered heading facts', async () => {
  const env = await setup({ numberedHeading: true });
  const expected = { paraId: '00000001', outlineLevel: 0, list: { marker: '1.', level: 0, numId: '1', format: 'decimal' } };
  const paragraphs = await env.clients.read.readParagraphs({ view: 'accepted' });
  expect(paragraphs).toEqual(env.session.readParagraphs({ view: 'accepted' }));
  expect(paragraphs).toMatchObject({ ok: true, paragraphs: expect.arrayContaining([expect.objectContaining(expected)]) });
  const stories = await env.clients.read.readStories({ stories: ['body'], view: 'accepted' });
  expect(stories).toEqual(env.session.readStories({ stories: ['body'], view: 'accepted' }));
  expect(stories).toMatchObject({ ok: true, stories: [{ story: 'body', paragraphs: expect.arrayContaining([expect.objectContaining(expected)]) }] });
});

for (const route of ['main', 'worker'] as const) {
  test(`${route} plugin reads preserve paragraph facts and shown true false and absent uses`, async () => {
    const env = await setup();
    const paragraph = { story: 'body', paraId: '00000001', text: 'Heading', atoms: [], outlineLevel: 2, list: { marker: '2.1.3', level: 2, numId: '7', format: 'decimal' } };
    const paragraphs = { ok: true as const, version: env.session.version(), view: 'original' as const, paragraphs: [paragraph, { ...paragraph, paraId: '00000002', outlineLevel: null, list: null }] };
    const stories = { ok: true as const, version: env.session.version(), view: 'original' as const, stories: [{ story: 'body', ok: true as const, paragraphs: paragraphs.paragraphs }], truncated: false };
    const listed = { ok: true as const, version: env.session.version(), stories: [{ story: 'hf:rIdHeader', kind: 'header' as const, root: 'hf:rIdHeader', uses: [{ sectionIndex: 0, variant: 'first' as const, shown: true }, { sectionIndex: 0, variant: 'default' as const, shown: false }, { sectionIndex: 1, variant: 'default' as const }] }] };
    const spies = route === 'main'
      ? [spyOn(env.session, 'readParagraphs').mockReturnValue(paragraphs), spyOn(env.session, 'readStories').mockReturnValue(stories), spyOn(env.session, 'listStories').mockReturnValue(listed)]
      : (() => {
          const worker = routeWorker(env);
          return [spyOn(worker.authority, 'readParagraphs').mockResolvedValue(paragraphs), spyOn(worker.authority, 'readStories').mockResolvedValue(stories), spyOn(worker.authority, 'listStories').mockResolvedValue(listed)];
        })();
    restoreWorkers.push(() => { for (const spy of spies) spy.mockRestore(); });
    expect(await env.clients.read.readParagraphs({ view: 'original' })).toEqual(paragraphs);
    expect(await env.clients.read.readStories({ stories: ['body'], view: 'original' })).toEqual(stories);
    expect(await env.clients.read.listStories()).toEqual(listed);
  });
}
