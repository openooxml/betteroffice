import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, beforeEach, expect, mock, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { useCallback, useRef, useState } from 'react';
import JSZip from 'jszip';
import { buildResidentRegionLayoutRequest } from '@betteroffice/docx/editor';
import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from '@betteroffice/docx/docx/rezip/parts';
import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import * as wasm from '@betteroffice/docx/yrs/wasm/index';
import * as yrs from '@betteroffice/docx/yrs';
import {
  createYrsSession,
  ResidentEngineWorkerClient,
  ResidentWorkerOutOfMemoryError,
  DocxWorkerSaveUnavailableError,
  type YrsDocxHost,
  type YrsSession,
} from '@betteroffice/docx/yrs';
import { residentWorkerFactory, type InProcessResidentWorker } from '@betteroffice/docx/yrs/__fixtures__/residentWorker';
import { createStyleResolver } from '@betteroffice/docx/styles';
import { isMacPlatform } from '../../../commands/descriptors';
import type { DocxEditorProps, DocxEditorRef, DocxEditorSaveInfo } from '../../DocxEditor';
import type { PagedEditorRef } from '../PagedEditor';
import { createCommentIdAllocator } from '../commentFactories';
import { awaitWorkerOpenReplica, requestWorkerOpenReplica, workerOpenReplicaStarted } from '../internals/workerOpenReplica';
import { workerOpenExport } from '../internals/workerOpenExport';
import { registerWorkerOpenSave, workerOpenSave } from '../internals/workerOpenSave';
import { registeredWorkerProposalAuthority, registerWorkerProposalAuthority } from '../internals/workerProposalAuthority';
import { useViewerSession } from '../internals/viewerSession';
import { useCanvasRenderer, type OpenInWorker, type WorkerOpenedDocument } from './useDisplayList';
import { useDocxCommandBinding, type DocxCommandInputs } from './useDocxCommands';
import { useDocxEditorRefApi } from './useDocxEditorRefApi';
import { useFileIO } from './useFileIO';
import { useYrsCoreSession } from './useYrsCoreSession';
import { useKeyboardShortcuts } from './useKeyboardShortcuts';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, renderHook, waitFor } = await import('@testing-library/react');
const ROOT = resolve(import.meta.dir, '../../../../../..');
const bytes = new Uint8Array(readFileSync(resolve(ROOT, 'crates/docx-edit/tests/fixtures/page-fragments/pages.docx')));
const originalWorker = globalThis.Worker;
const sessions: YrsSession[] = [];
let startWorker!: () => InProcessResidentWorker;
let compileModule: ReturnType<typeof spyOn<typeof wasm, 'editWasmModule'>>;
let workers: InProcessResidentWorker[];

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(ROOT, 'packages/docx/src/wasm/generated/edit/docx_edit_bg.wasm'))));
  startWorker = await residentWorkerFactory();
}, 30_000);
beforeEach(() => {
  compileModule = spyOn(wasm, 'editWasmModule').mockResolvedValue(new WebAssembly.Module(
    new Uint8Array([0x00, 0x61, 0x73, 0x6d, 0x01, 0x00, 0x00, 0x00])
  ));
  workers = [];
  globalThis.Worker = class {
    constructor() {
      const worker = startWorker();
      workers.push(worker);
      return worker;
    }
  } as unknown as typeof Worker;
});
afterEach(() => {
  cleanup();
  compileModule.mockRestore();
  globalThis.Worker = originalWorker;
  for (const session of sessions.splice(0)) session.destroy();
});
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

function zeroLengthBodyComment(header?: string, table = ''): Uint8Array {
  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
    'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
  const office = 'application/vnd.openxmlformats-officedocument';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const paragraph = (id: string, text: string) =>
    `<w:p w14:paraId="${id}"><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const parts: PartsMap = new Map();
  const set = (name: string, content: string) => parts.set(name, toBytes(content));
  set('[Content_Types].xml',
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${office}.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="${office}.wordprocessingml.header+xml"/><Override PartName="/word/comments.xml" ContentType="${office}.wordprocessingml.comments+xml"/></Types>`);
  set('_rels/.rels',
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`);
  set('word/_rels/document.xml.rels',
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdH1" Type="${rel}/header" Target="header1.xml"/><Relationship Id="rIdC" Type="${rel}/comments" Target="comments.xml"/></Relationships>`);
  set('word/comments.xml', `<w:comments ${ns}><w:comment w:id="1" w:author="Host" w:date="2026-09-29T12:00:00Z">` +
    paragraph('0000C001', 'Zero-length comment') + '</w:comment></w:comments>');
  set('word/header1.xml', `<w:hdr ${ns}>${header ?? paragraph('0000A001', 'Header text')}</w:hdr>`);
  set('word/document.xml', `<w:document ${ns} xmlns:r="${rel}"><w:body>` +
    '<w:p w14:paraId="0000B001"><w:commentRangeStart w:id="1"/><w:commentRangeEnd w:id="1"/>' +
    '<w:r><w:commentReference w:id="1"/><w:t>Alpha beta gamma.</w:t></w:r></w:p>' +
    paragraph('0000B002', 'Delta epsilon zeta.') + table + paragraph('0000B003', 'Eta theta iota.') +
    '<w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/></w:sectPr></w:body></w:document>');
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

async function workerOpened(
  initialViewer = true,
  workerProposals = false,
  source: Uint8Array = bytes,
  onSaveRequest?: DocxEditorProps['onSaveRequest']
) {
  let client!: ResidentEngineWorkerClient;
  const open = ResidentEngineWorkerClient.prototype.open;
  const capture = spyOn(ResidentEngineWorkerClient.prototype, 'open').mockImplementation(function (
    this: ResidentEngineWorkerClient, ...args: Parameters<ResidentEngineWorkerClient['open']>
  ) {
    client = this;
    return open.apply(this, args);
  });
  const saved: ArrayBuffer[] = [];
  const onSave = mock((buffer: ArrayBuffer, _info?: DocxEditorSaveInfo) => { saved.push(buffer); });
  const errors: Error[] = [];
  const opens: boolean[] = [];
  const bootstraps: Parameters<YrsSession['bootstrapPeer']>[] = [];
  const snapshots: Awaited<ReturnType<ResidentEngineWorkerClient['encodeVersionedState']>>[] = [];
  const flush = mock(async () => {});
  const project = mock(() => {});
  const hook = renderHook((generation: number) => {
    const [viewing, setViewing] = useState(initialViewer);
    const viewer = useViewerSession(true, viewing, generation);
    const modeRef = useRef<'viewing' | 'editing'>(viewing ? 'viewing' : 'editing');
    modeRef.current = viewing ? 'viewing' : 'editing';
    const viewerSessionRef = useRef(viewer);
    viewerSessionRef.current = viewer;
    const renderer = useCanvasRenderer(undefined, undefined, undefined, undefined, undefined, true, viewerSessionRef);
    const workerDocument = useRef<WorkerOpenedDocument | null>(null);
    const openInWorker = useCallback<OpenInWorker>(async (...args) => {
      const opened = await renderer.openInWorker(...args);
      if (opened?.encodeVersionedState) {
        const encode = opened.encodeVersionedState;
        opened.encodeVersionedState = async (prefetch) => {
          const snapshot = await encode(prefetch);
          snapshots.push(snapshot);
          return snapshot;
        };
      }
      if (opened) {
        const handOver = opened.handOver;
        opened.handOver = async (...args) => {
          const snapshot = await handOver(...args);
          snapshots.push(snapshot);
          return snapshot;
        };
      }
      workerDocument.current = opened;
      return opened;
    }, [renderer.openInWorker]);
    const [host, setHost] = useState<YrsDocxHost | null>(null);
    const [renderedFrame, setRenderedFrame] = useState<object | null>(null);
    const core = useYrsCoreSession(true, host?.document ?? null, null, source, generation, undefined, {
      onSession: (session) => {
        renderer.recordSession(session);
        const open = session.openDocx.bind(session);
        session.openDocx = (input, seed, options) => {
          opens.push(seed);
          return open(input, seed, options);
        };
        const bootstrap = session.bootstrapPeer.bind(session);
        session.bootstrapPeer = (...args) => {
          bootstraps.push(args);
          return bootstrap(...args);
        };
      },
      onHostDocument: (document) => setHost(document),
      onError: (error) => errors.push(error),
    }, {
      workerOpen: {
        openInWorker,
        renderedFrame,
        pendingCompletion: renderer.pendingCompletion,
        workerProposals,
        viewer,
        onWorkerRevisions: () => {},
      },
    });
    const pagedEditorRef = useRef<PagedEditorRef | null>(null);
    pagedEditorRef.current = core.session ? {
      getYrsSession: () => core.session,
      isWorkerViewer: () => viewer,
      isFocused: () => true,
      flushPendingInput: async () => {
        if (!viewer) await awaitWorkerOpenReplica(core.session!);
        await flush();
      },
      syncYrsInputState: (_sync: boolean, stories: string[]) => core.publishDirectInput(stories),
      getDocument: () => {
        project();
        return core.documentFromYrs();
      },
    } as unknown as PagedEditorRef : null;
    const io = useFileIO({
      pagedEditorRef,
      viewerSession: viewer,
      resolveImage: () => null,
      comments: host?.document.package.document.comments ?? [],
      documentName: undefined,
      onSave,
      onSaveRequest,
      downloadOnSave: false,
      onOpen: undefined,
      onError: (error) => errors.push(error),
      onPrint: undefined,
      onDocumentNameChange: undefined,
      loadBuffer: async () => {},
      focusActiveEditor: () => {},
    });
    const { controller } = useDocxCommandBinding({
      pagedEditorRef,
      session: core.session,
      document: host?.document ?? null,
      viewerSession: viewer,
      readOnly: viewing,
      mode: viewing ? 'viewing' : 'editing',
      experimentalWorkerOpen: true,
      bridgeRef: { current: {
        session: () => core.session,
        rootStory: () => 'body',
        hasPendingInput: () => false,
        hasSelection: () => false,
        toolbarSelection: () => null,
        selectedImage: () => null,
        subscribe: () => () => {},
        runAfterPendingInput: () => { throw new Error('Save must not wait in the input queue'); },
      } },
      save: io.handleDownloadDocument,
    } as unknown as DocxCommandInputs);
    useKeyboardShortcuts({
      commands: controller,
      pagedEditorRef,
      disableFindReplaceShortcuts: true,
      tableSelection: { state: { tableIndex: null } } as never,
    });
    const ref = useRef<DocxEditorRef>(null);
    const allowHostProposalsRef = useRef(false);
    useDocxEditorRefApi({
      ref,
      experimentalWorkerOpen: true,
      viewerSession: viewer,
      document: host?.document ?? null,
      documentFromYrs: core.documentFromYrs,
      historyStateRef: { current: host?.document ?? null },
      pagedEditorRef,
      handleSave: io.handleSave,
      zoom: 1,
      setZoom: () => {},
      scrollPageInfo: { currentPage: 1, totalPages: 1, visible: true },
      loadParsedDocument: () => {},
      loadBuffer: async () => {},
      comments: host?.document.package.document.comments ?? [],
      setComments: () => {},
      setShowCommentsSidebar: () => {},
      contentChangeSubscribersRef: { current: new Set() },
      selectionChangeSubscribersRef: { current: new Set() },
      getCachedStyleResolver: createStyleResolver,
      commentIdAllocator: createCommentIdAllocator(),
      commands: controller.store,
      modeRef,
      allowHostProposalsRef,
      hostSearch: {
        search: async () => ({ query: '', options: { caseSensitive: false }, total: 0, current: -1 }),
        searchNext: () => null,
        searchPrevious: () => null,
        searchGoTo: () => null,
        clearSearch: () => {},
        getSearchState: () => null,
        onSearchChange: () => () => {},
      },
    });
    return { core, io, pagedEditorRef, ref, host, setHost, controller, workerDocument, renderer, setRenderedFrame, allowHostProposalsRef, setViewing };
  }, { initialProps: 1 });
  try {
    await waitFor(() => expect(hook.result.current.core.session).not.toBeNull());
  } finally {
    capture.mockRestore();
  }
  const session = hook.result.current.core.session!;
  return { hook, session, client, worker: workers.at(-1)!, saved, onSave, errors, opens, bootstraps, snapshots, flush, project };
}

function expectPeerBootstrap(opened: Awaited<ReturnType<typeof workerOpened>>) {
  expect(opened.opens).toEqual([]);
  expect(opened.bootstraps).toHaveLength(1);
  const snapshot = opened.snapshots.at(-1);
  if (!snapshot || snapshot.metadata === undefined) throw new Error('Expected captured worker state and peer metadata');
  expect(opened.bootstraps[0]![0]).toBe(snapshot.state);
  expect(opened.bootstraps[0]![1]).toBe(snapshot.metadata);
}

async function layOut(opened: Awaited<ReturnType<typeof workerOpened>>) {
  const metadata = await createYrsSession({});
  sessions.push(metadata);
  metadata.registerFont(new Uint8Array(readFileSync(resolve(ROOT, 'crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'))));
  metadata.adoptResidentWorkerLayout!(JSON.stringify({
    bodyStory: 'body',
    regions: { sections: [{ sectionId: 'main', properties: {} }] },
    measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' } },
    renderEnv: {},
  }));
  await opened.client.bootstrap(
    { ...metadata.residentWorkerSnapshot()!, workerAuthoritative: true },
    '{}',
    { opened: true, layoutExtras: '{}' }
  );
}

test.each(['save', 'download', 'ref'] as const)('viewer %s saves in the worker without starting its replica', async (kind) => {
  const opened = await workerOpened();
  const { io, ref } = opened.hook.result.current;
  const save = spyOn(opened.hook.result.current.workerDocument.current!, 'save');
  const buffer = kind === 'ref' ? await ref.current!.save()
    : kind === 'download' ? await io.handleDownloadDocument() : await io.handleSave();
  expect(kind === 'download' ? buffer : buffer instanceof ArrayBuffer).toBe(kind === 'download' ? 'saved' : true);
  expect(opened.worker.requests.filter((type) => type === 'save')).toHaveLength(1);
  expect(opened.worker.requests).not.toContain('encodeState');
  expect(workerOpenReplicaStarted(opened.session)).toBe(false);
  expect(opened.flush).not.toHaveBeenCalled();
  expect(opened.project).not.toHaveBeenCalled();
  expect(opened.opens).toEqual([]);
  expect(opened.saved).toHaveLength(1);
  expect(opened.errors).toEqual([]);
  expect(save.mock.calls[0]![0]).not.toHaveProperty('stories');
  expect(save.mock.calls[0]![1]).toBeUndefined();
  save.mockRestore();
});

test.each(['worker', 'loaded copy'] as const)('an editor switched to viewing preserves body comment markers after a %s header proposal and margin change', async (owner) => {
  const opened = await workerOpened(true, true, zeroLengthBodyComment());
  await layOut(opened);
  act(() => opened.hook.result.current.setRenderedFrame({}));
  await waitFor(() => expect(opened.hook.result.current.core.workerProposalsReady).toBe(true));
  opened.hook.result.current.allowHostProposalsRef.current = true;
  const propose = async () => {
    await act(async () => {
      expect(await opened.hook.result.current.ref.current!.proposeChanges({
        expectVersion: opened.session.version(),
        proposals: [{
          id: 'header-proposal',
          paragraph: {
            kind: 'persisted', story: { kind: 'header', partUri: '/word/header1.xml' }, paraId: '0000A001',
          },
          suggest: { author: 'Host', date: '2026-09-29T12:00:00Z' },
          op: 'replaceText', search: 'Header', replaceWith: 'Changed header',
        }],
      })).toMatchObject({
        ok: true,
        snapshot: { proposals: [{ changed: true, paragraph: { story: 'hf:rIdH1' } }] },
      });
    });
  };
  if (owner === 'worker') await propose();
  act(() => opened.hook.result.current.setViewing(false));
  await act(async () => { await requestWorkerOpenReplica(opened.session); });
  act(() => opened.hook.result.current.setViewing(true));
  expect(opened.hook.result.current.core.replicaReady).toBe(true);
  expect(opened.hook.result.current.pagedEditorRef.current!.isWorkerViewer()).toBe(false);
  expect(opened.session.listComments()).toEqual([]);
  if (owner === 'loaded copy') await propose();
  const body = opened.hook.result.current.host!.document.package.document;
  body.finalSectionProperties = { ...body.finalSectionProperties, marginTop: 2000 };
  const posted = opened.worker.requests.length;
  const flushed = opened.flush.mock.calls.length;
  const save = spyOn(opened.hook.result.current.workerDocument.current!, 'save');
  const clientSave = spyOn(opened.client, 'save');
  try {
    const buffer = await opened.hook.result.current.io.handleSave();
    expect(buffer).toBeInstanceOf(ArrayBuffer);
    expect(save.mock.calls).toHaveLength(1);
    expect(save.mock.calls[0]![0].stories).toEqual(['hf:rIdH1']);
    expect(save.mock.calls[0]![1]).toBe(opened.session);
    expect(clientSave.mock.calls[0]![0].stateVector).toBeInstanceOf(Uint8Array);
    const zip = await JSZip.loadAsync(buffer!);
    const xml = await zip.file('word/document.xml')!.async('string');
    expect(xml).toMatch(/<w:commentRangeStart\b[^>]*\bw:id="1"/);
    expect(xml).toMatch(/<w:commentRangeEnd\b[^>]*\bw:id="1"/);
    expect(xml).toContain('w:top="2000"');
    expect(await zip.file('word/header1.xml')!.async('string')).toContain('Changed header');
    expect(await zip.file('word/comments.xml')!.async('string')).toMatch(/<w:comment\b[^>]*\bw:id="1"/);
    expect(opened.flush.mock.calls).toHaveLength(flushed + 1);
    expect(opened.worker.requests.slice(posted)).not.toContain('encodeState');
    expect(opened.session.encodeStateVector()).toEqual(opened.worker.sessions[0]!.encodeStateVector());
    expectPeerBootstrap(opened);
    expect(opened.project).not.toHaveBeenCalled();
    expect(opened.errors).toEqual([]);
  } finally {
    clientSave.mockRestore();
    save.mockRestore();
  }
});

test.each(['command', 'shortcut'] as const)('viewer %s saves through the worker without starting the replica', async (kind) => {
  const opened = await workerOpened();
  if (kind === 'command') {
    expect(await opened.hook.result.current.controller.store.execute('save', null)).toEqual({ ok: true, status: 'executed' });
  } else {
    act(() => window.document.dispatchEvent(new KeyboardEvent('keydown', {
      key: 's', cancelable: true, ...(isMacPlatform() ? { metaKey: true } : { ctrlKey: true }),
    })));
    await waitFor(() => expect(opened.saved).toHaveLength(1));
  }
  expect(opened.worker.requests).toContain('save');
  expect(opened.worker.requests).not.toContain('encodeState');
  expect(workerOpenReplicaStarted(opened.session)).toBe(false);
  expect(opened.flush).not.toHaveBeenCalled();
  expect(opened.project).not.toHaveBeenCalled();
  expect(opened.errors).toEqual([]);
});

test('viewer save posts after a queued proposal call', async () => {
  const opened = await workerOpened();
  await layOut(opened);
  const authority = registerWorkerProposalAuthority(opened.session, opened.hook.result.current.workerDocument.current!, {
    current: () => true,
    laidOut: async () => {},
    relayout: () => {},
    adopted: () => {},
    handedOver: () => {},
    contentChanged: () => {},
  });
  await authority.initialize();
  const posted = opened.worker.requests.length;
  opened.worker.hold();
  const proposal = authority.propose({ expectVersion: opened.session.version(), proposals: [] }, async () => {
    throw new Error('Unexpected main proposal');
  });
  const saving = opened.hook.result.current.io.handleSave();
  await waitFor(() => expect(opened.worker.requests.slice(posted)).toEqual(['proposal']));
  opened.worker.release();
  await proposal;
  expect(await saving).toBeInstanceOf(ArrayBuffer);
  expect(opened.worker.requests.slice(posted)).toEqual(['proposal', 'save', 'proposal']);
  expect(workerOpenReplicaStarted(opened.session)).toBe(false);
  expect(opened.flush).not.toHaveBeenCalled();
  expect(opened.project).not.toHaveBeenCalled();
});

test('an editor with an unloaded peer saves without hydrating', async () => {
  const opened = await workerOpened(false);
  expect(await opened.hook.result.current.ref.current!.save()).toBeInstanceOf(ArrayBuffer);
  expect(workerOpenReplicaStarted(opened.session)).toBe(false);
  expect(opened.worker.requests).not.toContain('encodeState');
  expect(opened.flush).not.toHaveBeenCalled();
  expect(opened.project).not.toHaveBeenCalled();
  expect(opened.errors).toEqual([]);
});

test('a save without the editing copy clears the editor\'s save marks for the next editor save', async () => {
  const opened = await workerOpened(true, true);
  await layOut(opened);
  act(() => opened.hook.result.current.setRenderedFrame({}));
  await waitFor(() => expect(opened.hook.result.current.core.workerProposalsReady).toBe(true));
  expect(workerOpenReplicaStarted(opened.session)).toBe(false);
  expect(opened.hook.result.current.core.replicaReady).toBe(false);
  expect(opened.session.storyIds()).toEqual([]);
  expect(opened.opens).toEqual([]);
  const authority = registeredWorkerProposalAuthority(opened.session)!;
  const identities = await authority.paragraphIdentities(async () => {
    throw new Error('Unexpected main paragraph identities');
  });
  const story = 'hf:rIdHeader1';
  const paragraph = identities.paragraphs.find((identity) => identity.session?.story === story)!.session!;
  expect(paragraph.story).not.toBe('body');
  await act(async () => {
    expect(await authority.propose({
      expectVersion: opened.session.version(),
      proposals: [{
        id: 'header-proposal', paragraph,
        suggest: { author: 'Host', date: '2026-09-29T12:00:00Z' },
        op: 'insertText', at: 'start', text: 'Worker header ',
      }],
    }, async () => {
      throw new Error('Unexpected main proposal');
    })).toMatchObject({
      ok: true,
      snapshot: { proposals: [{ changed: true, paragraph: { story } }] },
    });
  });
  expect(authority.holdsCommittedWorkerState()).toBe(true);
  const save = spyOn(opened.hook.result.current.workerDocument.current!, 'save');
  try {
    expect(workerOpenReplicaStarted(opened.session)).toBe(false);
    expect(await opened.hook.result.current.io.handleSave()).toBeInstanceOf(ArrayBuffer);
    expect(save.mock.calls).toHaveLength(1);
    expect(save.mock.calls[0]![0]).not.toHaveProperty('stories');
    expect(save.mock.calls[0]![1]).toBeUndefined();
    expect(workerOpenReplicaStarted(opened.session)).toBe(false);
    expect(opened.worker.requests).not.toContain('encodeState');
    expect(opened.flush).not.toHaveBeenCalled();
    act(() => opened.hook.result.current.setViewing(false));
    await act(async () => { await requestWorkerOpenReplica(opened.session); });
    expect(opened.hook.result.current.core.replicaReady).toBe(true);
    expectPeerBootstrap(opened);
    expect(await opened.hook.result.current.io.handleSave()).toBeInstanceOf(ArrayBuffer);
    expect(save.mock.calls).toHaveLength(2);
    expect(save.mock.calls[1]![0].stories).toEqual([]);
    expect(save.mock.calls[1]![1]).toBe(opened.session);
    expect(opened.project).not.toHaveBeenCalled();
    expect(opened.errors).toEqual([]);
  } finally {
    save.mockRestore();
  }
});

test('an editor flushes its loaded peer and posts its diff immediately before save', async () => {
  const opened = await workerOpened(false);
  await act(async () => { await requestWorkerOpenReplica(opened.session); });
  opened.flush.mockImplementation(async () => {
    const first = opened.session.paragraphs('body')[0]!;
    opened.session.insertText({ story: 'body', paraId: first.paraId, offset: 0 }, 'Peer edit ');
    opened.hook.result.current.core.publishDirectInput('body');
  });
  const posted = opened.worker.requests.length;
  const save = spyOn(opened.hook.result.current.workerDocument.current!, 'save');
  const buffer = await opened.hook.result.current.io.handleSave();
  expect(buffer).toBeInstanceOf(ArrayBuffer);
  expect(opened.worker.requests.slice(posted)).toEqual(['applyUpdate', 'save']);
  const zip = await JSZip.loadAsync(buffer!);
  expect(await zip.file('word/document.xml')!.async('string')).toContain('Peer edit ');
  expect(opened.flush).toHaveBeenCalledTimes(1);
  expect(opened.project).not.toHaveBeenCalled();
  expect(opened.errors).toEqual([]);
  expect(save.mock.calls[0]![0].stories).toEqual(['body']);
  opened.flush.mockImplementation(async () => {});
  await opened.hook.result.current.io.handleSave();
  expect(save.mock.calls[1]![0].stories).toEqual([]);
  save.mockRestore();
});

test('a worker save keeps body edits already projected by getDocument', async () => {
  const opened = await workerOpened(false);
  await act(async () => { await requestWorkerOpenReplica(opened.session); });
  const { core, pagedEditorRef, io, workerDocument } = opened.hook.result.current;
  const body = opened.session.paragraphs('body')[0]!;
  opened.session.insertText({ story: 'body', paraId: body.paraId, offset: 0 }, 'Body edit ');
  core.publishDirectInput('body');
  const projected = pagedEditorRef.current!.getDocument();
  expect(projected).not.toBeNull();
  expect(JSON.stringify(projected!.package.document.content)).toContain('Body edit ');
  const story = 'hf:rIdHeader1';
  const header = opened.session.paragraphs(story)[0]!;
  opened.session.insertText({ story, paraId: header.paraId, offset: 0 }, 'Header edit ');
  core.publishDirectInput(story);
  const save = spyOn(workerDocument.current!, 'save');
  try {
    const buffer = await io.handleSave();
    expect(buffer).toBeInstanceOf(ArrayBuffer);
    const zip = await JSZip.loadAsync(buffer!);
    expect(await zip.file('word/document.xml')!.async('string')).toContain('Body edit ');
    expect(await zip.file('word/header1.xml')!.async('string')).toContain('Header edit ');
    expect(save.mock.calls[0]![0].stories).toEqual(['body', story]);
    expect(opened.errors).toEqual([]);
  } finally {
    save.mockRestore();
  }
});

test.each(['getDocument', 'fallback'] as const)('%s keeps body edits after a worker save and a header edit', async (kind) => {
  const opened = await workerOpened(false);
  await act(async () => { await requestWorkerOpenReplica(opened.session); });
  const { core, pagedEditorRef, io } = opened.hook.result.current;
  expect(pagedEditorRef.current!.getDocument()).not.toBeNull();
  const body = opened.session.paragraphs('body')[0]!;
  opened.session.insertText({ story: 'body', paraId: body.paraId, offset: 0 }, 'Body edit ');
  core.publishDirectInput('body');
  const saved = await io.handleSave();
  expect(saved).toBeInstanceOf(ArrayBuffer);
  const first = await JSZip.loadAsync(saved!);
  expect(await first.file('word/document.xml')!.async('string')).toContain('Body edit ');
  const story = 'hf:rIdHeader1';
  const header = opened.session.paragraphs(story)[0]!;
  opened.session.insertText({ story, paraId: header.paraId, offset: 0 }, 'Header edit ');
  core.publishDirectInput(story);
  if (kind === 'getDocument') {
    const projected = pagedEditorRef.current!.getDocument();
    expect(projected).not.toBeNull();
    expect(JSON.stringify(projected!.package.document.content)).toContain('Body edit ');
    expect(JSON.stringify(projected!.package.headers?.get('rIdHeader1')?.content)).toContain('Header edit ');
  } else {
    registerWorkerOpenSave(opened.session, {
      available: () => false,
      save: async () => { throw new Error('Unexpected worker save'); },
    });
    const buffer = await io.handleSave();
    expect(buffer).toBeInstanceOf(ArrayBuffer);
    const zip = await JSZip.loadAsync(buffer!);
    expect(await zip.file('word/document.xml')!.async('string')).toContain('Body edit ');
    expect(await zip.file('word/header1.xml')!.async('string')).toContain('Header edit ');
  }
  expect(opened.errors).toEqual([]);
});

test('a worker save after getDocument with no later edit projects every story', async () => {
  const opened = await workerOpened(false);
  await act(async () => { await requestWorkerOpenReplica(opened.session); });
  const { core, pagedEditorRef, io, workerDocument } = opened.hook.result.current;
  const body = opened.session.paragraphs('body')[0]!;
  opened.session.insertText({ story: 'body', paraId: body.paraId, offset: 0 }, 'Body edit ');
  core.publishDirectInput('body');
  expect(pagedEditorRef.current!.getDocument()).not.toBeNull();
  const save = spyOn(workerDocument.current!, 'save');
  try {
    const buffer = await io.handleSave();
    expect(save.mock.calls[0]![0].stories).toEqual([]);
    const zip = await JSZip.loadAsync(buffer!);
    expect(await zip.file('word/document.xml')!.async('string')).toContain('Body edit ');
    expect(opened.errors).toEqual([]);
  } finally {
    save.mockRestore();
  }
});

test('an unavailable worker save preserves peer stories for the main-thread fallback', async () => {
  const opened = await workerOpened(false);
  await act(async () => { await requestWorkerOpenReplica(opened.session); });
  opened.hook.result.current.core.publishDirectInput('body');
  const save = spyOn(opened.hook.result.current.workerDocument.current!, 'save')
    .mockRejectedValue(new DocxWorkerSaveUnavailableError('No source package'));
  const project = spyOn(yrs, 'yrsToDocument');
  try {
    expect(await opened.hook.result.current.io.handleSave()).toBeInstanceOf(ArrayBuffer);
    expect(save.mock.calls[0]![0].stories).toEqual(['body']);
    expect(project.mock.calls[0]![2]?.storyIds).toEqual(new Set(['body']));
    expect(opened.errors).toEqual([]);
  } finally {
    save.mockRestore();
    project.mockRestore();
  }
});

test('a worker save retains peer edits marked while its response is pending', async () => {
  const opened = await workerOpened(false);
  await act(async () => { await requestWorkerOpenReplica(opened.session); });
  const core = opened.hook.result.current.core;
  core.publishDirectInput('body');
  const save = spyOn(opened.hook.result.current.workerDocument.current!, 'save');
  const saver = workerOpenSave(opened.session)!;
  opened.worker.hold();
  const pending = saver.save([], opened.session);
  try {
    await waitFor(() => expect(opened.worker.requests).toContain('save'));
    const paragraph = opened.session.paragraphs('body')[0]!;
    opened.session.insertText({ story: 'body', paraId: paragraph.paraId, offset: 0 }, 'Later edit ');
    core.publishDirectInput('body');
    opened.worker.release();
    await pending;
    const buffer = await saver.save([], opened.session);
    expect(save.mock.calls[1]![0].stories).toEqual(['body']);
    expect(await (await JSZip.loadAsync(buffer)).file('word/document.xml')!.async('string')).toContain('Later edit ');
    await saver.save([], opened.session);
    expect(save.mock.calls[2]![0].stories).toEqual([]);
  } finally {
    opened.worker.release();
    save.mockRestore();
  }
});

test('a hydrated editor exports through its peer after snapshot-only worker recovery', async () => {
  const opened = await workerOpened(false);
  await act(async () => { await requestWorkerOpenReplica(opened.session); });
  const font = opened.session.registerFont(new Uint8Array(readFileSync(resolve(ROOT, 'crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'))));
  const inputs = buildResidentRegionLayoutRequest(opened.hook.result.current.host!.document, 24, {});
  const requirements = JSON.parse(opened.session.layoutFontRequirementsJson(JSON.stringify(inputs))) as Array<{ key: string }>;
  inputs.measurement = {
    fontChains: Object.fromEntries(requirements.map(({ key }) => [key, [font]])),
    defaults: { fontSize: 11, fontFamily: 'Calibri' },
    compat: { noLeading: false, doNotExpandShiftReturn: false },
    authoritativeShaping: true,
  };
  const request = JSON.stringify(inputs);
  const bindEditor = () => Object.assign(opened.hook.result.current.pagedEditorRef.current!, {
    getLayoutRequest: () => request,
    relayout: () => { opened.session.layoutDocumentWithRegionsRetainedJson(request); },
  });
  const peerExport = spyOn(opened.session, 'exportStructuredWithPagesFor');
  const warnings = spyOn(console, 'warn').mockImplementation(() => {});
  const failure = spyOn(opened.client, 'sync').mockRejectedValue(new ResidentWorkerOutOfMemoryError('out of memory', []));
  try {
    await act(async () => {
      const layout = await opened.hook.result.current.renderer.layoutInWorker(opened.session, request);
      expect(layout).not.toBeNull();
      if (layout?.complete) expect(await layout.complete).not.toBeNull();
    });
    bindEditor();
    expect(workerOpenExport(opened.session)).not.toBeNull();
    const first = await opened.hook.result.current.ref.current!.exportStructuredWithPages({ revisionView: 'markup' });
    if (!first.ok) throw new Error(first.failure.message);
    expect(first.content.structured.diagnostics.some(({ code }) => code === 'provenance-unavailable')).toBe(false);
    expect(opened.worker.requests).toContain('documentRead');
    expect(peerExport).not.toHaveBeenCalled();
    await act(async () => {
      const layout = await opened.hook.result.current.renderer.layoutInWorker(opened.session, request);
      expect(layout).not.toBeNull();
      if (layout?.complete) expect(await layout.complete).not.toBeNull();
    });
    const replacement = workers.at(-1)!;
    expect(replacement).not.toBe(opened.worker);
    expect(replacement.requests).toContain('bootstrap');
    expect(replacement.requests).not.toContain('open');
    expect(workerOpenExport(opened.session)).toBeNull();
    bindEditor();
    const posted = replacement.requests.length;
    expect((await opened.hook.result.current.ref.current!.exportStructuredWithPages({ revisionView: 'markup' })).ok).toBe(true);
    expect(peerExport).toHaveBeenCalledWith({ revisionView: 'markup' }, request);
    expect(replacement.requests).toHaveLength(posted);
    expect(opened.errors).toEqual([]);
  } finally {
    failure.mockRestore();
    warnings.mockRestore();
    peerExport.mockRestore();
  }
});

test('an editor integrates saved paragraph ID claims before later worker proposals', async () => {
  const opened = await workerOpened(false);
  await act(async () => { await requestWorkerOpenReplica(opened.session); });
  await layOut(opened);
  let paraId!: string;
  let beforeSave!: Uint8Array;
  const origins: string[] = [];
  let unsubscribe = () => {};
  opened.flush.mockImplementation(async () => {
    const first = opened.session.paragraphs('body')[0]!;
    paraId = opened.session.splitParagraph({ story: 'body', paraId: first.paraId, offset: 0 }).secondParaId;
    opened.session.insertText({ story: 'body', paraId, offset: 0 }, 'Peer claim ');
    opened.hook.result.current.core.publishDirectInput('body');
    beforeSave = opened.session.encodeStateVector();
    unsubscribe = opened.session.onUpdate((_update, origin) => origins.push(origin));
  });
  try {
    await act(async () => {
      expect(await opened.hook.result.current.io.handleSave()).toBeInstanceOf(ArrayBuffer);
    });
  } finally {
    unsubscribe();
  }
  expect(origins.length).toBeGreaterThan(0);
  expect(new Set(origins)).toEqual(new Set(['remote']));
  const saveIndex = opened.worker.requests.lastIndexOf('save');
  expect(saveIndex).toBeGreaterThanOrEqual(0);
  expect(opened.worker.requests.slice(saveIndex + 1)).not.toContain('applyUpdate');
  expect(opened.session.encodeStateVector()).not.toEqual(beforeSave);
  expect(opened.session.encodeStateVector()).toEqual(opened.worker.sessions[0]!.encodeStateVector());
  const paragraph = opened.session.paragraphIdentities().paragraphs
    .find((identity) => identity.session?.paraId === paraId)!.persisted!;
  const initial = await opened.client.proposal({ kind: 'snapshot' });
  const proposed = await opened.client.proposal({
    kind: 'propose',
    request: {
      expectVersion: initial.mirror.version,
      proposals: [{
        id: 'after-save', paragraph,
        suggest: { author: 'Host', date: '2026-09-29T12:00:00Z' },
        op: 'replaceText', search: 'Peer claim ', replaceWith: 'Worker proposal ',
      }],
    },
  });
  expect(proposed.result?.ok).toBe(true);
  expect(proposed.updates.length).toBeGreaterThan(0);
  await act(async () => {
    for (const update of proposed.updates) opened.session.applyUpdate(update);
  });
  expect(opened.session.encodeStateVector()).toEqual(opened.worker.sessions[0]!.encodeStateVector());
  expect(opened.session.readParagraphs({ story: 'body', paraIds: [paraId], view: 'accepted' }))
    .toMatchObject({ ok: true, paragraphs: [{ text: expect.stringContaining('Worker proposal ') }] });
  expect(opened.errors).toEqual([]);
});

test('a loaded peer with an empty diff posts only save', async () => {
  const opened = await workerOpened(false);
  await act(async () => { await requestWorkerOpenReplica(opened.session); });
  const posted = opened.worker.requests.length;
  expect(await opened.hook.result.current.io.handleSave()).toBeInstanceOf(ArrayBuffer);
  expect(opened.worker.requests.slice(posted)).toEqual(['save']);
});

test('an editor switched to viewing waits for its in-flight editing copy before saving', async () => {
  const opened = await workerOpened(false);
  const save = spyOn(opened.hook.result.current.workerDocument.current!, 'save');
  opened.worker.hold();
  try {
    const ready = requestWorkerOpenReplica(opened.session);
    await waitFor(() => expect(opened.worker.requests).toContain('encodeState'));
    expect(workerOpenReplicaStarted(opened.session)).toBe(true);
    expect(opened.hook.result.current.core.replicaReady).toBe(false);
    act(() => opened.hook.result.current.setViewing(true));
    const saving = opened.hook.result.current.io.handleSave();
    expect(opened.worker.requests).not.toContain('save');
    expect(opened.flush).not.toHaveBeenCalled();
    await act(async () => {
      opened.worker.release();
      await ready;
      expect(await saving).toBeInstanceOf(ArrayBuffer);
    });
    expect(save.mock.calls[0]![0].stories).toEqual([]);
    expect(save.mock.calls[0]![1]).toBe(opened.session);
    expect(opened.flush).toHaveBeenCalledTimes(1);
    expect(opened.errors).toEqual([]);
  } finally {
    opened.worker.release();
    save.mockRestore();
  }
});

test('a viewer switched to editing during a save request flushes its loaded peer before saving', async () => {
  let resolveRequest!: (proceed: boolean) => void;
  const request = new Promise<boolean>((resolve) => { resolveRequest = resolve; });
  const onSaveRequest = mock(() => request);
  const opened = await workerOpened(true, false, bytes, onSaveRequest);
  const save = spyOn(opened.hook.result.current.workerDocument.current!, 'save');
  try {
    const saving = opened.hook.result.current.io.handleDownloadDocument();
    await waitFor(() => expect(onSaveRequest).toHaveBeenCalledTimes(1));
    act(() => opened.hook.result.current.setViewing(false));
    await act(async () => { await requestWorkerOpenReplica(opened.session); });
    await waitFor(() => expect(opened.hook.result.current.core.replicaReady).toBe(true));
    expect(opened.hook.result.current.core.session).toBe(opened.session);
    expect(save).not.toHaveBeenCalled();
    await act(async () => {
      resolveRequest(true);
      expect(await saving).toBe('saved');
    });
    expect(save.mock.calls).toHaveLength(1);
    expect(save.mock.calls[0]![1]).toBe(opened.session);
    expect(opened.flush).toHaveBeenCalledTimes(1);
    expect(opened.saved).toHaveLength(1);
    expect(opened.errors).toEqual([]);
  } finally {
    resolveRequest(false);
    save.mockRestore();
  }
});

test('an editor waits for an in-flight peer load before flushing and saving', async () => {
  const opened = await workerOpened(false);
  opened.worker.hold();
  const ready = requestWorkerOpenReplica(opened.session);
  await waitFor(() => expect(opened.worker.requests).toContain('encodeState'));
  const saving = opened.hook.result.current.io.handleSave();
  expect(opened.worker.requests).not.toContain('save');
  expect(opened.flush).not.toHaveBeenCalled();
  await act(async () => {
    opened.worker.release();
    await ready;
    expect(await saving).toBeInstanceOf(ArrayBuffer);
  });
  expect(opened.flush).toHaveBeenCalledTimes(1);
  expect(opened.project).not.toHaveBeenCalled();
  expect(opened.errors).toEqual([]);
});

test.each([true, false])('worker save unavailable with viewer=%s (a viewer reports it and never requests its copy)', async (viewer) => {
  const opened = await workerOpened(viewer);
  registerWorkerOpenSave(opened.session, {
    available: () => true,
    save: async () => { throw new DocxWorkerSaveUnavailableError('No source package'); },
  });
  const buffer = await opened.hook.result.current.io.handleSave();
  if (viewer) {
    expect(buffer).toBeNull();
    expect(opened.errors).toEqual([expect.any(DocxWorkerSaveUnavailableError)]);
    expect(opened.saved).toEqual([]);
    expect(opened.project).not.toHaveBeenCalled();
    expect(opened.opens).toEqual([]);
    expect(workerOpenReplicaStarted(opened.session)).toBe(false);
  } else {
    expect(buffer).toBeInstanceOf(ArrayBuffer);
    expect(opened.errors).toEqual([]);
    expectPeerBootstrap(opened);
    expect(opened.project).toHaveBeenCalledTimes(1);
    expect(opened.saved).toEqual([buffer!]);
  }
});

test('an editor without a live worker uses its main-thread peer', async () => {
  const opened = await workerOpened(false);
  await act(async () => { await requestWorkerOpenReplica(opened.session); });
  registerWorkerOpenSave(opened.session, {
    available: () => false,
    save: async () => { throw new Error('Unexpected worker save'); },
  });
  expect(await opened.hook.result.current.io.handleSave()).toBeInstanceOf(ArrayBuffer);
  expect(opened.worker.requests).not.toContain('save');
  expect(opened.project).toHaveBeenCalledTimes(1);
  expect(opened.errors).toEqual([]);
});

test('a queued editor save falls back to its loaded copy when the worker fails during the preceding save', async () => {
  const opened = await workerOpened(false, false, zeroLengthBodyComment());
  await act(async () => { await requestWorkerOpenReplica(opened.session); });
  const story = 'hf:rIdH1';
  opened.session.insertText({ story, paraId: '0000A001', offset: 0 }, 'Unsaved header ');
  opened.hook.result.current.core.publishDirectInput(story);
  const body = opened.hook.result.current.host!.document.package.document;
  body.finalSectionProperties = { ...body.finalSectionProperties, marginTop: 2000 };
  const saver = workerOpenSave(opened.session)!;
  const queued = spyOn(saver, 'save');
  const save = spyOn(opened.hook.result.current.workerDocument.current!, 'save');
  opened.worker.hold();
  try {
    const first = opened.hook.result.current.io.handleSave();
    const second = opened.hook.result.current.io.handleSave();
    await waitFor(() => {
      expect(queued.mock.calls).toHaveLength(2);
      expect(save.mock.calls).toHaveLength(1);
      expect(opened.worker.requests.filter((type) => type === 'save')).toHaveLength(1);
    });
    expect(saver.available()).toBe(true);
    opened.worker.onerror?.({ message: 'Worker stopped', preventDefault() {} } as ErrorEvent);
    expect(saver.available()).toBe(false);
    expect(await first).toBeNull();
    const buffer = await second;
    expect(buffer).toBeInstanceOf(ArrayBuffer);
    expect(save.mock.calls).toHaveLength(1);
    expect(opened.project).toHaveBeenCalledTimes(1);
    expect(opened.saved).toEqual([buffer!]);
    expect(opened.errors.map((error) => error.message)).toEqual(['Document worker failed: Worker stopped']);
    const zip = await JSZip.loadAsync(buffer!);
    const xml = await zip.file('word/document.xml')!.async('string');
    expect(xml).toMatch(/<w:commentRangeStart\b[^>]*\bw:id="1"/);
    expect(xml).toMatch(/<w:commentRangeEnd\b[^>]*\bw:id="1"/);
    expect(xml).toContain('w:top="2000"');
    expect(await zip.file('word/header1.xml')!.async('string')).toContain('Unsaved header ');
    expectPeerBootstrap(opened);
  } finally {
    opened.worker.release();
    save.mockRestore();
    queued.mockRestore();
  }
});

test('a viewer with a main-thread selection surface still refuses a missing worker', async () => {
  const opened = await workerOpened();
  opened.hook.result.current.pagedEditorRef.current!.isWorkerViewer = () => false;
  registerWorkerOpenSave(opened.session, {
    available: () => false,
    save: async () => { throw new Error('No document worker'); },
  });
  expect(await opened.hook.result.current.io.handleSave()).toBeNull();
  expect(opened.errors.map((error) => error.message)).toEqual(['No document worker']);
  expect(opened.project).not.toHaveBeenCalled();
  expect(opened.flush).not.toHaveBeenCalled();
  expect(workerOpenReplicaStarted(opened.session)).toBe(false);
});

test('worker saves write a row deletion suggested on an inserted row beside the insertion', async () => {
  const table = '<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>' +
    '<w:tr><w:trPr><w:ins w:id="32" w:author="Alice" w:date="2026-01-05T10:00:00Z"/></w:trPr>' +
    '<w:tc><w:p w14:paraId="0000D001"><w:r><w:t>Inserted</w:t></w:r></w:p></w:tc></w:tr>' +
    '<w:tr><w:tc><w:p w14:paraId="0000D002"><w:r><w:t>Existing</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
  const { hook, session, worker, onSave } = await workerOpened(false, false, zeroLengthBodyComment(undefined, table));
  await act(async () => { await requestWorkerOpenReplica(session); });
  const { core, io } = hook.result.current;
  const at = { story: 'body', tableIndex: 0, row: 0, column: 0 };
  const deletion = session.deleteRow({ anchor: at, head: at }, { name: 'Carol', date: '2026-01-07T10:00:00Z' });
  const savedMarks = async () => {
    core.publishDirectInput('body');
    const buffer = await io.handleSave();
    if (!buffer) throw new Error('Expected the worker to save');
    expect(onSave.mock.calls.at(-1)).toStrictEqual([buffer]);
    const xml = await (await JSZip.loadAsync(buffer)).file('word/document.xml')!.async('string');
    const properties = xml.match(/<w:trPr>.*?<\/w:trPr>/s)?.[0] ?? '';
    return [...properties.matchAll(/<w:(ins|del)\b[^>]*w:author="([^"]*)"/g)].map(([, tag, author]) => [tag, author]);
  };
  expect(await savedMarks()).toEqual([['ins', 'Alice'], ['del', 'Carol']]);
  session.rejectChange({ revisionId: deletion.revisionIds[0]! });
  expect(await savedMarks()).toEqual([['ins', 'Alice']]);
  expect(worker.requests.filter(type => type === 'save')).toHaveLength(2);
});

test('worker saves pass only the buffer to onSave unless the header loses its smart tag', async () => {
  const header = '<w:p w14:paraId="0000A001"><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Near </w:t></w:r>' +
    '<w:smartTag w:uri="urn:schemas-microsoft-com:office:smarttags" w:element="place"><w:r><w:t>Place</w:t></w:r></w:smartTag></w:p>';
  const { hook, session, worker, onSave } = await workerOpened(false, false, zeroLengthBodyComment(header));
  await act(async () => { await requestWorkerOpenReplica(session); });
  const { core, io, host } = hook.result.current;
  const first = await io.handleSave();
  if (!first) throw new Error('Expected the worker to save the original header');
  expect(onSave.mock.calls[0]).toStrictEqual([first]);
  const story = 'hf:rIdH1';
  const paraId = '0000A001';
  session.clearFormatting({ story, start: { paraId, offset: 0 }, end: { paraId, offset: 5 } });
  core.publishDirectInput(story);
  const body = host!.document.package.document;
  body.finalSectionProperties = { ...body.finalSectionProperties, marginTop: 2000 };
  const second = await io.handleSave();
  if (!second) throw new Error('Expected the worker to save the formatted header');
  expect(worker.requests.filter(type => type === 'save')).toHaveLength(2);
  expect(onSave).toHaveBeenCalledTimes(2);
  expect(onSave.mock.calls[1]?.[0]).toBe(second);
  expect(onSave.mock.calls[1]?.[1]?.structureDropped).toContainEqual(
    expect.objectContaining({ part: 'word/header1.xml', dropped: ['w:smartTag'] })
  );
});

test('worker saves read current host metadata without projecting or changing the host package', async () => {
  const opened = await workerOpened();
  const { host, setHost, workerDocument } = opened.hook.result.current;
  const save = spyOn(workerDocument.current!, 'save');
  const currentHost = { ...host!, document: { ...host!.document, warnings: ['Current host metadata'] } };
  act(() => setHost(currentHost));
  const original = currentHost.document.originalBuffer;
  expect(await opened.hook.result.current.io.handleSave()).toBeInstanceOf(ArrayBuffer);
  const request = save.mock.calls[0]![0];
  expect(request.host?.warnings).toEqual(['Current host metadata']);
  expect(request.host?.originalBuffer).toBeUndefined();
  expect(request.host?.package.document.content).toEqual([]);
  expect(currentHost.document.originalBuffer).toBe(original);
  expect(opened.project).not.toHaveBeenCalled();
  expect(workerOpenReplicaStarted(opened.session)).toBe(false);
  save.mockRestore();
});

test('a terminal viewer worker reports the error without hydrating', async () => {
  const opened = await workerOpened();
  opened.worker.onerror?.({ message: 'Worker stopped', preventDefault() {} } as ErrorEvent);
  expect(await opened.hook.result.current.io.handleSave()).toBeNull();
  expect(opened.errors).toHaveLength(1);
  expect(opened.opens).toEqual([]);
  expect(opened.project).not.toHaveBeenCalled();
  expect(workerOpenReplicaStarted(opened.session)).toBe(false);
});

test('a document replaced mid-save reports the replacement and discards the bytes', async () => {
  const opened = await workerOpened();
  opened.worker.hold();
  const pending = opened.hook.result.current.io.handleSave();
  await waitFor(() => expect(opened.worker.requests).toContain('save'));
  const other = await createYrsSession();
  sessions.push(other);
  opened.hook.result.current.pagedEditorRef.current = { getYrsSession: () => other } as PagedEditorRef;
  opened.worker.release();
  expect(await pending).toBeNull();
  expect(opened.errors.map((error) => error.message)).toEqual(['The document changed while saving']);
  expect(opened.saved).toEqual([]);
});

test('unmount clears the session worker saver', async () => {
  const opened = await workerOpened();
  expect(workerOpenSave(opened.session)).not.toBeNull();
  opened.hook.unmount();
  expect(workerOpenSave(opened.session)).toBeNull();
});

test('replacing the document clears its saver and saves through the new owner', async () => {
  const opened = await workerOpened();
  opened.hook.rerender(2);
  expect(workerOpenSave(opened.session)).toBeNull();
  await waitFor(() => {
    expect(opened.hook.result.current.core.session).not.toBeNull();
    expect(opened.hook.result.current.core.session).not.toBe(opened.session);
  });
  const saves = opened.worker.requests.filter((type) => type === 'save').length;
  expect(await opened.hook.result.current.io.handleSave()).toBeInstanceOf(ArrayBuffer);
  expect(opened.worker.requests.filter((type) => type === 'save')).toHaveLength(saves);
  expect(workers.at(-1)!.requests).toContain('save');
  expect(workerOpenReplicaStarted(opened.hook.result.current.core.session!)).toBe(false);
});
