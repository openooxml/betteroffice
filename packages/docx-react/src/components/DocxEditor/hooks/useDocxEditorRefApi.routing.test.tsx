import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, beforeEach, expect, mock, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseDocx, updateMultipleFiles } from '@betteroffice/docx/docx';
import { rezipPartsToArrayBuffer, toBytes } from '@betteroffice/docx/docx/rezip/parts';
import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import { useRef } from 'react';
import { createStyleResolver } from '@betteroffice/docx/styles';
import type { Comment } from '@betteroffice/docx/types/content';
import type { Document } from '@betteroffice/docx/types/document';
import type { DisplayList, DisplayListQueries } from '@betteroffice/docx/layout/render';
import type { Layout } from '@betteroffice/docx/layout/pagination';
import { createYrsInputPositionMap, createYrsPositionProjection, createYrsSession, displayPositionToYrsLoc, layoutMetaSummary, ResidentWorkerFailureError } from '@betteroffice/docx/yrs';
import type {
  DocxContentControlsResult,
  DocxFindTextRequest,
  DocxFindTextResult,
  DocxParagraphIdentitySnapshot,
  DocxProposalRequest,
  DocxDocumentRead,
  DocxDocumentReadValues,
  DocxTextRange,
  ResidentEngineWorkerClient,
  ResidentProposalReply,
  YrsSession,
} from '@betteroffice/docx/yrs';
import { UNAVAILABLE_DOCX_COMMANDS } from '../../../commands/createDocxCommandStore';
import type { DocxDocumentChange, DocxEditorRef } from '../../DocxEditor';
import type { PagedEditorRef } from '../PagedEditor';
import type { YrsInputRef } from '../YrsInput';
import { createCommentIdAllocator } from '../commentFactories';
import type { EditorMode } from '../internals/editing-modes';
import { resetDeprecatedViewerMembersForTests } from '../internals/deprecatedViewerMembers';
import { markPresented, stampWorkerFrameVersion } from '../internals/layoutProvenance';
import { navigateViewer, readViewerSelectionInfo, type ViewerNavigationTarget, type ViewerRefReadAccess } from '../internals/viewerRefReads';
import * as workerOpenReplica from '../internals/workerOpenReplica';
import { deferWorkerOpenReplica, holdWorkerOpenDocument, releaseWorkerOpenDocument, workerOpenReplicaStarted } from '../internals/workerOpenReplica';
import { beginWorkerProposalHandover, registerWorkerProposalAuthority } from '../internals/workerProposalAuthority';
import { exportWorkerOpenPages, registerWorkerOpenExport, VIEWER_LAYOUT_WAIT_MS } from '../internals/workerOpenExport';
import { registerWorkerOpenSave } from '../internals/workerOpenSave';
import { workerExportVersions } from '../internals/workerExportVersions';
import { usePagedEditorRefApi } from './usePagedEditorRefApi';
import { useDocxCommandBinding, type DocxCommandInputs } from './useDocxCommands';
import { DOCX_REF_REPLICA_LOADING_MUTATIONS, DocxAsyncOnlyError, DocxReplicaNotReadyError, routeViewerRefAccess, useDocxEditorRefApi } from './useDocxEditorRefApi';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, renderHook } = await import('@testing-library/react');
const sessions: YrsSession[] = [];
beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(resolve(
  import.meta.dir, '../../../../../docx/src/wasm/generated/edit/docx_edit_bg.wasm'
)))), 30_000);
beforeEach(resetDeprecatedViewerMembersForTests);
afterEach(() => {
  cleanup();
  mock.restore();
  for (const session of sessions.splice(0)) session.destroy();
});
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

const INFO = { paraId: 'p', selectedText: 'hello', paragraphText: 'hello', before: '', after: '' };
const TEXT_RANGE: DocxTextRange = {
  story: 'body', start: { paraId: 'p', offset: 1 }, end: { paraId: 'p', offset: 3 }, view: 'original',
};
const PAGE_OPTIONS = { revisionView: 'markup' } as const;
const PAGE_REQUEST = JSON.stringify({ renderEnv: {} });
const PAGE_EXPORT = {
  ok: true, version: 'worker-v',
  content: { structured: {}, layout: { documentVersion: 'worker-v', layoutVersion: 'layout-v', pages: [] } },
} as unknown as Awaited<ReturnType<DocxEditorRef['exportStructuredWithPages']>>;
const PAGE_REFUSAL = {
  ok: false, version: 'worker-v',
  failure: { code: 'stale-layout', target: null, message: 'The layout is stale.' },
} as const;
const MATCHES = [{ paraId: 'p', match: 'hello', before: '', after: '' }];
const CONTROLS: DocxContentControlsResult = {
  ok: true, version: 'worker-v',
  content: { schemaVersion: 1, anchorScope: 'session', includedStories: ['body'], controls: [], complete: true, diagnostics: [] },
};

function apiFor(viewer = false, pendingReplica = false, settledDisplayList?: Parameters<typeof useDocxEditorRefApi>[0]['settledDisplayList'], bindCommands = false, viewerSession = false, readWorkerDocument?: ResidentEngineWorkerClient['documentRead']) {
  const events: string[] = [];
  const document = { package: {} } as Document;
  const state = { viewer, version: 'v' };
  const modeRef = { current: viewer || viewerSession ? 'viewing' : 'editing' } as { current: EditorMode };
  const allowHostProposalsRef = { current: true };
  const sidebar = mock(() => {});
  const setComments = mock((..._args: Parameters<Parameters<typeof useDocxEditorRefApi>[0]['setComments']>) => {});
  const session = {
    version: () => state.version,
    storyIds: () => ['body'],
    contentLocked: () => false,
    paragraphs: () => state.viewer ? [] : [{ paraId: 'p', text: 'hello', properties: {} }],
    paragraphIdentities: mock(() => ({ sessionId: 'shell', packageSha256: null, paragraphs: [] })),
    locateParagraph: () => ({ start: 0, end: 5 }),
    selection: () => ({ anchor: { story: 'body', paraId: 'p', offset: 0 }, head: { story: 'body', paraId: 'p', offset: 5 } }),
    selectionText: () => { events.push('selection'); return INFO; },
    commentTextTarget: mock(() => ({ ok: true })),
    formatTextTarget: mock(() => ({ ok: true })),
    applyParagraphStyle: mock(() => {}),
    splitParagraph: mock(() => ({ secondParaId: 'p2' })),
    insertPageBreak: mock(() => {}),
    mirrorWorkerDocument: (mirror: { version: string } | null) => { if (mirror) state.version = mirror.version; },
    getProposals: () => ({ version: 'v', previewVersion: 0, proposals: [] }),
    applyEdits: mock(() => ({ ok: true, applied: true, changedStories: ['body'] })),
    validateEdits: mock(() => ({ ok: true, version: state.version })),
    findText: mock(() => ({ ok: true, version: state.version, matches: [], truncated: false })),
    listContentControls: mock(() => CONTROLS),
    findContentControls: mock(() => CONTROLS),
    canUndo: () => false,
    canRedo: () => false,
    onUpdate: () => () => {},
    exportStructuredWithPagesFor: mock((): Awaited<ReturnType<DocxEditorRef['exportStructuredWithPages']>> => PAGE_EXPORT),
    layoutFontRequirementsJson: mock(() => '[]'),
  } as unknown as YrsSession;
  const hydrate = mock(async () => () => {});
  const fallback = mock(() => {});
  const request = mock(() => deferWorkerOpenReplica(session, hydrate, fallback, () => {}));
  if (pendingReplica && (viewer || viewerSession)) holdWorkerOpenDocument(session, request);
  const replica = pendingReplica
    ? viewer || viewerSession
      ? { start: () => {}, get started() { return workerOpenReplicaStarted(session); } }
      : deferWorkerOpenReplica(session, hydrate, fallback, () => {})
    : null;
  const editor = {
    isWorkerViewer: () => state.viewer,
    getYrsSession: () => session,
    getDocument: () => document,
    flushPendingInput: mock(async () => { events.push('flush'); }),
    getPositionAtPoint: mock(() => { events.push('point'); return null; }),
    readPositionAtPoint: mock(async () => null),
    readViewerSelectionInfo: mock(async () => INFO),
    navigateViewer: mock(async (..._args: Parameters<PagedEditorRef['navigateViewer']>) => true),
    scrollToParaId: mock((..._args: Parameters<PagedEditorRef['scrollToParaId']>) => { events.push('paragraph'); return true; }),
    scrollToCommentId: mock(() => { events.push('comment'); return false; }),
    scrollToChangeId: mock(() => { events.push('change'); return true; }),
    syncYrsInputState: () => { events.push('sync'); return true; },
    getLayout: (): Layout | null => null,
    getLayoutRequest: mock((): string | null => PAGE_REQUEST),
    readLayoutRequest: mock(async (): Promise<string | null> => PAGE_REQUEST),
    relayout: mock(() => {}),
  };
  const pagedEditorRef = { current: editor as unknown as PagedEditorRef | null };
  const bridge = {
    session: () => session, rootStory: () => 'body', hasPendingInput: () => pendingReplica,
    subscribe: () => () => {}, toolbarSelection: () => null, hasSelection: () => false,
    runAfterPendingInput: mock(async () => { throw new Error('unexpected input admission'); }),
  };
  const subscribers = new Set<(change: DocxDocumentChange) => void>();
  const hook = renderHook(() => {
    const ref = useRef<DocxEditorRef>(null);
    const commands = useDocxCommandBinding({
      session: bindCommands ? session : null, pagedEditorRef, bridgeRef: { current: bridge },
      document, readOnly: true, mode: 'viewing', experimentalWorkerOpen: pendingReplica, viewerSession,
    } as unknown as DocxCommandInputs);
    useDocxEditorRefApi({
      ref, document, documentFromYrs: () => document, historyStateRef: { current: document }, pagedEditorRef,
      experimentalWorkerOpen: pendingReplica, settledDisplayList, viewerSession, readWorkerDocument,
      handleSave: async () => null, zoom: 1, setZoom: () => {},
      scrollPageInfo: { currentPage: 1, totalPages: 1, visible: true },
      loadParsedDocument: () => {}, loadBuffer: async () => {},
      comments: [{ id: 1 } as never], setComments, setShowCommentsSidebar: sidebar,
      contentChangeSubscribersRef: { current: new Set() }, documentChangeSubscribersRef: { current: subscribers },
      selectionChangeSubscribersRef: { current: new Set() }, getCachedStyleResolver: createStyleResolver,
      commentIdAllocator: createCommentIdAllocator(), commands: bindCommands ? commands.controller.store : UNAVAILABLE_DOCX_COMMANDS,
      modeRef, allowHostProposalsRef,
      hostSearch: {
        search: async () => ({ query: '', options: { caseSensitive: false }, total: 0, current: -1 }),
        searchNext: () => null, searchPrevious: () => null, searchGoTo: () => null, clearSearch: () => {},
        getSearchState: () => null, onSearchChange: () => () => {},
      },
    });
    return ref;
  });
  return { api: hook.result.current.current!, editor, session, state, replica, hydrate, fallback, request, events, pagedEditorRef, subscribers, modeRef, allowHostProposalsRef, sidebar, setComments, bridge };
}

const WORKER_IDENTITIES: DocxParagraphIdentitySnapshot = {
  sessionId: 'worker-session', packageSha256: null,
  paragraphs: [
    { session: { kind: 'session', sessionId: 'worker-session', story: 'header', paraId: 'p' }, origin: 'authored', ooxmlParaId: null, idOrigin: null, persisted: null, source: null },
    { session: { kind: 'session', sessionId: 'worker-session', story: 'body:cell', paraId: 'p' }, origin: 'authored', ooxmlParaId: null, idOrigin: null, persisted: null, source: null },
  ],
};

function workerFor(
  host: ReturnType<typeof apiFor>,
  identities = WORKER_IDENTITIES,
  laidOut: () => Promise<void> = async () => {}
) {
  const snapshot: ResidentProposalReply = {
    mirror: { version: 'worker-v', proposals: { previewVersion: 0, entries: [] } },
    result: { ok: true, snapshot: { version: 'worker-v', previewVersion: 0, proposals: [] } },
    changedStories: [], geometry: { version: 'worker-v', previewVersion: 0, proposals: '', targets: {}, hidden: [] },
    updates: [], stateVector: new Uint8Array(),
  };
  const proposal = mock(async (_operation: Parameters<ResidentEngineWorkerClient['proposal']>[0]) => snapshot);
  const documentRead = mock(async (read: DocxDocumentRead): Promise<{ version: string; value: unknown }> => ({
    version: 'worker-v', value: read.kind === 'paragraphIdentities' ? identities : MATCHES,
  }));
  const authority = registerWorkerProposalAuthority(host.session, {
    proposal,
    documentRead: documentRead as ResidentEngineWorkerClient['documentRead'],
    handOver: async () => ({ state: new Uint8Array(), version: 'worker-v', proposals: snapshot.mirror.proposals }),
  }, { relayout: () => {}, current: () => true, laidOut, adopted: () => {}, handedOver: () => {}, contentChanged: () => {} });
  return { authority, proposal, documentRead, snapshot };
}

function editorWorkerFor(host: ReturnType<typeof apiFor>) {
  const resident = workerFor(host);
  const owner = { current: {} };
  let failure: Error | null = null;
  const result = {
    ...PAGE_EXPORT,
    content: { structured: {}, layout: { documentVersion: 'worker-v', layoutVersion: 'worker-v:7', pages: [] } },
  } as unknown as Awaited<ReturnType<DocxEditorRef['exportStructuredWithPages']>>;
  const catchUp = mock(async () => {
    host.events.push('syncUpdate');
    return { P: host.state.version, W: 'worker-v', changed: false };
  });
  type ExportRead = Awaited<ReturnType<ResidentEngineWorkerClient['documentReadAt']>>;
  const read = mock(async (_read: DocxDocumentRead, _version: string): Promise<ExportRead> => {
    host.events.push('worker export');
    return { status: 'ok', version: 'worker-v', value: JSON.stringify(result) };
  });
  registerWorkerOpenExport(host.session, {
    export: (options, context) => {
      const capturedOwner = owner.current;
      return exportWorkerOpenPages(host.session, options, context, {
        assertCurrent: () => {
          if (failure) throw failure;
          if (owner.current !== capturedOwner) throw new Error('The document changed while exporting');
        },
        catchUp,
        read: read as ResidentEngineWorkerClient['documentReadAt'],
        versions: workerExportVersions(host.session, capturedOwner, 1),
        serialize: (operation) => resident.authority.residentOperation(operation),
      });
    },
  });
  return { ...resident, catchUp, read, result, owner, fail: (error: Error) => { failure = error; } };
}

function expectLoadingMutations(api: DocxEditorRef, editor: PagedEditorRef) {
  const calls: Partial<Record<keyof DocxEditorRef, unknown[]>> = {
    addComment: [{ paraId: '00000001', search: 'paragraph', text: 'Check', author: 'Ann' }],
    proposeChange: [{ paraId: '00000001', search: 'paragraph', replaceWith: 'text', author: 'Host' }],
    applyFormatting: [{ paraId: '00000001', search: 'paragraph', marks: { bold: true } }],
    setParagraphStyle: [{ paraId: '00000001', styleId: 'Normal' }],
    insertBreak: [{ paraId: '00000001', type: 'page' }],
  };
  for (const member of DOCX_REF_REPLICA_LOADING_MUTATIONS) {
    const args = calls[member];
    if (!args) throw new Error(`Missing loading mutation: ${member}`);
    expect(() => Reflect.apply(api[member] as Function, api, args)).toThrow(DocxReplicaNotReadyError);
  }
  const session = editor.getYrsSession()!;
  const navigate = spyOn(editor, 'scrollToParaId');
  expect(api.getDocument()).toBeNull();
  expect(api.getEditorRef()).toBeNull();
  expect(api.findInDocument('hello')).toEqual([]);
  expect(api.scrollToParaId('p')).toBe(false);
  expect(navigate).not.toHaveBeenCalled();
  expect(workerOpenReplica.workerOpenReplicaStarted(session)).toBe(false);
  expect(workerOpenReplica.workerOpenReplicaPending(session)).toBe(true);
}

async function expectReadyMutations(host: ReturnType<typeof apiFor>) {
  const { api, session, editor } = host;
  const backend = await createYrsSession();
  sessions.push(backend);
  const search = 'paragraph';
  const { paraId } = backend.createStory('body', search, 'Heading1');
  const paragraphs = session.paragraphs('body');
  spyOn(session, 'paragraphs').mockImplementation(() => [...paragraphs, ...backend.paragraphs('body')]);
  spyOn(session, 'locateParagraph').mockImplementation((story, id) => id === paraId
    ? backend.locateParagraph(story, id)
    : { start: 0, end: 5 });
  spyOn(session, 'version').mockImplementation(backend.version);
  spyOn(session, 'commentTextTarget').mockImplementation(backend.commentTextTarget);
  spyOn(session, 'formatTextTarget').mockImplementation(backend.formatTextTarget);
  spyOn(session, 'applyParagraphStyle').mockImplementation(backend.applyParagraphStyle);
  spyOn(session, 'applyEdits').mockImplementation(backend.applyEdits);
  spyOn(session, 'splitParagraph').mockImplementation(backend.splitParagraph);
  spyOn(session, 'insertPageBreak').mockImplementation(backend.insertPageBreak);
  expect(api.getDocument()).toBe(editor.getDocument());
  expect(api.getEditorRef()).toBe(editor as unknown as PagedEditorRef);
  expect(api.findInDocument('hello')).toEqual(MATCHES);
  expect(api.scrollToParaId('p')).toBe(true);
  expect(editor.scrollToParaId).toHaveBeenCalledWith('p', undefined);
  act(() => {
    const comment = api.addComment({ paraId, search, text: 'Check', author: 'Ann' });
    expect(comment).toEqual(expect.any(Number));
    expect(backend.resolveComment(String(comment))).toEqual([{ story: 'body', start: 0, end: search.length }]);
    expect(api.applyFormatting({ paraId, search, marks: { bold: true } })).toBe(true);
    expect(backend.storySegments('body')).toContainEqual(expect.objectContaining({
      kind: 'text', text: search, attributes: expect.objectContaining({ bold: true }),
    }));
    expect(api.setParagraphStyle({ paraId, styleId: 'Normal' })).toBe(true);
    expect(session.paragraphs('body').find((entry) => entry.paraId === paraId)!.properties.pStyle).toBe('Normal');
    expect(api.proposeChange({ paraId, search, replaceWith: 'text', author: 'Host' })).toBe(true);
    expect(backend.listRevisions()).toContainEqual(expect.objectContaining({ kind: 'insertion', author: 'Host', preview: 'text' }));
    const breaks = backend.storySegments('body').filter((entry) => entry.kind === 'embed' && entry.embedKind === 'pageBreak').length;
    expect(api.insertBreak({ paraId, type: 'page' })).toBe(true);
    expect(backend.storySegments('body').filter((entry) => entry.kind === 'embed' && entry.embedKind === 'pageBreak')).toHaveLength(breaks + 1);
  });
}

function expectNoReplica(host: ReturnType<typeof apiFor>) {
  expect(host.replica!.started).toBe(false);
  expect(host.request).not.toHaveBeenCalled();
  expect(host.hydrate).not.toHaveBeenCalled();
  expect(host.fallback).not.toHaveBeenCalled();
  expect(host.editor.flushPendingInput).not.toHaveBeenCalled();
}

for (const search of ['hello', '']) {
  test(`viewer proposeChange queues ${search ? 'replacement' : 'append'} using worker identities and version`, async () => {
    spyOn(console, 'warn').mockImplementation(() => {});
    const host = apiFor(true, true);
    const worker = workerFor(host);
    const proposed = deferred<DocxProposalRequest>();
    const propose = worker.authority.propose;
    const call = spyOn(worker.authority, 'propose').mockImplementation((request, main) => {
      proposed.resolve(request);
      return propose(request, main);
    });
    expect(host.api.proposeChange({ paraId: 'p', search, replaceWith: 'world', author: 'Host' })).toBe(true);
    expectNoReplica(host);
    const request = await proposed.promise;
    await worker.authority.getProposals(async () => host.session.getProposals());
    expect(call).toHaveBeenCalledTimes(1);
    expect(request).toEqual({
      expectVersion: 'worker-v',
      proposals: [{
        id: expect.any(String),
        paragraph: { kind: 'session', sessionId: 'worker-session', story: 'body:cell', paraId: 'p' },
        suggest: { author: 'Host', date: expect.any(String) },
        ...(search ? { op: 'replaceText', search, replaceWith: 'world' } : { op: 'insertText', at: 'end', text: 'world' }),
      }],
    });
    expect(request.proposals[0]!.id.length).toBeGreaterThan(0);
    expect(new Date(request.proposals[0]!.suggest.date).toISOString()).toBe(request.proposals[0]!.suggest.date);
    expect(host.session.paragraphIdentities).not.toHaveBeenCalled();
    expect(host.session.applyEdits).not.toHaveBeenCalled();
    expect(host.sidebar).not.toHaveBeenCalled();
    expectNoReplica(host);
  });
}

test('viewer proposeChange returns false for empty input without starting a worker call', () => {
  spyOn(console, 'warn').mockImplementation(() => {});
  const host = apiFor(true, true);
  const worker = workerFor(host);
  expect(host.api.proposeChange({ paraId: 'p', search: '', replaceWith: '', author: 'Host' })).toBe(false);
  expect(worker.proposal).not.toHaveBeenCalled();
  expect(worker.documentRead).not.toHaveBeenCalled();
  expectNoReplica(host);
});

test('viewer proposeChange builds each queued request after the previous proposal settles', async () => {
  const host = apiFor(true, true);
  const identities = {
    ...WORKER_IDENTITIES,
    paragraphs: [...WORKER_IDENTITIES.paragraphs, {
      ...WORKER_IDENTITIES.paragraphs[1]!,
      session: { ...WORKER_IDENTITIES.paragraphs[1]!.session!, paraId: 'q' },
    }],
  };
  const worker = workerFor(host, identities);
  await worker.authority.initialize();
  const firstStarted = deferred<void>();
  const firstSettled = deferred<void>();
  const secondStarted = deferred<DocxProposalRequest>();
  let version = 'worker-v';
  spyOn(worker.authority, 'geometry').mockImplementation(() => ({ ...worker.snapshot.geometry, version }));
  const reads = spyOn(worker.authority, 'paragraphIdentities');
  const propose = spyOn(worker.authority, 'propose').mockImplementation(async (request) => {
    if (request.proposals[0]!.paragraph.kind !== 'session') throw new Error('Expected session paragraph');
    if (request.proposals[0]!.paragraph.paraId === 'p') {
      firstStarted.resolve();
      await firstSettled.promise;
      version = 'worker-v2';
    } else {
      secondStarted.resolve(request);
    }
    return { ok: true, snapshot: { version, previewVersion: 0, proposals: [] } };
  });
  for (const paraId of ['p', 'q']) {
    expect(host.api.proposeChange({ paraId, search: 'hello', replaceWith: 'world', author: 'Host' })).toBe(true);
  }
  await firstStarted.promise;
  await worker.authority.getProposals(async () => host.session.getProposals());
  expect(reads).toHaveBeenCalledTimes(1);
  expect(propose).toHaveBeenCalledTimes(1);
  firstSettled.resolve();
  const second = await secondStarted.promise;
  expect(reads).toHaveBeenCalledTimes(2);
  expect(propose).toHaveBeenCalledTimes(2);
  expect(second.expectVersion).toBe('worker-v2');
  expect(second.proposals[0]!.paragraph).toMatchObject({ paraId: 'q' });
  expectNoReplica(host);
});

for (const failure of ['missing paragraph', 'refused proposal', 'rejected proposal']) {
  test(`viewer proposeChange warns once and swallows a ${failure}`, async () => {
    const warned = deferred<void>();
    const warning = spyOn(console, 'warn').mockImplementation((message) => {
      if (message === '[DocxEditor] proposeChange:') warned.resolve();
    });
    const host = apiFor(true, true);
    const worker = workerFor(host, failure === 'missing paragraph' ? { ...WORKER_IDENTITIES, paragraphs: [] } : WORKER_IDENTITIES);
    if (failure === 'refused proposal') {
      worker.proposal.mockImplementation(async () => ({
        ...worker.snapshot, result: { ok: false, version: 'worker-v', failure: { code: 'read-only', message: 'Refused' } },
      }));
    } else if (failure === 'rejected proposal') {
      spyOn(worker.authority, 'propose').mockImplementation(async () => { throw new Error('Failed'); });
    }
    const options = { paraId: 'p', search: 'hello', replaceWith: 'world', author: 'Host' };
    expect(host.api.proposeChange(options)).toBe(true);
    expect(host.api.proposeChange(options)).toBe(true);
    await warned.promise;
    await worker.authority.getProposals(async () => host.session.getProposals());
    expect(warning.mock.calls.filter(([message]) => message === '[DocxEditor] proposeChange:')).toHaveLength(1);
    expectNoReplica(host);
  });
}

test('viewer proposeChange without host admission refuses before the replica gate', () => {
  spyOn(console, 'warn').mockImplementation(() => {});
  const host = apiFor(true, true);
  host.allowHostProposalsRef.current = false;
  expect(host.api.proposeChange({ paraId: 'p', search: 'hello', replaceWith: 'world', author: 'Host' })).toBe(false);
  expectNoReplica(host);
});

test('editor proposeChange preserves synchronous edits, refresh and sidebar behavior', () => {
  const warning = spyOn(console, 'warn').mockImplementation(() => {});
  const host = apiFor();
  expect(host.api.proposeChange({ paraId: 'p', search: 'hello', replaceWith: 'world', author: 'Host' })).toBe(true);
  expect(host.session.applyEdits).toHaveBeenCalledWith({
    expectVersion: 'v', source: 'agent',
    steps: [{ op: 'replaceText', target: { kind: 'search', text: 'hello', within: { kind: 'paragraph', story: 'body', paraId: 'p' }, view: 'accepted' }, text: 'world', suggest: { author: 'Host', date: expect.any(String) } }],
  });
  expect(host.events).toEqual(['sync']);
  expect(host.sidebar).toHaveBeenCalledWith(true);
  expect(host.api.proposeChange({ paraId: 'p', search: '', replaceWith: '', author: 'Host' })).toBe(false);
  expect(warning).not.toHaveBeenCalled();
});

for (const member of ['applyEdits', 'validateEdits'] as const) {
  test(`viewer ${member} refuses before replica waiting with the mirrored worker version`, async () => {
    const host = apiFor(true, true);
    await workerFor(host).authority.initialize();
    host.state.version = 'worker-v~';
    expect(await host.api[member]({ expectVersion: 'worker-v', source: 'agent', steps: [] })).toEqual({
      ok: false, version: 'worker-v', failure: { code: 'read-only', message: 'The editor is read-only' },
    });
    expect(host.session[member]).not.toHaveBeenCalled();
    expectNoReplica(host);
  });
}

test('viewer findText reads through the worker authority without a replica', async () => {
  const host = apiFor(true, true);
  const worker = workerFor(host);
  const request: DocxFindTextRequest = { text: 'hello', within: { kind: 'story', story: 'body' }, view: 'accepted', limit: 2 };
  const result: DocxFindTextResult = { ok: true, version: 'worker-v', matches: [], truncated: false };
  worker.documentRead.mockImplementation(async () => ({ version: 'worker-v', value: result }));
  const call = spyOn(worker.authority, 'findText');
  expect(await host.api.findText(request)).toEqual(result);
  expect(call).toHaveBeenCalledWith(request, expect.any(Function));
  expect(worker.documentRead).toHaveBeenCalledWith({ kind: 'findText', request });
  expect(host.session.findText).not.toHaveBeenCalled();
  expectNoReplica(host);
});

function expectWorkerPageExport(host: ReturnType<typeof apiFor>) {
  expectNoReplica(host);
  expect(host.editor.getLayoutRequest).not.toHaveBeenCalled();
  expect(host.editor.relayout).not.toHaveBeenCalled();
  expect(host.session.exportStructuredWithPagesFor).not.toHaveBeenCalled();
  expect(host.session.layoutFontRequirementsJson).not.toHaveBeenCalled();
}

test('viewer content-control reads answer from the worker without loading the replica', async () => {
  const host = apiFor(true, true);
  const worker = workerFor(host);
  worker.documentRead.mockResolvedValue({ version: 'worker-v', value: CONTROLS });
  const options = { stories: ['body'], maxControls: 1 } as const;
  const query = { kind: 'ooxmlId', ooxmlId: '1' } as const;
  expect(await host.api.listContentControls(options)).toEqual(CONTROLS);
  expect(await host.api.findContentControls(query, options)).toEqual(CONTROLS);
  expect(await host.api.listContentControls()).toEqual(CONTROLS);
  expect(await host.api.findContentControls(query)).toEqual(CONTROLS);
  expect(worker.documentRead.mock.calls.map(([read]) => read)).toEqual([
    { kind: 'listContentControls', options },
    { kind: 'findContentControls', query, options },
    { kind: 'listContentControls', options: {} },
    { kind: 'findContentControls', query, options: {} },
  ]);
  expect(host.session.listContentControls).not.toHaveBeenCalled();
  expect(host.session.findContentControls).not.toHaveBeenCalled();
  expectNoReplica(host);
});

test('a viewer reads a shape from the worker and an editor from its session', async () => {
  const shape = { id: '4', preset: 'rect' };
  const readWorkerDocument = mock(async () => ({ version: 'worker-v', value: shape }));
  const viewer = apiFor(true, true, undefined, false, false, readWorkerDocument as never);
  expect(await viewer.api.readShape({ id: '4' })).toEqual({ version: 'worker-v', shape } as never);
  await viewer.api.readShape();
  const at = { story: 'body', paraId: 'p' };
  expect(readWorkerDocument.mock.calls as unknown).toEqual([[{ kind: 'shape', id: '4' }],
    [{ kind: 'shape', selection: { anchor: { ...at, offset: 0 }, focus: { ...at, offset: 5 } } }]]);
  const { api, session } = apiFor();
  (session as { shapeProperties: unknown }).shapeProperties = mock(() => shape);
  expect(await api.readShape({ id: '4' })).toEqual({ version: 'v', shape } as never);
  expect(await api.readShape()).toEqual({ version: 'v', shape: null });
});

test('editor content-control reads still flush and read the main session', async () => {
  const host = apiFor(false, true);
  const worker = workerFor(host);
  const options = { stories: ['body'] } as const;
  const query = { kind: 'tag', tag: 'field' } as const;
  const listed = host.api.listContentControls(options);
  host.replica!.start();
  expect(await listed).toEqual(CONTROLS);
  expect(await host.api.findContentControls(query, options)).toEqual(CONTROLS);
  expect(host.session.listContentControls).toHaveBeenCalledWith(options);
  expect(host.session.findContentControls).toHaveBeenCalledWith(query, options);
  expect(host.editor.flushPendingInput).toHaveBeenCalledTimes(2);
  expect(worker.documentRead).not.toHaveBeenCalled();
});

test('viewer proposal decisions still use the worker after a refused revision command', async () => {
  const host = apiFor(true, true, undefined, true);
  const worker = workerFor(host);
  const refusal = await host.api.commands.execute('reviewAccept', { revisionId: 'revision' });
  expect(refusal).toMatchObject({ ok: false, failure: { code: 'read-only' } });
  expect(host.bridge.runAfterPendingInput).not.toHaveBeenCalled();
  expectNoReplica(host);
  await worker.authority.initialize();
  const request = { expectVersion: host.session.version(), expectPreviewVersion: 0, changes: [] };
  expect(await host.api.setProposalStates(request)).toEqual(worker.snapshot.result!);
  expect(worker.proposal).toHaveBeenLastCalledWith({ kind: 'setStates', request });
  expectNoReplica(host);
});

test.each([false, true])('viewer paged export and synchronous refusal ignore the published layout (summary=%s)', async (summary) => {
  spyOn(console, 'warn').mockImplementation(() => {});
  const host = apiFor(true, true);
  const worker = workerFor(host);
  const layout: Layout = {
    pageSize: { w: 816, h: 1056 },
    pages: [{
      number: 1, size: { w: 816, h: 1056 }, margins: { top: 72, right: 72, bottom: 72, left: 72 },
      fragments: [{ kind: 'shape', blockId: 'shape', x: 72, y: 72, width: 40, height: 40 }],
    }],
  };
  const published = summary ? layoutMetaSummary({
    v: 1, layoutRevision: 1, pageCount: 1, partial: false, provisional: false,
    notesConverged: true, pageSizes: Float64Array.of(816, 1056), headersFootersEpoch: 1,
    layoutShell: JSON.stringify({ ...layout, pages: layout.pages.map((page) => ({ ...page, fragments: [] })) }),
  }) : layout;
  const getLayout = spyOn(host.editor, 'getLayout').mockReturnValue(published);
  let caught: unknown;
  try { host.api.getPageContent(1); } catch (error) { caught = error; }
  const expected = new DocxAsyncOnlyError('getPageContent', 'exportStructuredWithPages');
  expect(caught).toBeInstanceOf(DocxAsyncOnlyError);
  expect(caught).toMatchObject({ member: expected.member, use: expected.use, message: expected.message });
  worker.documentRead.mockResolvedValue({ version: 'worker-v', value: JSON.stringify(PAGE_EXPORT) });
  expect(await host.api.exportStructuredWithPages(PAGE_OPTIONS)).toEqual(PAGE_EXPORT);
  expect(getLayout).not.toHaveBeenCalled();
  expect(worker.documentRead).toHaveBeenCalledWith({ kind: 'exportStructuredWithPages', options: PAGE_OPTIONS, currentRequest: PAGE_REQUEST });
  expect(host.editor.readLayoutRequest).toHaveBeenCalledTimes(1);
  expectWorkerPageExport(host);
});

test('viewer paged export refuses unavailable fonts after the poll budget', async () => {
  const host = apiFor(true, true);
  const worker = workerFor(host);
  await worker.authority.initialize();
  host.editor.readLayoutRequest.mockResolvedValue(null);
  let now = 0;
  spyOn(Date, 'now').mockImplementation(() => now += 1_000);
  expect(await host.api.exportStructuredWithPages(PAGE_OPTIONS)).toEqual({
    ok: false, version: 'worker-v',
    failure: { code: 'layout-unavailable', target: null, message: 'The fonts this document uses are not loaded yet.' },
  });
  expect(host.editor.readLayoutRequest).toHaveBeenCalledTimes(3);
  expect(worker.documentRead).not.toHaveBeenCalled();
  expectWorkerPageExport(host);
});

for (const code of ['stale-document', 'stale-layout', 'layout-unavailable', 'unsupported-revision-layout'] as const) {
  test(`viewer paged export waits for its own layout after ${code}`, async () => {
    const waiting = deferred<DisplayList>();
    const posted = deferred<void>();
    const settled = mock(() => { posted.resolve(); return waiting.promise; });
    const host = apiFor(true, true, settled);
    const worker = workerFor(host);
    worker.documentRead
      .mockResolvedValueOnce({ version: 'worker-v', value: JSON.stringify({ ...PAGE_REFUSAL, failure: { ...PAGE_REFUSAL.failure, code } }) })
      .mockResolvedValueOnce({ version: 'worker-v', value: JSON.stringify(PAGE_EXPORT) });
    const result = host.api.exportStructuredWithPages(PAGE_OPTIONS);
    await posted.promise;
    expect(settled).toHaveBeenCalledWith(null, 60_000, 'window');
    expect(worker.documentRead).toHaveBeenCalledTimes(1);
    waiting.resolve({} as DisplayList);
    expect(await result).toEqual(PAGE_EXPORT);
    expect(worker.documentRead).toHaveBeenCalledTimes(2);
    expectWorkerPageExport(host);
  });
}

test('viewer paged export retries after its layout wait rejects', async () => {
  const settled = mock(async () => { throw new Error('Layout wait timed out'); });
  const host = apiFor(true, true, settled);
  const worker = workerFor(host);
  worker.documentRead
    .mockResolvedValueOnce({ version: 'worker-v', value: JSON.stringify(PAGE_REFUSAL) })
    .mockResolvedValueOnce({ version: 'worker-v', value: JSON.stringify(PAGE_EXPORT) });
  expect(await host.api.exportStructuredWithPages(PAGE_OPTIONS)).toEqual(PAGE_EXPORT);
  expect(settled).toHaveBeenCalledWith(null, 60_000, 'window');
  expect(worker.documentRead).toHaveBeenCalledTimes(2);
  expect(host.editor.getLayoutRequest).not.toHaveBeenCalled();
  expect(host.editor.relayout).not.toHaveBeenCalled();
  expect(host.editor.flushPendingInput).not.toHaveBeenCalled();
});

test('viewer paged export does not retry an unsupported revision preview', async () => {
  const settled = mock(async () => ({} as DisplayList));
  const host = apiFor(true, true, settled);
  const worker = workerFor(host);
  host.editor.readLayoutRequest.mockResolvedValue(JSON.stringify({ renderEnv: { revisionPreview: { proposal: 'accept' } } }));
  const refusal = { ...PAGE_REFUSAL, failure: { ...PAGE_REFUSAL.failure, code: 'unsupported-revision-layout' as const } };
  worker.documentRead.mockResolvedValue({ version: 'worker-v', value: JSON.stringify(refusal) });
  expect(await host.api.exportStructuredWithPages(PAGE_OPTIONS)).toEqual(refusal);
  expect(worker.documentRead).toHaveBeenCalledTimes(1);
  expect(settled).not.toHaveBeenCalled();
  expectWorkerPageExport(host);
});

test('viewer paged export refuses when the worker never lays the document out in time', async () => {
  const host = apiFor(true, true);
  const worker = workerFor(host, WORKER_IDENTITIES, () => new Promise<void>(() => {}));
  const timeout = spyOn(globalThis, 'setTimeout').mockImplementation(((callback: () => void) => {
    callback();
    return 0;
  }) as unknown as typeof setTimeout);
  try {
    expect(await host.api.exportStructuredWithPages({ ...PAGE_OPTIONS, expectLayoutVersion: 'layout-v' })).toEqual({
      ok: false, version: 'v',
      failure: { code: 'layout-unavailable', target: null, message: 'The document is not laid out yet.' },
    });
  } finally {
    timeout.mockRestore();
  }
  expect(worker.documentRead).not.toHaveBeenCalled();
  expect(host.editor.readLayoutRequest).not.toHaveBeenCalled();
  expectWorkerPageExport(host);
});

test('viewer paged export with an expected layout version makes exactly one worker read', async () => {
  const settled = mock(async () => ({} as DisplayList));
  const host = apiFor(true, true, settled);
  const worker = workerFor(host);
  worker.documentRead.mockResolvedValue({ version: 'worker-v', value: JSON.stringify(PAGE_REFUSAL) });
  const options = { ...PAGE_OPTIONS, expectLayoutVersion: 'layout-v' };
  expect(await host.api.exportStructuredWithPages(options)).toEqual(PAGE_REFUSAL);
  expect(worker.documentRead).toHaveBeenCalledWith({ kind: 'exportStructuredWithPages', options, currentRequest: PAGE_REQUEST });
  expect(worker.documentRead).toHaveBeenCalledTimes(1);
  expect(settled).not.toHaveBeenCalled();
  expectWorkerPageExport(host);
});

test('viewer paged export rejects a session replacement while waiting for layout', async () => {
  const host = apiFor(true, true, async () => {
    host.pagedEditorRef.current = null;
    return {} as DisplayList;
  });
  const worker = workerFor(host);
  worker.documentRead.mockResolvedValue({ version: 'worker-v', value: JSON.stringify(PAGE_REFUSAL) });
  await expect(host.api.exportStructuredWithPages(PAGE_OPTIONS)).rejects.toThrow('The document changed while it was being laid out');
  expect(worker.documentRead).toHaveBeenCalledTimes(1);
  expectWorkerPageExport(host);
});

test('viewer paged export uses a main-thread copy that is already loaded', async () => {
  const host = apiFor(true);
  const worker = workerFor(host);
  expect(await host.api.exportStructuredWithPages(PAGE_OPTIONS)).toEqual(PAGE_EXPORT);
  expect(host.session.exportStructuredWithPagesFor).toHaveBeenCalledWith(PAGE_OPTIONS, PAGE_REQUEST);
  expect(host.editor.readLayoutRequest).not.toHaveBeenCalled();
  expect(worker.documentRead).not.toHaveBeenCalled();
});

test('a saved viewer exports the worker layout after proposal hand-over', async () => {
  const read = mock(async (_request: DocxDocumentRead) => ({ version: 'worker-v', value: JSON.stringify(PAGE_EXPORT) }));
  const host = apiFor(true, false, undefined, false, true, read as ResidentEngineWorkerClient['documentRead']);
  const worker = workerFor(host);
  await worker.authority.initialize();
  const handover = await beginWorkerProposalHandover(host.session);
  handover!.complete();
  host.editor.getLayoutRequest.mockReturnValue(null);
  expect(await host.api.exportStructuredWithPages(PAGE_OPTIONS)).toEqual(PAGE_EXPORT);
  expect(read).toHaveBeenCalledWith({ kind: 'exportStructuredWithPages', options: PAGE_OPTIONS, currentRequest: PAGE_REQUEST });
  expect(worker.documentRead).not.toHaveBeenCalled();
  expect(host.session.exportStructuredWithPagesFor).not.toHaveBeenCalled();
  expect(host.editor.getLayoutRequest).not.toHaveBeenCalled();
  expect(host.editor.relayout).not.toHaveBeenCalled();
  expect(await host.api.listContentControls()).toEqual(CONTROLS);
  expect(host.session.listContentControls).toHaveBeenCalledTimes(1);
  expect(read).toHaveBeenCalledTimes(1);
  expect(host.events).toEqual(['flush', 'flush']);
});

test('editor paged export flushes and reads the document worker after hand-over', async () => {
  const host = apiFor();
  const worker = editorWorkerFor(host);
  const handover = await beginWorkerProposalHandover(host.session)!;
  handover.complete();
  const result = await host.api.exportStructuredWithPages(PAGE_OPTIONS);
  expect(result).toMatchObject({ ok: true, version: 'v', content: { layout: { documentVersion: 'v', layoutVersion: expect.stringMatching(/^v:\d+:7$/) } } });
  expect(host.session.exportStructuredWithPagesFor).not.toHaveBeenCalled();
  expect(worker.read).toHaveBeenCalledWith({ kind: 'exportStructuredWithPages', options: PAGE_OPTIONS, currentRequest: PAGE_REQUEST }, 'worker-v');
  expect(host.editor.getLayoutRequest).toHaveBeenCalledTimes(1);
  expect(host.editor.readLayoutRequest).not.toHaveBeenCalled();
  expect(worker.documentRead).not.toHaveBeenCalled();
  expect(host.events).toEqual(['flush', 'syncUpdate', 'worker export']);
});

test('editor paged export without a worker uses the default session layout', async () => {
  const host = apiFor();
  expect(await host.api.exportStructuredWithPages(PAGE_OPTIONS)).toEqual(PAGE_EXPORT);
  expect(host.session.exportStructuredWithPagesFor).toHaveBeenCalledWith(PAGE_OPTIONS, PAGE_REQUEST);
  expect(host.events).toEqual(['flush']);
});

test('editor export round-trips a peer layout token through the original worker token', async () => {
  const settled = mock(async () => ({} as DisplayList));
  const host = apiFor(false, false, settled);
  const worker = editorWorkerFor(host);
  const first = await host.api.exportStructuredWithPages(PAGE_OPTIONS);
  if (!first.ok) throw new Error(first.failure.message);
  const options = { ...PAGE_OPTIONS, expectLayoutVersion: first.content.layout.layoutVersion };
  expect(await host.api.exportStructuredWithPages(options)).toEqual(first);
  expect(worker.read).toHaveBeenLastCalledWith({
    kind: 'exportStructuredWithPages', options: { ...PAGE_OPTIONS, expectLayoutVersion: 'worker-v:7' }, currentRequest: PAGE_REQUEST,
  }, 'worker-v');
  expect(worker.read).toHaveBeenCalledTimes(2);
  expect(host.editor.relayout).not.toHaveBeenCalled();
  expect(settled).not.toHaveBeenCalled();
});

test('an editor layout token pinned before worker replacement refuses the replacement layout', async () => {
  const settled = mock(async () => ({} as DisplayList));
  const host = apiFor(false, false, settled);
  const worker = editorWorkerFor(host);
  worker.read.mockImplementation(async (read, version) => {
    if (read.kind !== 'exportStructuredWithPages') throw new Error('Expected paged export');
    const value = read.options.expectLayoutVersion !== undefined && read.options.expectLayoutVersion !== 'worker-v:7'
      ? PAGE_REFUSAL
      : worker.result;
    return { status: 'ok', version, value: JSON.stringify(value) };
  });
  const first = await host.api.exportStructuredWithPages(PAGE_OPTIONS);
  if (!first.ok) throw new Error(first.failure.message);
  worker.owner.current = {};
  const replacement = await host.api.exportStructuredWithPages(PAGE_OPTIONS);
  if (!replacement.ok) throw new Error(replacement.failure.message);
  expect(replacement.version).toBe(first.version);
  expect(replacement.content.layout.layoutVersion).not.toBe(first.content.layout.layoutVersion);
  const pinned = { ...PAGE_OPTIONS, expectLayoutVersion: first.content.layout.layoutVersion };
  expect(await host.api.exportStructuredWithPages(pinned)).toMatchObject({ ok: false, version: 'v', failure: { code: 'stale-layout' } });
  expect(worker.read).toHaveBeenLastCalledWith({
    kind: 'exportStructuredWithPages', options: pinned, currentRequest: PAGE_REQUEST,
  }, 'worker-v');
  expect(worker.read).toHaveBeenCalledTimes(3);
  expect(host.session.exportStructuredWithPagesFor).not.toHaveBeenCalled();
  expect(host.editor.relayout).not.toHaveBeenCalled();
  expect(settled).not.toHaveBeenCalled();
});

test('editor export waits for peer readiness without starting its load', async () => {
  const host = apiFor(false, true);
  const worker = editorWorkerFor(host);
  const pending = host.api.exportStructuredWithPages(PAGE_OPTIONS);
  await Promise.resolve();
  expectNoReplica(host);
  expect(worker.catchUp).not.toHaveBeenCalled();
  host.replica!.start();
  expect((await pending).ok).toBe(true);
  expect(host.hydrate).toHaveBeenCalledTimes(1);
  expect(host.request).not.toHaveBeenCalled();
  expect(host.events).toEqual(['flush', 'syncUpdate', 'worker export']);
});

test('an editor export refuses after the passive readiness deadline when switched to viewing', async () => {
  const host = apiFor(false, true);
  const worker = editorWorkerFor(host);
  host.modeRef.current = 'viewing';
  const timeout = spyOn(globalThis, 'setTimeout').mockImplementation(((callback: () => void) => {
    callback();
    return 0;
  }) as unknown as typeof setTimeout);
  try {
    expect(await host.api.exportStructuredWithPages(PAGE_OPTIONS)).toEqual({
      ok: false, version: 'v',
      failure: { code: 'layout-unavailable', target: null, message: 'The document is not laid out yet.' },
    });
    expect(timeout).toHaveBeenCalledWith(expect.any(Function), VIEWER_LAYOUT_WAIT_MS);
  } finally {
    timeout.mockRestore();
  }
  expectNoReplica(host);
  expect(worker.catchUp).not.toHaveBeenCalled();
  expect(worker.read).not.toHaveBeenCalled();
  expect(host.editor.relayout).not.toHaveBeenCalled();
});

test('editor export waits for acknowledgment before reading the worker', async () => {
  const host = apiFor();
  const worker = editorWorkerFor(host);
  const barrier = deferred<{ P: string; W: string; changed: boolean }>();
  const posted = deferred<void>();
  worker.catchUp.mockImplementation(() => { posted.resolve(); return barrier.promise; });
  const pending = host.api.exportStructuredWithPages(PAGE_OPTIONS);
  await posted.promise;
  expect(worker.read).not.toHaveBeenCalled();
  barrier.resolve({ P: 'v', W: 'worker-v', changed: false });
  expect((await pending).ok).toBe(true);
  expect(worker.read).toHaveBeenCalledTimes(1);
});

test('typing during a worker export keeps the captured peer version', async () => {
  const host = apiFor();
  const worker = editorWorkerFor(host);
  const pendingRead = deferred<Awaited<ReturnType<ResidentEngineWorkerClient['documentReadAt']>>>();
  const posted = deferred<void>();
  host.editor.flushPendingInput.mockImplementation(async () => { host.state.version = 'flushed'; });
  worker.read.mockImplementation(() => { posted.resolve(); return pendingRead.promise; });
  const pending = host.api.exportStructuredWithPages(PAGE_OPTIONS);
  await posted.promise;
  host.state.version = 'later typing';
  pendingRead.resolve({ status: 'ok', version: 'worker-v', value: JSON.stringify(worker.result) });
  expect(await pending).toMatchObject({ ok: true, version: 'flushed', content: { layout: { documentVersion: 'flushed', layoutVersion: expect.stringMatching(/^flushed:\d+:7$/) } } });
  expect(worker.catchUp).toHaveBeenCalledTimes(1);
  expect(host.session.exportStructuredWithPagesFor).not.toHaveBeenCalled();
});

test('a superseded editor read never acquires the later typing version', async () => {
  const host = apiFor();
  const worker = editorWorkerFor(host);
  worker.read.mockImplementation(async () => {
    host.state.version = 'later';
    return { status: 'superseded' };
  });
  expect(await host.api.exportStructuredWithPages(PAGE_OPTIONS)).toMatchObject({ ok: false, version: 'v', failure: { code: 'stale-document' } });
  expect(worker.read).toHaveBeenCalledTimes(1);
  expect(host.editor.relayout).not.toHaveBeenCalled();
});

for (const replacement of ['session', 'owner'] as const) {
  test(`editor export rejects ${replacement} replacement during a worker read`, async () => {
    const host = apiFor();
    const worker = editorWorkerFor(host);
    worker.read.mockImplementation(async () => {
      if (replacement === 'session') host.pagedEditorRef.current = null;
      else worker.owner.current = {};
      return { status: 'ok', version: 'worker-v', value: JSON.stringify(worker.result) };
    });
    await expect(host.api.exportStructuredWithPages(PAGE_OPTIONS)).rejects.toThrow('The document changed while exporting');
    expect(host.session.exportStructuredWithPagesFor).not.toHaveBeenCalled();
  });
}

test('editor export rejects a worker crash without falling back to its peer', async () => {
  const host = apiFor();
  const worker = editorWorkerFor(host);
  const failure = new ResidentWorkerFailureError('Document worker failed: crash');
  worker.read.mockRejectedValue(failure);
  await expect(host.api.exportStructuredWithPages(PAGE_OPTIONS)).rejects.toBe(failure);
  expect(host.session.exportStructuredWithPagesFor).not.toHaveBeenCalled();
  expect(host.editor.relayout).not.toHaveBeenCalled();
});

test('a pinned editor export returns a superseded refusal with no relayout or retry', async () => {
  const host = apiFor();
  const worker = editorWorkerFor(host);
  worker.read.mockResolvedValue({ status: 'superseded' });
  expect(await host.api.exportStructuredWithPages({ ...PAGE_OPTIONS, expectLayoutVersion: 'v:7' })).toMatchObject({
    ok: false, version: 'v', failure: { code: 'stale-document' },
  });
  expect(worker.read).toHaveBeenCalledTimes(1);
  expect(host.editor.relayout).not.toHaveBeenCalled();
});

test('editor export does not retry an unsupported revision preview', async () => {
  const host = apiFor();
  const worker = editorWorkerFor(host);
  host.editor.getLayoutRequest.mockReturnValue(JSON.stringify({ renderEnv: { revisionPreview: { proposal: 'accept' } } }));
  const refusal = { ...PAGE_REFUSAL, failure: { ...PAGE_REFUSAL.failure, code: 'unsupported-revision-layout' as const } };
  worker.read.mockResolvedValue({ status: 'ok', version: 'worker-v', value: JSON.stringify(refusal) });
  expect(await host.api.exportStructuredWithPages(PAGE_OPTIONS)).toEqual({ ...refusal, version: 'v' });
  expect(worker.read).toHaveBeenCalledTimes(1);
  expect(host.editor.relayout).not.toHaveBeenCalled();
});

test('an editor retry reads the newly acknowledged worker token after layout settles', async () => {
  const settled = mock(async () => ({} as DisplayList));
  const host = apiFor(false, false, settled);
  const worker = editorWorkerFor(host);
  worker.read.mockResolvedValueOnce({ status: 'superseded' });
  worker.catchUp.mockResolvedValueOnce({ P: 'v', W: 'old-worker-v', changed: false });
  const result = await host.api.exportStructuredWithPages(PAGE_OPTIONS);
  expect(result).toMatchObject({ ok: true, version: 'v', content: { layout: { layoutVersion: expect.stringMatching(/^v:\d+:7$/) } } });
  expect(worker.read.mock.calls.map(([, version]) => version)).toEqual(['old-worker-v', 'worker-v']);
  expect(host.editor.relayout).toHaveBeenCalledTimes(1);
  expect(settled).toHaveBeenCalledWith(null, 60_000, 'window');
});

test('a worker retry refuses content introduced after the export capture', async () => {
  const host = apiFor();
  const worker = editorWorkerFor(host);
  worker.read.mockResolvedValueOnce({ status: 'superseded' });
  worker.catchUp.mockResolvedValueOnce({ P: 'v', W: 'old-worker-v', changed: false });
  worker.catchUp.mockImplementationOnce(async () => {
    host.state.version = 'later worker input';
    return { P: host.state.version, W: 'worker-v', changed: false };
  });
  expect(await host.api.exportStructuredWithPages(PAGE_OPTIONS)).toMatchObject({ ok: false, version: 'v', failure: { code: 'stale-document' } });
  expect(worker.read).toHaveBeenCalledTimes(1);
  expect(host.session.exportStructuredWithPagesFor).not.toHaveBeenCalled();
});

test('editor findText still flushes and reads the main session', async () => {
  const host = apiFor();
  const request: DocxFindTextRequest = { text: 'hello', within: { kind: 'story', story: 'body' }, view: 'accepted' };
  expect(await host.api.findText(request)).toEqual(host.session.findText(request));
  expect(host.events).toEqual(['flush']);
});

test('readDocument flushes a held viewer and uses its save projection without requesting a replica', async () => {
  const document: Document = { package: { document: { content: [] } } };
  const values: Partial<DocxDocumentReadValues> = { document };
  const reads: DocxDocumentRead[] = [];
  const readWorkerDocument: ResidentEngineWorkerClient['documentRead'] = async <K extends DocxDocumentRead['kind']>(
    request: DocxDocumentRead & { kind: K },
  ) => {
    expect(host.events).toEqual(['flush']);
    reads.push(request);
    const kind: K = request.kind;
    const value = values[kind];
    if (value === undefined) throw new Error(`Unexpected read: ${request.kind}`);
    return { version: 'worker-v', value };
  };
  const host = apiFor(true, true, undefined, false, true, readWorkerDocument);
  const documentProjection = mock((comments: Comment[]) => ({ host: document, comments }));
  registerWorkerOpenSave(host.session, { available: () => true, save: async () => new ArrayBuffer(0), documentProjection });
  const project = spyOn(host.editor, 'getDocument');
  expect(await host.api.readDocument()).toEqual({ version: 'worker-v', document });
  expect(documentProjection).toHaveBeenCalledWith([{ id: 1 } as never]);
  expect(reads).toEqual([{ kind: 'document', host: document, comments: [{ id: 1 } as never] }]);
  expect(project).not.toHaveBeenCalled();
  expect(host.request).not.toHaveBeenCalled();
  expect(host.replica?.started).toBe(false);
});

for (const [member, args, use] of [
  ['getDocument', [], 'readDocument'],
  ['getPageContent', [1], 'exportStructuredWithPages'],
  ['findInDocument', ['hello'], 'findParagraphs'],
] as const) {
  test(`${member} refuses worker viewers without requesting a replica and evaluates the session at call time`, async () => {
    const warning = spyOn(console, 'warn').mockImplementation(() => {});
    const host = apiFor(true, true);
    for (let attempt = 0; attempt < 2; attempt += 1) {
      let caught: unknown;
      try { Reflect.apply(host.api[member], host.api, args); } catch (error) { caught = error; }
      expect(caught).toBeInstanceOf(DocxAsyncOnlyError);
      expect((caught as DocxAsyncOnlyError).member).toBe(member);
      expect((caught as DocxAsyncOnlyError).use).toBe(use);
      expect((caught as Error).message).toBe(`${member} cannot read the document synchronously in a viewer session; use ${use}`);
    }
    expect(warning).toHaveBeenCalledTimes(1);
    expect(host.replica!.started).toBe(false);
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.fallback).not.toHaveBeenCalled();
    expect(host.request).not.toHaveBeenCalled();
    host.state.viewer = false;
    const replica = releaseWorkerOpenDocument(host.session)!;
    const request = spyOn(workerOpenReplica, 'requestWorkerOpenReplica');
    host.editor.getLayout = () => ({
      pages: [{ fragments: [{ kind: 'paragraph', pmStart: 0 }] }],
    }) as unknown as Layout;
    host.pagedEditorRef.current!.displayPositionToYrsLoc = () => ({ story: 'body', paraId: 'p', offset: 0 });
    expect(Reflect.apply(host.api[member], host.api, args)).toEqual(member === 'findInDocument' ? [] : null);
    expectLoadingMutations(host.api, host.pagedEditorRef.current!);
    expect(host.replica!.started).toBe(false);
    expect(host.request).toHaveBeenCalledTimes(1);
    expect(request).not.toHaveBeenCalled();
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.fallback).not.toHaveBeenCalled();
    expect(host.editor.flushPendingInput).not.toHaveBeenCalled();
    expect(warning).toHaveBeenCalledTimes(1);
    replica.start();
    await act(async () => { await replica.ready; });
    await expectReadyMutations(host);
    expect(Reflect.apply(host.api[member], host.api, args)).toEqual(
      member === 'getDocument' ? host.editor.getDocument() : member === 'findInDocument' ? MATCHES : {
        pageNumber: 1, text: '[p] hello', paragraphs: [{ paraId: 'p', text: 'hello' }],
      }
    );
    expect(host.hydrate).toHaveBeenCalledTimes(1);
    expect(host.request).toHaveBeenCalledTimes(1);
    expect(request).not.toHaveBeenCalled();
    expect(host.fallback).not.toHaveBeenCalled();
    expect(warning).toHaveBeenCalledTimes(1);
  });
}

test('a host retrying DocxReplicaNotReadyError after flushPendingInput gets DocxAsyncOnlyError from a viewer at once', async () => {
  spyOn(console, 'warn').mockImplementation(() => {});
  const host = apiFor(true);
  for (const [member, args] of [['getDocument', []], ['getPageContent', [1]], ['findInDocument', ['hello']]] as const) {
    let attempts = 0;
    let surfaced: unknown;
    while (surfaced === undefined && attempts < 5) {
      attempts += 1;
      try {
        Reflect.apply(host.api[member], host.api, args);
      } catch (error) {
        if (error instanceof DocxReplicaNotReadyError) await host.api.flushPendingInput();
        else surfaced = error;
      }
    }
    expect(surfaced).toBeInstanceOf(DocxAsyncOnlyError);
    expect(attempts).toBe(1);
  }
  expect(host.editor.flushPendingInput).not.toHaveBeenCalled();
});

const NAVIGATION = [
  ['scrollToParaId', 'scrollToParagraph', ['p', { highlight: { color: 'red' } }]],
  ['scrollToCommentId', 'scrollToComment', [1]],
  ['scrollToChangeId', 'scrollToChange', [2]],
] as const;
for (const [member, twin, args] of NAVIGATION) {
  test(`${member} starts ${twin} immediately, returns true and drops a rejection`, async () => {
    const warning = spyOn(console, 'warn').mockImplementation(() => {});
    const legacy = mock(() => false);
    const asyncCall = mock(async () => { throw new Error('gone'); });
    const api = routeViewerRefAccess({ [member]: legacy, [twin]: asyncCall } as unknown as DocxEditorRef, () => true);
    expect(Reflect.apply(api[member], api, args)).toBe(true);
    expect(asyncCall).toHaveBeenCalledWith(...args);
    expect(legacy).not.toHaveBeenCalled();
    Reflect.apply(api[member], api, args);
    await Promise.resolve();
    expect(warning).toHaveBeenCalledTimes(1);
  });
}

const PASS_THROUGH = [
  'getPositionAtPoint', 'proposeChange', 'highlightRange', 'scrollToPosition',
  'getComments', 'readParagraphs', 'onDocumentChange',
] as const;
for (const member of PASS_THROUGH) {
  test(`${member} passes through the gated implementation in both session kinds`, () => {
    const warning = spyOn(console, 'warn').mockImplementation(() => {});
    const value = {};
    const call = mock(() => value);
    let viewer = false;
    const api = routeViewerRefAccess({ [member]: call } as unknown as DocxEditorRef, () => viewer);
    expect(Reflect.apply(api[member] as Function, api, ['argument'])).toBe(value);
    expect(warning).not.toHaveBeenCalled();
    viewer = true;
    expect(Reflect.apply(api[member] as Function, api, ['argument'])).toBe(value);
    expect(Reflect.apply(api[member] as Function, api, ['argument'])).toBe(value);
    expect(call).toHaveBeenCalledTimes(3);
    const deprecated = !['getComments', 'resolveComment', 'readParagraphs', 'onDocumentChange'].includes(member);
    expect(warning).toHaveBeenCalledTimes(deprecated ? 1 : 0);
    if (['getPositionAtPoint', 'highlightRange', 'scrollToPosition'].includes(member)) {
      expect(warning).toHaveBeenCalledWith(expect.stringContaining('keeps its synchronous behaviour in viewer sessions'));
    }
  });
}

const REFUSALS = [
  ['getEditorRef', [], null, true],
  ['getSelectionInfo', [], null, true],
  ['setParagraphStyle', [{ paraId: 'p', styleId: 'Normal' }], false, true],
  ['applyFormatting', [{ paraId: 'p', search: 'hello', marks: { bold: true } }], false, true],
  ['insertBreak', [{ paraId: 'p', type: 'page' }], false, true],
  ['addComment', [{ paraId: 'p', search: 'hello', text: 'Comment', author: 'Author' }], null, true],
  ['replyToComment', [1, 'Reply', 'Author'], null, true],
  ['insertComment', [{ paraId: 'p', search: 'hello', text: 'Comment', author: 'Author' }], null, false],
  ['insertCommentReply', [1, 'Reply', 'Author'], null, false],
  ['resolveComment', [1], undefined, false],
] as const;

for (const [member, args, value, deprecated] of REFUSALS) {
  test(`viewer ${member} refuses before the gated implementation and warns once per page`, async () => {
    const warning = spyOn(console, 'warn').mockImplementation(() => {});
    const gated = mock(() => 'editor-result');
    let viewer = false;
    const api = routeViewerRefAccess({ [member]: gated } as unknown as DocxEditorRef, () => viewer);
    expect(Reflect.apply(api[member] as Function, api, args)).toBe('editor-result');
    expect(gated).toHaveBeenCalledWith(...args);
    expect(warning).not.toHaveBeenCalled();
    viewer = true;
    const second = routeViewerRefAccess({ [member]: gated } as unknown as DocxEditorRef, () => true);
    for (const ref of [api, api, second]) {
      const result = Reflect.apply(ref[member] as Function, ref, args);
      if (member === 'insertComment' || member === 'insertCommentReply') expect(result).toBeInstanceOf(Promise);
      else expect(result).toBe(value);
      expect(await result).toBe(value);
    }
    expect(gated).toHaveBeenCalledTimes(1);
    expect(warning).toHaveBeenCalledTimes(deprecated ? 1 : 0);
    if (deprecated) {
      expect(warning.mock.calls[0]![0]).toContain(`[DocxEditor] ${member} is deprecated; returns ${String(value)} in viewer sessions.`);
    }
    if (member === 'getEditorRef') {
      for (const twin of ['getParagraphIdentities', 'resolveParagraphAnchors', 'readParagraphs', 'readSelectionInfo', 'findParagraphs', 'exportStructuredWithPages', 'proposeChanges']) {
        expect(warning.mock.calls[0]![0]).toContain(twin);
      }
    }
  });

  test(`viewer ${member} never hydrates or mutates the main-thread document`, async () => {
    spyOn(console, 'warn').mockImplementation(() => {});
    const host = apiFor(true, true);
    const result = Reflect.apply(host.api[member] as Function, host.api, args);
    if (member !== 'insertComment' && member !== 'insertCommentReply') expect(result).toBe(value);
    expect(await result).toBe(value);
    expect(host.setComments).not.toHaveBeenCalled();
    expect(host.sidebar).not.toHaveBeenCalled();
    for (const mutation of ['commentTextTarget', 'formatTextTarget', 'applyParagraphStyle', 'insertPageBreak'] as const) {
      expect(host.session[mutation]).not.toHaveBeenCalled();
    }
    expect(host.events).toEqual([]);
    expectNoReplica(host);
  });
}

test('viewer ref refusals remain active after worker read routing ends', async () => {
  spyOn(console, 'warn').mockImplementation(() => {});
  const host = apiFor(false, true, undefined, false, true);
  for (const [member, args, value] of REFUSALS) {
    expect(await Reflect.apply(host.api[member] as Function, host.api, args)).toBe(value);
  }
  expect(host.setComments).not.toHaveBeenCalled();
  expect(host.events).toEqual([]);
  expectNoReplica(host);
});

test('editor refusal members preserve synchronous edits and comment state', () => {
  const warning = spyOn(console, 'warn').mockImplementation(() => {});
  const host = apiFor();
  expect(host.api.getEditorRef() as unknown).toBe(host.editor);
  expect(host.api.setParagraphStyle({ paraId: 'p', styleId: 'Normal' })).toBe(true);
  expect(host.api.applyFormatting({ paraId: 'p', search: 'hello', marks: { bold: true } })).toBe(true);
  expect(host.api.insertBreak({ paraId: 'p', type: 'page' })).toBe(true);
  expect(host.api.addComment({ paraId: 'p', search: 'hello', text: 'Comment', author: 'Author' })).toBeNumber();
  expect(host.api.replyToComment(1, 'Reply', 'Author')).toBeNumber();
  host.api.resolveComment(1);
  expect(host.session.applyParagraphStyle).toHaveBeenCalledTimes(1);
  expect(host.session.formatTextTarget).toHaveBeenCalledTimes(1);
  expect(host.session.insertPageBreak).toHaveBeenCalledTimes(1);
  expect(host.session.commentTextTarget).toHaveBeenCalledTimes(1);
  expect(host.setComments).toHaveBeenCalledTimes(3);
  const resolve = host.setComments.mock.calls[2]![0] as unknown as (comments: Array<{ id: number }>) => unknown;
  expect(resolve([{ id: 1 }, { id: 2 }])).toEqual([{ id: 1, done: true }, { id: 2 }]);
  expect(warning).not.toHaveBeenCalled();
});

test('editor twins flush before reading or navigating and preserve synchronous results', async () => {
  const warning = spyOn(console, 'warn').mockImplementation(() => {});
  const host = apiFor();
  expect(host.api.getDocument()).toBe(host.pagedEditorRef.current!.getDocument());
  expect(host.api.getPageContent(1)).toBeNull();
  expect(await host.api.readSelectionInfo()).toEqual(host.api.getSelectionInfo());
  expect(host.events.slice(0, 2)).toEqual(['flush', 'selection']);
  expect(await host.api.findParagraphs('hello')).toEqual(host.api.findInDocument('hello'));
  for (const [member, twin, args] of NAVIGATION) {
    host.events.length = 0;
    expect(await Reflect.apply(host.api[twin], host.api, args)).toBe(Reflect.apply(host.api[member], host.api, args));
    expect(host.events[0]).toBe('flush');
  }
  host.events.length = 0;
  expect(await host.api.insertComment({ paraId: 'p', text: 'Comment', author: 'Author' })).toBeNumber();
  expect(host.events).toEqual(['flush', 'sync']);
  host.events.length = 0;
  expect(await host.api.insertCommentReply(1, 'Reply', 'Author')).toBeNumber();
  expect(host.events).toEqual(['flush']);
  expect(warning).not.toHaveBeenCalled();
});

test('unavailable editor twins have nothing to flush', async () => {
  const host = apiFor();
  host.pagedEditorRef.current = null;
  expect(await host.api.readSelectionInfo()).toBeNull();
  expect(await host.api.findParagraphs('hello')).toEqual([]);
  expect(await host.api.scrollToParagraph('p')).toBe(false);
  expect(await host.api.scrollToComment(1)).toBe(false);
  expect(await host.api.scrollToRange(TEXT_RANGE)).toBe(false);
  expect(await host.api.scrollToChange(1)).toBe(false);
  expect(await host.api.insertComment({ paraId: 'p', text: '', author: '' })).toBeNull();
});

test('viewer synchronous selection stays null without asking for a replica', () => {
  spyOn(console, 'warn').mockImplementation(() => {});
  const host = apiFor(true, true);
  expect(host.api.getSelectionInfo()).toBeNull();
  expect(host.request).not.toHaveBeenCalled();
  expect(host.hydrate).not.toHaveBeenCalled();
});

test('editor twins propagate failed input flushes', async () => {
  const host = apiFor();
  host.editor.flushPendingInput.mockImplementation(async () => { throw new Error('input failed'); });
  await expect(host.api.readSelectionInfo()).rejects.toThrow('input failed');
  await expect(host.api.findParagraphs('hello')).rejects.toThrow('input failed');
  await expect(host.api.scrollToParagraph('p')).rejects.toThrow('input failed');
  expect(host.editor.scrollToParaId).not.toHaveBeenCalled();
});

test('worker twins read through PagedEditor and authority without requesting a replica', async () => {
  const host = apiFor(true, true);
  const reads: DocxDocumentRead[] = [];
  const snapshot: ResidentProposalReply = {
    mirror: { version: 'v', proposals: { previewVersion: 0, entries: [] } },
    changedStories: [], geometry: { version: 'v', previewVersion: 0, proposals: '', targets: {}, hidden: [] },
    updates: [], stateVector: new Uint8Array(),
  };
  registerWorkerProposalAuthority(host.session, {
    proposal: async () => snapshot,
    documentRead: (async (read: DocxDocumentRead) => { reads.push(read); return { version: 'v', value: MATCHES }; }) as ResidentEngineWorkerClient['documentRead'],
    handOver: async () => ({ state: new Uint8Array(), version: 'v', proposals: snapshot.mirror.proposals }),
  }, { relayout: () => {}, current: () => true, laidOut: async () => {}, adopted: () => {}, handedOver: () => {}, contentChanged: () => {} });
  expect(await host.api.findParagraphs('hello', { limit: 3 })).toEqual(MATCHES);
  expect(reads).toEqual([{ kind: 'findParagraphs', query: 'hello', limit: 3 }]);
  expect(await host.api.readSelectionInfo()).toEqual(INFO);
  expect(await host.api.readPositionAtPoint(1, 2)).toBeNull();
  await host.api.scrollToParagraph('p', { highlight: { color: 'red' } });
  await host.api.scrollToComment(1);
  expect(await host.api.scrollToRange(TEXT_RANGE)).toBe(true);
  await host.api.scrollToChange(2);
  expect(host.editor.navigateViewer.mock.calls).toEqual([
    [{ kind: 'paragraphTarget', paraId: 'p' }, { highlight: { color: 'red' } }],
    [{ kind: 'commentTarget', commentId: '1' }],
    [{ kind: 'range', range: TEXT_RANGE }],
    [{ kind: 'revisionTarget', revisionId: '2' }],
  ]);
  expect(await host.api.insertCommentReply(1, 'Reply', 'Author')).toBeNull();
  expect(host.setComments).not.toHaveBeenCalled();
  expect(host.events).toEqual([]);
  expect(host.request).not.toHaveBeenCalled();
  expect(host.replica!.started).toBe(false);
});

test('content registration warns once per page and version subscriptions unsubscribe', () => {
  const warning = spyOn(console, 'warn').mockImplementation(() => {});
  apiFor(false).api.onContentChange(() => {});
  expect(warning).not.toHaveBeenCalled();
  const first = apiFor(true);
  first.api.onContentChange(() => {});
  const second = apiFor(true);
  second.api.onContentChange(() => {});
  expect(warning).toHaveBeenCalledTimes(1);
  const listener = mock(() => {});
  const unsubscribe = first.api.onDocumentChange(listener);
  for (const subscriber of first.subscribers) subscriber({ version: 'v2' });
  expect(listener).toHaveBeenCalledWith({ version: 'v2' });
  unsubscribe();
  expect(first.subscribers.size).toBe(0);
});

function deferred<T>() {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>((done) => { resolve = done; });
  return { promise, resolve };
}

function readAccess(answer: (read: DocxDocumentRead) => Promise<{ version: string; value: unknown }>) {
  const host = document.createElement('div');
  const frame = (version: string) => {
    const queries = { displayList: {} } as DisplayListQueries;
    stampWorkerFrameVersion(queries, version);
    markPresented(host, queries.displayList);
    return queries;
  };
  const state = { queries: frame('v'), current: true, selection: { anchor: 1, head: 1 } as { anchor: number; head: number } | null };
  const reads: DocxDocumentRead[] = [];
  const access: ViewerRefReadAccess = {
    read: (async (read: DocxDocumentRead) => { reads.push(read); return answer(read); }) as ResidentEngineWorkerClient['documentRead'],
    story: 'body', host: () => host, queries: () => state.queries,
    awaitFrame: async () => { state.queries = frame('v2'); return state.queries; },
    current: () => state.current, selection: () => state.selection,
  };
  return { access, state, reads, frame };
}

test('selection info includes a collapsed caret and avoids reading a cleared selection', async () => {
  const host = readAccess(async () => ({ version: 'v', value: INFO }));
  expect(await readViewerSelectionInfo(host.access)).toEqual(INFO);
  expect(host.reads).toEqual([{ kind: 'selectionInfo', story: 'body', anchor: 1, head: 1, expectVersion: 'v' }]);
  host.state.selection = null;
  expect(await readViewerSelectionInfo(host.access)).toBeNull();
  expect(host.reads.length).toBe(1);
});

test('selection info re-reads the newly presented version after supersession', async () => {
  const host = readAccess(async (read) => ({ version: 'expectVersion' in read && read.expectVersion === 'v' ? 'superseded' : 'v2', value: INFO }));
  expect(await readViewerSelectionInfo(host.access)).toEqual(INFO);
  expect(host.reads.map((read) => 'expectVersion' in read && read.expectVersion)).toEqual(['v', 'v2']);
});

for (const cleared of [false, true]) {
  test(`selection info ${cleared ? 'returns null when cleared' : 'reads a changed selection'} during the await`, async () => {
    const pending = deferred<{ version: string; value: unknown }>();
    const host = readAccess(async () => host.reads.length === 1 ? pending.promise : { version: 'v', value: INFO });
    const result = readViewerSelectionInfo(host.access);
    host.state.selection = cleared ? null : { anchor: 2, head: 5 };
    pending.resolve({ version: 'v', value: INFO });
    expect(await result).toEqual(cleared ? null : INFO);
    if (!cleared) expect(host.reads[1]).toEqual({ kind: 'selectionInfo', story: 'body', anchor: 2, head: 5, expectVersion: 'v' });
  });
}

const TARGETS: Exclude<ViewerNavigationTarget, { kind: 'range' }>[] = [
  { kind: 'paragraphTarget', paraId: 'p' }, { kind: 'commentTarget', commentId: '1' }, { kind: 'revisionTarget', revisionId: '2' },
];
for (const target of TARGETS) {
  test(`${target.kind} re-reads superseded frames, then selects and reveals`, async () => {
    const host = readAccess(async (read) => ({ version: 'expectVersion' in read && read.expectVersion === 'v' ? 'old' : 'v2', value: { anchor: 2, head: 5 } }));
    const apply = mock(() => {});
    expect(await navigateViewer(host.access, target, apply, { highlight: { color: 'red' } })).toBe(true);
    expect(host.reads).toEqual([{ ...target, story: 'body', expectVersion: 'v' }, { ...target, story: 'body', expectVersion: 'v2' }]);
    expect(apply).toHaveBeenCalledWith({ anchor: 2, head: 5 }, { highlight: { color: 'red' } });
  });
  test(`${target.kind} drops a reply when its navigation context is invalidated`, async () => {
    const pending = deferred<{ version: string; value: unknown }>();
    const host = readAccess(() => pending.promise);
    const apply = mock(() => {});
    const result = navigateViewer(host.access, target, apply);
    host.state.current = false;
    pending.resolve({ version: 'v', value: { anchor: 1, head: 5 } });
    expect(await result).toBe(false);
    expect(apply).not.toHaveBeenCalled();
  });
  test(`${target.kind} re-reads a reply whose frame was replaced while it waited`, async () => {
    const pending = deferred<{ version: string; value: unknown }>();
    const host = readAccess(async () => host.reads.length === 1 ? pending.promise : { version: 'v2', value: { anchor: 4, head: 8 } });
    const apply = mock(() => {});
    const result = navigateViewer(host.access, target, apply);
    host.state.queries = host.frame('v2');
    pending.resolve({ version: 'v', value: { anchor: 1, head: 5 } });
    expect(await result).toBe(true);
    expect(apply).toHaveBeenCalledWith({ anchor: 4, head: 8 }, undefined);
  });
  test(`${target.kind} returns false for a missing target`, async () => {
    const host = readAccess(async () => ({ version: 'v', value: null }));
    expect(await navigateViewer(host.access, target, () => { throw new Error('unexpected navigation'); })).toBe(false);
  });
}

test('superseded reads are bounded', async () => {
  const host = readAccess(async () => ({ version: 'old', value: null }));
  expect(await navigateViewer(host.access, TARGETS[0]!, () => {})).toBe(false);
  expect(host.reads.length).toBe(5);
});

test('viewer range navigation reveals the requested range in its presented frame', async () => {
  const host = readAccess(async (read) => {
    if (read.kind !== 'anchorTargets' || read.targets[0]?.kind !== 'range') throw new Error('unexpected read');
    const version = read.targets[0].version;
    return version === 'v'
      ? { version: 'v2', value: [{ ok: false }] }
      : { version, value: [{ ok: true, ranges: [{ from: 4, to: 8 }], paragraph: 1 }] };
  });
  const apply = mock(() => {});
  const target = { kind: 'range', range: TEXT_RANGE } as const;
  expect(await navigateViewer(host.access, target, apply)).toBe(true);
  expect(host.reads).toEqual([
    { kind: 'anchorTargets', targets: [{ ...target, version: 'v' }] },
    { kind: 'anchorTargets', targets: [{ ...target, version: 'v2' }] },
  ]);
  expect(apply).toHaveBeenCalledWith({ anchor: 4, head: 8 }, undefined);
});

test('viewer range navigation returns false when the worker cannot resolve the range', async () => {
  const host = readAccess(async () => ({ version: 'v', value: [{ ok: false }] }));
  const apply = mock(() => {});
  expect(await navigateViewer(host.access, { kind: 'range', range: TEXT_RANGE }, apply)).toBe(false);
  expect(apply).not.toHaveBeenCalled();
});

function trackedRangeDocument(): Uint8Array {
  const runs = '<w:r><w:t>A</w:t></w:r><w:del w:id="1" w:author="Reviewer"><w:r><w:delText>dd</w:delText></w:r></w:del>' +
    '<w:r><w:t>B</w:t></w:r><w:ins w:id="2" w:author="Reviewer"><w:r><w:t>ii</w:t></w:r></w:ins><w:r><w:t>C</w:t></w:r>';
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
    ['_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
    ['word/document.xml', toBytes('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>' +
      `<w:p w14:paraId="00000001">${runs}</w:p>` +
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>' +
      '<w:p w14:paraId="00000002"><w:r><w:t>Cell text</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:sectPr/></w:body></w:document>')],
  ])));
}

test('an unlinked empty styles part still rejects an unknown paragraph style', async () => {
  const source = trackedRangeDocument().slice().buffer;
  const styles = '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>';
  const unlinked = await updateMultipleFiles(source, new Map([['word/styles.xml', styles]]));
  const { api, editor } = apiFor();
  for (const [bytes, allowed] of [[source, true], [unlinked, false]] as const) {
    editor.getDocument().package = (await parseDocx(bytes, { preloadFonts: false })).package;
    expect(api.setParagraphStyle({ paraId: 'p', styleId: 'Unknown' })).toBe(allowed);
  }
});

test.each(['editing', 'viewing'] as const)('in-thread %s selects and reveals revision-view ranges', async (mode) => {
  const host = apiFor(false, false, undefined, false, mode === 'viewing');
  const session = await createYrsSession();
  sessions.push(session);
  session.openDocx(trackedRangeDocument(), true);
  const projection = createYrsPositionProjection(session, 'body');
  if (!projection) throw new Error('missing body projection');
  const locAt = (position: number, story: string) =>
    displayPositionToYrsLoc(createYrsInputPositionMap(story, session.paragraphSpans(story)), position);
  const input = {
    flushPendingInput: mock(async () => { host.events.push('flush'); }),
    setSelectionFromDisplay: (from: number, to: number, story: string) => {
      const start = locAt(from, story);
      const end = locAt(to, story);
      if (!start || !end) throw new Error('missing selection endpoints');
      host.events.push('select');
      session.setSelection(start, end);
    },
  };
  const scroll = mock((_position: number, _forParaIdScroll?: boolean) => { host.events.push('scroll'); });
  const hook = renderHook(() => {
    const ref = useRef<PagedEditorRef>(null);
    usePagedEditorRefApi({
      ref, yrsSession: session, yrsInputRef: { current: input as unknown as YrsInputRef },
      layout: null, documentFromYrs: () => null, runLayoutPipeline: () => {},
      getLayoutRequest: () => null, readLayoutRequest: async () => null,
      scrollToPositionImpl: scroll, revealPositionImpl: () => 'scrolled',
      scrollToParaIdImpl: () => false, scrollToPageImpl: () => {},
      setIsFocused: () => {}, onReadyRef: { current: undefined },
      yrsLocToDisplayPosition: (loc) => projection.positionForLoc(loc),
      syncYrsInputState: () => true, applyYrsFormatting: () => false, applyYrsCommand: () => false,
      getYrsPositionProjection: () => projection,
      displayPositionToYrsLoc: (position) => {
        if (typeof position !== 'number') return null;
        const target = projection.targetAt(position);
        return locAt(target.displayPosition, target.story);
      },
      getPositionAtPoint: () => null,
    });
    return ref;
  });
  host.pagedEditorRef.current = hook.result.current.current;
  const paraId = '00000001';
  const cases = {
    accepted: [[0, 1, 0, 1], [1, 1, 3, 3], [1, 2, 3, 4], [2, 3, 4, 5], [4, 5, 6, 7]],
    original: [[0, 1, 0, 1], [1, 2, 1, 2], [3, 4, 3, 4], [4, 4, 6, 6], [4, 5, 6, 7]],
  } as const;
  for (const view of ['accepted', 'original'] as const) {
    for (const [from, to, start, end] of cases[view]) {
      host.events.length = 0;
      const story = 'body';
      expect(await host.api.scrollToRange({ story, view, start: { paraId, offset: from }, end: { paraId, offset: to } })).toBe(true);
      const anchor = { story, paraId, offset: start };
      expect(session.selection()).toEqual({ anchor, head: { story, paraId, offset: end } });
      expect(scroll).toHaveBeenLastCalledWith(projection.positionForLoc(anchor), true);
      expect(host.events).toEqual(['flush', 'select', 'scroll']);
    }
    const selection = session.selection();
    for (const at of [{ paraId: '00000003', offset: 0 }, { paraId, offset: 6 }]) {
      host.events.length = 0;
      expect(await host.api.scrollToRange({ story: 'body', view, start: at, end: at })).toBe(false);
      expect(session.selection()).toEqual(selection);
      expect(host.events).toEqual(['flush']);
    }
  }
  const story = 'body:t0:r0c0';
  const cellId = '00000002';
  const start = { paraId: cellId, offset: 1 };
  const end = { paraId: cellId, offset: 5 };
  expect(await host.api.scrollToRange({ story, start, end, view: 'accepted' })).toBe(true);
  expect(session.selection()).toEqual({ anchor: { story, ...start }, head: { story, ...end } });
  expect(scroll).toHaveBeenLastCalledWith(projection.positionForLoc({ story, ...start }), true);
});


test('a newer paged navigation invalidates a pending worker navigation across ref rebuilds', async () => {
  const pending = deferred<void>();
  const bump = mock(() => {});
  const hook = renderHook(() => {
    const ref = useRef<PagedEditorRef>(null);
    usePagedEditorRefApi({
      ref, viewerSelection: true, bumpInputEpoch: bump, yrsInputRef: { current: null },
      layout: null, yrsSession: {} as YrsSession, documentFromYrs: () => null,
      runLayoutPipeline: () => {}, getLayoutRequest: () => null, readLayoutRequest: async () => null,
      scrollToPositionImpl: () => {}, revealPositionImpl: () => 'scrolled',
      scrollToParaIdImpl: () => false, scrollToPageImpl: () => {},
      setIsFocused: () => {}, onReadyRef: { current: undefined },
      yrsLocToDisplayPosition: () => null, syncYrsInputState: () => true,
      applyYrsFormatting: () => false, applyYrsCommand: () => false,
      getYrsPositionProjection: () => null, displayPositionToYrsLoc: () => null,
      getPositionAtPoint: () => null,
      navigateViewer: async (_target, _options, current) => {
        await pending.promise;
        return current?.() ?? false;
      },
    });
    return ref;
  });
  const first = hook.result.current.current!.navigateViewer(TARGETS[0]!);
  hook.rerender();
  hook.result.current.current!.scrollToPage(2);
  pending.resolve();
  expect(await first).toBe(false);
  const second = hook.result.current.current!.navigateViewer(TARGETS[1]!);
  expect(await second).toBe(true);
  expect(bump).not.toHaveBeenCalled();
});

test('held paged viewer flush and highlight use viewer input without a replica or projection', async () => {
  const session = { version: () => 'v' } as YrsSession;
  const release = mock(() => { throw new Error('unexpected viewer release'); });
  holdWorkerOpenDocument(session, release);
  const helpers = [
    spyOn(workerOpenReplica, 'requestWorkerOpenReplica'),
    spyOn(workerOpenReplica, 'awaitWorkerOpenReplica'),
    spyOn(workerOpenReplica, 'ensureWorkerOpenReplica'),
  ];
  const input = { flushPendingInput: mock(async () => {}), setSelectionFromDisplay: mock(() => {}) };
  const projection = mock(() => null);
  const scroll = mock(() => {});
  const hook = renderHook(() => {
    const ref = useRef<PagedEditorRef>(null);
    usePagedEditorRefApi({
      ref, viewerSelection: true, experimentalWorkerOpen: true, replicaReady: false,
      yrsInputRef: { current: input as unknown as YrsInputRef },
      layout: null, yrsSession: session, documentFromYrs: () => null,
      runLayoutPipeline: () => {}, getLayoutRequest: () => null, readLayoutRequest: async () => null,
      scrollToPositionImpl: scroll, revealPositionImpl: () => 'scrolled',
      scrollToParaIdImpl: () => false, scrollToPageImpl: () => {},
      setIsFocused: () => {}, onReadyRef: { current: undefined },
      yrsLocToDisplayPosition: () => null, syncYrsInputState: () => true,
      applyYrsFormatting: () => false, applyYrsCommand: () => false,
      getYrsPositionProjection: projection, displayPositionToYrsLoc: () => null,
      getPositionAtPoint: () => null,
    });
    return ref;
  });
  await hook.result.current.current!.flushPendingInput();
  hook.result.current.current!.highlightRange(2, 5);
  expect(input.flushPendingInput).toHaveBeenCalledTimes(1);
  expect(input.setSelectionFromDisplay).toHaveBeenCalledWith(2, 5);
  expect(scroll).toHaveBeenCalledWith(2, true);
  expect(projection).not.toHaveBeenCalled();
  expect(release).not.toHaveBeenCalled();
  for (const helper of helpers) expect(helper).not.toHaveBeenCalled();
});
