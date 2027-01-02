import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeEach, describe, expect, mock, spyOn, test } from 'bun:test';
import { createRef, Profiler, startTransition, StrictMode, Suspense, useEffect, useLayoutEffect, useState } from 'react';
import * as measurement from '@betteroffice/docx/layout';
import * as utils from '@betteroffice/docx/utils';
import * as yrs from '@betteroffice/docx/yrs';
import * as peerless from '@betteroffice/docx/worker';
import * as frameRender from '@betteroffice/docx/layout/render';
import type {
  DocxCommandFrame,
  DocxWorkerEditSession,
  DocxCommandInitReply,
  DocxEngineWorkerHostModule,
  DocxEngineWorkerRequest,
  DocxEngineWorkerResponse,
} from '@betteroffice/docx/yrs';
import { spyOnFontFetch } from '../../../../../fonts/src/fontFetch.test-support';
import type { FontProvider } from '@betteroffice/fonts/options';
import docxPackage from '../../../../../docx/package.json';
import { DocxEditor, type DocxEditorProps, type DocxEditorRef, type DocxErrorInfo } from '../../DocxEditor';
import { defineDocxPlugin } from '../../../plugins/defineDocxPlugin';
import type { DocxPluginContext } from '../../../plugins/types';
import * as core from '../hooks/useYrsCoreSession';
import * as display from '../hooks/useDisplayList';
import type { PeerlessEditSessionBinding } from '../hooks/usePeerlessEditSession';
import type { PeerlessEchoIntent } from './echoPainter';
import type { PeerlessFrameGeometry } from './viewStore';
import * as paged from './PeerlessPagedEditor';
import * as sessionHook from '../hooks/usePeerlessEditSession';
import type { PeerlessViewSnapshot } from './viewStore';
import { OUTLINE_RESERVED_SPACE } from '../../DocumentOutline';
import { SIDEBAR_DOCUMENT_SHIFT } from '../../sidebar/constants';
import { resetEngineChoiceForTests, setMissingWorkerCapabilitiesForTests } from '../internals/engineChoice';
import { resetDocxFileAliasWarningsForTests } from '../internals/fileAliases';
import { LEGACY_SYNC_API_PROP, PeerlessSyncApiError } from './contracts';

import { createInputAdmission } from './inputAdmission';
import { createPeerlessCommandBinding } from './commandBinding';
import { createEchoPainter } from './echoPainter';
import { createFramePresentation } from './framePresentation';
import { inputs, proposalHost } from './workerProposalHost.testing';
import { peerlessPreviewPaint } from './WorkerDocumentPreview';
import * as clipboard from './clipboard';
import * as clipboardHtml from '../internals/clipboardHtml';
import { pictureCases, pictureSource, smallPicture } from '../internals/pictureSize.testing';
import { PeerlessInput } from './PeerlessInput';
import * as pasteText from '../pasteOptions/pasteText';
import * as reviewLayer from '../../sidebar/TrackedChangesReview';
import * as sidebarView from '../../UnifiedSidebar';
import * as workerCommentsHook from './useWorkerComments';
import type { ReactSidebarItem } from '../../../plugin-api/types';
import { toast } from 'sonner';
import { buildReportIssueUrl } from '../../reportIssue';
import { ToolbarCommand, ToolbarCommandButton } from '../../toolbar/ToolbarCommand';
import { isMacPlatform } from '../../../commands/descriptors';
import * as toolbarView from '../DocxEditorToolbar';
import { useEditorChrome } from '../../EditorToolbarContext';
import { systemAutosaveTimers } from '../../../../../../shared/autosave/autosave';
import { loadMenuList } from '../../../../../../shared/react-toolbar/menuListLoader';
import * as focusTracker from '../../../../../../shared/plugin-host/focusTracker';

await loadMenuList();

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render, waitFor, within } = await import('@testing-library/react');
const restorers: (() => void)[] = [];
const source = Uint8Array.of(1, 2, 3);
const peerlessProps: DocxEditorProps = {
  documentBuffer: source,
};
const requests: DocxEngineWorkerRequest[] = [];
const workers: FakeWorker[] = [];
let coreSession: ReturnType<typeof installCore>;
let surface: ReturnType<typeof installSurface>;
let binding: PeerlessEditSessionBinding | undefined;
let hostJson: string;
let fontRequirements: measurement.ResidentFontRequirement[];
let holdInitial = false;
let holdPreviewPaint = false;
let failPreview = false;
let refuseCut = false;
let holdCut = false;
let failWholeOpen = false;
let failWarm: { error: string; terminal?: true; outOfMemory?: true } | null = null;
let recoverSurface = false;
let realSurface = false;
let documentVersions = false;
/** Per source preview, in order: whether its first page is built or missing. */
let previewPages: ('built' | 'none')[] = [];
const PREVIEW_EPOCHS = { built: 90, none: 1 } as const;

function hostMetadata() {
  return {
    referencedFonts: [] as string[],
    envelope: {
      wireVersion: 1,
      document: {
        package: {
          document: { content: [], sections: [] as {
            id: string; contentStart: number; contentEnd: number; properties: Record<string, unknown>;
          }[] },
          theme: {}, numbering: {}, settings: {}, fontTable: { fonts: [] },
          relationshipEntries: [], mediaEntries: [], chartEntries: [],
        },
      },
      embeddedFontParts: [],
    },
  };
}

class FakeWorker {
  onmessage: ((event: MessageEvent<DocxEngineWorkerResponse>) => void) | null = null;
  onerror: ((event: ErrorEvent) => void) | null = null;
  onmessageerror: ((event: MessageEvent) => void) | null = null;
  terminate = mock(() => {});
  initial: DocxCommandInitReply | undefined;
  text = '';
  holdEdits = false;
  holdSave = false;
  refuseNextEdit = false;
  refused = new Set<number>();
  fontRevision = 0;
  pendingReplies: DocxEngineWorkerResponse[] = [];
  nextSaveReport?: Extract<DocxEngineWorkerResponse, { ok: true }>['saveReport'];
  outOfMemory = false;
  checkpoints: { state: Uint8Array; epoch: number; version: number; throughSeq: number }[] = [];
  lastPaste: { version: number; length: number } | null = null;
  selection: yrs.DocxCommandSelection | null = null;

  constructor() {
    workers.push(this);
  }

  paste(command: { kind: string; payload: unknown }, version: number): 'applied' | 'refused' | null {
    if (command.kind !== 'pasteFragment' && command.kind !== 'replacePasteFragment') return null;
    const payload = command.payload as { fragment: yrs.DocxClipboardFragment; merge?: boolean; plain?: boolean };
    const text = payload.fragment.paragraphs.map(paragraph => paragraph.text).join('\n');
    const last = this.lastPaste;
    this.lastPaste = null;
    if (command.kind === 'pasteFragment') {
      this.text += text;
      this.lastPaste = { version: version + 1, length: text.length };
      return 'applied';
    }
    if (!last || last.version !== version) return 'refused';
    const chosen = `${payload.merge ? '<merge>' : payload.plain ? '<plain>' : '<source>'}${text}`;
    this.text = this.text.slice(0, this.text.length - last.length) + chosen;
    this.lastPaste = { version: version + 1, length: chosen.length };
    return 'applied';
  }

  documentVersion() {
    return documentVersions ? { documentVersion: `worker-${workers.indexOf(this) + 1}-${this.text.length}` } : {};
  }

  postMessage(message: DocxEngineWorkerRequest | DocxEngineWorkerHostModule) {
    if (!('id' in message)) return;
    requests.push(message);
    if (message.type === 'prepare-save') return;
    let response: DocxEngineWorkerResponse;
    if (message.type === 'warm' && failWarm) {
      response = { id: message.id, ok: false, ...failWarm };
    } else if (this.outOfMemory) {
      response = { id: message.id, ok: false, error: 'Worker heap limit exceeded', terminal: true, outOfMemory: true };
    } else if (message.type === 'checkpoint' && this.initial) {
      const { epoch, version, throughSeq } = this.initial;
      const checkpoint = { state: new TextEncoder().encode(this.text), epoch, version, throughSeq,
        recoveryState: { selection: this.selection, storedMarks: null, stickyPositions: [], cellSelection: null,
          proposals: { previewVersion: 0, entries: [] }, selections: [] } };
      this.checkpoints.push(checkpoint);
      response = { id: message.id, ok: true, checkpoint: { ...checkpoint, state: checkpoint.state.slice() } };
    } else if (message.type === 'openSource' && message.source.cut && refuseCut) {
      response = { id: message.id, ok: true, previewRefused: true };
    } else if (message.type === 'openSource' && !message.source.cut && failWholeOpen) {
      response = { id: message.id, ok: false, error: 'Whole source failed to open' };
    } else if (message.type === 'openSource') {
      this.text = message.source.state ? new TextDecoder().decode(message.source.state) : '';
      response = { id: message.id, ok: true, hostJson, sourceDocument: yrs.decodeDocxHostJson(hostJson, source).document, stateVector: new ArrayBuffer(0),
        ...(message.source.preview ? { frame: commandFrame(1).payload.frame, documentPreview: true,
          caret: { frameEpoch: 1, caretRect: null }, selection: null, layoutRevision: 1 } : {}) };
    } else if (message.type === 'previewSource') {
      response = failPreview ? { id: message.id, ok: false, error: 'Preview layout failed' } : { id: message.id, ok: true,
        frame: commandFrame(PREVIEW_EPOCHS[previewPages.shift() ?? 'built']).payload.frame, documentPreview: true,
        caret: { frameEpoch: 1, caretRect: null }, selection: null, layoutRevision: 1 };
    } else if (message.type === 'fontRequirements') {
      response = { id: message.id, ok: true, requirementsJson: JSON.stringify(fontRequirements) };
    } else if (message.type === 'save') {
      response = {
        id: message.id, ok: true,
        saved: realSurface ? new TextEncoder().encode(this.text).buffer : Uint8Array.of(4, 5).buffer,
        updates: [], version: 'saved',
        ...(this.nextSaveReport ? { saveReport: this.nextSaveReport } : {}),
      };
      this.nextSaveReport = undefined;
      if (this.holdSave) { this.pendingReplies.push(response); return; }
    } else if (message.type === 'documentRead') {
      response = { id: message.id, ok: true, read: { version: 'worker-version', value: message.read.kind === 'clipboardSlice' ? { text: 'Selected text', fragment: null }
        : message.read.kind === 'headings'
        ? [{ story: 'body', paraId: 'heading', text: 'Worker heading', level: 0, position: 1 }]
        : message.read.kind === 'exportStructuredWithPages' ? JSON.stringify({ ok: true, version: 'worker-version', content: { structured: { text: this.text }, layout: { pages: [{ pageIndex: 0 }, { pageIndex: 1 }] } } })
        : message.read.kind === 'sectionProperties' ? { version: 'worker-version', sections: [{ section: 'final', properties: { marginLeft: 2160 } }], paragraphs: [] }
        : message.read.kind === 'searchText' ? { matches: [], carried: -1 }
        : message.read.kind === 'rangeHighlights' || message.read.kind === 'reviewSnapshot' || message.read.kind === 'sidebar' ? null
        : message.read.kind === 'toolbarMetadata' ? { styles: [], fontFamilies: [] }
        : message.read.kind === 'commentLiveness' ? { live: [] }
        : message.read.kind === 'navigationTarget' ? { loc: { story: 'body', paraId: 'heading', offset: 0 }, position: 1 }
        : message.read.kind === 'listStories' ? { ok: true, version: 'worker-version', stories: [{ story: 'hf:rId3', kind: 'header', root: 'hf:rId3' }] }
        : message.read.kind === 'readStories' ? { ok: true, version: 'worker-version', view: 'accepted', stories: [{ story: 'hf:rId3', ok: true, paragraphs: [] }], truncated: false }
        : { ok: true, view: 'accepted', version: 'worker-version', paragraphs: [] } } };
    } else if (message.type === 'requestFullFrame' && this.initial) {
      response = { id: message.id, ok: true, commandAck: { ...this.initial, frame: { ...commandFrame(this.initial.throughSeq + 1), coversThroughSeq: this.initial.throughSeq } } };
    } else if (message.type === 'commandInit') {
      const { session, incarnation, epoch, version = 0, throughSeq = 0, readOnly, layoutRevision, recoveryState } = message.request;
      this.selection = recoveryState?.selection ?? null;
      const initial: DocxCommandInitReply = {
        session, incarnation, epoch, version, throughSeq, outcomes: [], selection: this.selection,
        editState: {
          readOnly, toolbar: null, effectiveFormatting: null, storedMarks: null, ...this.documentVersion(),
          canUndo: false, canRedo: false, hyperlink: null, tableContext: null,
        },
        frame: realSurface ? { ...commandFrame(throughSeq + 1), coversThroughSeq: throughSeq } : {
          coversThroughSeq: throughSeq, revision: 1,
          payload: { frame: commandFrame(1).payload.frame, caret: { frameEpoch: 1, caretRect: null }, layoutRevision,
            stagedPresentation: { frameEpoch: 1, pages: [] } },

        },
      };
      this.initial = initial;
      response = { id: message.id, ok: true, commandInitial: initial };
      if (holdInitial) { this.pendingReplies.push(response); return; }
    } else if (message.type === 'edit' && this.initial) {
      const command = message.command;
      const state = this.initial;
      const readOnlyRefusal = command.kind === 'insertText' && state.editState.readOnly;
      const refused = this.refuseNextEdit || readOnlyRefusal;
      this.refuseNextEdit = false;
      const cancelled = command.afterSeq !== undefined && this.refused.has(command.afterSeq);
      if (refused || cancelled) this.refused.add(command.seq);
      const pasted = refused || cancelled ? null : this.paste(command, state.version);
      if (pasted === 'refused') this.refused.add(command.seq);
      const readOnly = !refused && !cancelled && command.kind === 'setReadOnly'
        ? (command.payload as { readOnly: boolean }).readOnly : state.editState.readOnly;
      if (!refused && !cancelled && command.kind === 'insertText') this.text += (command.payload as { text: string }).text;
      if (pasted === 'applied') {
        const caret = { story: 'body', paraId: 'a', offset: this.text.length };
        this.selection = { anchor: caret, focus: caret };
      }
      const ack = {
        session: state.session, incarnation: state.incarnation, epoch: state.epoch,
        version: state.version + ((!refused && !cancelled && command.kind === 'insertText') || pasted === 'applied' ? 1 : 0), throughSeq: command.seq,
        outcomes: [{
          seq: command.seq,
          status: refused ? 'refused' as const : cancelled ? 'cancelled' as const : pasted === 'refused' ? 'refused' as const :
            command.kind === 'insertText' || pasted === 'applied' ? 'applied' as const : 'noop' as const,
          ...(refused ? { reason: readOnlyRefusal ? 'read-only' : 'stale-version' } :
            cancelled ? { reason: 'dependency-refused' } : pasted === 'refused' ? { reason: 'paste-changed' } : {}),
        }],
        editState: { ...state.editState, readOnly, ...this.documentVersion() },
        ...((command.kind === 'select' || (command.kind === 'navigate' && (command.payload as yrs.DocxCommandPayloads['navigate']).extend)) ? { selection: { anchor: { story: 'body', paraId: 'a', offset: 0 }, focus: { story: 'body', paraId: 'a', offset: 13 } } } : {}),
        ...(pasted === 'applied' ? { selection: this.selection } : {}),
        ...(realSurface ? { frame: { ...commandFrame(command.seq + 1), coversThroughSeq: command.seq } } : {}),
      };
      this.initial = { ...state, ...ack };
      response = { id: message.id, ok: true, commandAck: ack };
      if (!refused && !cancelled && command.kind === 'setFontEnvironment') {
        response.fontEnvironmentEvent = { session: state.session, incarnation: state.incarnation, epoch: state.epoch,
          phase: 'ready', revision: ++this.fontRevision, families: (command.payload as yrs.DocxCommandPayloads['setFontEnvironment']).families };
      }
      if (this.holdEdits) {
        this.pendingReplies.push(response);
        return;
      }
    } else {
      response = { id: message.id, ok: true };
      if (message.type === 'attachCanvases' && holdPreviewPaint) { this.pendingReplies.push(response); return; }
    }
    if (message.type === 'openSource' && message.source.cut && holdCut) { this.pendingReplies.push(response); return; }
    queueMicrotask(() => this.onmessage?.({ data: response } as MessageEvent<DocxEngineWorkerResponse>));
  }
}

function fakeBinding(session: DocxWorkerEditSession<PeerlessEchoIntent>, initial: DocxCommandInitReply): PeerlessEditSessionBinding {
  const snapshot: PeerlessViewSnapshot = {
    identity: { session: initial.session, incarnation: initial.incarnation, epoch: initial.epoch },
    version: initial.version, throughSeq: initial.throughSeq, presentedThroughSeq: 0,
    workerSelection: initial.selection, anchors: null, editState: initial.editState, geometry: null,
  };
  const viewStore: PeerlessEditSessionBinding['viewStore'] = {
    subscribe: () => () => {}, getSnapshot: () => snapshot, getServerSnapshot: () => snapshot,
    acceptWorkerState() {}, installFrameGeometry() {}, setProvisionalCaret() {}, dispose() {},
  };
  const echoPainter: PeerlessEditSessionBinding['echoPainter'] = {
    installContext() {}, restoreBackground: () => false, preview: () => undefined,
    paint() {}, drop() {}, reconcile() {}, disable() {}, dispose() {},
  };
  const admission = createInputAdmission({ session, viewStore, echoPainter });
  return {
    session, viewStore, echoPainter, admission,
    commands: createPeerlessCommandBinding(admission),
    presentation: { hooks: { paint() {}, drop() {}, present() {} }, present: () => true, invalidate() {}, dispose() {} },
  };
}

function commandFrame(epoch: number, base = 0): DocxCommandFrame {
  const bytes = new Uint8Array(88);
  bytes.set([0x46, 0x44, 0x56, 0x31]);
  const data = new DataView(bytes.buffer);
  data.setUint16(4, 1, true);
  data.setUint16(6, 80, true);
  data.setUint32(8, bytes.length, true);
  data.setUint32(12, base === 0 ? 1 : 0, true);
  data.setBigUint64(16, 1n, true);
  data.setBigUint64(24, 1n, true);
  data.setBigUint64(32, BigInt(epoch), true);
  data.setBigUint64(40, BigInt(base), true);
  data.setUint32(56, 80, true);
  data.setUint32(60, 80, true);
  data.setUint32(64, 4, true);
  data.setUint32(68, 88, true);
  return {
    coversThroughSeq: epoch - 1, revision: epoch,
    ...(base ? { baseRevision: base } : {}),
    payload: { frame: bytes.buffer, caret: { frameEpoch: epoch, caretRect: null }, layoutRevision: epoch,
      stagedPresentation: { frameEpoch: epoch, pages: [] } },
  };
}

function previewPage(epoch: number): frameRender.RetainedFramePage | null {
  if (epoch !== PREVIEW_EPOCHS.built) return null;
  return { pageIndex: 0, pageId: 1n, fingerprint: 1n, primitiveIds: new BigUint64Array(0),
    page: { pageIndex: 0, width: 816, height: 1056, primitives: [] } };
}

function installPreviewPages() {
  const apply = frameRender.applyFrameDelta;
  const applied = spyOn(frameRender, 'applyFrameDelta').mockImplementation((previous, delta) => {
    const frame = apply(previous, delta);
    const page = previous === null ? previewPage(delta.frameEpoch) : null;
    return page ? { ...frame, pages: [page] } : frame;
  });
  const canvas = window.HTMLCanvasElement.prototype as { transferControlToOffscreen?: () => unknown };
  const transfer = Object.getOwnPropertyDescriptor(canvas, 'transferControlToOffscreen');
  Object.defineProperty(canvas, 'transferControlToOffscreen', { configurable: true, value: () => ({}) });
  return () => {
    applied.mockRestore();
    if (transfer) Object.defineProperty(canvas, 'transferControlToOffscreen', transfer);
    else Reflect.deleteProperty(canvas, 'transferControlToOffscreen');
  };
}

function installCore() {
  return spyOn(core, 'useYrsCoreSession').mockReturnValue({
    session: null, sessionGeneration: null, replicaReady: false, workerProposalsReady: false,
    requestReplica() {}, storyBlocks: () => null, bodyBlocks: () => null,
    inputPositionMap: () => null, displayPositionToLoc: () => null, locToDisplayPosition: () => null,
    documentFromYrs: () => null, publishDirectInput() {}, previewing: false, handoffFrom: null,
    opening: false, notifyFramePresented() {}, failOpening: () => false,
    scheduleCompatibilityWarm() {}, cancelCompatibilityWarm() {},
  });
}

function installSurface() {
  return spyOn(paged, 'PeerlessPagedEditor').mockImplementation(function Surface({ sessionOptions, onReady }) {
    const [opened, setOpened] = useState(false);
    useEffect(() => {
      const controller = new AbortController();
      let session: DocxWorkerEditSession<PeerlessEchoIntent> | undefined;
      void sessionOptions.openConnection(sessionOptions.source, controller.signal).then((value) => {
        if (controller.signal.aborted) void value.client.dispose();
        else {
          session = peerless.createDocxWorkerEditSession<typeof sessionOptions.source, PeerlessEchoIntent>({
            source: sessionOptions.source,
            connection: value,
            echo: { paint() {}, drop() {}, present() {} },
            recovery: recoverSurface && sessionOptions.recovery ? sessionOptions.recovery
              : { reopen: () => Promise.reject(new Error('unexpected recovery')) },
            ...(recoverSurface ? { maxRecoveryAttempts: 1, checkpointPolicy: () => true } : {}),
          });
          binding = fakeBinding(session, value.initial);
          onReady?.(binding);
          setOpened(true);
        }
      }, (error: Error) => { if (!controller.signal.aborted) sessionOptions.onError?.(error); });
      return () => {
        void session?.dispose();
        controller.abort();
      };
    }, [sessionOptions]);
    return <div data-testid="docx-worker-paged-editor" data-opened={opened}>
      <div data-page-id="17"><canvas data-testid="page-canvas" /></div>
      <div data-page-index="0"><canvas data-testid="index-canvas" /></div>
    </div>;
  });
}

beforeEach(() => {
  holdInitial = false;
  holdPreviewPaint = false;
  failPreview = false;
  refuseCut = false;
  holdCut = false;
  failWholeOpen = false;
  failWarm = null;
  recoverSurface = false;
  realSurface = false;
  documentVersions = false;
  previewPages = [];
  restorers.push(installPreviewPages());
  setMissingWorkerCapabilitiesForTests([]);
  requests.length = 0;
  workers.length = 0;
  binding = undefined;
  hostJson = JSON.stringify(hostMetadata());
  fontRequirements = [];
  let nextFontId = 70;
  const textEngine = spyOn(measurement, 'getRustTextEngine').mockResolvedValue({
    registerFont: () => nextFontId++, registerSubstituteFont: (base) => base, clearFonts() {},
  });
  restorers.push(() => textEngine.mockRestore());
  const worker = Object.getOwnPropertyDescriptor(globalThis, 'Worker');
  Object.defineProperty(globalThis, 'Worker', { configurable: true, value: FakeWorker });
  restorers.push(() => {
    if (worker) Object.defineProperty(globalThis, 'Worker', worker);
    else Reflect.deleteProperty(globalThis, 'Worker');
  });
  coreSession = installCore();
  surface = installSurface();
  restorers.push(() => coreSession.mockRestore(), () => surface.mockRestore());
});

afterEach(async () => {
  cleanup();
  await act(async () => { await new Promise<void>(resolve => setTimeout(resolve, 0)); });
  for (const restore of restorers.splice(0).reverse()) restore();
  resetEngineChoiceForTests();
});
afterAll(async () => {
  await act(async () => { await new Promise<void>((resolve) => setImmediate(resolve)); });
  if (ownsDom) await GlobalRegistrator.unregister();
});

async function shellRenderFixture(extra: Pick<DocxEditorProps, 'showHostProposalsInSidebar'> = {}) {
  const h = proposalHost({ automatic: false });
  const geometry = h.binding.viewStore.getSnapshot().geometry!;
  h.binding.viewStore.installFrameGeometry({ ...geometry, frameEpoch: geometry.frameEpoch + 1,
    pages: [{ page: { pageId: '1', pageIndex: 0 }, bounds: { x: 0, y: 0, width: 600, height: 800 },
      transform: [1, 0, 0, 1, 0, 0], displayPage: { pageIndex: 0, width: 600, height: 800, primitives: [], sectionIndex: 0 } }] });
  const probe = mock(() => { useEditorChrome(); return <div data-testid="toolbar-probe" />; });
  const toolbar = spyOn(toolbarView, 'DocxEditorToolbar').mockImplementation(probe);
  restorers.push(() => toolbar.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} {...extra} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  await act(async () => { await new Promise<void>(resolve => setImmediate(resolve)); });
  return { h, view, probe, present: async (change: (geometry: PeerlessFrameGeometry) => void = () => {}) => {
    const next = structuredClone(h.binding.viewStore.getSnapshot().geometry!);
    next.frameEpoch++;
    change(next);
    await act(async () => { h.binding.viewStore.installFrameGeometry(next); });
  } };
}

test('paint-only frame bursts keep the shell toolbar stable and point reads use the newest display page', async () => {
  const { h, view, probe, present } = await shellRenderFixture();
  const count = probe.mock.calls.length, surfaces = surface.mock.calls.length;
  const initialPage = h.binding.viewStore.getSnapshot().geometry!.pages[0]!;
  for (let index = 1; index <= 40; index++) {
    await present(geometry => { geometry.pages[0]!.displayPage!.sectionIndex = index; });
  }
  expect(probe.mock.calls.length).toBe(count);
  expect(surface.mock.calls.length - surfaces).toBeLessThanOrEqual(2);
  const onPartPoint = surface.mock.calls.at(-1)![0].onPartPoint!;
  const intent = { page: initialPage.page, x: 10, y: 5, clickCount: 2, frameEpoch: 1, layoutRevision: 1,
    modifiers: { shift: false, alt: false, ctrl: false, meta: false } };
  const query = spyOn(frameRender, 'findDisplayListHyperlinkAtPoint');
  restorers.push(() => query.mockRestore());
  await act(async () => { onPartPoint({ page: initialPage, x: 10, y: 100, clickCount: 1, intent: { ...intent, clickCount: 1 } }); });
  expect(query.mock.calls.at(-1)![0].pages[0]!.sectionIndex).toBe(40);
  view.unmount(); h.controller.dispose();
});

test('a press in a note goes the way of every press, in order with what follows it', async () => {
  const { h, view, present } = await shellRenderFixture();
  await present(geometry => {
    const { page: { pageId, pageIndex } } = geometry.pages[0]!;
    geometry.parts = [{ kind: 'footnote', story: 'fn:2', pageId, pageIndex, x: 0, y: 90, width: 100, height: 20 }];
  });
  const page = h.binding.viewStore.getSnapshot().geometry!.pages[0]!;
  const intent = { page: page.page, x: 10, y: 100, clickCount: 1, frameEpoch: 1, layoutRevision: 1,
    modifiers: { shift: false, alt: false, ctrl: false, meta: false } };
  expect(surface.mock.calls.at(-1)![0].onPartPoint!({ page, x: 10, y: 100, clickCount: 1, intent })).toBe(false);
  view.unmount(); h.controller.dispose();
});

for (const [name, change] of [
  ['page bounds', (geometry: PeerlessFrameGeometry) => { geometry.pages[0]!.bounds.width++; }],
  ['caret', (geometry: PeerlessFrameGeometry) => { geometry.caret = { x: 10, y: 20, width: 1, height: 12 }; }],
  ['selection', (geometry: PeerlessFrameGeometry) => { geometry.selectionRects = [{ x: 10, y: 20, width: 20, height: 12 }]; }],
  ['layoutRevision', (geometry: PeerlessFrameGeometry) => { geometry.layoutRevision++; }],
] as const) {
  test(`${name} frames still render the shell and leave the toolbar alone`, async () => {
    const { h, view, probe, present } = await shellRenderFixture();
    const count = probe.mock.calls.length, surfaces = surface.mock.calls.length;
    await present(change);
    expect(surface.mock.calls.length).toBeGreaterThan(surfaces);
    expect(probe.mock.calls.length).toBe(count);
    view.unmount(); h.controller.dispose();
  });
}

test('a shell showing host proposals still follows every frame', async () => {
  const { h, view, present } = await shellRenderFixture({ showHostProposalsInSidebar: true });
  const surfaces = surface.mock.calls.length;
  await present();
  expect(surface.mock.calls.length).toBeGreaterThan(surfaces);
  view.unmount(); h.controller.dispose();
});

test('document edits still render the shell', async () => {
  const { h, view } = await shellRenderFixture();
  const surfaces = surface.mock.calls.length;
  await act(async () => { await h.submit('insertText', { text: 'x' }, {}).ack; });
  expect(surface.mock.calls.length).toBeGreaterThan(surfaces);
  view.unmount(); h.controller.dispose();
});

test('the toolbar follows its own props and chrome configuration', async () => {
  const { h, view, probe } = await shellRenderFixture();
  const count = probe.mock.calls.length;
  await act(async () => { view.rerender(<DocxEditor {...peerlessProps} documentName="renamed" />); });
  expect(probe.mock.calls.length).toBeGreaterThan(count);
  expect((probe.mock.calls.at(-1) as unknown as [{ documentName?: string }])[0].documentName).toBe('renamed');
  const named = probe.mock.calls.length;
  await act(async () => { view.rerender(<DocxEditor {...peerlessProps} documentName="renamed" showZoomControl={false} />); });
  expect(probe.mock.calls.length).toBeGreaterThan(named);
  view.unmount(); h.controller.dispose();
});

test('a mounted host receives four proposals and a versioned plugin proposal event', async () => {
  const h = proposalHost();
  const ref = createRef<DocxEditorRef>();
  const events: { generation: string; version: string; previewVersion: number }[] = [];
  const snapshots: yrs.DocxProposalSnapshot[] = [];
  const plugin = defineDocxPlugin({ id: 'host-proposals', createState: () => null,
    async onEvent(context, event) {
      if (event.type !== 'proposal-change') return;
      events.push(event);
      snapshots.push(await ref.current!.getProposals());
      expect(context.snapshot.version).toBe(event.version);
    },
  });
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation(h.readAt as never);
  restorers.push(() => readAt.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} ref={ref} allowHostProposals plugins={[plugin]} showToolbar={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  await act(async () => {
    expect(await ref.current!.proposeChanges({ expectVersion: 'native-0', proposals: inputs })).toEqual({ ok: true, snapshot: h.snapshot() });
    expect(await ref.current!.getProposals()).toEqual(h.snapshot());
  });
  await waitFor(() => expect(snapshots.at(-1)?.proposals).toHaveLength(4));
  expect(events.at(-1)).toMatchObject({ generation: expect.any(String), version: h.snapshot().version, previewVersion: h.snapshot().previewVersion });
  view.unmount();
  h.controller.dispose();
});

test('a read-only viewer host proposing from its ref callback at mount gets the proposals once the worker document is ready', async () => {
  holdInitial = true;
  const h = proposalHost({ readOnly: true });
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation(h.readAt as never);
  restorers.push(() => readAt.mockRestore());
  const errors: Error[] = [];
  let proposed: Promise<yrs.DocxProposalResult> | undefined;
  const attach = (editor: DocxEditorRef | null) => {
    if (editor && !proposed) proposed = editor.proposeChanges({ expectVersion: 'native-0', proposals: inputs });
  };
  const view = render(<DocxEditor {...peerlessProps} ref={attach} mode="viewing" readOnly allowHostProposals showToolbar={false}
    onError={error => errors.push(error)} />);
  await waitFor(() => expect(surface.mock.calls.length).toBeGreaterThan(0));
  expect(proposed).toBeDefined();
  expect(h.submit).not.toHaveBeenCalled();
  await act(async () => {
    surface.mock.calls.at(-1)![0].onReady!(h.binding);
    expect(await proposed).toEqual({ ok: true, snapshot: h.snapshot() });
  });
  expect(h.snapshot().proposals).toHaveLength(4);
  expect(errors).toEqual([]);
  view.unmount();
  h.controller.dispose();
});

test('worker host proposal sidebar cards follow the public visibility prop', async () => {
  const h = proposalHost();
  await h.submit('propose', { proposals: inputs }, {}).ack;
  h.binding.viewStore.getSnapshot().geometry!.pages = [0, 1].map(pageIndex => ({
    page: { pageId: String(pageIndex), pageIndex }, bounds: { x: 0, y: pageIndex * 820, width: 600, height: 800 },
    transform: [1, 0, 0, 1, 0, pageIndex * 820] as const,
  }));
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation(h.readAt as never);
  restorers.push(() => readAt.mockRestore());
  const element = (showHostProposalsInSidebar: boolean) => <DocxEditor {...peerlessProps} allowHostProposals
    commentsSidebarOpen showHostProposalsInSidebar={showHostProposalsInSidebar} showToolbar={false} />;
  const view = render(element(false));
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  expect(view.container.querySelectorAll('.docx-tracked-change-card')).toHaveLength(0);
  view.rerender(element(true));
  await waitFor(() => expect(view.container.querySelectorAll('.docx-tracked-change-card')).toHaveLength(4));
  expect(view.container.textContent).toContain('Reviewer');
  view.rerender(element(false));
  await waitFor(() => expect(view.container.querySelectorAll('.docx-tracked-change-card')).toHaveLength(0));
  view.unmount();
  h.controller.dispose();
});

test('worker host proposal cards alone leave an uncontrolled sidebar closed', async () => {
  const h = proposalHost();
  await h.submit('propose', { proposals: inputs }, {}).ack;
  h.binding.viewStore.getSnapshot().geometry!.pages = [0, 1].map(pageIndex => ({
    page: { pageId: String(pageIndex), pageIndex }, bounds: { x: 0, y: pageIndex * 820, width: 600, height: 800 },
    transform: [1, 0, 0, 1, 0, pageIndex * 820] as const,
  }));
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation(h.readAt as never);
  restorers.push(() => readAt.mockRestore());
  const element = (open?: boolean) => <DocxEditor {...peerlessProps} allowHostProposals showHostProposalsInSidebar
    {...(open === undefined ? {} : { commentsSidebarOpen: open })} showToolbar={false} />;
  const view = render(element(true));
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  await waitFor(() => expect(view.container.querySelectorAll('.docx-tracked-change-card')).toHaveLength(4));
  view.rerender(element());
  await act(async () => {});
  expect(view.container.querySelectorAll('.docx-tracked-change-card')).toHaveLength(0);
  view.unmount();
  h.controller.dispose();
});

test('scroll-only display window updates keep review rects, props and card renders stable', async () => {
  const h = proposalHost({ automatic: false });
  h.binding.viewStore.getSnapshot().geometry!.pages = [{ page: { pageId: '0', pageIndex: 0 },
    bounds: { x: 0, y: 0, width: 600, height: 800 }, transform: [1, 0, 0, 1, 0, 0] as const }];
  const base = await h.readAt({ kind: 'reviewSnapshot', expectPreviewVersion: 0 }, h.snapshot().version) as { value: yrs.DocxReviewSnapshot };
  const review = { ...base.value, revisions: [{ revisionId: '7', kind: 'insertion', author: 'Editor', date: '2026-10-01T00:00:00Z', preview: 'Typed',
    range: { story: 'body', start: { paraId: 'p0', offset: 0 }, end: { paraId: 'p0', offset: 5 } } }],
  revisionGeometry: { 7: [{ pageIndex: 0, x: 30, y: 40, width: 50, height: 12 }] } };
  const sidebar = { comments: [], revisions: [{ key: 'revision-7', start: { story: 'body', position: 1 } }], trackedChanges: {
    entries: [{ revisionId: 7, type: 'insertion', text: 'Typed', author: 'Editor', date: '2026-10-01T00:00:00Z', from: 1, to: 6 }], commentToRevision: [] } };
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation((async (request: { kind: string }, version: string) =>
    ({ status: 'ok', version, value: request.kind === 'sidebar' ? sidebar : request.kind === 'reviewSnapshot' ? review
      : request.kind === 'toolbarMetadata' ? { styles: [], fontFamilies: [] } : null })) as never);
  restorers.push(() => readAt.mockRestore());
  let scans = 0;
  review.revisionGeometry = new Proxy(review.revisionGeometry, { ownKeys(target) { scans++; return Reflect.ownKeys(target); } });
  const layer = spyOn(reviewLayer, 'TrackedChangesReview');
  const column = spyOn(sidebarView, 'UnifiedSidebar');
  restorers.push(() => layer.mockRestore(), () => column.mockRestore());
  const renderCard = mock(({ measureRef }: Parameters<NonNullable<NonNullable<DocxEditorProps['trackedChanges']>['renderCard']>>[0]) =>
    <div ref={measureRef} data-testid="review-card">Typed</div>);
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} trackedChanges={{ renderCard }} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  await waitFor(() => expect(view.getByTestId('review-card')).toBeTruthy());
  await act(async () => { await new Promise<void>(resolve => requestAnimationFrame(() => resolve())); });
  const before = layer.mock.calls.at(-1)![0];
  const columnBefore = column.mock.calls.at(-1)![0];
  const renders = renderCard.mock.calls.length;
  const scansBefore = scans;
  for (const window of [[1, 4], [2, 5], [3, 6]] as const) {
    const updates = layer.mock.calls.length;
    await act(async () => { surface.mock.calls.at(-1)![0].onDisplayWindowChange!(window); });
    expect(layer.mock.calls.length).toBeGreaterThan(updates);
    const after = layer.mock.calls.at(-1)![0];
    for (const key of ['items', 'rects', 'pages', 'select', 'setActive', 'acceptAll', 'collaboration'] as const) expect(after[key]).toBe(before[key]);
    const columnAfter = column.mock.calls.at(-1)![0];
    for (const key of ['items', 'anchorPositions', 'renderedDomContext', 'onExpandedItemChange'] as const) expect(columnAfter[key]).toBe(columnBefore[key]);
    expect(scans).toBe(scansBefore);
    expect(renderCard.mock.calls.length).toBe(renders);
  }
  view.unmount();
  h.controller.dispose();
});

async function reviewCardRenderFixture() {
  const h = proposalHost({ automatic: false });
  const frame = h.binding.viewStore.getSnapshot().geometry!;
  frame.pages = [{ page: { pageId: '0', pageIndex: 0 }, bounds: { x: 0, y: 0, width: 600, height: 800 },
    transform: [1, 0, 0, 1, 0, 0], displayPage: { pageIndex: 0, width: 600, height: 800, primitives: [], sectionIndex: 0 } }];
  const base = await h.readAt({ kind: 'reviewSnapshot', expectPreviewVersion: 0 }, h.snapshot().version) as { value: yrs.DocxReviewSnapshot };
  let review: yrs.DocxReviewSnapshot = { ...base.value, uiComments: [noteComment(3, 'First note'), noteComment(4, 'Second note'),
    noteComment(5, 'Comment reply', { parentId: 3 }), noteComment(6, 'Change reply', { parentId: 7 })],
    commentIds: { first: 3, second: 4 }, commentGeometry: {
      first: [{ pageIndex: 0, x: 30, y: 240, width: 50, height: 12 }],
      second: [{ pageIndex: 0, x: 30, y: 340, width: 50, height: 12 }],
    }, revisions: [7, 8].map(id => ({ revisionId: String(id), kind: 'insertion' as const, story: 'body', author: `Reviewer ${id}`,
      date: '2026-10-01T00:00:00Z', preview: `Change ${id}`,
      range: { story: 'body', start: { paraId: 'p0', offset: id }, end: { paraId: 'p0', offset: id + 1 } } })),
    revisionGeometry: { 7: [{ pageIndex: 0, x: 30, y: 40, width: 50, height: 12 }], 8: [{ pageIndex: 0, x: 30, y: 140, width: 50, height: 12 }] } };
  let entries = [7, 8].map(id => ({ revisionId: id, type: 'insertion' as const, text: `Change ${id}`, author: `Reviewer ${id}`, from: id, to: id + 1 }));
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation((async (request: { kind: string }, version: string) => {
    const geometry = h.binding.viewStore.getSnapshot().geometry!;
    return { status: 'ok', version, value: request.kind === 'sidebar'
      ? structuredClone({ comments: [], revisions: entries.map(entry => ({ key: `revision-${entry.revisionId}`, start: { story: 'body', position: entry.from } })),
        trackedChanges: { entries, commentToRevision: [] } })
      : request.kind === 'reviewSnapshot' ? structuredClone({ ...review, version: h.snapshot().version, frameEpoch: geometry.frameEpoch,
        layoutRevision: geometry.layoutRevision, proposals: { ...review.proposals, version: h.snapshot().version },
        proposalGeometry: { ...review.proposalGeometry, version: h.snapshot().version } })
      : request.kind === 'toolbarMetadata' ? { styles: [], fontFamilies: [] } : null };
  }) as never);
  const counts = new Map<string, number>();
  const OriginalSidebar = sidebarView.UnifiedSidebar;
  const wrappedRenders = new WeakMap<ReactSidebarItem['render'], ReactSidebarItem['render']>();
  const wrappedItems = new WeakMap<ReactSidebarItem[], ReactSidebarItem[]>();
  const column = spyOn(sidebarView, 'UnifiedSidebar').mockImplementation(props => {
    let items = wrappedItems.get(props.items);
    if (!items) {
      items = props.items.map(item => {
        let render = wrappedRenders.get(item.render);
        if (!render) {
          render = cardProps => <Profiler id={item.id} onRender={id => counts.set(id, (counts.get(id) ?? 0) + 1)}>{item.render(cardProps)}</Profiler>;
          wrappedRenders.set(item.render, render);
        }
        return { ...item, render };
      });
      wrappedItems.set(props.items, items);
    }
    return <OriginalSidebar {...props} items={items} />;
  });
  restorers.push(() => readAt.mockRestore(), () => column.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} showHostProposalsInSidebar />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  await waitFor(() => expect(view.container.querySelectorAll('.docx-review-card')).toHaveLength(4));
  await act(async () => { await new Promise<void>(resolve => requestAnimationFrame(() => resolve())); });
  const paint = async () => {
    const next = structuredClone(h.binding.viewStore.getSnapshot().geometry!);
    next.frameEpoch++;
    const displayPage = next.pages[0]!.displayPage!;
    displayPage.sectionIndex = (displayPage.sectionIndex ?? 0) + 1;
    await act(async () => {
      h.binding.viewStore.installFrameGeometry(next);
      await new Promise<void>(resolve => setImmediate(resolve));
    });
  };
  const edit = async (update: () => void) => {
    await act(async () => {
      update();
      await h.submit('undo', {}, {}).ack;
      const next = structuredClone(h.binding.viewStore.getSnapshot().geometry!);
      next.frameEpoch++;
      next.documentVersion = h.snapshot().version;
      next.coversThroughSeq = h.binding.viewStore.getSnapshot().throughSeq;
      h.binding.viewStore.installFrameGeometry(next);
    });
    await waitFor(() => expect(column.mock.calls.at(-1)![0].items).toHaveLength(4));
    await act(async () => { await new Promise<void>(resolve => setImmediate(resolve)); });
  };
  return { h, view, counts, paint, edit, column, updateReview: (update: (value: yrs.DocxReviewSnapshot) => yrs.DocxReviewSnapshot) => { review = update(review); },
    updateChange: () => { entries = entries.map(entry => entry.revisionId === 7 ? { ...entry, author: 'Edited reviewer', text: 'Edited change' } : entry); } };
}

test('forty paint-only scroll frames keep real tracked change and comment card renders flat', async () => {
  const { h, view, counts, paint } = await reviewCardRenderFixture();
  const before = new Map(counts);
  expect([...before.keys()].sort()).toEqual(['comment-3', 'comment-4', 'tc-7-0', 'tc-8-0']);
  for (let index = 0; index < 40; index++) {
    await paint();
    expect(counts).toEqual(before);
  }
  view.unmount(); h.controller.dispose();
});

test('real review cards update their data, replies, expansion and positions independently', async () => {
  const { h, view, counts, edit, updateReview, updateChange } = await reviewCardRenderFixture();
  const unchangedExcept = (before: Map<string, number>, id: string) => {
    expect(counts.get(id)!).toBeGreaterThan(before.get(id)!);
    for (const [other, count] of before) if (other !== id) expect(counts.get(other)).toBe(count);
  };
  let before = new Map(counts);
  await edit(updateChange);
  await waitFor(() => expect(view.container.querySelector('[data-revision-id="7"]')?.textContent).toContain('Edited reviewer'));
  unchangedExcept(before, 'tc-7-0');
  before = new Map(counts);
  await edit(() => updateReview(value => ({ ...value, uiComments: value.uiComments!.map(comment => comment.id === 6 ? noteComment(6, 'Edited change reply', { parentId: 7 }) : comment) })));
  await waitFor(() => expect(view.container.querySelector('[data-revision-id="7"]')?.textContent).toContain('Edited change reply'));
  unchangedExcept(before, 'tc-7-0');
  before = new Map(counts);
  await edit(() => updateReview(value => ({ ...value, uiComments: value.uiComments!.map(comment => comment.id === 3 ? noteComment(3, 'Edited note') : comment) })));
  await waitFor(() => expect(view.container.querySelector('[data-comment-id="3"]')?.textContent).toContain('Edited note'));
  unchangedExcept(before, 'comment-3');
  before = new Map(counts);
  await edit(() => updateReview(value => ({ ...value, uiComments: value.uiComments!.map(comment => comment.id === 5 ? noteComment(5, 'Edited comment reply', { parentId: 3 }) : comment) })));
  await waitFor(() => expect(view.container.querySelector('[data-comment-id="3"]')?.textContent).toContain('Edited comment reply'));
  unchangedExcept(before, 'comment-3');
  before = new Map(counts);
  fireEvent.click(view.container.querySelector('[data-revision-id="7"]')!);
  expect(view.container.querySelector('[data-revision-id="7"]')?.getAttribute('data-active')).toBe('true');
  unchangedExcept(before, 'tc-7-0');
  fireEvent.click(view.container.querySelector('[data-revision-id="7"]')!);
  before = new Map(counts);
  fireEvent.click(view.container.querySelector('[data-comment-id="3"]')!);
  expect(view.container.querySelector('[data-comment-id="3"]')?.getAttribute('data-active')).toBe('true');
  expect(view.container.querySelector('[data-comment-id="3"] .docx-review-input')).not.toBeNull();
  unchangedExcept(before, 'comment-3');
  fireEvent.click(view.container.querySelector('[data-comment-id="3"]')!);
  before = new Map(counts);
  const wrapper = () => view.container.querySelector<HTMLElement>('[data-comment-id="3"]')!.parentElement!;
  const top = wrapper().style.top;
  await edit(() => updateReview(value => ({ ...value, commentGeometry: { ...value.commentGeometry,
    first: [{ pageIndex: 0, x: 30, y: 270, width: 50, height: 12 }] } })));
  await waitFor(() => expect(wrapper().style.top).not.toBe(top));
  expect(counts).toEqual(before);
  fireEvent.click(view.container.querySelector('[data-revision-id="7"] .docx-review-accept')!);
  await waitFor(() => expect(h.submit.mock.calls.filter(call => call[0] === 'acceptRevision').at(-1)?.[1])
    .toEqual({ revisionId: '7', expectVersion: 'worker-version' }));
  fireEvent.click(view.container.querySelector('[data-revision-id="7"] .docx-review-reject')!);
  await waitFor(() => expect(h.submit.mock.calls.filter(call => call[0] === 'rejectRevision').at(-1)?.[1])
    .toEqual({ revisionId: '7', expectVersion: 'worker-version' }));
  view.unmount(); h.controller.dispose();
});

test('an answer to a thread that is gone stays readable in its notice', async () => {
  const { h, view } = await reviewCardRenderFixture();
  const box = () => view.container.querySelector<HTMLInputElement>('[data-comment-id="3"] .docx-review-input')!;
  fireEvent.click(view.container.querySelector('[data-comment-id="3"]')!);
  fireEvent.click(box());
  fireEvent.change(box(), { target: { value: 'My answer' } });
  const before = toast.getHistory().length;
  fireEvent.keyDown(box(), { key: 'Enter' });
  await waitFor(() => expect(toast.getHistory().slice(before)).toEqual([expect.objectContaining({ title: 'The command could not be completed.', description: 'My answer', duration: Infinity, closeButton: true })]));
  expect(box().value).toBe('My answer');
  const told = () => toast.getToasts().some(entry => 'description' in entry && entry.description === 'My answer');
  expect(told()).toBe(true);
  view.rerender(<DocxEditor documentBuffer={Uint8Array.of(7, 8)} showToolbar={false} />);
  await waitFor(() => expect(told()).toBe(false));
  view.unmount(); h.controller.dispose();
});

test('worker tracked change cards accept and reject through worker review commands', async () => {
  const h = proposalHost({ automatic: false });
  h.binding.viewStore.getSnapshot().geometry!.pages = [{ page: { pageId: '0', pageIndex: 0 },
    bounds: { x: 0, y: 0, width: 600, height: 800 }, transform: [1, 0, 0, 1, 0, 0] as const }];
  const base = await h.readAt({ kind: 'reviewSnapshot', expectPreviewVersion: 0 }, h.snapshot().version) as { value: yrs.DocxReviewSnapshot };
  const review = { ...base.value, revisions: [{ revisionId: '7', kind: 'insertion', author: 'Editor', date: '2026-10-01T00:00:00Z', preview: 'Typed',
    range: { story: 'body', start: { paraId: 'p0', offset: 0 }, end: { paraId: 'p0', offset: 5 } } }],
  revisionGeometry: { 7: [{ pageIndex: 0, x: 30, y: 40, width: 50, height: 12 }] } };
  const sidebar = { comments: [], revisions: [{ key: 'revision-7', start: { story: 'body', position: 1 } }], trackedChanges: {
    entries: [{ revisionId: 7, type: 'insertion', text: 'Typed', author: 'Editor', date: '2026-10-01T00:00:00Z', from: 1, to: 6 }], commentToRevision: [] } };
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation((async (request: { kind: string }, version: string) =>
    ({ status: 'ok', version, value: request.kind === 'sidebar' ? sidebar : request.kind === 'reviewSnapshot' ? review
      : request.kind === 'toolbarMetadata' ? { styles: [], fontFamilies: [] } : null })) as never);
  restorers.push(() => readAt.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  await waitFor(() => expect(view.container.querySelectorAll('.docx-tracked-change-card')).toHaveLength(1));
  expect(view.container.textContent).toContain('Editor');
  fireEvent.click(view.container.querySelector('.docx-tracked-change-card')!);
  const reviewed = (kind: string) => h.submit.mock.calls.filter(call => call[0] === kind).map(call => call[1]);
  fireEvent.click(await view.findByTitle('Accept change'));
  await waitFor(() => expect(reviewed('acceptRevision')).toEqual([{ revisionId: '7', expectVersion: 'worker-version' }]));
  fireEvent.click(await view.findByTitle('Reject change'));
  await waitFor(() => expect(reviewed('rejectRevision')).toEqual([{ revisionId: '7', expectVersion: 'worker-version' }]));
  view.unmount();
  h.controller.dispose();
});

test('dots review keeps revisions out of the sidebar, preserves comment space and accepts every shown revision', async () => {
  const h = proposalHost({ automatic: false });
  h.binding.viewStore.getSnapshot().geometry!.pages = [{ page: { pageId: '0', pageIndex: 0 },
    bounds: { x: 0, y: 0, width: 600, height: 800 }, transform: [1, 0, 0, 1, 0, 0] as const }];
  const base = await h.readAt({ kind: 'reviewSnapshot', expectPreviewVersion: 0 }, h.snapshot().version) as { value: yrs.DocxReviewSnapshot };
  const review = { ...base.value, revisions: [7, 8].map(id => ({ revisionId: String(id), kind: 'insertion', story: 'body', author: 'Editor', date: '2026-10-01T09:00:00Z', preview: `Change ${id}`,
    range: { story: 'body', start: { paraId: 'p0', offset: id }, end: { paraId: 'p0', offset: id + 1 } } })),
    revisionGeometry: { 7: [{ pageIndex: 0, x: 30, y: 40, width: 50, height: 12 }], 8: [{ pageIndex: 0, x: 90, y: 60, width: 20, height: 12 }] } };
  const sidebar = { comments: [], revisions: [7, 8].map(id => ({ key: `revision-${id}`, start: { story: 'body', position: id } })), trackedChanges: {
    entries: [7, 8].map(id => ({ revisionId: id, type: 'insertion', text: `Change ${id}`, author: 'Editor', from: id, to: id + 1 })), commentToRevision: [] } };
  let refreshed: Promise<void> = Promise.resolve();
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation((async (request: { kind: string }, version: string) => {
    if (request.kind === 'reviewSnapshot') await refreshed;
    return { status: 'ok', version, value: request.kind === 'sidebar' ? sidebar : request.kind === 'reviewSnapshot' ? review
      : request.kind === 'toolbarMetadata' ? { styles: [], fontFamilies: [] } : null };
  }) as never);
  restorers.push(() => readAt.mockRestore());
  const onSidebar = mock((_open: boolean) => {});
  const element = (withComments: boolean) => <DocxEditor {...peerlessProps} showToolbar={false} trackedChanges={{ display: 'dots' }}
    onCommentsSidebarOpenChange={onSidebar} comments={withComments ? [{ id: 1, author: 'Reader', content: [] }] : []} />;
  const view = render(element(false));
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  await waitFor(() => expect(view.container.querySelectorAll('.docx-review-dot')).toHaveLength(2));
  expect(view.container.querySelector('.docx-unified-sidebar')).toBeNull();
  expect(view.container.querySelector('.docx-review-card')).toBeNull();
  expect(view.getByTestId('docx-worker-paged-editor').parentElement!.style.paddingRight).toBe('0px');
  expect(onSidebar).not.toHaveBeenCalledWith(true);
  expect(view.container.querySelector('.docx-review-summary')?.getAttribute('data-orientation')).toBe('vertical');
  let refresh!: () => void;
  refreshed = new Promise(resolve => { refresh = resolve; });
  await act(async () => { await h.submit('undo', {}, {}).ack; });
  await waitFor(() => expect(view.container.querySelectorAll('.docx-review-dot')).toHaveLength(0));
  fireEvent.click(view.getByRole('button', { name: 'Accept all changes' }));
  refresh();
  await waitFor(() => expect(h.submit.mock.calls.filter(call => call[0] === 'acceptRevision').map(call => (call[1] as { revisionId: string }).revisionId)).toEqual(['7', '8']));
  view.rerender(element(true));
  await waitFor(() => expect(view.container.querySelector('.docx-unified-sidebar')).not.toBeNull());
  expect(view.container.querySelector('.docx-unified-sidebar .docx-tracked-change-card')).toBeNull();
  expect(view.getByTestId('docx-worker-paged-editor').parentElement!.style.paddingRight).toBe(`${SIDEBAR_DOCUMENT_SHIFT * 2}px`);
  view.unmount();
  h.controller.dispose();
});

for (const reason of ['unknown-revision', 'stale-version', 'another listed behind it', 'a list that cannot be read'] as const) {
  test(`accepting everything ${{ 'unknown-revision': 'goes on after a change that an earlier one took along', 'stale-version': 'stops at a change it cannot accept and says so', 'another listed behind it': 'takes a change of the file that is listed once the one around it is accepted, and none just made', 'a list that cannot be read': 'accepts the proposals of an agent when the changes left cannot be listed' }[reason]}`, async () => {
    const h = proposalHost();
    await h.submit('propose', { proposals: inputs }, {}).ack;
    h.binding.viewStore.getSnapshot().geometry!.pages = [0, 1].map(pageIndex => ({
      page: { pageId: String(pageIndex), pageIndex }, bounds: { x: 0, y: pageIndex * 820, width: 600, height: 800 },
      transform: [1, 0, 0, 1, 0, pageIndex * 820] as const,
    }));
    const base = await h.readAt({ kind: 'reviewSnapshot', expectPreviewVersion: h.snapshot().previewVersion }, h.snapshot().version) as { value: yrs.DocxReviewSnapshot };
    const changes = [7, 8, 9].map(id => ({ revisionId: String(id), kind: 'deletion', story: 'body', author: 'Editor', date: '2026-10-01T09:00:00Z', preview: `Change ${id}`,
      range: { story: 'body', start: { paraId: 'p0', offset: id }, end: { paraId: 'p0', offset: id + 1 } } }));
    let behind: typeof changes = [], typed = 2;
    const revisionGeometry = Object.fromEntries([7, 8, 9].map(id => [id, [{ pageIndex: 0, x: id * 10, y: 40, width: 8, height: 12 }]]));
    const sidebar = { comments: [], revisions: [...base.value.revisions, ...changes].map(({ revisionId }, position) => ({ key: `revision-${frameRender.yrsIdToNumericId(revisionId)}`, start: { story: 'body', position } })), trackedChanges: {
      entries: [7, 8, 9].map(id => ({ revisionId: id, type: 'deletion', text: `Change ${id}`, author: 'Editor', from: id, to: id + 1 })), commentToRevision: [] } };
    const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation((async (request: { kind: string; expectPreviewVersion?: number }, version: string) => {
      if (request.kind === 'sidebar') return { status: 'ok', version, value: sidebar };
      if (request.kind !== 'reviewSnapshot') return h.readAt(request, version);
      if (behind.length && reason === 'a list that cannot be read' && request.expectPreviewVersion === undefined) return { status: 'ok', version, value: null };
      // Somebody types while the list is read again.
      if (behind.length && reason === 'another listed behind it' && typed > 0) {
        typed -= 1;
        return typed > 0 ? { status: 'ok', version, value: null } : { status: 'superseded', version };
      }
      const live = await h.readAt(request, h.snapshot().version) as { value?: yrs.DocxReviewSnapshot | null };
      const value = live.value ?? (request.expectPreviewVersion === undefined ? base.value : null);
      return { status: 'ok', version, value: value && { ...value, revisions: [...value.revisions, ...changes, ...behind], revisionGeometry } };
    }) as never);
    restorers.push(() => readAt.mockRestore(), () => h.controller.dispose());
    const submit = h.submit.getMockImplementation()!;
    h.submit.mockImplementation((kind, payload, metadata) => {
      const ticket = submit(kind, payload, metadata);
      if (reason === 'another listed behind it' || reason === 'a list that cannot be read') {
        if (kind === 'acceptRevision' && (payload as { revisionId: string }).revisionId === '9') behind = ['10', '77:1'].map(revisionId => ({ ...changes[2]!, revisionId }));
        return ticket;
      }
      return kind === 'acceptRevision' && (payload as { revisionId: string }).revisionId === '8'
        ? { ...ticket, ack: ticket.ack.then(outcome => ({ ...outcome, status: 'refused' as const, reason })) } : ticket;
    });
    const errors: string[] = [];
    const view = render(<DocxEditor {...peerlessProps} allowHostProposals showHostProposalsInSidebar showToolbar={false}
      trackedChanges={{ display: 'dots' }} onError={error => { errors.push(error.message); }} />);
    await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
    await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
    await waitFor(() => expect(view.container.querySelectorAll('.docx-review-dot')).toHaveLength(7));
    fireEvent.click(view.getByRole('button', { name: 'Accept all changes' }));
    const sent = () => h.submit.mock.calls.filter(call => call[0] === 'acceptRevision').map(call => (call[1] as { revisionId: string }).revisionId);
    if (reason !== 'stale-version') {
      await waitFor(() => expect(h.snapshot().proposals.map(proposal => proposal.state)).toEqual(inputs.map(() => 'accepted' as const)));
      await act(async () => { h.present(); });
      await waitFor(() => expect(errors).toEqual(reason === 'a list that cannot be read' ? ['The changes that are left could not be listed.'] : []));
      expect(sent()).toEqual(reason === 'another listed behind it' ? ['7', '8', '9', '10'] : ['7', '8', '9']);
    } else {
      await waitFor(() => expect(errors).toEqual(['stale-version']));
      expect(sent()).toEqual(['7', '8']);
      expect(h.snapshot().proposals.some(proposal => proposal.state === 'accepted')).toBe(false);
    }
  });
}

test('the toolbar does not mean the proposal of an agent whose dot was pressed', async () => {
  const h = proposalHost();
  await h.submit('propose', { proposals: inputs }, {}).ack;
  h.binding.viewStore.getSnapshot().geometry!.pages = [{ page: { pageId: '0', pageIndex: 0 }, bounds: { x: 0, y: 0, width: 600, height: 800 }, transform: [1, 0, 0, 1, 0, 0] as const }];
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation(h.readAt as never);
  restorers.push(() => readAt.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} allowHostProposals showHostProposalsInSidebar showToolbar={undefined} trackedChanges={{ display: 'dots' }}
    toolbar={<ToolbarCommandButton id="reviewAccept" />} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  await waitFor(() => expect(view.container.querySelector('.docx-review-dot[data-kind="agent"]')).not.toBeNull());
  fireEvent.click(view.container.querySelector('.docx-review-dot[data-kind="agent"]')!);
  await act(async () => { await new Promise(resolve => setTimeout(resolve, 30)); });
  const accept = view.getAllByRole('button', { name: /^accept change/i }).find(button => !button.closest('.docx-review-card'))!;
  expect(accept.getAttribute('aria-disabled') === 'true' || (accept as HTMLButtonElement).disabled).toBe(true);
  view.unmount();
  h.controller.dispose();
});

test('dots review includes proposals as agent dots and accepts them through proposal decisions', async () => {
  const h = proposalHost();
  await h.submit('propose', { proposals: inputs }, {}).ack;
  h.binding.viewStore.getSnapshot().geometry!.pages = [0, 1].map(pageIndex => ({
    page: { pageId: String(pageIndex), pageIndex }, bounds: { x: 0, y: pageIndex * 820, width: 600, height: 800 },
    transform: [1, 0, 0, 1, 0, pageIndex * 820] as const,
  }));
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation(h.readAt as never);
  restorers.push(() => readAt.mockRestore());
  const onSidebar = mock((_open: boolean) => {});
  const view = render(<DocxEditor {...peerlessProps} allowHostProposals showHostProposalsInSidebar showToolbar={false}
    trackedChanges={{ display: 'dots' }} onCommentsSidebarOpenChange={onSidebar} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  await waitFor(() => expect(view.container.querySelectorAll('.docx-review-dot[data-kind="agent"]')).toHaveLength(4));
  expect(onSidebar).not.toHaveBeenCalledWith(true);
  expect(view.container.querySelector('.docx-unified-sidebar')).toBeNull();
  fireEvent.focus(view.container.querySelector('.docx-review-dot')!);
  expect(view.container.querySelector('.docx-review-balloon .docx-review-card[data-kind="agent"]')).not.toBeNull();
  fireEvent.click(view.getByRole('button', { name: 'Accept all changes' }));
  await waitFor(() => expect(h.snapshot().proposals.every(proposal => proposal.state === 'accepted')).toBe(true));
  view.unmount();
  h.controller.dispose();
});

const changedNotice = 'The content this action was opened for changed before it could be applied.';
const goneNotice = 'That tracked change no longer exists.';
/** An editor that shows insertions with these ids; `answer` gives the reason to refuse a decision, and none is answered before `release`. */
async function reviewEditor(ids: number[], answer: (revisionId: string) => string | undefined, props: Pick<DocxEditorProps, 'showToolbar' | 'toolbar'> = {}) {
  const h = proposalHost({ automatic: false });
  h.binding.viewStore.getSnapshot().geometry!.pages = [{ page: { pageId: '0', pageIndex: 0 },
    bounds: { x: 0, y: 0, width: 600, height: 800 }, transform: [1, 0, 0, 1, 0, 0] as const }];
  const base = await h.readAt({ kind: 'reviewSnapshot', expectPreviewVersion: 0 }, h.snapshot().version) as { value: yrs.DocxReviewSnapshot };
  const review = { ...base.value, revisions: ids.map(id => ({ revisionId: String(id), kind: 'pPrIns', story: 'body', author: 'Editor', date: '2026-10-01T09:00:00Z', preview: `Change ${id}`,
    range: { story: 'body', start: { paraId: 'p0', offset: id }, end: { paraId: 'p0', offset: id + 1 } } })),
    revisionGeometry: Object.fromEntries(ids.map(id => [id, [{ pageIndex: 0, x: 30, y: id * 20, width: 50, height: 12 }]])) };
  const sidebar = { comments: [], revisions: ids.map(id => ({ key: `revision-${id}`, start: { story: 'body', position: id } })), trackedChanges: {
    entries: ids.map(id => ({ revisionId: id, type: 'insertion', text: `Change ${id}`, author: 'Editor', from: id, to: id + 1 })), commentToRevision: [] } };
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation((async (request: { kind: string }, version: string) =>
    ({ status: 'ok', version, value: request.kind === 'sidebar' ? sidebar : request.kind === 'reviewSnapshot' ? review
      : request.kind === 'toolbarMetadata' ? { styles: [], fontFamilies: [] } : null })) as never);
  restorers.push(() => readAt.mockRestore());
  const released = Promise.withResolvers<void>();
  const decided: string[] = [];
  const submit = h.submit.getMockImplementation()!;
  h.submit.mockImplementation((kind, payload, metadata) => {
    if (kind !== 'acceptRevision' && kind !== 'rejectRevision') return submit(kind, payload, metadata);
    const { revisionId } = payload as { revisionId: string };
    decided.push(`${kind === 'acceptRevision' ? 'accept' : 'reject'} ${revisionId}`);
    const reason = answer(revisionId);
    if (reason) h.refuse(reason);
    const ticket = submit(kind, payload, metadata);
    return { ...ticket, ack: released.promise.then(() => ticket.ack) };
  });
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} {...props} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  await waitFor(() => expect(view.container.querySelectorAll('.docx-tracked-change-card')).toHaveLength(ids.length));
  const before = toast.getHistory().length;
  return { view, decided, release: () => act(async () => { released.resolve(); }),
    press: (id: number, button: 'accept' | 'reject') => fireEvent.click(view.container.querySelectorAll(`.docx-review-${button}`)[ids.indexOf(id)]!),
    told: () => toast.getHistory().slice(before).map(entry => 'title' in entry ? entry.title : undefined),
    close() { view.unmount(); h.controller.dispose(); } };
}

test('the document has the keyboard from the press on a card, and a key press on its button leaves it there', async () => {
  const editor = await reviewEditor([7, 8], () => undefined);
  const [first, second] = editor.view.container.querySelectorAll<HTMLElement>('.docx-review-accept');
  first!.focus();
  fireEvent.mouseDown(first!);
  editor.press(7, 'accept');
  await waitFor(() => expect(document.activeElement !== first && editor.view.container.contains(document.activeElement)).toBe(true));
  second!.focus();
  fireEvent.keyDown(second!, { key: 'Enter' });
  editor.press(8, 'accept');
  await act(async () => { await new Promise(resolve => setTimeout(resolve, 50)); });
  expect(document.activeElement).toBe(second!);
  await editor.release();
  await waitFor(() => expect(editor.decided).toEqual(['accept 7', 'accept 8']));
  editor.close();
});

test('a tap on a card does not open the keyboard of a phone for somebody who only reviews', async () => {
  const editor = await reviewEditor([7, 8], () => undefined);
  const accept = editor.view.container.querySelector<HTMLElement>('.docx-review-accept')!;
  const pressed = async (pointerType: string) => {
    accept.focus();
    accept.dispatchEvent(Object.assign(new Event('pointerdown', { bubbles: true, composed: true }), { pointerType }));
    fireEvent.mouseDown(accept);
    editor.press(7, 'accept');
    await act(async () => { await new Promise(resolve => setTimeout(resolve, 50)); });
    return document.activeElement === accept;
  };
  expect([await pressed('touch'), await pressed('pen'), await pressed('mouse')]).toEqual([true, true, false]);
  await editor.release();
  editor.close();
});

test('a press on a card beside its fields and buttons leaves the keyboard with the text', async () => {
  const { h, view } = await reviewCardRenderFixture();
  const text = document.createElement('textarea');
  text.className = 'paged-editor__input';
  view.getByTestId('docx-worker-paged-editor').append(text);
  const find = (selector: string) => view.container.querySelector<HTMLElement>(selector)!;
  const selects = () => h.submit.mock.calls.filter(call => call[0] === 'select').length;
  /** A press as a browser does it: what can hold the keyboard takes it, anything else takes it from the text. */
  const press = async (target: HTMLElement, from: HTMLElement | null) => {
    (document.activeElement as HTMLElement | null)?.blur();
    from?.focus();
    fireEvent.pointerDown(target);
    fireEvent.mouseDown(target);
    (document.activeElement as HTMLElement | null)?.blur();
    if (target.matches('input, button')) target.focus();
    else target.closest<HTMLElement>('[tabindex="0"]')?.focus();
    fireEvent.click(target);
    await act(async () => { await new Promise(resolve => setTimeout(resolve, 40)); });
    return document.activeElement;
  };
  const before = selects();
  for (const card of ['[data-revision-id="7"]', '[data-comment-id="3"]']) {
    expect(await press(find(`${card} .docx-review-card__name`), text)).toBe(text);
    expect(find(card).getAttribute('data-active')).toBe('true');
    expect(await press(find(`${card} .docx-review-card__header`), null)).not.toBe(text);
    expect(await press(find(`${card} .docx-review-card__header`), text)).toBe(text);
  }
  expect(await press(find('[data-comment-id="3"] .docx-review-input'), text)).toBe(find('[data-comment-id="3"] .docx-review-input'));
  const marked = spyOn(document, 'getSelection').mockReturnValue({ isCollapsed: false } as Selection);
  expect(await press(find('[data-comment-id="4"] .docx-review-card__body'), text)).not.toBe(text);
  marked.mockRestore();
  expect(await press(find('[data-comment-id="4"] .docx-review-card__body'), text)).toBe(text);

  const field = document.body.appendChild(document.createElement('input'));
  expect(await press(field, text)).toBe(field);
  fireEvent.click(find('[data-comment-id="3"]'));
  await act(async () => { await new Promise(resolve => setTimeout(resolve, 40)); });
  expect(document.activeElement).toBe(field);
  field.remove();

  const other = document.body.appendChild(document.createElement('textarea'));
  other.className = 'paged-editor__input';
  for (const target of ['[data-comment-id="3"] .docx-review-card__name', '[data-revision-id="8"] .docx-review-accept']) {
    expect(await press(find(target), other)).not.toBe(text);
    expect(document.activeElement).not.toBe(other);
  }
  other.remove();

  const opened = document.createElement('input');
  text.focus();
  fireEvent.mouseDown(find('[data-comment-id="4"] .docx-review-card__name'));
  text.blur();
  fireEvent.click(find('[data-comment-id="4"] .docx-review-card__name'));
  find('[data-comment-id="4"]').append(opened);
  opened.focus();
  await act(async () => { await new Promise(resolve => setTimeout(resolve, 40)); });
  expect(document.activeElement).toBe(opened);
  opened.remove();

  if (find('[data-comment-id="4"]').getAttribute('data-active') !== 'true') await press(find('[data-comment-id="4"] .docx-review-card__name'), text);
  expect(await press(find('[data-comment-id="4"] .docx-review-resolve'), text)).toBe(text);
  expect(selects()).toBe(before);
  view.unmount(); h.controller.dispose();
});

test('a refused press on a card is told, and a double click counts once', async () => {
  const editor = await reviewEditor([7, 8, 9], id => ({ 7: 'changed-revision', 8: 'unknown-revision' })[id]);
  editor.press(7, 'accept');
  editor.press(7, 'accept');
  editor.press(8, 'reject');
  editor.press(9, 'accept');
  await editor.release();
  await waitFor(() => expect(editor.told()).toEqual([changedNotice, goneNotice]));
  expect(editor.decided).toEqual(['accept 7', 'reject 8', 'accept 9']);
  editor.close();
});

test('opening a card opens it and nothing else', async () => {
  const editor = await reviewEditor([7, 8], () => undefined, { showToolbar: undefined, toolbar: <ToolbarCommandButton id="reviewAccept" /> });
  await editor.release();
  const card = editor.view.container.querySelector('.docx-tracked-change-card[data-revision-id="8"]')!;
  const accept = editor.view.getAllByRole('button', { name: /accept/i }).find(button => !button.closest('.docx-tracked-change-card'))!;
  fireEvent.click(card);
  await waitFor(() => expect(card.getAttribute('data-active')).toBe('true'));
  fireEvent.click(accept);
  await act(async () => { await new Promise(resolve => setTimeout(resolve, 20)); });
  expect(editor.decided).toEqual([]);
  expect(card.getAttribute('data-active')).toBe('true');
  editor.close();
});

test.each(['changed-revision', 'stale-version'])('a press in the toolbar that is refused as %s is told', async (reason) => {
  const editor = await reviewEditor([7], () => reason, { showToolbar: undefined, toolbar: <ToolbarCommandButton id="reviewReject" args={{ revisionId: '7' }} /> });
  await editor.release();
  fireEvent.click(editor.view.getAllByRole('button', { name: /reject/i }).find(button => !button.closest('.docx-tracked-change-card'))!);
  await waitFor(() => expect(editor.told()).toEqual([changedNotice]));
  expect(editor.decided).toEqual(['reject 7']);
  editor.close();
});

test.each([
  ['its editor is closed', (view: ReturnType<typeof render>) => view.unmount()],
  ['another document is open', (view: ReturnType<typeof render>) => view.rerender(<DocxEditor documentBuffer={Uint8Array.of(7, 8)} showToolbar={false} />)],
])('a refused press is not told once %s', async (_what, leave) => {
  const editor = await reviewEditor([7], () => 'changed-revision');
  editor.press(7, 'accept');
  await waitFor(() => expect(editor.decided).toHaveLength(1));
  leave(editor.view);
  for (const step of [() => {}, editor.release]) {
    await step();
    await act(async () => { await new Promise(resolve => setTimeout(resolve, 50)); });
  }
  expect(editor.told()).toEqual([]);
  editor.close();
});

test('worker shell draws unmanaged plugin overlays under the managed overlay layer', async () => {
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} pluginOverlays={<div data-testid="host-overlay" />} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const layer = view.getByTestId('host-overlay').parentElement!;
  const managed = view.getByTestId('plugin-overlays');
  expect(layer.parentElement).toBe(managed.parentElement);
  expect(Number(layer.style.zIndex)).toBeLessThan(Number(managed.style.zIndex));
});

test('unmanaged plugin sidebar items are placed from worker geometry without plugins', async () => {
  const h = proposalHost();
  h.binding.viewStore.getSnapshot().geometry!.pages = [{ page: { pageId: '0', pageIndex: 0 },
    bounds: { x: 0, y: 0, width: 600, height: 800 }, transform: [1, 0, 0, 1, 0, 0] as const }];
  const queries = { pageBounds: (pageIndex: number) => ({ pageIndex, x: 0, y: 0, width: 600, height: 800 }), anchorRect: () => null,
    rangeRects: (from: number) => from === 4 ? [{ pageIndex: 0, x: 10, y: 30, width: 5, height: 12 }] : [], dispose() {} } as unknown as frameRender.DisplayListQueries;
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation(h.readAt as never);
  const load = spyOn(frameRender, 'loadRustDisplayListQueryEngine').mockResolvedValue({} as never);
  const create = spyOn(frameRender, 'createDisplayListQueries').mockReturnValue(queries);
  restorers.push(() => readAt.mockRestore(), () => load.mockRestore(), () => create.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false}
    pluginSidebarItems={[{ id: 'note', anchorPos: 4, render: () => <div data-testid="host-note" /> }]} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  view.getByTestId('docx-worker-paged-editor').setAttribute('data-docx-pages-host', '');
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  await waitFor(() => expect(view.getByTestId('host-note').parentElement!.style.top).toBe('30px'));
  view.unmount();
  h.controller.dispose();
});

const noteComment = (id: number, text: string, extra: object = {}) => ({ id, author: 'Host', date: '2026-02-01T00:00:00Z',
  content: [{ type: 'paragraph' as const, formatting: {}, content: [{ type: 'run' as const, formatting: {}, content: [{ type: 'text' as const, text }] }] }], ...extra });

for (const hide of [{ commentsSidebarOpen: false }, { readOnly: true }]) {
  test(`orphan cleanup resumes with a drafted comment after ${'readOnly' in hide ? 'switching to read-only' : 'closing the sidebar'}`, async () => {
    const h = proposalHost();
    const comments = [noteComment(3, 'Anchored note')];
    const metadata = hostMetadata();
    Object.assign(metadata.envelope.document.package.document, { comments });
    hostJson = JSON.stringify(metadata);
    let live = [3];
    const read = yrs.ResidentEngineWorkerClient.prototype.documentRead;
    const reads = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentRead').mockImplementation(function (this: yrs.ResidentEngineWorkerClient, request) {
      if (request.kind === 'commentLiveness') return Promise.resolve({ version: h.snapshot().version, value: { live, comments } }) as never;
      return read.call(this, request) as never;
    });
    const selection = { anchor: { story: 'body', paraId: 'p', offset: 1 }, focus: { story: 'body', paraId: 'p', offset: 2 } };
    const useComments = workerCommentsHook.useWorkerComments;
    let composer!: ReturnType<typeof useComments>;
    const hook = spyOn(workerCommentsHook, 'useWorkerComments').mockImplementation(options => {
      composer = useComments({ ...options, selectionAnchor: () => ({ y: 48, right: 0 }),
        controller: { ...options.controller, beginComment: async () => ({ binding: h.binding, selection }) } });
      return composer;
    });
    restorers.push(() => reads.mockRestore(), () => hook.mockRestore(), () => h.controller.dispose());
    const deleted = mock(() => {});
    const changed = mock(() => {});
    const props = { ...peerlessProps, showToolbar: false, commentsSidebarOpen: true, onCommentDelete: deleted, onCommentsChange: changed };
    const view = render(<DocxEditor {...props} />);
    await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
    await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
    await act(async () => { await composer.beginAddComment(); });
    expect(composer.adding).toBe(true);
    live = [];
    await act(async () => { await h.submit('insertText', { text: 'x' }, {}).ack; });
    await act(async () => { await new Promise(resolve => setTimeout(resolve, 500)); });
    expect(deleted).not.toHaveBeenCalled();
    expect(changed).not.toHaveBeenCalled();
    view.rerender(<DocxEditor {...props} {...hide} />);
    expect(composer.adding).toBe(true);
    await waitFor(() => expect(deleted).toHaveBeenCalledTimes(1));
    expect(changed).toHaveBeenCalledWith([]);
  });
}

test('comment cards retain fixed positions through an edit until current review geometry arrives', async () => {
  const h = proposalHost({ automatic: false });
  const pages = [{ page: { pageId: '0', pageIndex: 0 },
    bounds: { x: 0, y: 0, width: 600, height: 800 }, transform: [1, 0, 0, 1, 0, 0] as const }];
  h.binding.viewStore.getSnapshot().geometry!.pages = pages;
  const base = await h.readAt({ kind: 'reviewSnapshot', expectPreviewVersion: 0 }, h.snapshot().version) as { value: yrs.DocxReviewSnapshot };
  let review: yrs.DocxReviewSnapshot = { ...base.value, uiComments: [noteComment(3, 'Anchored note')], commentIds: { native: 3 },
    commentGeometry: { native: [{ pageIndex: 0, x: 30, y: 40, width: 50, height: 12 }] } };
  let refreshed: Promise<void> = Promise.resolve();
  let reads = 0;
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation((async (request: { kind: string }, version: string) => {
    if (request.kind === 'reviewSnapshot') { reads++; await refreshed; }
    return { status: 'ok', version, value: request.kind === 'reviewSnapshot' ? review
      : request.kind === 'toolbarMetadata' ? { styles: [], fontFamilies: [] } : null };
  }) as never);
  const column = spyOn(sidebarView, 'UnifiedSidebar');
  restorers.push(() => readAt.mockRestore(), () => column.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  const cardItem = () => column.mock.calls.at(-1)![0].items.find(item => item.id === 'comment-3');
  await waitFor(() => expect(cardItem()?.fixedY).toBe(88));
  const wrapper = () => view.container.querySelector<HTMLElement>('.docx-comment-card')!.parentElement!;
  const before = { top: wrapper().style.top, opacity: wrapper().style.opacity };
  const initialCalls = column.mock.calls.length;
  const initialReads = reads;
  let refresh!: () => void;
  refreshed = new Promise(resolve => { refresh = resolve; });
  await act(async () => { await h.submit('insertText', { text: 'x' }, {}).ack; });
  await waitFor(() => expect(reads).toBeGreaterThan(initialReads));
  expect(column.mock.calls.length).toBeGreaterThan(initialCalls);
  for (const [props] of column.mock.calls.slice(initialCalls)) {
    expect(props.items.find(item => item.id === 'comment-3')).toMatchObject({ fixedY: 88 });
    expect(props.items.find(item => item.id === 'comment-3')?.hidden).not.toBe(true);
    expect(props.anchorPositions.get('comment-3')).toBe(88);
  }
  expect(view.getByRole('complementary').style.opacity).toBe('1');
  expect({ top: wrapper().style.top, opacity: wrapper().style.opacity }).toEqual(before);
  await act(async () => {
    h.present();
    const frame = h.binding.viewStore.getSnapshot().geometry!;
    frame.pages = pages;
    review = { ...review, frameEpoch: frame.frameEpoch, layoutRevision: frame.layoutRevision,
      commentGeometry: { native: [{ pageIndex: 0, x: 30, y: 70, width: 50, height: 12 }] } };
    refresh();
  });
  await waitFor(() => expect(cardItem()?.fixedY).toBe(118));
  expect(cardItem()?.hidden).not.toBe(true);
  expect(wrapper().style.transition).toBe('none');
  refreshed = new Promise(resolve => { refresh = resolve; });
  await act(async () => { await h.submit('insertText', { text: 'y' }, {}).ack; });
  expect(cardItem()?.fixedY).toBe(118);
  await act(async () => {
    h.present();
    const frame = h.binding.viewStore.getSnapshot().geometry!;
    frame.pages = pages;
    review = { ...review, frameEpoch: frame.frameEpoch, layoutRevision: frame.layoutRevision, commentGeometry: { native: [] } };
    refresh();
  });
  await waitFor(() => expect(cardItem()?.fixedY).toBe(48));
  expect(cardItem()?.hidden).not.toBe(true);
  expect(wrapper().style.opacity).toBe('1');
  await act(async () => {
    await h.submit('insertText', { text: 'z' }, {}).ack;
    h.present();
    const frame = h.binding.viewStore.getSnapshot().geometry!;
    frame.pages = pages;
    review = { ...review, frameEpoch: frame.frameEpoch, layoutRevision: frame.layoutRevision,
      uiComments: [], commentIds: {}, commentGeometry: {} };
  });
  await waitFor(() => expect(view.container.querySelector('.docx-comment-card')).toBeNull());
  expect(view.container.querySelector('.docx-unified-sidebar')).toBeNull();
  view.unmount();
  h.controller.dispose();
});

test('zero-length comments with native ids keep their first-page position through an edit', async () => {
  const h = proposalHost({ automatic: false });
  const pages = [{ page: { pageId: '0', pageIndex: 0 },
    bounds: { x: 0, y: 0, width: 600, height: 800 }, transform: [1, 0, 0, 1, 0, 0] as const }];
  h.binding.viewStore.getSnapshot().geometry!.pages = pages;
  const base = await h.readAt({ kind: 'reviewSnapshot', expectPreviewVersion: 0 }, h.snapshot().version) as { value: yrs.DocxReviewSnapshot };
  let review: yrs.DocxReviewSnapshot = { ...base.value, uiComments: [noteComment(3, 'Zero-length comment')],
    commentIds: { native: 3 }, commentGeometry: { native: [] } };
  let refreshed: Promise<void> = Promise.resolve();
  let reads = 0;
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation((async (request: { kind: string }, version: string) => {
    if (request.kind === 'reviewSnapshot') { reads++; await refreshed; }
    return { status: 'ok', version, value: request.kind === 'reviewSnapshot' ? review
      : request.kind === 'toolbarMetadata' ? { styles: [], fontFamilies: [] } : null };
  }) as never);
  const column = spyOn(sidebarView, 'UnifiedSidebar');
  restorers.push(() => readAt.mockRestore(), () => column.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  const cardItem = () => column.mock.calls.at(-1)![0].items.find(item => item.id === 'comment-3');
  const wrapper = () => view.container.querySelector<HTMLElement>('.docx-comment-card')!.parentElement!;
  await waitFor(() => expect(cardItem()?.fixedY).toBe(48));
  expect(cardItem()?.hidden).not.toBe(true);
  const before = { top: wrapper().style.top, opacity: wrapper().style.opacity };
  expect(before).toEqual({ top: '48px', opacity: '1' });
  const initialCalls = column.mock.calls.length;
  const initialReads = reads;
  let refresh!: () => void;
  refreshed = new Promise(resolve => { refresh = resolve; });
  await act(async () => { await h.submit('insertText', { text: 'x' }, {}).ack; });
  await waitFor(() => expect(reads).toBeGreaterThan(initialReads));
  expect({ top: wrapper().style.top, opacity: wrapper().style.opacity }).toEqual(before);
  const pendingReads = reads;
  await act(async () => {
    h.present();
    const frame = h.binding.viewStore.getSnapshot().geometry!;
    frame.pages = pages;
    review = { ...review, frameEpoch: frame.frameEpoch, layoutRevision: frame.layoutRevision };
    refresh();
  });
  await waitFor(() => expect(reads).toBeGreaterThan(pendingReads));
  expect(column.mock.calls.length).toBeGreaterThan(initialCalls);
  for (const [props] of column.mock.calls.slice(initialCalls)) {
    expect(props.items.find(item => item.id === 'comment-3')?.fixedY).toBe(48);
    expect(props.items.find(item => item.id === 'comment-3')?.hidden).not.toBe(true);
    expect(props.anchorPositions.get('comment-3')).toBe(48);
  }
  expect({ top: wrapper().style.top, opacity: wrapper().style.opacity }).toEqual(before);
  expect(view.getByRole('complementary').style.opacity).toBe('1');
  view.unmount();
  h.controller.dispose();
});

test('current comment geometry positions new and moved cards while another page stays unbuilt', async () => {
  const h = proposalHost({ automatic: false });
  const pages: PeerlessFrameGeometry['pages'] = [0, 1].map(pageIndex => ({
    page: { pageId: String(pageIndex), pageIndex }, bounds: { x: 0, y: pageIndex * 820, width: 600, height: 800 },
    transform: [1, 0, 0, 1, 0, pageIndex * 820] as const,
    displayPage: { pageIndex, width: 600, height: 800, primitives: [], unbuilt: pageIndex === 1 },
  }));
  h.binding.viewStore.getSnapshot().geometry!.pages = pages;
  const base = await h.readAt({ kind: 'reviewSnapshot', expectPreviewVersion: 0 }, h.snapshot().version) as { value: yrs.DocxReviewSnapshot };
  let review: yrs.DocxReviewSnapshot = { ...base.value, uiComments: [noteComment(3, 'Anchored note')], commentIds: { native: 3 },
    commentGeometry: { native: [{ pageIndex: 0, x: 30, y: 40, width: 50, height: 12 }] } };
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation((async (request: { kind: string }, version: string) =>
    ({ status: 'ok', version, value: request.kind === 'reviewSnapshot' ? review
      : request.kind === 'toolbarMetadata' ? { styles: [], fontFamilies: [] } : null })) as never);
  const column = spyOn(sidebarView, 'UnifiedSidebar');
  restorers.push(() => readAt.mockRestore(), () => column.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  const cardItem = () => column.mock.calls.at(-1)![0].items.find(item => item.id === 'comment-3');
  const wrapper = () => view.container.querySelector<HTMLElement>('.docx-comment-card')!.parentElement!;
  await waitFor(() => expect(cardItem()?.fixedY).toBe(88));
  expect(cardItem()?.hidden).not.toBe(true);
  expect(wrapper().style.top).toBe('88px');
  expect(wrapper().style.opacity).toBe('1');
  await act(async () => {
    await h.submit('insertText', { text: 'x' }, {}).ack;
    h.present();
    const frame = h.binding.viewStore.getSnapshot().geometry!;
    frame.pages = pages;
    review = { ...review, frameEpoch: frame.frameEpoch, layoutRevision: frame.layoutRevision,
      commentGeometry: { native: [{ pageIndex: 0, x: 30, y: 70, width: 50, height: 12 }] } };
  });
  await waitFor(() => expect(cardItem()?.fixedY).toBe(118));
  expect(cardItem()?.hidden).not.toBe(true);
  expect(wrapper().style.top).toBe('118px');
  expect(wrapper().style.opacity).toBe('1');
  expect(h.binding.viewStore.getSnapshot().geometry!.pages[1]!.displayPage!.unbuilt).toBe(true);
  view.unmount();
  h.controller.dispose();
});

test('a zoom change after a paint-only frame reprojects comment cards before the review read returns', async () => {
  const h = proposalHost({ automatic: false });
  h.binding.viewStore.getSnapshot().geometry!.pages = [{ page: { pageId: '0', pageIndex: 0 },
    bounds: { x: 0, y: 0, width: 600, height: 800 }, transform: [1, 0, 0, 1, 0, 0] as const }];
  const base = await h.readAt({ kind: 'reviewSnapshot', expectPreviewVersion: 0 }, h.snapshot().version) as { value: yrs.DocxReviewSnapshot };
  const review = { ...base.value, uiComments: [noteComment(3, 'Anchored note')], commentIds: { native: 3 },
    commentGeometry: { native: [{ pageIndex: 0, x: 30, y: 40, width: 50, height: 12 }] } };
  let hold: Promise<void> | null = null;
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation((async (request: { kind: string }, version: string) => {
    if (request.kind === 'reviewSnapshot' && hold) await hold;
    return { status: 'ok', version, value: request.kind === 'reviewSnapshot' ? review
      : request.kind === 'toolbarMetadata' ? { styles: [], fontFamilies: [] } : null };
  }) as never);
  const column = spyOn(sidebarView, 'UnifiedSidebar');
  restorers.push(() => readAt.mockRestore(), () => column.mockRestore());
  const ref = createRef<DocxEditorRef>();
  const view = render(<DocxEditor {...peerlessProps} ref={ref} showToolbar={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  const cardItem = () => column.mock.calls.at(-1)![0].items.find(item => item.id === 'comment-3');
  await waitFor(() => expect(cardItem()?.fixedY).toBe(88));
  let release!: () => void;
  hold = new Promise<void>(resolve => { release = resolve; });
  await act(async () => {
    const frame = h.binding.viewStore.getSnapshot().geometry!;
    h.binding.viewStore.installFrameGeometry({ ...frame, frameEpoch: frame.frameEpoch + 1 });
  });
  await act(async () => { ref.current!.setZoom(2); });
  await waitFor(() => expect(cardItem()?.fixedY).toBe(64));
  hold = null;
  await act(async () => { release(); await new Promise<void>(resolve => setImmediate(resolve)); });
  expect(cardItem()?.fixedY).toBe(64);
  view.unmount();
  h.controller.dispose();
});

test('controlled comments replace the worker comment projection in the sidebar and follow prop updates', async () => {
  const h = proposalHost({ automatic: false });
  h.binding.viewStore.getSnapshot().geometry!.pages = [{ page: { pageId: '0', pageIndex: 0 },
    bounds: { x: 0, y: 0, width: 600, height: 800 }, transform: [1, 0, 0, 1, 0, 0] as const }];
  const base = await h.readAt({ kind: 'reviewSnapshot', expectPreviewVersion: 0 }, h.snapshot().version) as { value: yrs.DocxReviewSnapshot };
  const review = { ...base.value, uiComments: [noteComment(3, 'Worker note')], commentIds: { native: 3 },
    commentGeometry: { native: [{ pageIndex: 0, x: 30, y: 40, width: 50, height: 12 }] } };
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation((async (request: { kind: string }, version: string) =>
    ({ status: 'ok', version, value: request.kind === 'reviewSnapshot' ? review : request.kind === 'toolbarMetadata' ? { styles: [], fontFamilies: [] } : null })) as never);
  restorers.push(() => readAt.mockRestore());
  const ref = createRef<DocxEditorRef>();
  const hosted = [noteComment(3, 'Host note'), noteComment(8, 'Host only')];
  const view = render(<DocxEditor {...peerlessProps} ref={ref} showToolbar={false} comments={hosted} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  const cards = () => [...view.container.querySelectorAll<HTMLElement>('.docx-comment-card')].map(card => card.textContent ?? '');
  await waitFor(() => expect(cards()).toHaveLength(2));
  expect(cards().join()).toContain('Host note');
  expect(cards().join()).toContain('Host only');
  expect(cards().join()).not.toContain('Worker note');
  expect(ref.current!.getComments().map(comment => comment.id)).toEqual([3, 8]);
  view.rerender(<DocxEditor {...peerlessProps} ref={ref} showToolbar={false} comments={[noteComment(3, 'Edited note')]} />);
  await waitFor(() => expect(cards()).toEqual([expect.stringContaining('Edited note')]));
  view.rerender(<DocxEditor {...peerlessProps} ref={ref} showToolbar={false} comments={[]} />);
  await waitFor(() => expect(cards()).toEqual([]));
  view.unmount();
  h.controller.dispose();
});

test('worker comments sidebar opens once for comments, toggles with its callback and shows resolved comments', async () => {
  const h = proposalHost({ automatic: false });
  h.binding.viewStore.getSnapshot().geometry!.pages = [{ page: { pageId: '0', pageIndex: 0 },
    bounds: { x: 0, y: 0, width: 600, height: 800 }, transform: [1, 0, 0, 1, 0, 0] as const }];
  const base = await h.readAt({ kind: 'reviewSnapshot', expectPreviewVersion: 0 }, h.snapshot().version) as { value: yrs.DocxReviewSnapshot };
  const review = { ...base.value, uiComments: [noteComment(3, 'Open note'), noteComment(4, 'Done note', { done: true })], commentIds: {}, commentGeometry: {} };
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation((async (request: { kind: string }, version: string) =>
    ({ status: 'ok', version, value: request.kind === 'reviewSnapshot' ? review : request.kind === 'toolbarMetadata' ? { styles: [], fontFamilies: [] } : null })) as never);
  restorers.push(() => readAt.mockRestore());
  const ref = createRef<DocxEditorRef>();
  const opened = mock((_open: boolean) => {});
  const view = render(<DocxEditor {...peerlessProps} ref={ref} showToolbar={false} onCommentsSidebarOpenChange={opened} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  await waitFor(() => expect(view.container.querySelectorAll('.docx-comment-card')).toHaveLength(1));
  expect(view.container.querySelectorAll('[data-comment-resolved="true"]')).toHaveLength(1);
  expect(opened.mock.calls).toEqual([[true]]);
  expect(ref.current!.commands.getState('commentsSidebar')).toMatchObject({ enabled: true, active: true });
  await act(async () => { expect(await ref.current!.commands.execute('commentsSidebar', null)).toEqual({ ok: true, status: 'executed' }); });
  expect(opened.mock.calls).toEqual([[true], [false]]);
  await waitFor(() => expect(view.container.querySelectorAll('.docx-comment-card, [data-comment-resolved="true"]')).toHaveLength(0));
  view.rerender(<DocxEditor {...peerlessProps} ref={ref} showToolbar={false} onCommentsSidebarOpenChange={opened} commentsSidebarOpen={false} />);
  await act(async () => { expect(await ref.current!.commands.execute('commentsSidebar', null)).toEqual({ ok: true, status: 'requested' }); });
  expect(opened.mock.calls.at(-1)).toEqual([true]);
  expect(view.container.querySelectorAll('.docx-comment-card')).toHaveLength(0);
  view.unmount();
  h.controller.dispose();
});

test('plugin sidebar cards discard placement across source replacement and incarnations', async () => {
  const hosts = [proposalHost(), proposalHost(), proposalHost()];
  hosts[2]!.binding.viewStore.getSnapshot().identity.incarnation = 2;
  hosts[2]!.binding.viewStore.getSnapshot().geometry!.identity.incarnation = 2;
  for (const h of hosts) h.binding.viewStore.getSnapshot().geometry!.pages = [{ page: { pageId: '0', pageIndex: 0 },
    bounds: { x: 0, y: 0, width: 600, height: 800 }, transform: [1, 0, 0, 1, 0, 0] as const }];
  let y: number | null = 30;
  let currentHost = hosts[0]!;
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt')
    .mockImplementation(((...args: Parameters<typeof currentHost.readAt>) => currentHost.readAt(...args)) as never);
  const load = spyOn(frameRender, 'loadRustDisplayListQueryEngine').mockResolvedValue({} as never);
  const create = spyOn(frameRender, 'createDisplayListQueries').mockImplementation(() => {
    const top = y;
    return { pageBounds: (pageIndex: number) => ({ pageIndex, x: 0, y: 0, width: 600, height: 800 }),
      anchorRect: () => null, rangeRects: (from: number) => from === 4 && top !== null
        ? [{ pageIndex: 0, x: 10, y: top, width: 5, height: 12 }] : [], dispose() {} } as unknown as frameRender.DisplayListQueries;
  });
  restorers.push(() => readAt.mockRestore(), () => load.mockRestore(), () => create.mockRestore(),
    () => hosts.forEach(h => h.controller.dispose()));
  const items = [{ id: 'note', anchorPos: 4, render: () => <div data-testid="host-note" /> }];
  const element = (documentBuffer: Uint8Array) => <DocxEditor documentBuffer={documentBuffer} showToolbar={false} pluginSidebarItems={items} />;
  const view = render(element(source));
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  view.getByTestId('docx-worker-paged-editor').setAttribute('data-docx-pages-host', '');
  await act(async () => { surface.mock.calls.at(-1)![0].onReady!(hosts[0]!.binding); });
  await waitFor(() => expect(view.getByTestId('host-note').parentElement!.style.top).toBe('30px'));
  const isPlaced = () => {
    const note = view.queryByTestId('host-note');
    const sidebar = note?.closest<HTMLElement>('.docx-unified-sidebar');
    return !!sidebar && sidebar.style.opacity !== '0' && note!.parentElement!.style.visibility !== 'hidden';
  };
  holdInitial = true;
  view.rerender(element(Uint8Array.of(4, 5, 6)));
  expect(isPlaced()).toBe(false);
  await waitFor(() => expect(workers.at(-1)!.pendingReplies.length).toBeGreaterThan(0));
  expect(isPlaced()).toBe(false);
  y = null;
  currentHost = hosts[1]!;
  await act(async () => {
    const worker = workers.at(-1)!;
    for (const response of worker.pendingReplies.splice(0)) worker.onmessage?.({ data: response } as MessageEvent<DocxEngineWorkerResponse>);
  });
  await act(async () => { surface.mock.calls.at(-1)![0].onReady!(hosts[1]!.binding); });
  await waitFor(() => expect(create.mock.calls.length).toBeGreaterThan(1));
  expect(isPlaced()).toBe(false);
  y = 140;
  const frame = hosts[1]!.binding.viewStore.getSnapshot().geometry!;
  await act(async () => { hosts[1]!.binding.viewStore.installFrameGeometry({ ...frame, frameEpoch: frame.frameEpoch + 1 }); });
  await waitFor(() => expect(view.getByTestId('host-note').parentElement!.style.top).toBe('140px'));
  const previousQueries = create.mock.calls.length;
  y = null;
  currentHost = hosts[2]!;
  await act(async () => { surface.mock.calls.at(-1)![0].onReady!(hosts[2]!.binding); });
  await waitFor(() => expect(create.mock.calls.length).toBeGreaterThan(previousQueries));
  expect(isPlaced()).toBe(false);
  y = 250;
  const recoveredFrame = hosts[2]!.binding.viewStore.getSnapshot().geometry!;
  await act(async () => { hosts[2]!.binding.viewStore.installFrameGeometry({ ...recoveredFrame, frameEpoch: recoveredFrame.frameEpoch + 1 }); });
  await waitFor(() => expect(view.getByTestId('host-note').parentElement!.style.top).toBe('250px'));
});

test('unmanaged plugin overlays wait for a ready document and clear on replacement', async () => {
  holdInitial = true;
  const element = (documentBuffer: Uint8Array) => <DocxEditor documentBuffer={documentBuffer} showToolbar={false}
    pluginOverlays={<div data-testid="host-overlay" />} />;
  const view = render(element(source));
  expect(view.queryByTestId('host-overlay')).toBeNull();
  await waitFor(() => expect(workers[0]!.pendingReplies.length).toBeGreaterThan(0));
  expect(view.queryByTestId('host-overlay')).toBeNull();
  await act(async () => {
    for (const response of workers[0]!.pendingReplies.splice(0)) workers[0]!.onmessage?.({ data: response } as MessageEvent<DocxEngineWorkerResponse>);
  });
  await waitFor(() => expect(view.queryByTestId('host-overlay')).not.toBeNull());
  view.rerender(element(Uint8Array.of(4, 5, 6)));
  expect(view.queryByTestId('host-overlay')).toBeNull();
});

test('unmanaged plugin overlays stay hidden for placeholder and parse errors', async () => {
  const element = (documentBuffer?: Uint8Array) => <DocxEditor documentBuffer={documentBuffer} showToolbar={false}
    pluginOverlays={<div data-testid="host-overlay" />} />;
  const view = render(element());
  expect(view.queryByTestId('host-overlay')).toBeNull();
  failWholeOpen = true;
  const onError = mock(() => {});
  view.rerender(<DocxEditor {...peerlessProps} showToolbar={false} onError={onError}
    pluginOverlays={<div data-testid="host-overlay" />} />);
  await waitFor(() => expect(onError).toHaveBeenCalled());
  expect(view.queryByTestId('host-overlay')).toBeNull();
});

test('unmanaged plugin sidebar items keyed to a host proposal card are placed at that card', async () => {
  const h = proposalHost();
  await h.submit('propose', { proposals: inputs }, {}).ack;
  h.binding.viewStore.getSnapshot().geometry!.pages = [0, 1].map(pageIndex => ({
    page: { pageId: String(pageIndex), pageIndex }, bounds: { x: 0, y: pageIndex * 820, width: 600, height: 800 },
    transform: [1, 0, 0, 1, 0, pageIndex * 820] as const,
  }));
  const readAt = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation(h.readAt as never);
  restorers.push(() => readAt.mockRestore());
  const anchorKey = `revision-${frameRender.yrsIdToNumericId('revision-change-1')}`;
  const view = render(<DocxEditor {...peerlessProps} allowHostProposals commentsSidebarOpen showHostProposalsInSidebar showToolbar={false}
    pluginSidebarItems={[{ id: 'note', anchorPos: -1, anchorKey, render: () => <div data-testid="host-note" /> }]} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { surface.mock.calls[0]![0].onReady!(h.binding); });
  await waitFor(() => expect(view.container.querySelectorAll('.docx-tracked-change-card')).toHaveLength(4));
  const note = view.getByTestId('host-note').parentElement!;
  await waitFor(() => expect([note.style.position, note.style.visibility]).toEqual(['absolute', '']));
  const cards = [...view.container.querySelectorAll('.docx-tracked-change-card')]
    .map(card => Number.parseFloat(card.closest<HTMLElement>('.docx-unified-sidebar > div > div')!.style.top)).sort((a, b) => a - b);
  expect(Number.parseFloat(note.style.top)).toBeGreaterThan(cards[0]!);
  expect(Number.parseFloat(note.style.top)).toBeLessThan(cards[1]!);
  view.unmount();
  h.controller.dispose();
});

test('d8a_peerless_mount_creates_no_main_document', async () => {
  const main = spyOn(yrs, 'createYrsSession').mockImplementation(() => {
    throw new Error('main document created');
  });
  const renderer = spyOn(display, 'useCanvasRenderer');
  const workerSession = spyOn(peerless, 'createDocxCommandConnection');
  const commands = spyOn(peerless, 'createDocxWorkerEditSession');
  restorers.push(() => main.mockRestore(), () => renderer.mockRestore(), () => workerSession.mockRestore(),
    () => commands.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} initialZoom={1.25} />);
  expect(core.useYrsCoreSession).not.toHaveBeenCalled();
  expect(main).not.toHaveBeenCalled();
  expect(renderer).not.toHaveBeenCalled();
  await waitFor(() => expect(paged.PeerlessPagedEditor).toHaveBeenCalled());
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  expect(workerSession).toHaveBeenCalledTimes(1);
  expect(commands).toHaveBeenCalledTimes(1);
  expect(workers).toHaveLength(1);
  expect(requests.filter(({ type }) => type === 'openSource')).toHaveLength(1);
  expect(requests.filter(({ type }) => type === 'commandInit')).toHaveLength(1);
  expect(requests.some(({ type }) => type === 'encodeState' || type === 'bootstrap')).toBe(false);
  const props = surface.mock.calls[0][0];
  expect(props.zoom).toBe(1.25);
  expect(props.sessionOptions.source).toEqual(source);
  view.unmount();
  await waitFor(() => expect(workers[0].terminate).toHaveBeenCalledTimes(1));
});

test('parsed input opens once in the worker with source options and no main engine', async () => {
  const parsed = yrs.decodeDocxHostJson(hostJson, source).document;
  const view = render(<DocxEditor document={parsed} mediaTokens previewFirstPage showToolbar={false} />);
  await waitFor(() => expect(requests.some(request => request.type === 'openSource')).toBe(true));
  expect(requests.find(request => request.type === 'openSource')).toMatchObject({ source: {
    document: parsed, mediaTokens: true,
  } });
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  expect(requests.filter(request => request.type === 'commandInit')).toHaveLength(1);
  expect(requests.filter(request => request.type === 'previewSource')).toHaveLength(1);
  expect(requests.some(request => request.type === 'open' || request.type === 'bootstrap')).toBe(false);
  expect(requests.filter(request => request.type === 'warm')).toHaveLength(1);
  expect(coreSession).not.toHaveBeenCalled();
});

test('previewFirstPage paints the first page with the command fonts and layout before the command session lays out', async () => {
  render(<DocxEditor {...peerlessProps} previewFirstPage showToolbar={false} />);
  await waitFor(() => expect(requests.some(request => request.type === 'commandInit')).toBe(true));
  const opened = requests.find(request => request.type === 'openSource');
  const preview = requests.find(request => request.type === 'previewSource');
  const init = requests.find(request => request.type === 'commandInit');
  if (opened?.type !== 'openSource' || preview?.type !== 'previewSource' || init?.type !== 'commandInit') throw new Error('Worker did not preview');
  expect(opened.source.preview).toBeUndefined();
  const order = requests.map(request => request.type);
  expect(order.indexOf('fontRequirements')).toBeLessThan(order.indexOf('previewSource'));
  expect(order.indexOf('previewSource')).toBeLessThan(order.indexOf('attachCanvases'));
  expect(order.indexOf('attachCanvases')).toBeLessThan(order.indexOf('commandInit'));
  const { layoutInput, ...options } = preview.preview;
  expect(options).toEqual({ fonts: init.request.fonts, fontRegistrationSlots: init.request.fontRegistrationSlots, extras: init.request.extras });
  expect(JSON.parse(layoutInput)).toEqual({ ...JSON.parse(init.request.layoutInput), cachedPageTotals: true });
  expect(JSON.parse(init.request.layoutInput)).not.toHaveProperty('cachedPageTotals');
});

test('previewFirstPage previews a cut of the source before the whole source opens', async () => {
  render(<DocxEditor {...peerlessProps} previewFirstPage showToolbar={false} />);
  await waitFor(() => expect(requests.some(request => request.type === 'commandInit')).toBe(true));
  const order = requests.map(request => request.type).filter(type => ['openSource', 'previewSource', 'attachCanvases', 'commandInit'].includes(type));
  expect(order.slice(0, order.indexOf('commandInit') + 1)).toEqual(['openSource', 'previewSource', 'attachCanvases', 'openSource', 'commandInit']);
  const [cut, whole] = requests.filter(request => request.type === 'openSource');
  if (cut?.type !== 'openSource' || whole?.type !== 'openSource') throw new Error('Worker did not open the source');
  expect(cut.source.cut).toEqual({ blocks: 200, paragraphBudget: 256 });
  expect(whole.source.cut).toBeUndefined();
  expect(Buffer.from(cut.source.bytes!)).toEqual(Buffer.from(whole.source.bytes!));
});

test('a cut preview leaves the tracked paragraph mark a text item while the whole source names its face', async () => {
  fontRequirements = [{ key: 'calibri|0|0', family: 'Calibri', bold: false, italic: false }];
  const bundled = Uint8Array.of(21, 22).buffer;
  render(<DocxEditor {...peerlessProps} previewFirstPage showToolbar={false} measurementFontProvider={{ resolve: () => async () => bundled }} />);
  await waitFor(() => expect(requests.some(request => request.type === 'commandInit')).toBe(true));
  const preview = requests.find(request => request.type === 'previewSource');
  const init = requests.find(request => request.type === 'commandInit');
  if (preview?.type !== 'previewSource' || init?.type !== 'commandInit') throw new Error('Worker did not preview');
  const mark = '@betteroffice/fonts/paragraph-mark';
  const chains = (extras: string) => JSON.parse(extras).fontChains as Record<string, number[]>;
  const whole = chains(init.request.extras);
  expect(Object.keys(chains(preview.preview.extras!))).toEqual(['calibri|0|0']);
  expect(JSON.parse(preview.preview.layoutInput).measurement.fontChains).not.toHaveProperty(mark);
  expect(whole[mark]).toEqual(whole['calibri|0|0']!.slice(0, 1));
});

const PARAGRAPH_MARK = '@betteroffice/fonts/paragraph-mark';
const calibriRequirement = { key: 'calibri|0|0', family: 'Calibri', bold: false, italic: false };
const arialRequirement = { key: 'arial|0|0', family: 'Arial', bold: false, italic: false };

function fontEnvironmentChains() {
  return requests.flatMap(request => request.type === 'edit' && request.command.kind === 'setFontEnvironment'
    ? [(request.command.payload as yrs.DocxCommandPayloads['setFontEnvironment']).chains] : []);
}

const fontRequirementQueries = () => requests.filter(request => request.type === 'fontRequirements').length;

async function hintFontRequirements(next: measurement.ResidentFontRequirement[]) {
  fontRequirements = next;
  const worker = workers[0]!;
  const { session, incarnation, epoch } = worker.initial!;
  const hint = () => act(async () => {
    worker.onmessage?.({ data: { id: 0, ok: true, fontRequirementsHint: { session, incarnation, epoch } } } as MessageEvent<DocxEngineWorkerResponse>);
  });
  const asked = fontRequirementQueries();
  await hint();
  await waitFor(() => expect(fontRequirementQueries()).toBe(asked + 1), { timeout: 3000 });
  await hint();
  await waitFor(() => expect(fontRequirementQueries()).toBe(asked + 2), { timeout: 3000 });
}

test('an edit that drops the default family from the requirements sends no font environment and keeps the paragraph mark face', async () => {
  fontRequirements = [calibriRequirement, arialRequirement];
  const bundled = Uint8Array.of(21, 22).buffer;
  render(<DocxEditor {...peerlessProps} measurementFontProvider={{ resolve: () => async () => bundled }} />);
  await waitFor(() => expect(binding).toBeDefined());
  const init = requests.find(request => request.type === 'commandInit');
  if (init?.type !== 'commandInit') throw new Error('command initialization missing');
  expect(JSON.parse(init.request.extras).fontChains).toHaveProperty(PARAGRAPH_MARK);
  await hintFontRequirements([arialRequirement]);
  expect(fontEnvironmentChains()).toHaveLength(0);
});

test('an edit that brings a picked default family into the requirements sends no font environment beyond the pick', async () => {
  fontRequirements = [arialRequirement];
  const bundled = Uint8Array.of(21, 22).buffer;
  const ref = createRef<DocxEditorRef>();
  render(<DocxEditor {...peerlessProps} ref={ref} measurementFontProvider={{ resolve: () => async () => bundled }} />);
  await waitFor(() => expect(binding).toBeDefined());
  const init = requests.find(request => request.type === 'commandInit');
  if (init?.type !== 'commandInit') throw new Error('command initialization missing');
  expect(JSON.parse(init.request.extras).fontChains).not.toHaveProperty(PARAGRAPH_MARK);
  selectWorkerText();
  await act(async () => { await ref.current!.commands.execute('fontFamily', { family: 'Calibri' }); });
  await waitFor(() => expect(fontEnvironmentChains()).toHaveLength(1));
  expect(fontEnvironmentChains()[0]).toHaveProperty('calibri|0|0');
  await hintFontRequirements([arialRequirement, calibriRequirement]);
  expect(fontEnvironmentChains()).toHaveLength(1);
  expect(fontEnvironmentChains()[0]).not.toHaveProperty(PARAGRAPH_MARK);
});

test('a declined source cut previews the whole source before the command session', async () => {
  refuseCut = true;
  render(<DocxEditor {...peerlessProps} previewFirstPage showToolbar={false} />);
  await waitFor(() => expect(requests.some(request => request.type === 'commandInit')).toBe(true));
  const order = requests.map(request => request.type).filter(type => ['openSource', 'previewSource', 'attachCanvases', 'commandInit'].includes(type));
  expect(order.slice(0, order.indexOf('commandInit') + 1)).toEqual(['openSource', 'openSource', 'previewSource', 'attachCanvases', 'commandInit']);
});

test('the preview releases its worker surfaces once the command session presents', async () => {
  const view = render(<DocxEditor {...peerlessProps} previewFirstPage showToolbar={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await waitFor(() => expect(requests.filter(request => request.type === 'attachCanvases')).toHaveLength(2));
  const order = requests.map(request => request.type);
  const [painted, released] = requests.filter(request => request.type === 'attachCanvases');
  if (painted?.type !== 'attachCanvases') throw new Error('The preview attached no surfaces');
  expect(painted.pages.length).toBeGreaterThan(0);
  expect(order.indexOf('attachCanvases')).toBeLessThan(order.indexOf('commandInit'));
  expect(order.lastIndexOf('attachCanvases')).toBeGreaterThan(order.indexOf('commandInit'));
  expect(released).toMatchObject({ pages: [], activePageIds: [] });
  expect(view.queryByLabelText('Document preview')).toBeNull();
});

test('a cut preview without a built first page keeps opening and previews the whole source', async () => {
  holdInitial = true;
  previewPages = ['none', 'built'];
  const view = render(<DocxEditor {...peerlessProps} previewFirstPage showToolbar={false} loadingIndicator={<span>Opening source</span>} />);
  await waitFor(() => expect(requests.some(request => request.type === 'commandInit')).toBe(true));
  const order = requests.map(request => request.type).filter(type => ['openSource', 'previewSource', 'attachCanvases', 'commandInit'].includes(type));
  expect(order).toEqual(['openSource', 'previewSource', 'openSource', 'previewSource', 'attachCanvases', 'commandInit']);
  expect(view.queryByText('Opening source')).toBeNull();
  expect(view.getByLabelText('Document preview')).toBeTruthy();
});

test('the preview budget covers the source cut and its late steps preview nothing', async () => {
  holdCut = true;
  const budget = peerlessPreviewPaint.timeoutMs;
  peerlessPreviewPaint.timeoutMs = 4_321;
  restorers.push(() => { peerlessPreviewPaint.timeoutMs = budget; });
  const schedule = globalThis.setTimeout;
  const expiries: (() => void)[] = [];
  const timers = spyOn(globalThis, 'setTimeout').mockImplementation(((callback: () => void, delay?: number, ...rest: unknown[]) => {
    if (delay !== 4_321) return schedule(callback, delay, ...rest);
    expiries.push(callback);
    return schedule(() => {}, 0);
  }) as typeof setTimeout);
  restorers.push(() => timers.mockRestore());
  const turns = async (done: () => boolean) => {
    for (let turn = 0; turn < 200 && !done(); turn += 1) await act(async () => { await new Promise<void>((resolve) => setImmediate(resolve)); });
    expect(done()).toBe(true);
  };
  const view = render(<DocxEditor {...peerlessProps} previewFirstPage showToolbar={false} />);
  await turns(() => expiries.length === 1);
  expect(requests.filter(request => request.type === 'openSource')).toHaveLength(1);
  act(() => expiries[0]!());
  await turns(() => view.queryByTestId('docx-worker-paged-editor')?.dataset.opened === 'true');
  await act(async () => workers[0].onmessage?.({ data: workers[0].pendingReplies.shift()! } as MessageEvent<DocxEngineWorkerResponse>));
  await act(async () => { await new Promise<void>((resolve) => setImmediate(resolve)); });
  expect(requests.map(request => request.type).filter(type => ['openSource', 'previewSource', 'attachCanvases', 'commandInit'].includes(type)))
    .toEqual(['openSource', 'openSource', 'commandInit']);
});

test('a whole source that fails after the cut painted keeps the preview and reports the failure', async () => {
  failWholeOpen = true;
  const errors: Error[] = [];
  const view = render(<DocxEditor {...peerlessProps} previewFirstPage showToolbar={false} onError={error => errors.push(error)}
    loadingIndicator={<span>Opening source</span>} />);
  await waitFor(() => expect(errors.map(error => error.message)).toEqual(['Whole source failed to open']));
  await act(async () => { await new Promise<void>((resolve) => setImmediate(resolve)); });
  expect(view.getByLabelText('Document preview')).toBeTruthy();
  expect(view.queryByText('Opening source')).toBeNull();
  expect(workers[0].terminate).not.toHaveBeenCalled();
  expect(requests.some(request => request.type === 'commandInit')).toBe(false);
});

test('a buffer load whose whole source fails after the cut painted rejects, and a later load opens', async () => {
  const ref = createRef<DocxEditorRef>();
  const view = render(<DocxEditor {...peerlessProps} ref={ref} previewFirstPage showToolbar={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  failWholeOpen = true;
  let outcome = 'pending';
  act(() => { ref.current!.loadDocumentBuffer(Uint8Array.of(8, 9)).catch((error: Error) => { outcome = error.message; }); });
  await waitFor(() => expect(outcome).toBe('Whole source failed to open'));
  await expect(ref.current!.whenLayoutComplete()).rejects.toThrow('Whole source failed to open');
  failWholeOpen = false;
  let pending!: Promise<void>;
  act(() => { pending = ref.current!.loadDocumentBuffer(Uint8Array.of(10, 11)); });
  await pending;
});

async function paintPreviewAfterBudget(onFirstPagePainted?: () => void) {
  holdInitial = true;
  holdPreviewPaint = true;
  const budget = peerlessPreviewPaint.timeoutMs;
  peerlessPreviewPaint.timeoutMs = 4_321;
  const schedule = globalThis.setTimeout;
  const expiries: (() => void)[] = [];
  globalThis.setTimeout = ((callback: () => void, delay?: number, ...rest: unknown[]) =>
    delay === 4_321 ? (expiries.push(callback), schedule(() => {}, 0)) : schedule(callback, delay, ...rest)) as typeof setTimeout;
  restorers.push(() => { peerlessPreviewPaint.timeoutMs = budget; globalThis.setTimeout = schedule; });
  const view = render(<DocxEditor {...peerlessProps} previewFirstPage showToolbar={false} onFirstPagePainted={onFirstPagePainted}
    loadingIndicator={<span>Opening source</span>} />);
  await waitFor(() => expect(requests.some(request => request.type === 'attachCanvases')).toBe(true));
  act(() => expiries[0]!());
  await waitFor(() => expect(requests.some(request => request.type === 'commandInit')).toBe(true));
  await act(async () => workers[0].onmessage?.({ data: workers[0].pendingReplies.shift()! } as MessageEvent<DocxEngineWorkerResponse>));
  await act(async () => { await new Promise<void>((resolve) => setImmediate(resolve)); });
  return view;
}

test('a preview that paints after its budget expired presents nothing', async () => {
  const painted = mock(() => {});
  const view = await paintPreviewAfterBudget(painted);
  expect(painted).not.toHaveBeenCalled();
  expect(view.getByText('Opening source')).toBeTruthy();
});

test('a preview that paints after its budget expired settles and releases its surfaces before the document opens', async () => {
  const settled = spyOn(AbortSignal.prototype, 'removeEventListener');
  restorers.push(() => settled.mockRestore());
  const view = await paintPreviewAfterBudget();
  expect(settled).toHaveBeenCalledWith('abort', expect.any(Function));
  for (const reply of workers[0].pendingReplies.splice(0)) await act(async () => workers[0].onmessage?.({ data: reply } as MessageEvent<DocxEngineWorkerResponse>));
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  expect(requests.filter(request => request.type === 'attachCanvases'))
    .toMatchObject([{ pages: [expect.anything()] }, { pages: [], activePageIds: [] }]);
});

for (const failure of ['layout', 'paint'] as const) {
  test(`a preview ${failure} failure still opens the document`, async () => {
    const errors: Error[] = [];
    failPreview = failure === 'layout';
    holdPreviewPaint = failure === 'paint';
    const budget = peerlessPreviewPaint.timeoutMs;
    peerlessPreviewPaint.timeoutMs = 20;
    restorers.push(() => { peerlessPreviewPaint.timeoutMs = budget; });
    const view = render(<DocxEditor {...peerlessProps} previewFirstPage showToolbar={false} onError={error => errors.push(error)} />);
    await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
    expect(requests.filter(request => request.type === 'commandInit')).toHaveLength(1);
    expect(errors.map(error => error.message)).toEqual(failure === 'layout' ? ['Preview layout failed'] : []);
  });
}

test('preview paint hides opening while commands and plugins wait for handoff', async () => {
  holdInitial = true;
  holdPreviewPaint = true;
  const ref = createRef<DocxEditorRef>();
  const initialize = mock(() => {});
  const plugin = defineDocxPlugin({ id: 'preview-check', createState: () => null, initialize });
  const view = render(<DocxEditor {...peerlessProps} ref={ref} previewFirstPage plugins={[plugin]}
    showToolbar={false} loadingIndicator={<span>Opening source</span>} />);
  await waitFor(() => expect(requests.some(request => request.type === 'attachCanvases')).toBe(true));
  expect(view.getByText('Opening source')).toBeTruthy();
  expect(ref.current!.commands.getState('save').enabled).toBe(false);
  expect(initialize).not.toHaveBeenCalled();
  await act(async () => workers[0].onmessage?.({ data: workers[0].pendingReplies.shift()! } as MessageEvent<DocxEngineWorkerResponse>));
  await waitFor(() => expect(requests.some(request => request.type === 'commandInit')).toBe(true));
  expect(view.queryByText('Opening source')).toBeNull();
  expect(view.getByLabelText('Document preview')).toBeTruthy();
  expect(initialize).not.toHaveBeenCalled();
  await act(async () => workers[0].onmessage?.({ data: workers[0].pendingReplies.shift()! } as MessageEvent<DocxEngineWorkerResponse>));
  await waitFor(() => expect(initialize).toHaveBeenCalledTimes(1));
  expect(view.queryByLabelText('Document preview')).toBeNull();
  expect(ref.current!.commands.getState('save').enabled).toBe(true);
  expect(requests.filter(request => request.type === 'openSource').map(request => request.type === 'openSource' && !!request.source.cut)).toEqual([true, false]);
});

test('worker render props initialize layout and update through the shared command tail', async () => {
  const theme = { colorScheme: { accent1: 'FF0000' } } as DocxEditorProps['theme'];
  const ref = createRef<DocxEditorRef>();
  const view = render(<DocxEditor {...peerlessProps} ref={ref} theme={theme} colorMode="dark" showHiddenText showTableGridlines readOnly />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const opened = requests.find((request) => request.type === 'commandInit');
  if (opened?.type !== 'commandInit') throw new Error('Worker did not initialize');
  expect(JSON.parse(opened.request.layoutInput).renderEnv).toMatchObject({ themeColors: { accent1: 'FF0000' }, showHiddenText: true, showTableGridlines: true });
  expect(ref.current!.commands.getState('tableGridlines').active).toBe(true);
  expect(view.getByTestId('docx-editor').classList.contains('dark')).toBe(true);
  view.rerender(<DocxEditor {...peerlessProps} ref={ref} theme={{ colorScheme: { accent1: '0000FF' } } as DocxEditorProps['theme']}
    colorMode="light" showHiddenText={false} showTableGridlines={false} readOnly />);
  await waitFor(() => expect(requests.filter((request) => request.type === 'edit' && request.command.kind === 'setRenderEnvironment')).toHaveLength(1));
  expect(requests.find((request) => request.type === 'edit' && request.command.kind === 'setRenderEnvironment')).toMatchObject({ command: {
    payload: { themeColors: { accent1: '0000FF' }, showHiddenText: false, showTableGridlines: false },
  } });
  await expect(ref.current!.refreshPageNumbers()).resolves.toEqual({ ok: false, reason: 'read-only' });
  expect(requests.filter((request) => request.type === 'edit' && request.command.kind === 'refreshPageNumbers')).toHaveLength(0);
  const editsBeforePrint = requests.filter((request) => request.type === 'edit').length;
  act(() => ref.current!.print());
  await new Promise((resolve) => setTimeout(resolve, 0));
  expect(requests.filter((request) => request.type === 'edit' && request.command.kind === 'refreshPageNumbers')).toHaveLength(0);
  expect(requests.filter((request) => request.type === 'edit').length).toBe(editsBeforePrint);
  expect(view.getByTestId('docx-editor').classList.contains('dark')).toBe(false);
  expect(requests.filter((request) => request.type === 'openSource')).toHaveLength(1);
  expect(coreSession).not.toHaveBeenCalled();
});

test('refreshPageNumbers sends one worker command', async () => {
  const ref = createRef<DocxEditorRef>();
  const view = render(<DocxEditor {...peerlessProps} ref={ref} showToolbar={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await ref.current!.refreshPageNumbers();
  const edits = () => requests.filter((request) => request.type === 'edit');
  expect(edits().filter((request) => request.command.kind === 'refreshPageNumbers')).toMatchObject([{ command: { payload: {} } }]);
  const before = edits().length;
  act(() => ref.current!.print());
  await new Promise((resolve) => setTimeout(resolve, 0));
  expect(edits()).toHaveLength(before);
});

test('font callbacks follow worker readiness and a reverted provider is reapplied after a held acknowledgement', async () => {
  const onFontsLoaded = mock(() => {});
  const view = render(<DocxEditor {...peerlessProps} onFontsLoaded={onFontsLoaded} />);
  await waitFor(() => expect(onFontsLoaded).toHaveBeenCalledTimes(1));
  const client = workers[0];
  client.holdEdits = true;
  view.rerender(<DocxEditor {...peerlessProps} onFontsLoaded={onFontsLoaded} measurementFontProvider={{ resolve: () => undefined }} />);
  await waitFor(() => expect(client.pendingReplies).toHaveLength(1));
  expect(onFontsLoaded).toHaveBeenCalledTimes(1);
  view.rerender(<DocxEditor {...peerlessProps} onFontsLoaded={onFontsLoaded} />);
  client.holdEdits = false;
  await act(async () => {
    for (const response of client.pendingReplies.splice(0)) client.onmessage?.({ data: response } as MessageEvent<DocxEngineWorkerResponse>);
  });
  await waitFor(() => expect(requests.filter(request => request.type === 'edit' && request.command.kind === 'setFontEnvironment')).toHaveLength(3));
  await waitFor(() => expect(onFontsLoaded).toHaveBeenCalledTimes(3));
  expect(requests.filter(request => request.type === 'openSource')).toHaveLength(1);
  expect(coreSession).not.toHaveBeenCalled();
});

test('changing preloadFontScripts refreshes the open worker font environment', async () => {
  const spec = { slot: 0, fill: true, source: {
    ref: { format: 1, index: 'slices.json', indexSha256: '0'.repeat(64) },
    urls: { 'slices.json': 'https://fonts.example/slices.json' },
  } };
  const measure = spyOn(measurement, 'createRustMeasureSource').mockImplementation(({ engine, fill }) => {
    const preload = fill?.includes('cjk-kr') === true;
    return {
      setCompat() {}, setEmbeddedFaces() {}, coverageCheck: () => () => true, clear() {},
      async prepareFontRequirements() {
        if (preload) engine.registerFont(Uint8Array.of(1, 2));
        return preload;
      },
      measurementConfigForRequirements: () => ({ fontChains: {}, defaults: { fontFamily: 'Calibri', fontSize: 11 },
        compat: { noLeading: false, doNotExpandShiftReturn: false }, authoritativeShaping: true }),
      progressiveFonts: async () => preload ? [spec] : [],
    };
  });
  restorers.push(() => measure.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const environments = () => requests.flatMap(request => request.type === 'edit' && request.command.kind === 'setFontEnvironment'
    ? [(request.command.payload as yrs.DocxCommandPayloads['setFontEnvironment']).progressive] : []);
  expect(environments()).toEqual([]);
  view.rerender(<DocxEditor {...peerlessProps} preloadFontScripts={['cjk-kr']} />);
  await waitFor(() => expect(environments()).toEqual([[spec]]));
  view.rerender(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(environments()).toEqual([[spec], undefined]));
  expect(requests.filter(request => request.type === 'commandInit')).toHaveLength(1);
});

test('a failed save command says that the changes are still there, unless the session has ended', async () => {
  const ref = createRef<DocxEditorRef>();
  const onError = mock((_error: Error) => {});
  let failure: Error = new peerless.SessionFailure('crash', 'Worker stopped');
  const view = render(<DocxEditor {...peerlessProps} ref={ref} downloadOnSave={false} onError={onError}
    onSave={() => { throw failure; }} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const before = toast.getHistory().length;
  const save = () => act(async () => { await ref.current!.commands.execute('save', null); });
  await save();
  failure = new Error('raw text');
  await expect(ref.current!.save()).rejects.toThrow('raw text');
  expect(toast.getHistory()).toHaveLength(before);
  await save();
  expect(toast.getHistory().slice(before)).toEqual([
    expect.objectContaining({ title: 'The document could not be saved. Your changes are still here.' }),
  ]);
  expect(onError.mock.calls.map(([error]) => error.message)).toEqual(['Worker stopped', 'raw text']);
});

test('the notice of a failed save goes when a save works and when another document opens', async () => {
  const ref = createRef<DocxEditorRef>();
  let fails = true;
  const ui = (documentBuffer: Uint8Array) => <DocxEditor {...peerlessProps} documentBuffer={documentBuffer} ref={ref} downloadOnSave={false}
    onSave={() => { if (fails) throw new Error('raw text'); }} />;
  const view = render(ui(source));
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const save = () => act(async () => { await ref.current!.commands.execute('save', null); });
  const shown = () => toast.getToasts().filter((entry) => 'title' in entry &&
    entry.title === 'The document could not be saved. Your changes are still here.').length;
  await save();
  await save();
  expect(shown()).toBe(1);
  fails = false;
  await save();
  expect(shown()).toBe(0);
  fails = true;
  await save();
  expect(shown()).toBe(1);
  view.rerender(ui(source.slice()));
  await waitFor(() => expect(shown()).toBe(0));
});

test('a save asked for while the editor stops for good does not say that the changes are still there', async () => {
  surface.mockRestore();
  realSurface = true;
  const ref = createRef<DocxEditorRef>();
  const onError = mock((_error: Error) => {});
  let allow!: (value: boolean) => void;
  const request = mock(() => new Promise<boolean>((resolve) => { allow = resolve; }));
  const view = render(<DocxEditor {...peerlessProps} ref={ref} collaboration={{ onReplica() {} }} downloadOnSave={false}
    onSaveRequest={request} onError={onError} />);
  await waitFor(() => expect(view.container.querySelector('.paged-editor__input')).toBeTruthy());
  const before = toast.getHistory().length;
  let saving!: Promise<unknown>;
  await act(async () => { saving = ref.current!.commands.execute('save', null); });
  expect(request).toHaveBeenCalledTimes(1);
  act(() => workers[0]!.onerror?.({ message: 'Worker stopped' } as ErrorEvent));
  await view.findByRole('alert');
  await act(async () => { allow(true); await saving; });
  expect(await saving).toMatchObject({ ok: false, failure: { code: 'command-failed' } });
  expect(toast.getHistory()).toHaveLength(before);
});

test('a 404 URL font reports a recoverable error after the peerless editor opens', async () => {
  const fetchFont = spyOn(globalThis, 'fetch').mockResolvedValue(new Response(null, { status: 404 }));
  restorers.push(() => fetchFont.mockRestore());
  const onError = mock((_error: Error, _info?: DocxErrorInfo) => {});
  const view = render(<DocxEditor {...peerlessProps} fonts={[{ family: 'Brand Sans', src: '/brand.woff2' }]} onError={onError} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await waitFor(() => expect(onError).toHaveBeenCalledWith(
    expect.objectContaining({ message: 'DOCX font Brand Sans failed to load: 404' }), { recoverable: true }
  ));
  expect(fetchFont).toHaveBeenCalled();
  expect(requests.filter(request => request.type === 'commandInit')).toHaveLength(1);
  expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true');
});

test('custom fonts fetch bytes for worker faces without global CSS and wait for composition', async () => {
  const original = document.head.innerHTML;
  const fontBytes = new Uint8Array(16);
  new DataView(fontBytes.buffer).setUint32(0, 0x774f4632);
  const fetchFont = spyOn(globalThis, 'fetch').mockResolvedValue(new Response(fontBytes));
  const measure = spyOn(measurement, 'createRustMeasureSource').mockImplementation(({ engine }) => {
    let embedded: { data: ArrayBuffer }[] = [];
    let slots: number[] = [];
    return { setCompat() {}, setEmbeddedFaces(faces, appFaces = []) { embedded = [...faces, ...appFaces]; },
      async prepareFontRequirements() { slots = embedded.map(face => engine.registerFont(new Uint8Array(face.data))); return true; },
      measurementConfigForRequirements: () => ({ fontChains: { 'custom|0|0': slots }, defaults: { fontFamily: 'Custom', fontSize: 11 },
        compat: { noLeading: false, doNotExpandShiftReturn: false }, authoritativeShaping: true }), coverageCheck: () => () => true, clear() {} };
  });
  restorers.push(() => fetchFont.mockRestore(), () => measure.mockRestore());
  const onFontsLoaded = mock(() => {});
  const view = render(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(binding).toBeDefined());
  const reservation = binding!.admission.reserveComposition();
  view.rerender(<DocxEditor {...peerlessProps} fonts={[{ family: 'Custom', src: '/custom.woff2' }]} onFontsLoaded={onFontsLoaded} />);
  await act(async () => { await Promise.resolve(); });
  expect(fetchFont).not.toHaveBeenCalled();
  await act(async () => binding!.admission.settleComposition(reservation.slot, { text: 'x', target: reservation.target }));
  await waitFor(() => expect(onFontsLoaded).toHaveBeenCalledTimes(1));
  const fontCommand = requests.find(request => request.type === 'edit' && request.command.kind === 'setFontEnvironment');
  expect(fontCommand).toMatchObject({ command: { payload: { faces: [{ family: 'Custom', data: fontBytes }],
    chains: { 'custom|0|0': [0] }, families: ['Custom'] } } });
  expect(document.head.innerHTML).toBe(original);
});

function selectWorkerText() {
  const snapshot = binding!.viewStore.getSnapshot();
  snapshot.workerSelection = { anchor: { story: 'body', paraId: 'a', offset: 0 }, focus: { story: 'body', paraId: 'a', offset: 3 } };
  snapshot.editState = { ...snapshot.editState!, toolbar: {
    paraId: 'a', bold: false, italic: false, underline: false, strike: false, superscript: false, subscript: false,
    fontFamily: 'Calibri', fontSize: 22, color: null, highlight: null, styleId: null, alignment: null,
    paragraphProperties: {}, hasSelection: true, isMultiParagraph: false, inTable: false,
    isSingleEmbed: false, embedKind: null, isImage: false, inInsertion: false, inDeletion: false,
  } };
}

test('a script typed after open loads its fallback face once and a covered script loads nothing', async () => {
  fontRequirements = [{ key: 'calibri|0|0', family: 'Calibri', bold: false, italic: false }];
  const measure = spyOn(measurement, 'createRustMeasureSource').mockImplementation(({ engine }) => {
    let chains: Record<string, number[]> = {};
    return { setCompat() {}, setEmbeddedFaces() {}, coverageCheck: () => () => true, clear() {},
      async prepareFontRequirements(requirements) {
        chains = Object.fromEntries(requirements.map(({ key, scripts }) => [key, [key, ...scripts ?? []]
          .map(name => engine.registerFont(new TextEncoder().encode(name.padEnd(12))))]));
        return true;
      },
      measurementConfigForRequirements: () => ({ fontChains: chains, defaults: { fontFamily: 'Calibri', fontSize: 11 },
        compat: { noLeading: false, doNotExpandShiftReturn: false }, authoritativeShaping: true }) };
  });
  restorers.push(() => measure.mockRestore());
  render(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(binding).toBeDefined());
  const worker = workers[0]!;
  const { session, incarnation, epoch } = worker.initial!;
  const sent: yrs.DocxCommandPayloads['setFontEnvironment'][] = [];
  const post = worker.postMessage.bind(worker);
  worker.postMessage = (message) => {
    if ('id' in message && message.type === 'edit' && message.command.kind === 'setFontEnvironment') {
      sent.push(structuredClone(message.command.payload as yrs.DocxCommandPayloads['setFontEnvironment']));
    }
    post(message);
  };
  const environments = () => sent;
  const asked = () => requests.filter(request => request.type === 'fontRequirements').length;
  const hint = () => act(async () => {
    worker.onmessage?.({ data: { id: 0, ok: true, fontRequirementsHint: { session, incarnation, epoch } } } as MessageEvent<DocxEngineWorkerResponse>);
  });
  const opened = environments().length;
  fontRequirements = [{ key: 'calibri|0|0', family: 'Calibri', bold: false, italic: false, scripts: ['cjk-jp'] }];
  await hint();
  await waitFor(() => expect(environments()).toHaveLength(opened + 1));
  const { faces, chains } = environments().at(-1)!;
  expect(chains['calibri|0|0']!.map(slot => {
    const face = faces[slot]!;
    return 'data' in face ? new TextDecoder().decode(face.data).trim() : null;
  })).toEqual(['calibri|0|0', 'cjk-jp']);
  const before = asked();
  const second = performance.now();
  await hint();
  await waitFor(() => expect(asked()).toBe(before + 1), { timeout: 3000 });
  expect(performance.now() - second).toBeGreaterThan(500);
  await act(async () => { await new Promise(resolve => setTimeout(resolve, 50)); });
  expect(environments()).toHaveLength(opened + 1);
});

test('a requirements hint during a toolbar font pick waits for the pick instead of aborting it', async () => {
  fontRequirements = [{ key: 'calibri|0|0', family: 'Calibri', bold: false, italic: false }];
  let release = () => {};
  const held = new Promise<void>(resolve => { release = resolve; });
  let picking = false;
  const measure = spyOn(measurement, 'createRustMeasureSource').mockImplementation(({ engine }) => {
    let chains: Record<string, number[]> = {};
    return { setCompat() {}, setEmbeddedFaces() {}, coverageCheck: () => () => true, clear() {},
      async prepareFontRequirements(requirements) {
        if (requirements.some(({ key }) => key === 'picked|0|0')) { picking = true; await held; }
        chains = Object.fromEntries(requirements.map(({ key, scripts }) => [key, [key, ...scripts ?? []]
          .map(name => engine.registerFont(new TextEncoder().encode(name.padEnd(12))))]));
        return true;
      },
      measurementConfigForRequirements: () => ({ fontChains: chains, defaults: { fontFamily: 'Calibri', fontSize: 11 },
        compat: { noLeading: false, doNotExpandShiftReturn: false }, authoritativeShaping: true }) };
  });
  restorers.push(() => measure.mockRestore());
  const ref = createRef<DocxEditorRef>();
  render(<DocxEditor {...peerlessProps} ref={ref} />);
  await waitFor(() => expect(binding).toBeDefined());
  const worker = workers[0]!;
  const { session, incarnation, epoch } = worker.initial!;
  selectWorkerText();
  let picked: Promise<unknown> | undefined;
  await act(async () => { picked = ref.current!.commands.execute('fontFamily', { family: 'Picked' }); });
  await waitFor(() => expect(picking).toBe(true));
  fontRequirements = [{ key: 'calibri|0|0', family: 'Calibri', bold: false, italic: false, scripts: ['cjk-jp'] }];
  const asked = requests.filter(request => request.type === 'fontRequirements').length;
  await act(async () => {
    worker.onmessage?.({ data: { id: 0, ok: true, fontRequirementsHint: { session, incarnation, epoch } } } as MessageEvent<DocxEngineWorkerResponse>);
    await new Promise(resolve => setTimeout(resolve, 300));
  });
  expect(requests.filter(request => request.type === 'fontRequirements')).toHaveLength(asked);
  release();
  await act(async () => { await picked; });
  const environments = () => requests.flatMap(request => request.type === 'edit' && request.command.kind === 'setFontEnvironment'
    ? [(request.command.payload as yrs.DocxCommandPayloads['setFontEnvironment']).families] : []);
  expect(environments()[0]).toContain('Picked');
  await waitFor(() => expect(requests.filter(request => request.type === 'fontRequirements')).toHaveLength(asked + 1));
  await waitFor(() => expect(environments()).toHaveLength(2));
});

test('an aborted toolbar font pick whose loader never settles no longer holds font refreshes back', async () => {
  fontRequirements = [{ key: 'calibri|0|0', family: 'Calibri', bold: false, italic: false }];
  let picking = false;
  const measure = spyOn(measurement, 'createRustMeasureSource').mockImplementation(({ engine }) => {
    let chains: Record<string, number[]> = {};
    return { setCompat() {}, setEmbeddedFaces() {}, coverageCheck: () => () => true, clear() {},
      async prepareFontRequirements(requirements) {
        if (requirements.some(({ key }) => key === 'picked|0|0')) { picking = true; await new Promise(() => {}); }
        chains = Object.fromEntries(requirements.map(({ key, scripts }) => [key, [key, ...scripts ?? []]
          .map(name => engine.registerFont(new TextEncoder().encode(name.padEnd(12))))]));
        return true;
      },
      measurementConfigForRequirements: () => ({ fontChains: chains, defaults: { fontFamily: 'Calibri', fontSize: 11 },
        compat: { noLeading: false, doNotExpandShiftReturn: false }, authoritativeShaping: true }) };
  });
  restorers.push(() => measure.mockRestore());
  const ref = createRef<DocxEditorRef>();
  const view = render(<DocxEditor {...peerlessProps} ref={ref} />);
  await waitFor(() => expect(binding).toBeDefined());
  const worker = workers[0]!;
  const { session, incarnation, epoch } = worker.initial!;
  selectWorkerText();
  await act(async () => { void ref.current!.commands.execute('fontFamily', { family: 'Picked' }); });
  await waitFor(() => expect(picking).toBe(true));
  view.rerender(<DocxEditor {...peerlessProps} ref={ref} measurementFontProvider={{ resolve: () => undefined }} />);
  const environments = () => requests.filter(request => request.type === 'edit' && request.command.kind === 'setFontEnvironment').length;
  await waitFor(() => expect(environments()).toBe(1));
  fontRequirements = [{ key: 'calibri|0|0', family: 'Calibri', bold: false, italic: false, scripts: ['cjk-jp'] }];
  await act(async () => {
    worker.onmessage?.({ data: { id: 0, ok: true, fontRequirementsHint: { session, incarnation, epoch } } } as MessageEvent<DocxEngineWorkerResponse>);
  });
  await waitFor(() => expect(environments()).toBe(2));
});

test('a toolbar font pick the worker refuses leaves its fonts uncovered for the next refresh', async () => {
  fontRequirements = [{ key: 'calibri|0|0', family: 'Calibri', bold: false, italic: false }];
  const measure = spyOn(measurement, 'createRustMeasureSource').mockImplementation(({ engine }) => {
    let chains: Record<string, number[]> = {};
    return { setCompat() {}, setEmbeddedFaces() {}, coverageCheck: () => () => true, clear() {},
      async prepareFontRequirements(requirements) {
        chains = Object.fromEntries(requirements.map(({ key, scripts }) => [key, [key, ...scripts ?? []]
          .map(name => engine.registerFont(new TextEncoder().encode(name.padEnd(12))))]));
        return true;
      },
      measurementConfigForRequirements: () => ({ fontChains: chains, defaults: { fontFamily: 'Calibri', fontSize: 11 },
        compat: { noLeading: false, doNotExpandShiftReturn: false }, authoritativeShaping: true }) };
  });
  restorers.push(() => measure.mockRestore());
  const ref = createRef<DocxEditorRef>();
  render(<DocxEditor {...peerlessProps} ref={ref} />);
  await waitFor(() => expect(binding).toBeDefined());
  const worker = workers[0]!;
  const { session, incarnation, epoch } = worker.initial!;
  const environments = () => requests.filter(request => request.type === 'edit' && request.command.kind === 'setFontEnvironment').length;
  selectWorkerText();
  worker.refuseNextEdit = true;
  await act(async () => { expect(await ref.current!.commands.execute('fontFamily', { family: 'Picked' })).toMatchObject({ ok: false }); });
  expect(environments()).toBe(1);
  fontRequirements = [{ key: 'calibri|0|0', family: 'Calibri', bold: false, italic: false },
    { key: 'picked|0|0', family: 'Picked', bold: false, italic: false }];
  await act(async () => {
    worker.onmessage?.({ data: { id: 0, ok: true, fontRequirementsHint: { session, incarnation, epoch } } } as MessageEvent<DocxEngineWorkerResponse>);
  });
  await waitFor(() => expect(environments()).toBe(2));
});

test('peerless shell ref and plugin readiness use worker state', async () => {
  const ref = createRef<DocxEditorRef>();
  const setup = mock(() => {});
  const plugin = defineDocxPlugin({ id: 'shell-check', createState: () => null, initialize: setup });
  const view = render(<DocxEditor {...peerlessProps} ref={ref} plugins={[plugin]} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  expect(ref.current).not.toBeNull();
  expect(() => ref.current!.getDocument()).toThrow(LEGACY_SYNC_API_PROP);
  expect(() => ref.current!.onContentChange(() => {})).toThrow(LEGACY_SYNC_API_PROP);
  await waitFor(() => expect(setup).toHaveBeenCalledTimes(1));
  expect(coreSession).not.toHaveBeenCalled();
});

test('default rejects Document callbacks through an alert and one error without throwing', () => {
  const onError = mock((_error: Error) => {});
  const invalid = { onChange() {} } as unknown as DocxEditorProps;
  const view = render(<DocxEditor {...peerlessProps} {...invalid} onError={onError} />);
  expect(view.getByRole('alert').textContent).toContain(LEGACY_SYNC_API_PROP);
  expect(onError).toHaveBeenCalledTimes(1);
  expect(onError.mock.calls[0]).toEqual([expect.any(PeerlessSyncApiError)]);
  expect(String(onError.mock.calls[0])).toContain('onChange(Document)');
  expect(view.getByRole('alert').textContent).toContain('onDocumentChange');
  expect(view.getByRole('alert').textContent).not.toMatch(/worker-only|peer-?less/i);
  view.rerender(<DocxEditor {...peerlessProps} {...invalid} onError={onError} documentName="Changed" />);
  expect(onError).toHaveBeenCalledTimes(1);
  expect(coreSession).not.toHaveBeenCalled();
  expect(workers).toHaveLength(0);
});

test('peerless plugin story reads go to the worker', async () => {
  let context: DocxPluginContext<null> | undefined;
  const plugin = defineDocxPlugin({ id: 'stories', createState: () => null, initialize: (value) => { context = value; } });
  const view = render(<DocxEditor {...peerlessProps} plugins={[plugin]} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await waitFor(() => expect(context).toBeDefined());
  expect(await context!.read.listStories()).toEqual({
    ok: true, version: 'worker-version', stories: [{ story: 'hf:rId3', kind: 'header', root: 'hf:rId3' }],
  });
  const request = { stories: ['header'], view: 'accepted' } as const;
  expect(await context!.read.readStories(request)).toMatchObject({ ok: true, stories: [{ story: 'hf:rId3', ok: true }] });
  const reads = requests.flatMap((entry) => entry.type === 'documentRead' ? [entry.read] : []);
  expect(reads).toContainEqual({ kind: 'listStories' });
  expect(reads).toContainEqual({ kind: 'readStories', request });
  expect(coreSession).not.toHaveBeenCalled();
});

test('peerless rejects Document callbacks with the sync opt-in named', () => {
  const onError = mock((_error: Error) => {});
  const invalid = { onChange() {} } as unknown as DocxEditorProps;
  const view = render(<DocxEditor {...peerlessProps} {...invalid} onError={onError} />);
  expect(view.getByRole('alert').textContent).toContain(LEGACY_SYNC_API_PROP);
  expect(onError).toHaveBeenCalledTimes(1);
  expect(onError.mock.calls[0]).toEqual([expect.any(PeerlessSyncApiError)]);
  expect(String(onError.mock.calls[0])).toContain('onChange(Document)');
  expect(coreSession).not.toHaveBeenCalled();
  expect(workers).toHaveLength(0);
});

test('peerless zoom controls stay usable while opening and update the worker surface', async () => {
  const ref = createRef<DocxEditorRef>();
  const view = render(<DocxEditor {...peerlessProps} ref={ref} initialZoom={1.25} />);
  await waitFor(() => expect(ref.current).not.toBeNull());
  expect(ref.current!.commands.getState('zoom').enabled).toBe(true);
  await act(async () => { expect(await ref.current!.commands.execute('zoom', { scale: 1.5 })).toMatchObject({ ok: true }); });
  await waitFor(() => expect(surface.mock.calls.at(-1)![0].zoom).toBe(1.5));
  expect(ref.current!.getZoom()).toBe(1.5);
  expect(workers).toHaveLength(1);
  expect(view.getByTestId('docx-editor')).toBeTruthy();
});

for (const [initialZoom, expected] of [[0.01, 0.1], [9, 5], [Number.NaN, 1]] as const) {
  test(`initialZoom ${initialZoom} opens at ${expected * 100}%`, async () => {
    const ref = createRef<DocxEditorRef>();
    render(<DocxEditor {...peerlessProps} ref={ref} initialZoom={initialZoom} />);
    await waitFor(() => expect(ref.current).not.toBeNull());
    expect(ref.current!.getZoom()).toBe(expected);
  });
}

test('peerless shell keeps the opening indicator until worker readiness and supplies an empty placeholder', async () => {
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} loadingIndicator={<span>Opening source</span>} />);
  expect(view.getByText('Opening source')).toBeTruthy();
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  expect(view.queryByText('Opening source')).toBeNull();
  view.unmount();
  const empty = render(<DocxEditor showToolbar={false} />);
  await waitFor(() => expect(empty.getByText('No document loaded')).toBeTruthy());
  empty.rerender(<DocxEditor showToolbar={false} placeholder={<span>Choose source</span>} />);
  expect(empty.getByText('Choose source')).toBeTruthy();
});

test('shell background returns focus to the worker input', async () => {
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const host = view.getByTestId('docx-worker-paged-editor').parentElement!;
  const input = document.createElement('textarea');
  input.className = 'paged-editor__input';
  host.appendChild(input);
  const focus = spyOn(input, 'focus');
  restorers.push(() => focus.mockRestore());
  act(() => { host.parentElement!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true })); });
  expect(focus).toHaveBeenCalled();
});

test('worker shell save flushes pending edits and calls host callbacks without a main document', async () => {
  const ref = createRef<DocxEditorRef>();
  const onSave = mock(() => {});
  const onSaveRequest = mock(async () => true);
  const view = render(<DocxEditor {...peerlessProps} ref={ref} onSave={onSave} onSaveRequest={onSaveRequest} downloadOnSave={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const result = await ref.current!.save();
  expect(result).toEqual(Uint8Array.of(4, 5).buffer);
  expect(onSave).toHaveBeenCalledTimes(1);
  await act(async () => { expect(await ref.current!.commands.execute('save', null)).toMatchObject({ ok: true }); });
  expect(onSaveRequest).toHaveBeenCalledTimes(1);
  expect(onSave).toHaveBeenCalledTimes(2);
  expect(requests.filter(({ type }) => type === 'save')).toHaveLength(2);
  expect(coreSession).not.toHaveBeenCalled();
});

test('worker onSave receives an info object with each save', async () => {
  const ref = createRef<DocxEditorRef>();
  const onSave = mock<NonNullable<DocxEditorProps['onSave']>>(() => {});
  const view = render(<DocxEditor {...peerlessProps} ref={ref} onSave={onSave} downloadOnSave={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const report: NonNullable<FakeWorker['nextSaveReport']> = {
    keptUnchanged: { structure: 1, paragraphs: [{
      part: 'word/document.xml', ordinal: 1, text: 'TargetPlace', scope: 'paragraph', dropped: ['w:smartTag'],
    }] },
    structureDropped: [{ part: 'word/header1.xml', dropped: ['w:smartTag'], paragraphs: [] }],
  };
  workers.at(-1)!.nextSaveReport = report;

  const saved = await ref.current!.save();
  expect(saved).toBeInstanceOf(ArrayBuffer);
  expect(onSave.mock.calls[0] as unknown[]).toEqual([saved, report]);

  await act(async () => { expect(await ref.current!.commands.execute('save', null)).toMatchObject({ ok: true }); });
  expect(onSave).toHaveBeenCalledTimes(2);
  expect(onSave.mock.calls[1]).toStrictEqual([expect.any(ArrayBuffer), {
    keptUnchanged: undefined,
    structureDropped: undefined,
  }]);
});

test.each(['hover', 'focus', 'control', 'meta'])('save intent from %s is sent once per worker session', async (intent) => {
  const ref = createRef<DocxEditorRef>();
  const toolbar = <ToolbarCommandButton id="save" />;
  const view = render(<DocxEditor {...peerlessProps} ref={ref} toolbar={toolbar} />);
  const prepared = () => requests.filter(request => request.type === 'prepare-save');
  const trigger = () => {
    const save = view.getByRole('button', { name: 'Save' });
    if (intent === 'hover') fireEvent.pointerEnter(save);
    else if (intent === 'focus') fireEvent.focus(save);
    else fireEvent.keyDown(document, intent === 'control' ? { key: 'Control', ctrlKey: true } : { key: 'Meta', metaKey: true });
  };
  await waitFor(() => expect(ref.current!.commands.getState('save').enabled).toBe(true));
  expect(prepared()).toHaveLength(0);
  trigger();
  trigger();
  fireEvent.pointerEnter(view.getByRole('button', { name: 'Save' }));
  fireEvent.focus(view.getByRole('button', { name: 'Save' }));
  fireEvent.keyDown(document, { key: 'Control', ctrlKey: true });
  expect(prepared()).toHaveLength(1);
  view.rerender(<DocxEditor documentBuffer={Uint8Array.of(7, 8)} ref={ref} toolbar={toolbar} />);
  await waitFor(() => expect(requests.filter(request => request.type === 'commandInit')).toHaveLength(2));
  await waitFor(() => expect(ref.current!.commands.getState('save').enabled).toBe(true));
  expect(prepared()).toHaveLength(1);
  trigger();
  trigger();
  expect(prepared()).toHaveLength(2);
});

test.each(['hover', 'focus'])('the File menu Save control prepares saving on %s', async (intent) => {
  const ref = createRef<DocxEditorRef>();
  const view = render(<DocxEditor {...peerlessProps} ref={ref} />);
  await waitFor(() => expect(ref.current!.commands.getState('save').enabled).toBe(true));
  fireEvent.click(view.getByRole('menuitem', { name: 'File' }));
  const save = view.getByRole('menuitem', { name: /^Save/ });
  expect(requests.filter(request => request.type === 'prepare-save')).toHaveLength(0);
  if (intent === 'hover') fireEvent.pointerEnter(save);
  else fireEvent.focus(save);
  fireEvent.pointerEnter(save);
  fireEvent.focus(save);
  expect(requests.filter(request => request.type === 'prepare-save')).toHaveLength(1);
});

function captureRealBinding() {
  surface.mockRestore();
  realSurface = true;
  const original = sessionHook.usePeerlessEditSession;
  const hook = spyOn(sessionHook, 'usePeerlessEditSession').mockImplementation(options => {
    const result = original(options);
    if (result.binding) binding = result.binding;
    return result;
  });
  restorers.push(() => hook.mockRestore());
}

test('keeps an undelivered document dirty and autosaves once when onSave returns', async () => {
  captureRealBinding();
  const timer = spyOn(systemAutosaveTimers, 'setTimeout').mockReturnValue(undefined);
  restorers.push(() => timer.mockRestore());
  const ref = createRef<DocxEditorRef>();
  const states: string[] = [];
  const onSave = mock((_bytes: ArrayBuffer) => {});
  const editor = (online: boolean) => <DocxEditor {...peerlessProps} ref={ref} showToolbar={false}
    autosave onSave={online ? onSave : undefined} onSaveState={state => states.push(state)} />;
  const view = render(editor(true));
  await waitFor(() => expect(ref.current!.commands.getState('save').enabled).toBe(true));
  const worker = workers[0]!;
  worker.holdSave = true;
  await act(async () => {
    const submitted = binding!.commands.submit({ kind: 'insertText', payload: { text: 'edited' } });
    if (submitted.status !== 'submitted') throw new Error('edit not submitted');
    expect((await submitted.ticket.ack).status).toBe('applied');
  });
  expect(timer).toHaveBeenCalledTimes(1);
  await act(async () => { timer.mock.calls[0]![0](); });
  await waitFor(() => expect(worker.pendingReplies).toHaveLength(1));
  view.rerender(editor(false));
  worker.holdSave = false;
  await act(async () => worker.onmessage?.({ data: worker.pendingReplies.shift()! } as MessageEvent<DocxEngineWorkerResponse>));
  expect(states).toEqual(['idle', 'dirty', 'saving', 'dirty']);
  expect(onSave).not.toHaveBeenCalled();
  expect(timer).toHaveBeenCalledTimes(1);

  view.rerender(editor(true));
  expect(timer).toHaveBeenCalledTimes(2);
  await act(async () => { timer.mock.calls[1]![0](); });
  await waitFor(() => expect(states.slice(-2)).toEqual(['saving', 'saved']));
  expect(onSave).toHaveBeenCalledTimes(1);
  expect(new TextDecoder().decode(onSave.mock.calls[0]![0])).toBe('edited');
});

test('the first accepted edit prepares saving once per worker session', async () => {
  captureRealBinding();
  const ref = createRef<DocxEditorRef>();
  const onDocumentChange = mock(() => {});
  const view = render(<DocxEditor {...peerlessProps} ref={ref} onDocumentChange={onDocumentChange} showToolbar={false} />);
  await waitFor(() => expect(ref.current!.commands.getState('save').enabled).toBe(true));
  const prepared = () => requests.filter(request => request.type === 'prepare-save');
  expect(prepared()).toHaveLength(0);
  const edit = async () => {
    await act(async () => {
      const submitted = binding!.commands.submit({ kind: 'insertText', payload: { text: 'edited' } });
      if (submitted.status !== 'submitted') throw new Error('edit not submitted');
      await submitted.ticket.ack;
    });
  };
  workers[0]!.refuseNextEdit = true;
  await edit();
  expect(prepared()).toHaveLength(0);
  await edit();
  expect(onDocumentChange).toHaveBeenCalledTimes(1);
  expect(prepared()).toHaveLength(1);
  await edit();
  fireEvent.keyDown(document, { key: 'Meta', metaKey: true });
  expect(prepared()).toHaveLength(1);
  view.rerender(<DocxEditor documentBuffer={Uint8Array.of(7, 8)} ref={ref} onDocumentChange={onDocumentChange} showToolbar={false} />);
  await waitFor(() => expect(requests.filter(request => request.type === 'commandInit')).toHaveLength(2));
  await waitFor(() => expect(ref.current!.commands.getState('save').enabled).toBe(true));
  expect(prepared()).toHaveLength(1);
  await edit();
  expect(prepared()).toHaveLength(2);
});

test.each([{ readOnly: true }, { mode: 'viewing' as const }])('read-only save intent is ignored with %j', async (options) => {
  const view = render(<DocxEditor {...peerlessProps} {...options} toolbar={<ToolbarCommandButton id="save" />} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  fireEvent.pointerEnter(view.getByRole('button', { name: 'Save' }));
  fireEvent.focus(view.getByRole('button', { name: 'Save' }));
  fireEvent.keyDown(document, { key: 'Control', ctrlKey: true });
  fireEvent.keyDown(document, { key: 'Meta', metaKey: true });
  expect(binding!.commands.submit({ kind: 'insertText', payload: { text: 'blocked' } })).toEqual({ status: 'ignored', reason: 'read-only' });
  expect(requests.filter(request => request.type === 'prepare-save')).toHaveLength(0);
});

test('save intent is ignored during the first-page preview and after unmount', async () => {
  holdInitial = true;
  const view = render(<DocxEditor {...peerlessProps} previewFirstPage toolbar={<ToolbarCommandButton id="save" />} />);
  await waitFor(() => expect(requests.some(request => request.type === 'commandInit')).toBe(true));
  fireEvent.pointerEnter(view.getByRole('button', { name: 'Save' }));
  fireEvent.focus(view.getByRole('button', { name: 'Save' }));
  fireEvent.keyDown(document, { key: 'Control', ctrlKey: true });
  expect(requests.filter(request => request.type === 'prepare-save')).toHaveLength(0);
  view.unmount();
  fireEvent.keyDown(document, { key: 'Meta', metaKey: true });
  expect(requests.filter(request => request.type === 'prepare-save')).toHaveLength(0);
});

test('the worker editor shows editor notifications', async () => {
  const view = render(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  act(() => { toast('Link removed'); });
  await waitFor(() => expect(view.getByText('Link removed')).toBeTruthy());
});

test('a failed worker save command reports a recoverable error and allows retry', async () => {
  const ref = createRef<DocxEditorRef>();
  const onError = mock((_error: Error, _info?: DocxErrorInfo) => {});
  const failure = new Error('Save request failed');
  let fail = true;
  const view = render(<DocxEditor {...peerlessProps} ref={ref} onError={onError} downloadOnSave={false}
    onSaveRequest={() => { if (fail) throw failure; return true; }} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => {
    expect(await ref.current!.commands.execute('save', null))
      .toEqual({ ok: false, failure: { code: 'command-failed', message: 'The command could not be completed.' } });
  });
  expect(onError.mock.calls).toEqual([[failure, { recoverable: true }]]);
  expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true');
  fail = false;
  await act(async () => { expect(await ref.current!.commands.execute('save', null)).toMatchObject({ ok: true }); });
});

test('worker saves retain source comments unless the host controls them', async () => {
  const metadata = hostMetadata();
  const comments = [{ id: 1, author: 'Writer', content: [] }];
  Object.assign(metadata.envelope.document.package.document, { comments });
  hostJson = JSON.stringify(metadata);
  const ref = createRef<DocxEditorRef>();
  const view = render(<DocxEditor {...peerlessProps} ref={ref} downloadOnSave={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { await ref.current!.save(); });
  expect(requests.filter((request) => request.type === 'save').at(-1)).toMatchObject({ comments });
  expect(requests.filter((request) => request.type === 'save').at(-1)).not.toHaveProperty('commentsSource');
  view.rerender(<DocxEditor {...peerlessProps} ref={ref} downloadOnSave={false} comments={[]} />);
  await act(async () => { await ref.current!.save(); });
  expect(requests.filter((request) => request.type === 'save').at(-1)).toMatchObject({ comments: [], commentsSource: 'host' });
  expect(coreSession).not.toHaveBeenCalled();
});

test('worker ref buffer loads replace the worker and resolve on readiness', async () => {
  const ref = createRef<DocxEditorRef>();
  const view = render(<DocxEditor {...peerlessProps} ref={ref} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  let pending!: Promise<void>;
  act(() => { pending = ref.current!.loadDocumentBuffer(Uint8Array.of(8, 9)); });
  await waitFor(() => expect(workers).toHaveLength(2));
  await waitFor(() => expect(ref.current!.commands.getState('save').enabled).toBe(true));
  await pending;
  expect(requests.filter(({ type }) => type === 'openSource')).toHaveLength(2);
  await waitFor(() => expect(workers[0]!.terminate).toHaveBeenCalled());
  expect(coreSession).not.toHaveBeenCalled();
});

test('worker ref document loads open the parsed document in a new worker', async () => {
  const ref = createRef<DocxEditorRef>();
  const parsed = yrs.decodeDocxHostJson(hostJson, source).document;
  const view = render(<DocxEditor {...peerlessProps} ref={ref} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  act(() => { expect(ref.current!.loadDocument(parsed)).toBeUndefined(); });
  await waitFor(() => expect(workers).toHaveLength(2));
  await waitFor(() => expect(requests.filter(({ type }) => type === 'openSource')).toHaveLength(2));
  expect(requests.filter(request => request.type === 'openSource').at(-1)).toMatchObject({ source: { document: parsed } });
  await waitFor(() => expect(ref.current!.commands.getState('save').enabled).toBe(true));
  await waitFor(() => expect(workers[0]!.terminate).toHaveBeenCalled());
  expect(coreSession).not.toHaveBeenCalled();
});

test('worker file picker delegates to the host and save can be intercepted', async () => {
  const ref = createRef<DocxEditorRef>();
  const onOpen = mock(async (_file: File) => {});
  const view = render(<DocxEditor {...peerlessProps} ref={ref} onOpen={onOpen} onSaveRequest={() => {}} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const file = new File([source], 'picked.docx');
  fireEvent.change(view.getByTestId('docx-file-input'), { target: { files: [file] } });
  await waitFor(() => expect(onOpen).toHaveBeenCalledWith(file));
  await act(async () => { expect(await ref.current!.commands.execute('save', null)).toMatchObject({ ok: true }); });
  expect(requests.filter(({ type }) => type === 'save')).toHaveLength(0);
  expect(workers).toHaveLength(1);
});

test('a throwing file-open callback reports a recoverable error and keeps the document open', async () => {
  const failure = new Error('Open request failed');
  const onError = mock((_error: Error, _info?: DocxErrorInfo) => {});
  const view = render(<DocxEditor {...peerlessProps} onError={onError} onOpen={() => { throw failure; }} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const editor = view.getByTestId('docx-worker-paged-editor');
  await act(async () => {
    fireEvent.change(view.getByTestId('docx-file-input'), { target: { files: [new File([source], 'picked.docx')] } });
  });
  expect(onError.mock.calls).toEqual([[failure, { recoverable: true }]]);
  expect(view.getByTestId('docx-worker-paged-editor')).toBe(editor);
  expect(editor.dataset.opened).toBe('true');
});

test('a superseded file open reports a recoverable error while the replacement opens', async () => {
  const onError = mock((_error: Error, _info?: DocxErrorInfo) => {});
  const read = spyOn(utils, 'toArrayBuffer').mockResolvedValue(source.buffer);
  restorers.push(() => read.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} onError={onError} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => {
    const input = view.getByTestId('docx-file-input');
    fireEvent.change(input, { target: { files: [new File([source], 'first.docx')] } });
    fireEvent.change(input, { target: { files: [new File([source], 'second.docx')] } });
  });
  await waitFor(() => expect(workers).toHaveLength(2));
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  expect(onError.mock.calls).toEqual([[new Error('Document was replaced'), { recoverable: true }]]);
});

test('a property-dialog command failure reports a recoverable error and keeps the document open', async () => {
  const ref = createRef<DocxEditorRef>();
  const failure = new Error('Watermark properties failed');
  const onError = mock((_error: Error, _info?: DocxErrorInfo) => {});
  const view = render(<DocxEditor {...peerlessProps} ref={ref} onError={onError} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const original = yrs.ResidentEngineWorkerClient.prototype.documentReadAt;
  const read = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockImplementation(function (
    this: yrs.ResidentEngineWorkerClient, request: { kind: string; target?: { kind: string } }, token: string) {
    return request.kind === 'properties' && request.target?.kind === 'watermark'
      ? Promise.reject(failure) : original.call(this, request as never, token);
  } as never);
  restorers.push(() => read.mockRestore());
  await act(async () => { expect(await ref.current!.commands.execute('watermark', null)).toMatchObject({ ok: false }); });
  expect(onError.mock.calls).toEqual([[failure, { recoverable: true }]]);
  expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true');
});

test('a find-dialog search failure reports a recoverable error and keeps the document open', async () => {
  const ref = createRef<DocxEditorRef>();
  const failure = new Error('Search failed');
  const onError = mock((_error: Error, _info?: DocxErrorInfo) => {});
  const view = render(<DocxEditor {...peerlessProps} ref={ref} onError={onError} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { await ref.current!.commands.execute('find', null); });
  const read = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'documentReadAt').mockRejectedValueOnce(failure);
  restorers.push(() => read.mockRestore());
  fireEvent.change(view.getByTestId('find-replace-dialog').querySelector('#find-text')!, { target: { value: 'cat' } });
  await waitFor(() => expect(onError.mock.calls).toEqual([[failure, { recoverable: true }]]));
  expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true');
});

test('worker save downloads the worker bytes with the host document name', async () => {
  const ref = createRef<DocxEditorRef>();
  const downloads: string[] = [];
  const click = spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(function (this: HTMLAnchorElement) { downloads.push(this.download); });
  restorers.push(() => click.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} ref={ref} documentName="draft.docx" />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { expect(await ref.current!.commands.execute('save', null)).toMatchObject({ ok: true }); });
  expect(downloads).toEqual(['draft.docx']);
  expect(requests.filter(({ type }) => type === 'save')).toHaveLength(1);
});

test('file and fileName open and name the worker document like documentBuffer and documentName', async () => {
  const ref = createRef<DocxEditorRef>();
  const downloads: string[] = [];
  const click = spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(function (this: HTMLAnchorElement) { downloads.push(this.download); });
  restorers.push(() => click.mockRestore());
  const view = render(<DocxEditor ref={ref} file={source} fileName="aliased.docx" />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  expect(surface.mock.calls[0][0].sessionOptions.source).toEqual(source);
  expect(requests.filter(({ type }) => type === 'openSource')).toHaveLength(1);
  await act(async () => { expect(await ref.current!.commands.execute('save', null)).toMatchObject({ ok: true }); });
  expect(downloads).toEqual(['aliased.docx']);
  expect(coreSession).not.toHaveBeenCalled();
});

test('documentBuffer and documentName win over file and fileName with one warning', async () => {
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  restorers.push(() => { warn.mockRestore(); resetDocxFileAliasWarningsForTests(); });
  const ref = createRef<DocxEditorRef>();
  const downloads: string[] = [];
  const click = spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(function (this: HTMLAnchorElement) { downloads.push(this.download); });
  restorers.push(() => click.mockRestore());
  const view = render(<DocxEditor ref={ref} documentBuffer={source} file={Uint8Array.of(9)} documentName="old.docx" fileName="new.docx" />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  expect(surface.mock.calls[0][0].sessionOptions.source).toEqual(source);
  await act(async () => { expect(await ref.current!.commands.execute('save', null)).toMatchObject({ ok: true }); });
  expect(downloads).toEqual(['old.docx']);
  view.rerender(<DocxEditor ref={ref} documentBuffer={source} file={Uint8Array.of(9)} documentName="old.docx" fileName="new.docx" />);
  const conflicts = warn.mock.calls.map(([message]) => String(message)).filter((message) => message.includes('Pass only one'));
  expect(conflicts).toEqual([
    '[DocxEditor] Both documentBuffer and file are set; using documentBuffer. Pass only one.',
    '[DocxEditor] Both documentName and fileName are set; using documentName. Pass only one.',
  ]);
});

test('worker print builds all pages and invokes the host after complete rendering', async () => {
  const ref = createRef<DocxEditorRef>();
  const onPrint = mock(() => {});
  const popup = { document: document.implementation.createHTMLDocument(), opener: null, closed: false,
    focus() {}, print: mock(() => {}), close: mock(() => {}) };
  const open = spyOn(window, 'open').mockReturnValue(popup as unknown as Window);
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({ drawImage() {} } as unknown as CanvasRenderingContext2D);
  const png = spyOn(HTMLCanvasElement.prototype, 'toDataURL').mockReturnValue('data:image/png;base64,cGFnZQ==');
  const build = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'buildPages').mockImplementation(async (indices) => {
    surface.mock.calls.at(-1)![0].sessionOptions.prepareGeometry({ ...commandFrame(2), payload: {
      ...commandFrame(2).payload, stagedPresentation: { frameEpoch: 2, pages: indices.map((pageIndex) => ({
        page: { pageId: String(pageIndex + 1), pageIndex }, frameEpoch: 2,
        bitmap: { width: 200, height: 100, close() {} } as ImageBitmap,
      })) },
    } });
    return null as never;
  });
  restorers.push(() => open.mockRestore(), () => context.mockRestore(), () => png.mockRestore(), () => build.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} ref={ref} onPrint={onPrint} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  binding!.viewStore.getSnapshot().geometry = { identity: { session: 'print', incarnation: 1, epoch: 1 }, coversThroughSeq: 0,
    frameEpoch: 1, layoutRevision: 1, caret: null, selectionRects: [], pages: [0, 1, 2].map((pageIndex) => ({
      page: { pageId: String(pageIndex + 1), pageIndex }, bounds: { x: 0, y: pageIndex * 100, width: 200, height: 100 },
      transform: [1, 0, 0, 1, 0, 0],
    })) };
  await act(async () => { expect(await ref.current!.commands.execute('print', null)).toMatchObject({ ok: true }); });
  expect(build.mock.calls.map(([indices]) => indices)).toEqual([[0], [1], [2]]);
  expect(popup.document.querySelectorAll('img')).toHaveLength(3);
  expect(popup.print).toHaveBeenCalledTimes(1);
  expect(onPrint).toHaveBeenCalledTimes(1);
});

test('overlapping prints during a provisional prefix both capture the whole document', async () => {
  const ref = createRef<DocxEditorRef>();
  const onError = mock(() => {});
  const popups = [0, 1].map(() => ({ document: document.implementation.createHTMLDocument(), opener: null, closed: false,
    focus() {}, print: mock(() => {}), close: mock(() => {}) }));
  let opened = 0;
  const open = spyOn(window, 'open').mockImplementation(() => popups[opened++] as unknown as Window);
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({ drawImage() {} } as unknown as CanvasRenderingContext2D);
  const png = spyOn(HTMLCanvasElement.prototype, 'toDataURL').mockReturnValue('data:image/png;base64,cGFnZQ==');
  let release!: () => void;
  const completing = new Promise<void>((resolve) => { release = resolve; });
  const complete = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'completeLayout').mockImplementation(async () => {
    await completing;
    return null as never;
  });
  const geometry = (provisional: boolean): PeerlessFrameGeometry => ({
    identity: { session: 'print', incarnation: 1, epoch: 1 }, coversThroughSeq: 0,
    frameEpoch: provisional ? 1 : 2, layoutRevision: 1, layoutProvisional: provisional, caret: null, selectionRects: [],
    pages: Array.from({ length: provisional ? 3 : 5 }, (_, pageIndex) => ({
      page: { pageId: String(pageIndex + 1), pageIndex }, bounds: { x: 0, y: pageIndex * 100, width: 200, height: 100 },
      transform: [1, 0, 0, 1, 0, 0],
    })),
  });
  const build = spyOn(yrs.ResidentEngineWorkerClient.prototype, 'buildPages').mockImplementation(async (indices) => {
    binding!.viewStore.getSnapshot().geometry = geometry(false);
    surface.mock.calls.at(-1)![0].sessionOptions.prepareGeometry({ ...commandFrame(2), payload: {
      ...commandFrame(2).payload, stagedPresentation: { frameEpoch: 2, pages: indices.map((pageIndex) => ({
        page: { pageId: String(pageIndex + 1), pageIndex }, frameEpoch: 2,
        bitmap: { width: 200, height: 100, close() {} } as ImageBitmap,
      })) },
    } });
    return null as never;
  });
  restorers.push(() => open.mockRestore(), () => context.mockRestore(), () => png.mockRestore(),
    () => complete.mockRestore(), () => build.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} ref={ref} onError={onError} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  binding!.viewStore.getSnapshot().geometry = geometry(true);
  await act(async () => {
    const first = ref.current!.commands.execute('print', null);
    const second = ref.current!.commands.execute('print', null);
    await waitFor(() => expect(complete).toHaveBeenCalledTimes(2));
    release();
    const outcomes = await Promise.all([first, second]);
    expect(outcomes).toMatchObject([{ ok: true }, { ok: true }]);
  });
  expect(onError).not.toHaveBeenCalled();
  for (const popup of popups) {
    expect(popup.document.querySelectorAll('img')).toHaveLength(5);
    expect(popup.print).toHaveBeenCalledTimes(1);
  }
});

test('worker context menu reads selection and table context without a session', async () => {
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const snapshot = binding!.viewStore.getSnapshot();
  snapshot.workerSelection = { anchor: { story: 'body', paraId: 'a', offset: 0 }, focus: { story: 'body', paraId: 'a', offset: 3 } };
  snapshot.editState = { ...snapshot.editState!, tableContext: { story: 'body', tableIndex: 0, rowIndex: 0,
    columnIndex: 0, rowCount: 2, columnCount: 2, hasMultiCellSelection: false, canSplitCell: true } };
  fireEvent.contextMenu(view.getByTestId('docx-worker-paged-editor'), { clientX: 40, clientY: 60 });
  expect(view.getByRole('menu')).toBeTruthy();
  expect(view.getByRole('menuitem', { name: /^Copy/ }).getAttribute('aria-disabled')).not.toBe('true');
  expect(view.getByRole('menuitem', { name: /Insert row above/ }).getAttribute('aria-disabled')).not.toBe('true');
  expect(coreSession).not.toHaveBeenCalled();
});

test('worker outline queries headings and navigates through worker selection commands', async () => {
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} showOutline />);
  await waitFor(() => expect(view.getByText('Worker heading')).toBeTruthy());
  fireEvent.click(view.getByText('Worker heading'));
  await waitFor(() => expect(requests.some((request) => request.type === 'edit' && request.command.kind === 'select')).toBe(true));
  expect(coreSession).not.toHaveBeenCalled();
});

test('hybrid compatibility opt-in preserves Document callbacks and warns once', () => {
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  restorers.push(() => { warn.mockRestore(); resetEngineChoiceForTests(); });
  const first = render(<DocxEditor {...peerlessProps} {...{ [LEGACY_SYNC_API_PROP]: true }} onChange={() => {}} />);
  expect(coreSession).toHaveBeenCalled();
  expect(workers).toHaveLength(0);
  first.unmount();
  render(<DocxEditor {...peerlessProps} {...{ [LEGACY_SYNC_API_PROP]: true }} onChange={() => {}} />);
  expect(warn.mock.calls.filter(([message]) => String(message).includes(LEGACY_SYNC_API_PROP))).toHaveLength(1);
});

test('collaboration with legacySyncApi uses the hybrid', () => {
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  restorers.push(() => warn.mockRestore());
  render(<DocxEditor {...peerlessProps} {...{ [LEGACY_SYNC_API_PROP]: true }} collaboration={{ onReplica() {} }} />);
  expect(coreSession).toHaveBeenCalled();
  expect(workers).toHaveLength(0);
});

test('collaboration takes the default worker route without a runtime warning', async () => {
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  restorers.push(() => warn.mockRestore());
  const onError = mock(() => {});
  const view = render(<DocxEditor {...peerlessProps} collaboration={{ onReplica() {} }} onError={onError} />);
  await waitFor(() => expect(workers).toHaveLength(1));
  expect(view.queryByRole('alert')).toBeNull();
  expect(onError).not.toHaveBeenCalled();
  expect(coreSession).not.toHaveBeenCalled();
  expect(warn.mock.calls.filter(([message]) => String(message).includes('collaboration'))).toEqual([]);
});

test('collaboration remounts between default and hybrid routes on legacySyncApi', async () => {
  const view = render(<DocxEditor {...peerlessProps} collaboration={{ onReplica() {} }} />);
  await waitFor(() => expect(workers).toHaveLength(1));
  view.rerender(<DocxEditor {...peerlessProps} {...{ [LEGACY_SYNC_API_PROP]: true }} collaboration={{ onReplica() {} }} />);
  await waitFor(() => expect(workers[0]!.terminate).toHaveBeenCalled());
  expect(view.queryByTestId('docx-worker-paged-editor')).toBeNull();
  expect(coreSession).toHaveBeenCalled();
  coreSession.mockClear();
  view.rerender(<DocxEditor {...peerlessProps} collaboration={{ onReplica() {} }} />);
  await waitFor(() => expect(workers).toHaveLength(2));
  expect(coreSession).not.toHaveBeenCalled();
});

test('in-thread opt-in warns once across two mounts and accepts Document callbacks', () => {
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  restorers.push(() => warn.mockRestore());
  const first = render(<DocxEditor {...peerlessProps} experimentalWorkerOpen={false} onChange={() => {}} />);
  expect(coreSession).toHaveBeenCalled();
  expect(workers).toHaveLength(0);
  first.unmount();
  render(<DocxEditor {...peerlessProps} experimentalWorkerOpen={false} onChange={() => {}} />);
  expect(warn.mock.calls.filter(([message]) => String(message).includes('experimentalWorkerOpen={false}'))).toHaveLength(1);
});

test('in-thread opt-in remounts a mounted default editor and can return to the worker', async () => {
  const view = render(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  view.rerender(<DocxEditor {...peerlessProps} experimentalWorkerOpen={false} onChange={() => {}} />);
  await waitFor(() => expect(workers[0]!.terminate).toHaveBeenCalled());
  expect(coreSession).toHaveBeenCalled();
  expect(view.queryByTestId('docx-worker-paged-editor')).toBeNull();
  coreSession.mockClear();
  view.rerender(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(workers).toHaveLength(2));
  expect(coreSession).not.toHaveBeenCalled();
});

test('capability fallback accepts sync callbacks and emits only its capability warning', () => {
  setMissingWorkerCapabilitiesForTests(['OffscreenCanvas']);
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const onError = mock(() => {});
  restorers.push(() => warn.mockRestore());
  const invalid = { onChange() {} } as unknown as DocxEditorProps;
  const view = render(<DocxEditor {...peerlessProps} {...invalid} onError={onError} />);
  expect(view.queryByRole('alert')).toBeNull();
  expect(coreSession).toHaveBeenCalled();
  expect(onError).not.toHaveBeenCalled();
  expect(warn.mock.calls).toEqual([[expect.stringContaining('browser features are unavailable: OffscreenCanvas')]]);
});

test('hybrid opt-in takes precedence over collaboration and sync callbacks', () => {
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  restorers.push(() => warn.mockRestore());
  render(<DocxEditor {...peerlessProps} {...{ [LEGACY_SYNC_API_PROP]: true }} collaboration={{}} onChange={() => {}} />);
  expect(coreSession).toHaveBeenCalled();
  expect(workers).toHaveLength(0);
  expect(warn.mock.calls).toEqual([[expect.stringContaining(`${LEGACY_SYNC_API_PROP}={true}`)]]);
});

test('unrelated prop changes keep the route until a routing input changes', async () => {
  const view = render(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  setMissingWorkerCapabilitiesForTests(['OffscreenCanvas']);
  view.rerender(<DocxEditor {...peerlessProps} documentName="Changed" onDocumentChange={() => {}} />);
  expect(workers).toHaveLength(1);
  expect(coreSession).not.toHaveBeenCalled();
  setMissingWorkerCapabilitiesForTests([]);
  const invalid = { onChange() {} } as unknown as DocxEditorProps;
  view.rerender(<DocxEditor {...peerlessProps} {...invalid} />);
  expect(view.getByRole('alert').textContent).toContain(LEGACY_SYNC_API_PROP);
  await waitFor(() => expect(workers[0]!.terminate).toHaveBeenCalled());
  view.rerender(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(workers).toHaveLength(2));
});

test.each(['Worker', 'OffscreenCanvas'] as const)('peerless mount falls back with the existing warning when %s is missing', (capability) => {
  setMissingWorkerCapabilitiesForTests([capability]);
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  restorers.push(() => { warn.mockRestore(); resetEngineChoiceForTests(); });
  const view = render(<DocxEditor {...peerlessProps} />);
  expect(view.queryByTestId('docx-worker-paged-editor')).toBeNull();
  expect(coreSession).toHaveBeenCalled();
  expect(workers).toHaveLength(0);
  expect(warn.mock.calls.some(([message]) => String(message).includes(`browser features are unavailable: ${capability}`))).toBe(true);
});



test('peerless shell catches chrome failures and reports worker errors in the banner', async () => {
  const onError = mock(() => {});
  function BrokenChrome(): never { throw new Error('chrome failed'); }
  const log = spyOn(console, 'error').mockImplementation(() => {});
  restorers.push(() => log.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} toolbar={<BrokenChrome />} onError={onError} />);
  await waitFor(() => expect(onError).toHaveBeenCalled());
  expect(view.getByRole('heading', { name: 'Something went wrong' })).toBeTruthy();
  view.unmount();
  const next = render(<DocxEditor {...peerlessProps} onError={onError} />);
  await waitFor(() => expect(next.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  act(() => { surface.mock.calls.at(-1)![0].sessionOptions.onError?.(new Error('worker failed to open')); });
  await waitFor(() => expect(next.getByText('worker failed to open')).toBeTruthy());
});

test('a recoverable presentation failure reaches the host without closing the document', async () => {
  const onError = mock((_error: Error, _info?: DocxErrorInfo) => {});
  const view = render(<DocxEditor {...peerlessProps} onError={onError} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const stall = new Error('Full frame responses did not satisfy requested coverage and revision');
  act(() => { surface.mock.calls.at(-1)![0].sessionOptions.onRecoverableError!(stall); });
  expect(onError.mock.calls).toEqual([[stall, { recoverable: true }]]);
  await act(async () => { await new Promise<void>((resolve) => setImmediate(resolve)); });
  expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true');
  expect(view.queryByText(stall.message)).toBeNull();
});

test('a collaboration worker crash after open shows the recovery explanation', async () => {
  surface.mockRestore();
  realSurface = true;
  const view = render(<DocxEditor {...peerlessProps} collaboration={{ onReplica() {} }} />);
  await waitFor(() => expect(view.container.querySelector('.paged-editor__input')).toBeTruthy());
  act(() => workers[0]!.onerror?.({ message: 'Worker stopped' } as ErrorEvent));
  const failure = await view.findByRole('alert');
  expect(failure.textContent).toContain('The editor stopped and could not restore your recent changes. The file itself is not damaged.');
  expect(failure.textContent).not.toMatch(/The file may be damaged|Couldn't open this document/);
  expect(workers).toHaveLength(1);
});

for (const [name, update, message] of [
  ['read-only', { readOnly: true }, 'DOCX read-only transition was rejected'],
  ['render', { showHiddenText: true }, 'DOCX render environment was rejected: stale-version'],
  ['font', { measurementFontProvider: { resolve: () => undefined } }, 'DOCX font environment was rejected: stale-version'],
] as const) {
  test(`a rejected ${name} environment reaches the host as recoverable`, async () => {
    const onError = mock(() => {});
    const view = render(<DocxEditor {...peerlessProps} onError={onError} />);
    await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
    workers[0].refuseNextEdit = true;
    view.rerender(<DocxEditor {...peerlessProps} {...update} onError={onError} />);
    await waitFor(() => expect(onError).toHaveBeenCalledWith(expect.objectContaining({ message }), { recoverable: true }));
    expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true');
    expect(view.queryByText(message)).toBeNull();
  });
}

test('a failed open reaches the host without recoverable metadata', async () => {
  failWholeOpen = true;
  surface.mockRestore();
  realSurface = true;
  const onError = mock((_error: Error, _info?: DocxErrorInfo) => {});
  const view = render(<DocxEditor {...peerlessProps} onError={onError} />);
  const failure = await view.findByRole('alert');
  expect(failure.textContent).toContain("Couldn't open this document");
  expect(failure.textContent).toContain('The file may be damaged');
  expect(failure.textContent).not.toContain('could not restore your recent changes');
  expect(onError.mock.calls).toEqual([[expect.objectContaining({ message: expect.stringContaining('Whole source failed to open') })]]);
});

test('an engine that could not be loaded is not blamed on the file', async () => {
  failWarm = { error: 'Load failed' };
  surface.mockRestore();
  realSurface = true;
  const onError = mock((_error: Error, _info?: DocxErrorInfo) => {});
  const view = render(<DocxEditor {...peerlessProps} onError={onError} />);
  const failure = await view.findByRole('alert');
  expect(failure.textContent).toContain("The editor couldn't load");
  expect(failure.textContent).toContain('Check your connection, then reload the page.');
  expect(failure.textContent).not.toMatch(/The file may be damaged|Couldn't open this document/);
  expect(view.getByRole('button', { name: 'Reload page' })).toBeTruthy();
  expect(onError).toHaveBeenCalledTimes(1);
  expect(onError.mock.calls[0]![0]).toMatchObject({ message: 'Load failed', reason: 'engine-load-failed' });
  expect(onError.mock.calls[0]![0]).not.toHaveProperty('code');
});

// The worker does not answer 'warm' with outOfMemory yet; this covers the editor's side only.
test('an engine that ran out of memory while loading is not blamed on the connection', async () => {
  failWarm = { error: 'Worker heap limit exceeded', terminal: true, outOfMemory: true };
  surface.mockRestore();
  realSurface = true;
  const view = render(<DocxEditor {...peerlessProps} />);
  expect((await view.findByRole('alert')).textContent).not.toContain('Check your connection');
});

test('a failed Blob read ends opening and reaches the shell error banner', async () => {
  const conversion = spyOn(utils, 'toArrayBuffer').mockRejectedValue(new Error('source read failed'));
  restorers.push(() => conversion.mockRestore());
  const onError = mock(() => {});
  const view = render(<DocxEditor {...peerlessProps} documentBuffer={new Blob(['source'])} onError={onError} />);
  await waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
  await waitFor(() => expect(view.getByText('source read failed')).toBeTruthy());
  expect(view.queryByTestId('canvas-renderer-loading')).toBeNull();
  expect(workers).toHaveLength(0);
});

test('d8a_peerless_imports_use_exported_docx_entry_points', async () => {
  const files = [
    './PeerlessDocxEditor.tsx', './PeerlessDocxEditor.test.tsx', '../../DocxEditor.tsx',
    '../hooks/useRustMeasurement.ts', '../../../index.ts',
    '../../../../../docx/src/yrs/index.ts', '../../../../../docx/src/yrs/yrsSessionFacade.ts',
    '../../../../../docx/src/editor/computeLayout.ts', '../../../../../../apps/desktop/src/Editor.tsx',
  ];
  for (const file of files) {
    const code = await Bun.file(new URL(file, import.meta.url)).text();
    for (const match of code.matchAll(/from ['"](@betteroffice\/docx(?:\/[^'"]*)?)['"]/g)) {
      const suffix = match[1]!.slice('@betteroffice/docx'.length);
      expect(Object.hasOwn(docxPackage.exports, suffix ? `.${suffix}` : '.')).toBe(true);
    }
  }
  expect(typeof peerless.createDocxCommandConnection).toBe('function');
  expect(typeof peerless.createDocxWorkerEditSession).toBe('function');
});

test('d8a_command_init_uses_opened_sections_and_fonts', async () => {
  const metadata = hostMetadata();
  const first = { pageWidth: 9000, pageHeight: 14000, marginLeft: 720 };
  const second = { pageWidth: 16000, pageHeight: 10000, orientation: 'landscape', marginTop: 360 };
  metadata.envelope.document.package.document.sections = [
    { id: 'first', contentStart: 0, contentEnd: 0, properties: first },
    { id: 'second', contentStart: 0, contentEnd: 0, properties: second },
  ];
  metadata.referencedFonts = ['Embedded Serif', 'Authored Sans'];
  hostJson = JSON.stringify(metadata);
  fontRequirements = [
    { key: 'Embedded Serif|0|0', family: 'Embedded Serif', bold: false, italic: false },
    { key: 'Authored Sans|1|0', family: 'Authored Sans', bold: true, italic: false },
  ];
  const embedded = Uint8Array.of(11, 12).buffer;
  const bundled = Uint8Array.of(21, 22).buffer;
  const faces = spyOn(utils, 'extractEmbeddedFontFaces').mockResolvedValue([
    { family: 'Embedded Serif', weight: 'normal', style: 'normal', data: embedded, subsetted: false },
  ]);
  const resolve = mock((family: string, bold: boolean, italic: boolean) =>
    family === 'Authored Sans' && bold && !italic ? async () => bundled : undefined);
  const main = spyOn(yrs, 'createYrsSession').mockImplementation(() => {
    throw new Error('main document created');
  });
  restorers.push(() => faces.mockRestore(), () => main.mockRestore());
  render(<DocxEditor {...peerlessProps} measurementFontProvider={{ resolve }} />);
  await waitFor(() => expect(binding).toBeDefined());
  const init = requests.find((request) => request.type === 'commandInit');
  if (!init || init.type !== 'commandInit') throw new Error('command initialization missing');
  const layout = JSON.parse(init.request.layoutInput);
  expect(layout.regions.sections).toEqual([
    { sectionId: 'first', properties: first },
    { sectionId: 'second', properties: second },
    { sectionId: 'second', properties: second },
  ]);
  expect(init.request.fonts.filter((font) => font instanceof Uint8Array)).toEqual(
    expect.arrayContaining([new Uint8Array(embedded), new Uint8Array(bundled)]));
  expect(Object.keys(layout.measurement.fontChains).sort()).toEqual(fontRequirements.map(({ key }) => key).sort());
  expect(Object.values(layout.measurement.fontChains).sort()).toEqual([[0], [1]]);
  expect(resolve).toHaveBeenCalledWith('Authored Sans', true, false);
  const requirements = requests.find((request) => request.type === 'fontRequirements');
  if (!requirements || requirements.type !== 'fontRequirements') throw new Error('font requirements missing');
  expect(JSON.parse(requirements.layoutInput).regions).toEqual(layout.regions);
  expect(main).not.toHaveBeenCalled();
});

test('d8a_readonly_retries_after_refused_predecessor', async () => {
  const view = render(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(binding).toBeDefined());
  const current = binding!;
  const worker = workers[0];
  worker.holdEdits = true;
  worker.refuseNextEdit = true;
  const edit = current.commands.submit({ kind: 'insertText', payload: { text: 'refused' } });
  if (edit.status !== 'submitted') throw new Error('edit not submitted');
  await waitFor(() => expect(worker.pendingReplies).toHaveLength(1));
  view.rerender(<DocxEditor {...peerlessProps} readOnly />);
  await waitFor(() => expect(worker.pendingReplies).toHaveLength(2));
  expect(current.session.state.editState?.readOnly).toBe(false);
  worker.holdEdits = false;
  for (const response of worker.pendingReplies.splice(0)) {
    worker.onmessage?.({ data: response } as MessageEvent<DocxEngineWorkerResponse>);
  }
  expect((await edit.ticket.ack).status).toBe('refused');
  await waitFor(() => expect(current.session.state.editState?.readOnly).toBe(true));
  const commands = requests.filter((request): request is Extract<DocxEngineWorkerRequest, { type: 'edit' }> => request.type === 'edit');
  expect(commands.map(({ command }) => command.kind)).toEqual(['insertText', 'setReadOnly']);
  expect(commands[1].command.afterSeq).toBeUndefined();
  expect(worker.text).toBe('');
  expect(workers).toHaveLength(1);
  view.rerender(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(current.session.state.editState?.readOnly).toBe(false));
  view.rerender(<DocxEditor {...peerlessProps} readOnly />);
  await waitFor(() => expect(current.session.state.editState?.readOnly).toBe(true));
});

test('d8a_readonly_unlock_precedes_typing_with_lock_ack_withheld', async () => {
  const view = render(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(binding).toBeDefined());
  const current = binding!;
  const worker = workers[0];
  worker.holdEdits = true;
  view.rerender(<DocxEditor {...peerlessProps} readOnly />);
  await waitFor(() => expect(worker.pendingReplies).toHaveLength(1));
  view.rerender(<DocxEditor {...peerlessProps} />);
  const edit = current.commands.submit({ kind: 'insertText', payload: { text: 'after unlock' } });
  if (edit.status !== 'submitted') throw new Error('edit not submitted');
  await waitFor(() => expect(worker.pendingReplies).toHaveLength(3));
  const commands = requests.filter((request): request is Extract<DocxEngineWorkerRequest, { type: 'edit' }> => request.type === 'edit');
  expect(commands.map(({ command }) => command.kind)).toEqual(['setReadOnly', 'setReadOnly', 'insertText']);
  expect(commands.slice(0, 2).map(({ command }) => command.payload)).toEqual([
    { readOnly: true }, { readOnly: false },
  ]);
  expect(worker.text).toBe('after unlock');
  worker.holdEdits = false;
  for (const response of worker.pendingReplies.splice(0)) {
    worker.onmessage?.({ data: response } as MessageEvent<DocxEngineWorkerResponse>);
  }
  expect((await edit.ticket.ack).status).toBe('applied');
  await waitFor(() => expect(current.session.state.editState?.readOnly).toBe(false));
  expect(requests.filter(({ type }) => type === 'edit')).toHaveLength(3);
});

test('d8a_readonly_unlock_precedes_parent_layout_input', async () => {
  const submitted: { edit?: ReturnType<PeerlessEditSessionBinding['commands']['submit']> } = {};
  let passiveReadOnly = true;
  function Parent({ readOnly, input = false }: { readOnly: boolean; input?: boolean }) {
    useLayoutEffect(() => {
      if (!input) return;
      expect(passiveReadOnly).toBe(true);
      submitted.edit = binding!.commands.submit({ kind: 'insertText', payload: { text: 'after unlock' } });
    }, [readOnly, input]);
    useEffect(() => { passiveReadOnly = readOnly; }, [readOnly]);
    return <DocxEditor {...peerlessProps} readOnly={readOnly} />;
  }
  const view = render(<Parent readOnly />);
  await waitFor(() => expect(binding).toBeDefined());
  expect(binding!.session.state.editState?.readOnly).toBe(true);
  view.rerender(<Parent readOnly={false} input />);
  const edit = submitted.edit;
  if (!edit || edit.status !== 'submitted') throw new Error('edit not submitted');
  expect((await edit.ticket.ack).status).toBe('applied');
  expect(workers[0].text).toBe('after unlock');
  const commands = requests.filter((request): request is Extract<DocxEngineWorkerRequest, { type: 'edit' }> => request.type === 'edit');
  expect(commands.map(({ command }) => command.kind)).toEqual(['setReadOnly', 'insertText']);
  expect(commands[0].command.payload).toEqual({ readOnly: false });
});

test('d8a_readonly_lock_precedes_parent_layout_input', async () => {
  const submitted: { edit?: ReturnType<PeerlessEditSessionBinding['commands']['submit']> } = {};
  let passiveReadOnly = false;
  function Parent({ readOnly, input = false }: { readOnly: boolean; input?: boolean }) {
    useLayoutEffect(() => {
      if (!input) return;
      expect(passiveReadOnly).toBe(false);
      submitted.edit = binding!.commands.submit({ kind: 'insertText', payload: { text: 'after lock' } });
    }, [readOnly, input]);
    useEffect(() => { passiveReadOnly = readOnly; }, [readOnly]);
    return <DocxEditor {...peerlessProps} readOnly={readOnly} />;
  }
  const view = render(<Parent readOnly={false} />);
  await waitFor(() => expect(binding).toBeDefined());
  expect(binding!.session.state.editState?.readOnly).toBe(false);
  view.rerender(<Parent readOnly input />);
  const edit = submitted.edit;
  expect(edit).toEqual({ status: 'ignored', reason: 'read-only' });
  expect(workers[0].text).toBe('');
  await waitFor(() => expect(requests.filter(({ type }) => type === 'edit')).toHaveLength(1));
  const commands = requests.filter((request): request is Extract<DocxEngineWorkerRequest, { type: 'edit' }> => request.type === 'edit');
  expect(commands.map(({ command }) => command.kind)).toEqual(['setReadOnly']);
  expect(commands[0].command.payload).toEqual({ readOnly: true });
});

test('d8a_edits_survive_readonly_and_budget_changes', async () => {
  const view = render(<DocxEditor {...peerlessProps} memoryBudget={{ workerLimitBytes: 1024 }} />);
  await waitFor(() => expect(binding).toBeDefined());
  const current = binding!;
  workers[0].holdEdits = true;
  const edit = current.commands.submit({ kind: 'insertText', payload: { text: 'live edit' } });
  expect(edit.status).toBe('submitted');
  if (edit.status !== 'submitted') throw new Error('edit not submitted');
  await waitFor(() => expect(workers[0].text).toBe('live edit'));
  const options = surface.mock.calls[0][0].sessionOptions;
  view.rerender(<DocxEditor {...peerlessProps} readOnly memoryBudget={{ workerLimitBytes: 2048 }} />);
  expect(surface.mock.calls.at(-1)![0].sessionOptions).toBe(options);
  expect(workers).toHaveLength(1);
  expect(requests.filter(({ type }) => type === 'openSource')).toHaveLength(1);
  expect(requests.filter(({ type }) => type === 'commandInit')).toHaveLength(1);
  expect(workers[0].terminate).not.toHaveBeenCalled();
  workers[0].holdEdits = false;
  for (const response of workers[0].pendingReplies.splice(0)) {
    workers[0].onmessage?.({ data: response } as MessageEvent<DocxEngineWorkerResponse>);
  }
  await edit.ticket.ack;
  await waitFor(() => expect(current.session.state.editState?.readOnly).toBe(true));
  expect(binding).toBe(current);
  expect(workers[0].text).toBe('live edit');
  const commands = requests.filter((request): request is Extract<DocxEngineWorkerRequest, { type: 'edit' }> => request.type === 'edit');
  expect(commands.map(({ command }) => command.kind)).toEqual(['insertText', 'setReadOnly']);
  expect(commands[1].command.afterSeq).toBeUndefined();
  view.rerender(<DocxEditor {...peerlessProps} memoryBudget={{ workerLimitBytes: 4096 }} />);
  await waitFor(() => expect(current.session.state.editState?.readOnly).toBe(false));
  expect(workers[0].text).toBe('live edit');
  expect(workers).toHaveLength(1);
  view.unmount();
  await waitFor(() => expect(workers[0].terminate).toHaveBeenCalledTimes(1));
});

test('d8a_canvas_lookup_uses_page_identity_without_scanning', async () => {
  const view = render(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(binding).toBeDefined());
  const host = view.container.firstElementChild!;
  const scan = spyOn(host, 'querySelectorAll').mockImplementation(() => {
    throw new Error('canvas scan');
  });
  restorers.push(() => scan.mockRestore());
  const options = surface.mock.calls[0][0].sessionOptions;
  expect(options.canvasForPage({ pageId: '17', pageIndex: 0 })).toBe(view.getByTestId('page-canvas') as HTMLCanvasElement);
  expect(options.canvasForPage({ pageId: '18', pageIndex: 0 })).toBeNull();
  expect(options.canvasForPage({ pageId: '17"]', pageIndex: 0 })).toBeNull();
  expect(scan).not.toHaveBeenCalled();
});

test('d8a_rejected_presentation_can_retry_prepared_frame', async () => {
  render(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(binding).toBeDefined());
  const options = surface.mock.calls[0][0].sessionOptions;
  expect(options.prepareGeometry(commandFrame(1))?.frameEpoch).toBe(1);
  const frame = commandFrame(3, 2);
  frame.payload.pageFrames = [commandFrame(2).payload.frame];
  const state: { ready: boolean; installed?: PeerlessFrameGeometry } = { ready: false };
  const present = (value: DocxCommandFrame) => {
    const geometry = options.prepareGeometry(value);
    if (!geometry || !state.ready) return false;
    state.installed = geometry;
    return true;
  };
  expect(present(frame)).toBe(false);
  expect(state.installed).toBeUndefined();
  state.ready = true;
  expect(present(frame)).toBe(true);
  expect(state.installed?.frameEpoch).toBe(3);
  expect(state.installed?.coversThroughSeq).toBe(2);
  expect(options.prepareGeometry(frame)).toBe(state.installed);
  expect(options.prepareGeometry(commandFrame(4, 3))?.frameEpoch).toBe(4);
});

test('prepared geometry keeps worker selection rectangles for the page overlay', async () => {
  render(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(binding).toBeDefined());
  const frame = commandFrame(1);
  Object.assign(frame.payload, { selectionRects: [{ pageIndex: 0, x: 12, y: 20, width: 30, height: 16 }] });
  const options = surface.mock.calls[0][0].sessionOptions;
  expect(options.prepareGeometry(frame)?.selectionRects).toEqual([{ x: 12, y: 20, width: 30, height: 16 }]);
});

test('a typing presentation decodes each buffer once across validation, geometry and echo', async () => {
  render(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(binding).toBeDefined());
  const options = surface.mock.calls[0][0].sessionOptions;
  const painter = createEchoPainter({ canvasForPage: options.canvasForPage });
  const presentation = createFramePresentation({ viewStore: binding!.viewStore, echoPainter: painter,
    canvasForPage: options.canvasForPage, prepareGeometry: options.prepareGeometry,
    requestFullFrame() { throw new Error('Unexpected full frame request'); } });
  const decode = spyOn(frameRender, 'decodeFrameDelta');
  try {
    const initial = commandFrame(1);
    initial.payload.stagedPresentation = { frameEpoch: 1, pages: [] };
    expect(presentation.present(initial, [], [])).toBe(true);
    decode.mockClear();
    const typed = commandFrame(4, 1);
    const buffers = [commandFrame(2, 1).payload.frame, commandFrame(3, 2).payload.frame, typed.payload.frame];
    const data = new DataView(typed.payload.frame);
    data.setBigUint64(40, 3n, true);
    typed.payload.pageFrames = buffers.slice(0, 2);
    typed.payload.stagedPresentation = { frameEpoch: 4, pages: [] };
    expect(presentation.present(typed, [], [])).toBe(true);
    expect(buffers.map((bytes) => decode.mock.calls.filter(([input]) => input === bytes).length)).toEqual([1, 1, 1]);
    decode.mockClear();
    data.setBigUint64(32, 5n, true);
    data.setBigUint64(40, 4n, true);
    const next = commandFrame(5, 4);
    next.payload.frame = typed.payload.frame;
    next.payload.stagedPresentation = { frameEpoch: 5, pages: [] };
    expect(presentation.present(next, [], [])).toBe(true);
    expect(decode).toHaveBeenCalledTimes(1);
    expect(decode.mock.calls[0]![0]).toBe(next.payload.frame);
  } finally {
    decode.mockRestore();
    presentation.dispose();
    painter.dispose();
  }
});

test('hybrid opt-in remounts the editor when toggled', async () => {
  const renderer = spyOn(display, 'useCanvasRenderer');
  restorers.push(() => renderer.mockRestore());
  const view = render(<DocxEditor {...{ [LEGACY_SYNC_API_PROP]: true }} showToolbar={false} />);
  expect(core.useYrsCoreSession).toHaveBeenCalled();
  expect(renderer).toHaveBeenCalled();
  expect(paged.PeerlessPagedEditor).not.toHaveBeenCalled();
  expect(workers).toHaveLength(0);
  coreSession.mockClear();
  renderer.mockClear();
  view.rerender(<DocxEditor {...peerlessProps} showToolbar={false} />);
  await waitFor(() => expect(paged.PeerlessPagedEditor).toHaveBeenCalled());
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  expect(core.useYrsCoreSession).not.toHaveBeenCalled();
  expect(renderer).not.toHaveBeenCalled();
  view.rerender(<DocxEditor {...{ [LEGACY_SYNC_API_PROP]: true }} showToolbar={false} />);
  expect(core.useYrsCoreSession).toHaveBeenCalled();
  expect(renderer).toHaveBeenCalled();
  expect(view.queryByTestId('docx-worker-paged-editor')).toBeNull();
  expect(workers).toHaveLength(1);
});

async function workerPasteMenu(fragment: yrs.DocxClipboardFragment = { paragraphs: [{ text: 'Rich sample' }] }, shared = false) {
  const read = mock(async () => [{
    types: ['text/html'],
    getType: async () => new Blob([clipboardHtml.clipboardFragmentHtml(fragment)]),
  }]);
  const readText = mock(async () => 'Plain sample');
  const original = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
  Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { read, readText } });
  restorers.push(() => {
    if (original) Object.defineProperty(navigator, 'clipboard', original);
    else Reflect.deleteProperty(navigator, 'clipboard');
  });
  const allowed = spyOn(clipboard, 'isPasteFragmentAllowed').mockReturnValue(true);
  restorers.push(() => allowed.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} collaboration={shared ? {} : undefined} toolbar={<ToolbarCommand id="paste" />} />);
  await waitFor(() => expect(view.getByRole('button', { name: 'Paste' }).getAttribute('aria-disabled')).toBeNull());
  const arrow = view.queryByRole('button', { name: 'Paste options' });
  expect(arrow).not.toBeNull();
  fireEvent.click(arrow!);
  const [paste, merge, plain] = within(view.getByRole('menu', { name: 'Paste options' })).getAllByRole('menuitem');
  return { view, paste, merge, plain, read, readText };
}

test('worker Paste reads a rich fragment once', async () => {
  const { paste, read, readText } = await workerPasteMenu();
  const before = toast.getHistory().length;
  fireEvent.click(paste!);
  await waitFor(() => expect(workers[0]!.text).toBe('Rich sample'));
  expect(read).toHaveBeenCalledTimes(1);
  expect(read.mock.calls.length + readText.mock.calls.length).toBe(1);
  expect(toast.getHistory()).toHaveLength(before);
});

test.each(['Paste', 'Merge Formatting'])('worker %s reports a version change during the read once', async label => {
  const { paste, merge, read, readText } = await workerPasteMenu();
  const pending = Promise.withResolvers<string>();
  read.mockResolvedValueOnce([]);
  readText.mockReturnValueOnce(pending.promise);
  const before = toast.getHistory().length;
  fireEvent.click(label === 'Paste' ? paste! : merge!);
  await waitFor(() => expect(readText).toHaveBeenCalledTimes(1));
  const start = requests.length;
  binding!.viewStore.getSnapshot().version += 1;
  await act(async () => pending.resolve('Stale paste'));
  await waitFor(() => expect(toast.getHistory().length).toBe(before + 1));
  expect(requests.slice(start).filter(request => request.type === 'edit')).toHaveLength(0);
  expect(toast.getHistory().slice(before)).toEqual([expect.objectContaining({ title: pasteFailed })]);
});

test('the shared worker Paste command currently reads twice when the clipboard has no HTML', async () => {
  const { paste, read, readText } = await workerPasteMenu();
  read.mockResolvedValueOnce([{
    types: ['text/plain'],
    getType: async () => new Blob(['Plain sample']),
  }]);
  fireEvent.click(paste!);
  await waitFor(() => expect(requests).toContainEqual(expect.objectContaining({
    type: 'edit',
    command: expect.objectContaining({ kind: 'replaceSelection', payload: expect.objectContaining({ text: 'Plain sample' }) }),
  })));
  expect(read).toHaveBeenCalledTimes(1);
  expect(readText).toHaveBeenCalledTimes(1);
  expect(read.mock.calls.length + readText.mock.calls.length).toBe(2);
});

test('worker Merge Formatting reads once and pastes with the formatting at the caret', async () => {
  const source: yrs.DocxClipboardFragment = { paragraphs: [{ text: 'Rich sample', runs: [
    { text: 'Rich', format: { other: { bold: true, fontSize: { size: 40 }, textColor: { rgb: 'FF0000' } } } },
    { text: ' sample', format: { other: { fontSize: { size: 40 } } } },
  ] }] };
  const { merge, read, readText } = await workerPasteMenu(source);
  const recorded = mock((..._paste: unknown[]) => {});
  (surface.mock.calls.at(-1)![0] as { pasteRecorder: { current: unknown } }).pasteRecorder.current = recorded;
  expect(merge!.textContent).toBe('Merge Formatting');
  fireEvent.click(merge!);
  await waitFor(() => expect(workers[0]!.text).toBe('Rich sample'));
  const pasted = requests.flatMap(request => request.type === 'edit' && request.command.kind === 'pasteFragment' ? [request.command.payload] : []);
  expect(pasted).toEqual([expect.objectContaining({ merge: true, fragment: { paragraphs: [{ text: 'Rich sample', runs: [
    { text: 'Rich', format: { other: { bold: true } } }, { text: ' sample', format: { other: {} } },
  ] }] } })]);
  expect(recorded.mock.calls).toEqual([[source, expect.objectContaining({ status: 'submitted' }), 'merge']]);
  expect(read.mock.calls.length + readText.mock.calls.length).toBe(1);
});

for (const { shared, fits } of pictureCases) {
  test(`worker Merge Formatting checks picture size (shared=${shared}, fits=${fits})`, async () => {
    const fragment: yrs.DocxClipboardFragment = { paragraphs: [{ text: 'X', inlines: [{ text: 'X' }, { image: { src: pictureSource(fits) } }] }] };
    const content = spyOn(clipboardHtml, 'readClipboardFragment').mockResolvedValue(fragment);
    restorers.push(() => content.mockRestore());
    const { merge, readText } = await workerPasteMenu(undefined, shared);
    const before = toast.getHistory().length;
    const start = requests.length;
    await act(async () => {
      fireEvent.click(merge!);
      await binding!.session.flush();
    });
    const refused = shared && !fits;
    const edits = () => requests.slice(start).flatMap(request => request.type === 'edit' ? [request.command] : []);
    if (refused) await waitFor(() => expect(toast.getHistory().length).toBe(before + 1));
    else await waitFor(() => expect(edits()).toHaveLength(1));
    expect(edits().map(({ kind, payload }) => [kind, (payload as { merge?: boolean }).merge])).toEqual(refused ? [] : [['pasteFragment', true]]);
    expect(toast.getHistory().slice(before)).toEqual(refused
      ? [expect.objectContaining({ title: 'The paste could not be completed. Nothing was changed.' })] : []);
    expect(readText).not.toHaveBeenCalled();
  });
}

test('worker Paste text only reads plain text once', async () => {
  const { plain, read, readText } = await workerPasteMenu();
  fireEvent.click(plain!);
  await waitFor(() => expect(requests).toContainEqual(expect.objectContaining({
    type: 'edit',
    command: expect.objectContaining({ kind: 'replaceSelection', payload: expect.objectContaining({ text: 'Plain sample' }) }),
  })));
  expect(readText).toHaveBeenCalledTimes(1);
  expect(read.mock.calls.length + readText.mock.calls.length).toBe(1);
});

test('worker Paste shows the existing message for a refused fragment submission', async () => {
  const { view, paste } = await workerPasteMenu();
  const before = toast.getHistory().length;
  workers[0]!.refuseNextEdit = true;
  fireEvent.click(paste!);
  await waitFor(() => expect(view.getByText('The paste could not be completed. Nothing was changed.')).toBeTruthy());
  expect(workers[0]!.text).toBe('');
  expect(toast.getHistory().slice(before)).toEqual([expect.objectContaining({ title: pasteFailed })]);
});

const picture: yrs.DocxClipboardFragment = { paragraphs: [{ text: '', inlines: [{ image: { src: 'data:image/png;base64,AA==', width: 24, height: 12 } }] }] };
const pasteFailed = 'The paste could not be completed. Nothing was changed.';
const suggestingUnsupported = "This change can't be recorded as a suggestion.";

for (const { name, fragment = picture, html = '', text = '', notice, select = true, worker = false, readOnly = false, viewing = false } of [
  { name: 'usable picture in suggesting mode', notice: suggestingUnsupported },
  { name: 'internally copied picture in suggesting mode', html: clipboardHtml.clipboardFragmentHtml(picture), notice: suggestingUnsupported },
  { name: 'broken picture in suggesting mode', fragment: null, notice: pasteFailed },
  { name: 'missing selection in suggesting mode', select: false, notice: pasteFailed },
  { name: 'text fallback in suggesting mode', text: 'fallback' },
  { name: 'worker refusal', worker: true, notice: pasteFailed },
  { name: 'read-only document', readOnly: true },
  { name: 'viewing mode', viewing: true },
]) {
  test(`keyboard picture paste with ${name}`, async () => {
    captureRealBinding();
    const view = render(<DocxEditor {...peerlessProps} showToolbar={false} readOnly={readOnly}
      mode={viewing ? 'viewing' : worker ? 'editing' : 'suggesting'} author="Writer" />);
    const input = await view.findByLabelText('Document input');
    if (select) selectWorkerText();
    const content = spyOn(clipboardHtml, 'clipboardContent');
    if (!html) content.mockReturnValueOnce(Promise.resolve(fragment));
    restorers.push(() => content.mockRestore());
    workers[0]!.refuseNextEdit = worker;
    const before = toast.getHistory().length;
    const start = requests.length;
    await act(async () => {
      fireEvent.paste(input, { clipboardData: { files: [], getData: (type: string) => type === 'text/html' ? html : text } });
      await binding!.admission.getSnapshot().tail?.ack;
    });
    expect(content).toHaveBeenCalledTimes(1);
    expect(toast.getHistory().slice(before)).toEqual(notice ? [expect.objectContaining({ title: notice })] : []);
    const edits = requests.slice(start).filter(request => request.type === 'edit');
    if (text) expect(edits).toMatchObject([{ command: { kind: 'replaceSelection', payload: { text } } }]);
    else if (worker) expect(edits).toMatchObject([{ command: { kind: 'pasteFragment' } }]);
    else expect(edits).toEqual([]);
  });
}

for (const via of ['menu', 'shortcut'] as const) {
  for (const text of ['', 'fallback']) {
    test(`suggesting picture paste via ${via} ${text ? 'uses text silently' : 'reports one reason'}`, async () => {
      const onError = mock(() => {});
      const read = spyOn(clipboardHtml, 'readClipboardFragment').mockResolvedValue(picture);
      const readText = spyOn(navigator.clipboard, 'readText').mockResolvedValue(text);
      restorers.push(() => read.mockRestore(), () => readText.mockRestore());
      const view = render(<DocxEditor {...peerlessProps} showToolbar={false} mode="suggesting" author="Writer"
        shortcuts={{ paste: 'Mod+Alt+V' }} onError={onError} />);
      await waitFor(() => expect(binding).toBeDefined());
      selectWorkerText();
      const editor = view.getByTestId('docx-worker-paged-editor');
      const before = toast.getHistory().length;
      if (via === 'menu') {
        fireEvent.contextMenu(editor);
        fireEvent.click(view.getByRole('menuitem', { name: /^Paste$/ }));
      } else {
        fireEvent.keyDown(editor, { key: 'v', code: 'KeyV', ctrlKey: !isMacPlatform(), metaKey: isMacPlatform(), altKey: true });
      }
      await waitFor(() => expect(readText).toHaveBeenCalledTimes(1));
      expect(read).toHaveBeenCalledTimes(1);
      const edits = requests.filter(request => request.type === 'edit');
      if (text) expect(edits).toMatchObject([{ command: { kind: 'replaceSelection', payload: { text } } }]);
      else expect(edits).toEqual([]);
      expect(toast.getHistory().slice(before)).toEqual(text ? [] : [expect.objectContaining({ title: suggestingUnsupported })]);
      expect(onError).toHaveBeenCalledTimes(!text && via === 'menu' ? 1 : 0);
      if (!text && via === 'menu') expect(onError).toHaveBeenCalledWith(expect.objectContaining({ message: 'Clipboard is empty' }), { recoverable: true });
    });
  }
}

test('context paste keeps the text when the clipboard also offers a PNG', async () => {
  const text = 'Q1\t10';
  const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aD1sAAAAASUVORK5CYII=';
  const getType = mock(async (type: string) => type === 'image/png'
    ? new Blob([Uint8Array.from(atob(png), c => c.charCodeAt(0))], { type })
    : new Blob([text], { type }));
  const read = spyOn(navigator.clipboard, 'read').mockResolvedValue([{
    types: ['text/plain', 'image/png'], presentationStyle: 'unspecified', getType,
  }]);
  const readText = spyOn(navigator.clipboard, 'readText').mockResolvedValue(text);
  const allowed = spyOn(clipboard, 'isPasteFragmentAllowed').mockReturnValue(true);
  restorers.push(() => read.mockRestore(), () => readText.mockRestore(), () => allowed.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  fireEvent.contextMenu(view.getByTestId('docx-worker-paged-editor'));
  fireEvent.click(view.getByRole('menuitem', { name: /^Paste$/ }));
  await waitFor(() => expect(requests.filter(request => request.type === 'edit')).toMatchObject([
    { command: { kind: 'replaceSelection', payload: { text } } },
  ]));
  expect(getType).not.toHaveBeenCalledWith('image/png');
});

test('context paste follows a peer edit but refuses a document replacement while the clipboard read is pending', async () => {
  const onError = mock(() => {});
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} onError={onError} />);
  await waitFor(() => expect(binding).toBeDefined());
  const snapshot = binding!.viewStore.getSnapshot();
  const worker = workers[0]!;
  const start = { story: 'body', paraId: 'a', offset: 0 };
  snapshot.workerSelection = { anchor: start, focus: start };
  const allowed = spyOn(clipboard, 'isPasteFragmentAllowed').mockReturnValue(true);
  const read = spyOn(clipboardHtml, 'readClipboardFragment');
  restorers.push(() => allowed.mockRestore(), () => read.mockRestore());
  const startPaste = () => {
    const pending = Promise.withResolvers<yrs.DocxClipboardFragment>();
    read.mockReturnValueOnce(pending.promise);
    fireEvent.contextMenu(view.getByTestId('docx-worker-paged-editor'));
    fireEvent.click(view.getByRole('menuitem', { name: /^Paste$/ }));
    return (text: string) => act(async () => pending.resolve({ paragraphs: [{ text }] }));
  };
  const finish = startPaste();
  expect(read).toHaveBeenCalledTimes(1);
  worker.text = 'peer ';
  const afterPeer = { ...start, offset: worker.text.length };
  snapshot.version += 1;
  snapshot.selectionCause = 'remote';
  snapshot.workerSelection = worker.selection = { anchor: afterPeer, focus: afterPeer };
  await finish('clipboard text');
  await waitFor(() => expect(worker.text).toBe('peer clipboard text'));
  expect(onError).not.toHaveBeenCalled();

  const finishAfterReopen = startPaste();
  expect(read).toHaveBeenCalledTimes(2);
  snapshot.identity.epoch += 1;
  await finishAfterReopen('stale text');
  expect(requests.filter(request => request.type === 'edit')).toHaveLength(1);
  expect(worker.text).toBe('peer clipboard text');
  expect(onError).toHaveBeenCalledWith(expect.objectContaining({ message: 'Document was replaced' }), { recoverable: true });
  await waitFor(() => expect(view.getByText('The paste could not be completed. Nothing was changed.')).toBeTruthy());
  expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true');
});

for (const { shared, fits } of pictureCases) {
  test(`worker keyboard, replacement, menu and command Paste check picture size (shared=${shared}, fits=${fits})`, async () => {
    const fragment: yrs.DocxClipboardFragment = { paragraphs: [{ text: 'X', inlines: [
      { text: 'X' }, { image: { src: smallPicture } }, { image: { src: pictureSource(fits) } },
    ] }] };
    const allowed = spyOn(clipboard, 'isPasteFragmentAllowed').mockReturnValue(true);
    const read = spyOn(clipboardHtml, 'readClipboardFragment').mockResolvedValue(fragment);
    const plain = spyOn(navigator.clipboard, 'readText').mockResolvedValue('fallback');
    restorers.push(() => allowed.mockRestore(), () => read.mockRestore(), () => plain.mockRestore());
    const onPaste = mock(() => {});
    const onError = mock(() => {});
    const ref = createRef<DocxEditorRef>();
    const view = render(<DocxEditor {...peerlessProps} ref={ref} showToolbar={false}
      collaboration={shared ? {} : undefined} onPaste={onPaste} onError={onError} />);
    await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
    const props = surface.mock.calls.at(-1)![0];
    const at = { story: 'body', paraId: 'a', offset: 1 };
    const refused = shared && !fits;
    const original = binding!.session.state;
    let start = toast.getHistory().length;
    const checkMessage = () => {
      expect(toast.getHistory().slice(start)).toEqual(refused
        ? [expect.objectContaining({ title: 'The paste could not be completed. Nothing was changed.' })] : []);
      start = toast.getHistory().length;
    };
    await act(async () => {
      expect(props.onPasteFragment!(fragment, 0)).toBe(true);
      await binding!.session.flush();
    });
    checkMessage();
    await act(async () => {
      expect(props.onReplacePasteFragment!(fragment, { anchor: at, focus: at }) === false).toBe(refused);
      await binding!.session.flush();
    });
    checkMessage();
    fireEvent.contextMenu(view.getByTestId('docx-worker-paged-editor'));
    await act(async () => { fireEvent.click(view.getByRole('menuitem', { name: /^Paste$/ })); });
    checkMessage();
    expect(onError).toHaveBeenCalledTimes(refused ? 1 : 0);
    await act(async () => {
      expect(await ref.current!.commands.execute('paste', null)).toEqual({ ok: true, status: 'executed' });
      await binding!.session.flush();
    });
    checkMessage();
    expect(plain).not.toHaveBeenCalled();
    expect(onPaste).toHaveBeenCalledTimes(refused ? 0 : 3);
    expect(requests.flatMap(r => r.type === 'edit' ? [r.command.kind] : [])).toEqual(refused
      ? [] : ['pasteFragment', 'replacePasteFragment', 'pasteFragment', 'pasteFragment']);
    if (refused) {
      const { selection, version, editState } = original;
      expect(binding!.session.state).toMatchObject({ selection, version, editState });
    }
  });
}

test.each(['viewing', 'suggesting'] as const)('a disallowed oversized picture keeps the usual paste behavior in %s mode', async mode => {
  const fragment: yrs.DocxClipboardFragment = { paragraphs: [{ text: '', inlines: [{ image: { src: pictureSource(false) } }] }] };
  const content = spyOn(clipboardHtml, 'clipboardContent').mockReturnValue(fragment);
  const read = spyOn(clipboardHtml, 'readClipboardFragment').mockResolvedValue(fragment);
  const plain = spyOn(navigator.clipboard, 'readText').mockResolvedValue('menu');
  restorers.push(() => content.mockRestore(), () => read.mockRestore(), () => plain.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} collaboration={{}} mode={mode} author="Writer" />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const props = surface.mock.calls.at(-1)![0];
  const input = render(<PeerlessInput admission={binding!.admission} viewStore={binding!.viewStore}
    onPasteFragment={props.onPasteFragment} />).container.querySelector('textarea')!;
  const start = toast.getHistory().length;
  const at = { story: 'body', paraId: 'a', offset: 0 };
  expect(props.onReplacePasteFragment!(fragment, { anchor: at, focus: at })).toBe(false);
  await act(async () => {
    fireEvent.paste(input, { clipboardData: { getData: () => 'keyboard' } });
    await binding!.session.flush();
  });
  expect(content).toHaveBeenCalledTimes(1);
  if (mode === 'suggesting') {
    fireEvent.contextMenu(view.getByTestId('docx-worker-paged-editor'));
    await act(async () => { fireEvent.click(view.getByRole('menuitem', { name: /^Paste$/ })); });
    await act(async () => { await binding!.session.flush(); });
    expect(plain).toHaveBeenCalledTimes(1);
  }
  const edits = requests.flatMap(r => r.type === 'edit' ? [r.command] : []);
  if (mode === 'viewing') expect(edits).toHaveLength(0);
  else expect(edits).toMatchObject([
    { kind: 'replaceSelection', payload: { text: 'keyboard' } },
    { kind: 'replaceSelection', payload: { text: 'menu' } },
  ]);
  expect(toast.getHistory()).toHaveLength(start);
});

test('a refused queued picture paste skips fallback text and releases letters typed during decoding', async () => {
  const pending = Promise.withResolvers<yrs.DocxClipboardFragment>();
  const content = spyOn(clipboardHtml, 'clipboardContent').mockReturnValue(pending.promise);
  const allowed = spyOn(clipboard, 'isPasteFragmentAllowed').mockReturnValue(true);
  restorers.push(() => content.mockRestore(), () => allowed.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} collaboration={{}} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const input = render(<PeerlessInput admission={binding!.admission} viewStore={binding!.viewStore}
    onPasteFragment={surface.mock.calls.at(-1)![0].onPasteFragment} />).container.querySelector('textarea')!;
  const start = toast.getHistory().length;
  fireEvent.paste(input, { clipboardData: { getData: () => 'fallback' } });
  for (const data of 'abc') {
    fireEvent(input, new InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'insertText', data }));
  }
  expect(requests.filter(r => r.type === 'edit')).toHaveLength(0);
  await act(async () => {
    pending.resolve({ paragraphs: [{ text: '', inlines: [{ image: { src: pictureSource(false) } }] }] });
    await binding!.admission.getSnapshot().tail!.ack;
  });
  expect(workers[0]!.text).toBe('abc');
  expect(requests.flatMap(r => r.type === 'edit' ? [r.command.kind] : [])).toEqual(['insertText', 'insertText', 'insertText']);
  expect(toast.getHistory().slice(start)).toEqual([
    expect.objectContaining({ title: 'The paste could not be completed. Nothing was changed.' }),
  ]);
});

test('a keyboard paste hands its submission to the paste recorder', async () => {
  const allowed = spyOn(clipboard, 'isPasteFragmentAllowed').mockImplementation(() => true);
  restorers.push(() => allowed.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const recorded = mock((_fragment: yrs.DocxClipboardFragment, _submission?: unknown) => {});
  const props = surface.mock.calls.at(-1)![0] as { pasteRecorder?: { current: unknown }; onPasteFragment?: (...args: unknown[]) => boolean };
  if (props.pasteRecorder) props.pasteRecorder.current = recorded;
  const bold: yrs.DocxClipboardFragment = { paragraphs: [{ text: 'Bold', runs: [{ text: 'Bold', format: { other: { bold: true } } }] }] };
  let accepted: boolean | undefined;
  act(() => { accepted = props.onPasteFragment?.(bold, 0); });
  expect(accepted).toBe(true);
  await waitFor(() => expect(requests.some(request => request.type === 'edit' && request.command.kind === 'pasteFragment')).toBe(true));
  expect(recorded).toHaveBeenCalledTimes(1);
  const [fragment, submission] = recorded.mock.calls[0]!;
  expect(fragment).toEqual(bold);
  expect((submission as { status?: unknown } | undefined)?.status).toBe('submitted');
});

test('a queued keyboard paste submits through the reserved paste slot and respects paste permission', async () => {
  let allow = true;
  const allowed = spyOn(clipboard, 'isPasteFragmentAllowed').mockImplementation(() => allow);
  const onPaste = mock(() => {});
  restorers.push(() => allowed.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} onPaste={onPaste} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const props = surface.mock.calls.at(-1)![0] as {
    onPasteFragment?: (fragment: yrs.DocxClipboardFragment, inputTime: number, queuedPaste?: { isCurrent(): boolean; pasteFragment(fragment: yrs.DocxClipboardFragment, onRefused: () => void): unknown }) => boolean;
  };
  const queuedCalls: yrs.DocxClipboardFragment[] = [];
  const queuedPaste = {
    isCurrent: () => true,
    pasteFragment: (fragment: yrs.DocxClipboardFragment, _onRefused: () => void) => {
      queuedCalls.push(fragment);
      return { status: 'submitted' as const, ticket: { id: 1, seq: 1, ack: new Promise(() => {}), presented: new Promise(() => {}) }, echoEnabled: false };
    },
  };
  allow = false;
  expect(props.onPasteFragment?.(picture, 10, queuedPaste)).toBe(false);
  expect(queuedCalls).toEqual([]);
  expect(onPaste).not.toHaveBeenCalled();

  allow = true;
  expect(props.onPasteFragment?.(picture, 20, queuedPaste)).toBe(true);
  expect(queuedCalls).toEqual([picture]);
  expect(onPaste).toHaveBeenCalledTimes(1);
  expect(requests.filter(request => request.type === 'edit' && request.command.kind === 'pasteFragment')).toEqual([]);
});

test('replacing a paste checks the replacement fragment and submits only an allowed one', async () => {
  const allowed = spyOn(clipboard, 'isPasteFragmentAllowed')
    .mockImplementation((_commands, fragment) => fragment !== undefined && fragment.paragraphs[0]?.text !== 'Refused');
  restorers.push(() => allowed.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const replace = surface.mock.calls.at(-1)![0].onReplacePasteFragment!;
  const at = { story: 'body', paraId: 'a', offset: 4 };
  const refused: yrs.DocxClipboardFragment = { paragraphs: [{ text: 'Refused', runs: [{ text: 'Refused', format: { other: { bold: true } } }] }] };
  const kept: yrs.DocxClipboardFragment = { paragraphs: [{ text: 'Kept', runs: [{ text: 'Kept', format: { other: { bold: true } } }] }] };
  const replacements = () => requests.filter(request => request.type === 'edit' && request.command.kind === 'replacePasteFragment');
  expect(replace(refused, { anchor: at, focus: at })).toBe(false);
  expect(allowed).toHaveBeenLastCalledWith(expect.anything(), refused);
  let outcome: unknown = false;
  await act(async () => { outcome = replace(kept, { anchor: at, focus: at }); });
  expect(outcome).not.toBe(false);
  expect(allowed).toHaveBeenLastCalledWith(expect.anything(), kept);
  await waitFor(() => expect(replacements()).toHaveLength(1));
  expect(replacements()[0]).toMatchObject({ command: { payload: { fragment: kept, selection: { anchor: at, focus: at } } } });
});

test('with paste options off a context menu paste of a fragment derives no plain text from it', async () => {
  const bold: yrs.DocxClipboardFragment = { paragraphs: [{ text: 'Bold', runs: [{ text: 'Bold', format: { other: { bold: true } } }] }] };
  const allowed = spyOn(clipboard, 'isPasteFragmentAllowed').mockImplementation(() => true);
  const read = spyOn(clipboardHtml, 'readClipboardFragment').mockImplementation(async () => structuredClone(bold));
  const readText = spyOn(navigator.clipboard, 'readText').mockImplementation(async () => 'Bold');
  const derived = spyOn(pasteText, 'clipboardFragmentPlainText');
  restorers.push(() => allowed.mockRestore(), () => read.mockRestore(), () => readText.mockRestore(), () => derived.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} pasteOptions={false} showToolbar={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  fireEvent.contextMenu(view.getByTestId('docx-worker-paged-editor'));
  fireEvent.click(view.getByRole('menuitem', { name: /^Paste$/ }));
  await waitFor(() => expect(requests.some(request => request.type === 'edit' && request.command.kind === 'pasteFragment')).toBe(true));
  expect(read).toHaveBeenCalledTimes(1);
  expect(derived).not.toHaveBeenCalled();
});

test('suggesting mode offers no paste options and editing mode offers them', async () => {
  const view = render(<DocxEditor {...peerlessProps} mode="suggesting" author="Writer" showToolbar={false} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  expect(surface.mock.calls.at(-1)![0].pasteOptions).toBe(false);
  view.rerender(<DocxEditor {...peerlessProps} mode="editing" author="Writer" showToolbar={false} />);
  await waitFor(() => expect(surface.mock.calls.at(-1)![0].pasteOptions).not.toBe(false));
});

test('worker shell reserves the widest scaled page and retains host styling', async () => {
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} initialZoom={1.5} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  binding!.viewStore.getSnapshot().geometry = { identity: { session: 'sizes', incarnation: 1, epoch: 1 }, coversThroughSeq: 0,
    frameEpoch: 1, layoutRevision: 1, caret: null, selectionRects: [], pages: [816, 1200].map((width, pageIndex) => ({
      page: { pageId: String(pageIndex + 1), pageIndex }, bounds: { x: 0, y: pageIndex * 100, width, height: 100 },
      transform: [1, 0, 0, 1, 0, 0],
    })) };
  view.rerender(<DocxEditor {...peerlessProps} showToolbar={false} initialZoom={1.5} showOutline
    className="host-editor" style={{ height: 300, width: 400 }} pluginSidebarItems={[{ id: 'card', anchorPos: 0, hidden: false, render: () => null }]} />);
  await waitFor(() => {
    const root = view.getByTestId('docx-editor');
    expect(root.classList.contains('host-editor')).toBe(true);
    expect(root.style.height).toBe('300px');
    expect(root.style.backgroundColor).toBe('var(--doc-bg)');
    const layout = view.container.querySelector('.docx-editor__scroll-container')!.firstElementChild as HTMLElement;
    expect(layout.style.minWidth).toBe(`${1200 * 1.5 + 2 * OUTLINE_RESERVED_SPACE + 2 * SIDEBAR_DOCUMENT_SHIFT}px`);
  });
  expect(coreSession).not.toHaveBeenCalled();
});


test('suspended_readonly_render_preserves_committed_editability', async () => {
  const pending = new Promise<void>(() => {});
  let requestLock!: () => void;
  let renders = 0;
  function Suspend({ active }: { active: boolean }) {
    if (active) { renders += 1; throw pending; }
    return null;
  }
  function Parent() {
    const [locked, setLocked] = useState(false);
    requestLock = () => startTransition(() => setLocked(true));
    return <Suspense fallback={<span>pending</span>}>
      <DocxEditor {...peerlessProps} readOnly={locked} />
      <Suspend active={locked} />
    </Suspense>;
  }
  const view = render(<Parent />);
  await waitFor(() => expect(binding).toBeDefined());
  await act(async () => { requestLock(); });
  await waitFor(() => expect(renders).toBeGreaterThan(0));
  const edit = binding!.commands.submit({ kind: 'insertText', payload: { text: 'committed' } });
  if (edit.status !== 'submitted') throw new Error('edit not submitted');
  expect((await edit.ticket.ack).status).toBe('applied');
  expect(workers[0].text).toBe('committed');
  expect(requests.filter((request) => request.type === 'edit').map((request) => request.command.kind)).toEqual(['insertText']);
  view.unmount();
});


test('withheld_refused_edit_cannot_cancel_unlock_or_following_input', async () => {
  const view = render(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(binding).toBeDefined());
  const current = binding!;
  const worker = workers[0];
  worker.holdEdits = true;
  view.rerender(<DocxEditor {...peerlessProps} readOnly />);
  const refused = current.session.submit('insertText', { text: 'locked' }, {
    after: current.admission.getSnapshot().tail,
  });
  await waitFor(() => expect(worker.pendingReplies).toHaveLength(2));
  view.rerender(<DocxEditor {...peerlessProps} />);
  const edit = current.commands.submit({ kind: 'insertText', payload: { text: 'valid' } });
  if (edit.status !== 'submitted') throw new Error('edit not submitted');
  await waitFor(() => expect(worker.pendingReplies).toHaveLength(4));
  expect(worker.text).toBe('valid');
  worker.holdEdits = false;
  for (const response of worker.pendingReplies.splice(0)) {
    worker.onmessage?.({ data: response } as MessageEvent<DocxEngineWorkerResponse>);
  }
  expect(await refused.ack).toMatchObject({ status: 'refused', reason: 'read-only' });
  expect((await edit.ticket.ack).status).toBe('applied');
  expect(current.session.state.editState?.readOnly).toBe(false);
  expect(workers).toHaveLength(1);
});

test('rapid_mode_changes_keep_queued_input_on_its_committed_side', async () => {
  const view = render(<DocxEditor {...peerlessProps} readOnly />);
  await waitFor(() => expect(binding).toBeDefined());
  const current = binding!;
  const worker = workers[0];
  worker.holdEdits = true;
  view.rerender(<DocxEditor {...peerlessProps} />);
  const edit = current.commands.submit({ kind: 'insertText', payload: { text: 'valid' } });
  if (edit.status !== 'submitted') throw new Error('edit not submitted');
  view.rerender(<DocxEditor {...peerlessProps} readOnly />);
  expect(current.commands.submit({ kind: 'insertText', payload: { text: 'locked' } })).toEqual({ status: 'ignored', reason: 'read-only' });
  await waitFor(() => expect(worker.pendingReplies).toHaveLength(3));
  worker.holdEdits = false;
  for (const response of worker.pendingReplies.splice(0)) {
    worker.onmessage?.({ data: response } as MessageEvent<DocxEngineWorkerResponse>);
  }
  expect((await edit.ticket.ack).status).toBe('applied');
  expect(worker.text).toBe('valid');
  expect(current.session.state.editState?.readOnly).toBe(true);
});

test('suspended_mode_does_not_change_an_inflight_open', async () => {
  let release!: () => void;
  const prepared = new Promise<void>((resolve) => { release = resolve; });
  let preparing = false;
  const create = measurement.createRustMeasureSource;
  const gate = spyOn(measurement, 'createRustMeasureSource').mockImplementation((options) => {
    const provider = create(options);
    const prepare = provider.prepareFontRequirements.bind(provider);
    provider.prepareFontRequirements = async (requirements) => {
      preparing = true;
      await prepared;
      return prepare(requirements);
    };
    return provider;
  });
  restorers.push(() => gate.mockRestore());
  const pending = new Promise<void>(() => {});
  let requestLock!: () => void;
  let suspended = false;
  function Suspend({ active }: { active: boolean }) {
    if (active) { suspended = true; throw pending; }
    return null;
  }
  function Parent() {
    const [locked, setLocked] = useState(false);
    requestLock = () => startTransition(() => setLocked(true));
    return <Suspense fallback={<span>pending</span>}>
      <DocxEditor {...peerlessProps} readOnly={locked} />
      <Suspend active={locked} />
    </Suspense>;
  }
  render(<Parent />);
  await waitFor(() => expect(preparing).toBe(true));
  await act(async () => { requestLock(); });
  await waitFor(() => expect(suspended).toBe(true));
  release();
  await waitFor(() => expect(binding).toBeDefined());
  expect(binding!.session.state.editState?.readOnly).toBe(false);
  const edit = binding!.commands.submit({ kind: 'insertText', payload: { text: 'valid' } });
  if (edit.status !== 'submitted') throw new Error('edit not submitted');
  expect((await edit.ticket.ack).status).toBe('applied');
  expect(workers[0].text).toBe('valid');
});

test('toolbar and owned history shortcuts dispatch worker history', async () => {
  const view = render(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(binding).toBeDefined());
  binding!.viewStore.getSnapshot().editState!.canUndo = true;
  view.rerender(<DocxEditor {...peerlessProps} documentName="History" />);
  fireEvent.click(view.getByRole('button', { name: /^Undo/ }));
  await waitFor(() => expect(requests.some((request) => request.type === 'edit' && request.command.kind === 'undo')).toBe(true));
  const input = document.createElement('textarea');
  input.className = 'paged-editor__input';
  view.getByTestId('docx-worker-paged-editor').appendChild(input);
  fireEvent.keyDown(input, { key: 'z', ctrlKey: true });
  await waitFor(() => expect(requests.filter((request) => request.type === 'edit' && request.command.kind === 'undo')).toHaveLength(2));
  expect(coreSession).not.toHaveBeenCalled();
});

test('the worker menu bar ends with a Help menu that reports an issue unless the host hides it', async () => {
  const opened = spyOn(window, 'open').mockImplementation(() => null);
  restorers.push(() => opened.mockRestore());
  const ref = createRef<DocxEditorRef>();
  const view = render(<DocxEditor {...peerlessProps} ref={ref} />);
  await waitFor(() => expect(binding).toBeDefined());
  const help = view.getByRole('menuitem', { name: 'Help' });
  expect(view.getByRole('menuitem', { name: 'Insert' }).compareDocumentPosition(help) & Node.DOCUMENT_POSITION_FOLLOWING).toBeTruthy();
  fireEvent.click(help);
  fireEvent.click(view.getByRole('menuitem', { name: 'Report issue' }));
  await waitFor(() => expect(opened).toHaveBeenCalledWith(buildReportIssueUrl(), '_blank', 'noopener,noreferrer'));
  view.rerender(<DocxEditor {...peerlessProps} ref={ref} showHelpMenu={false} />);
  await waitFor(() => expect(view.queryByRole('menuitem', { name: 'Help' })).toBeNull());
  expect(ref.current!.commands.getState('reportIssue')).toMatchObject({ enabled: false, disabledReason: { code: 'host-disabled' } });
  expect(opened).toHaveBeenCalledTimes(1);
});

test('shell find opens its dialog and exposes worker host search methods', async () => {
  const ref = createRef<DocxEditorRef>();
  const view = render(<DocxEditor {...peerlessProps} ref={ref} />);
  await waitFor(() => expect(binding).toBeDefined());
  await act(async () => { expect(await ref.current!.commands.execute('find', null)).toMatchObject({ ok: true, status: 'opened' }); });
  expect(view.getByRole('dialog')).toBeTruthy();
  const changed = mock(() => {});
  ref.current!.onSearchChange(changed);
  await act(async () => { expect(await ref.current!.search('cat')).toMatchObject({ total: 0, current: -1 }); });
  expect(changed).toHaveBeenCalled();
  expect(requests.some(request => request.type === 'documentRead' && request.read.kind === 'searchText')).toBe(true);
  ref.current!.clearSearch();
  expect(ref.current!.getSearchState()).toBeNull();
});

test.each(['Escape', 'close button'])('closing find with %s restores document input focus', async method => {
  surface.mockRestore();
  const ref = createRef<DocxEditorRef>();
  const view = render(<DocxEditor {...peerlessProps} ref={ref} showToolbar={false} />);
  const input = await view.findByRole('textbox', { name: 'Document input' }, { timeout: 500 });
  await act(async () => { await ref.current!.commands.execute('find', null); });
  const searchInput = view.getByRole('textbox', { name: 'Find text' });
  act(() => { searchInput.focus(); });
  expect(searchInput.ownerDocument.activeElement === searchInput).toBe(true);
  if (method === 'Escape') fireEvent.keyDown(searchInput, { key: 'Escape' });
  else fireEvent.click(view.getByRole('button', { name: 'Close dialog' }));
  expect(view.queryByRole('dialog')).toBeNull();
  expect(input.ownerDocument.activeElement === input).toBe(true);
});

test('shell surface receives controller table navigation', async () => {
  render(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(binding).toBeDefined());
  surface.mock.calls.at(-1)![0].onNavigateCell!('backward');
  await waitFor(() => expect(requests.some(request => request.type === 'edit' && request.command.kind === 'navigateCell')).toBe(true));
  const request = requests.find(request => request.type === 'edit' && request.command.kind === 'navigateCell');
  expect(request?.type === 'edit' && request.command.payload).toEqual({ direction: 'backward', extend: false, createLastRow: false });
});

test('viewing mode initializes worker read-only and internal mode changes use its barrier', async () => {
  const view = render(<DocxEditor {...peerlessProps} mode="viewing" />);
  await waitFor(() => expect(binding).toBeDefined());
  expect(workers[0].initial!.editState.readOnly).toBe(true);
  const prior = binding;
  view.unmount();
  const ref = createRef<DocxEditorRef>();
  render(<DocxEditor {...peerlessProps} ref={ref} />);
  await waitFor(() => expect(binding).not.toBe(prior));
  await act(async () => { expect(await ref.current!.commands.execute('editingMode', { mode: 'viewing' })).toMatchObject({ ok: true }); });
  await waitFor(() => expect(binding!.admission.getSnapshot().readOnly).toBe(true));
  expect(binding!.commands.submit({ kind: 'insertText', payload: { text: 'locked' } })).toEqual({ status: 'ignored', reason: 'read-only' });
  await act(async () => { expect(await ref.current!.commands.execute('editingMode', { mode: 'editing' })).toMatchObject({ ok: true }); });
  await waitFor(() => expect(binding!.admission.getSnapshot().readOnly).toBe(false));
});

test('viewing mode reports read-only to worker plugins', async () => {
  let context: DocxPluginContext<null> | undefined;
  const events: { mode: string; readOnly: boolean; snapshot: boolean }[] = [];
  const plugin = defineDocxPlugin({ id: 'mode-check', createState: () => null, initialize: (value) => { context = value; },
    onEvent(value, event) {
      if (event.type === 'mode-change') events.push({ mode: event.mode, readOnly: event.readOnly, snapshot: value.snapshot.readOnly });
    } });
  const view = render(<DocxEditor {...peerlessProps} mode="viewing" plugins={[plugin]} />);
  await waitFor(() => expect(context?.snapshot).toMatchObject({ mode: 'viewing', readOnly: true }));
  view.rerender(<DocxEditor {...peerlessProps} mode="editing" plugins={[plugin]} />);
  await waitFor(() => expect(events.at(-1)).toEqual({ mode: 'editing', readOnly: false, snapshot: false }));
});

test('suggesting shell edits carry the current host author', async () => {
  const view = render(<DocxEditor {...peerlessProps} mode="suggesting" author="Writer" />);
  await waitFor(() => expect(binding).toBeDefined());
  const first = binding!.commands.submit({ kind: 'insertText', payload: { text: 'one' } });
  if (first.status !== 'submitted') throw new Error('edit not submitted');
  await first.ticket.ack;
  view.rerender(<DocxEditor {...peerlessProps} mode="suggesting" author="Next writer" />);
  const second = binding!.commands.submit({ kind: 'insertText', payload: { text: 'two' } });
  if (second.status !== 'submitted') throw new Error('edit not submitted');
  await second.ticket.ack;
  const edits = requests.filter(request => request.type === 'edit' && request.command.kind === 'insertText');
  expect(edits.map(request => request.type === 'edit' && request.command.payload)).toMatchObject([
    { text: 'one', suggesting: { name: 'Writer' } }, { text: 'two', suggesting: { name: 'Next writer' } },
  ]);
});

test('controlled viewing mode locks admission before parent layout input', async () => {
  const submitted: { result?: ReturnType<PeerlessEditSessionBinding['commands']['submit']> } = {};
  function Parent({ mode, input = false }: { mode: 'editing' | 'viewing'; input?: boolean }) {
    useLayoutEffect(() => {
      if (input) submitted.result = binding!.commands.submit({ kind: 'insertText', payload: { text: 'locked' } });
    }, [mode, input]);
    return <DocxEditor {...peerlessProps} mode={mode} />;
  }
  const view = render(<Parent mode="editing" />);
  await waitFor(() => expect(binding).toBeDefined());
  view.rerender(<Parent mode="viewing" input />);
  expect(submitted.result).toEqual({ status: 'ignored', reason: 'read-only' });
  expect(workers[0].text).toBe('');
});


test('worker rulers show native section values and the first-line indent control', async () => {
  const view = render(<DocxEditor {...peerlessProps} showRuler />);
  await waitFor(() => expect(binding).toBeDefined());
  await waitFor(() => expect(requests.some(request => request.type === 'documentRead' && request.read.kind === 'sectionProperties')).toBe(true));
  expect(view.getByRole('slider', { name: 'First line indent' })).toBeDefined();
});

test('worker rulers use the host ruler unit', async () => {
  const view = render(<DocxEditor {...peerlessProps} showRuler rulerUnit="cm" />);
  await waitFor(() => expect(binding).toBeDefined());
  expect(view.getByRole('slider', { name: 'Horizontal ruler' }).textContent).toContain('21');
  expect(view.getByRole('slider', { name: 'Vertical ruler' }).textContent).toContain('27');
});

test('worker-only opens request the font-ready certified initial display window', async () => {
  render(<DocxEditor {...peerlessProps} showToolbar={false} />);
  await waitFor(() => expect(requests.some(request => request.type === 'commandInit')).toBe(true));
  const request = requests.find(request => request.type === 'commandInit');
  expect(request?.type === 'commandInit' && request.request).toMatchObject({
    provisionalPages: 3, displayWindow: [0, 3], layoutWithRegions: true,
  });
});


test('loading the same parsed prop document reopens exactly once for every load', async () => {
  const ref = createRef<DocxEditorRef>();
  const parsed = yrs.decodeDocxHostJson(hostJson, source).document;
  const view = render(<DocxEditor document={parsed} ref={ref} showToolbar={false} />);
  await waitFor(() => expect(ref.current!.commands.getState('save').enabled).toBe(true));
  for (const count of [2, 3]) {
    act(() => { ref.current!.loadDocument(parsed); });
    await waitFor(() => expect(workers).toHaveLength(count));
    await waitFor(() => expect(ref.current!.commands.getState('save').enabled).toBe(true));
    expect(requests.filter(({ type }) => type === 'openSource')).toHaveLength(count);
  }
  view.unmount();
});


test('each file load waits for its own bytes and opens one worker when revisiting a source', async () => {
  const ref = createRef<DocxEditorRef>();
  const file = new Blob([source]);
  const view = render(<DocxEditor documentBuffer={file} ref={ref} showToolbar={false} />);
  await waitFor(() => expect(ref.current!.commands.getState('save').enabled).toBe(true));
  let pending!: Promise<void>;
  act(() => { pending = ref.current!.loadDocumentBuffer(Uint8Array.of(8, 9)); });
  await waitFor(() => expect(workers).toHaveLength(2));
  await pending;
  let finish!: (bytes: ArrayBuffer) => void;
  const read = spyOn(file, 'arrayBuffer').mockImplementationOnce(() => new Promise<ArrayBuffer>(resolve => { finish = resolve; }));
  restorers.push(() => read.mockRestore());
  act(() => { pending = ref.current!.loadDocumentBuffer(file); });
  void pending.catch(() => {});
  try {
    await waitFor(() => expect(read).toHaveBeenCalledTimes(1));
    expect(workers).toHaveLength(2);
    act(() => { finish(new Uint8Array(source).buffer); });
    await waitFor(() => expect(workers).toHaveLength(3));
    await pending;
    expect(requests.filter(({ type }) => type === 'openSource')).toHaveLength(3);
    act(() => { pending = ref.current!.loadDocumentBuffer(file); });
    await waitFor(() => expect(workers).toHaveLength(4));
    await pending;
    expect(requests.filter(({ type }) => type === 'openSource')).toHaveLength(4);
  } finally { finish?.(new Uint8Array(source).buffer); view.unmount(); }
});


test('the real worker editor serves one copy event from its prefetched selection without the async API', async () => {
  surface.mockRestore();
  const descriptor = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
  Object.defineProperty(navigator, 'clipboard', { configurable: true, value: undefined });
  restorers.push(() => { if (descriptor) Object.defineProperty(navigator, 'clipboard', descriptor); else Reflect.deleteProperty(navigator, 'clipboard'); });
  const onCopy = mock(() => {});
  const onError = mock(() => {});
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} onCopy={onCopy} onError={onError} />);
  const input = await view.findByRole('textbox', { name: 'Document input' });
  await act(async () => { fireEvent.keyDown(input, { key: 'a', ctrlKey: true }); });
  await waitFor(() => expect(requests.filter(r => r.type === 'documentRead' && r.read.kind === 'clipboardSlice')).toHaveLength(1));
  await act(async () => { await new Promise<void>(resolve => setImmediate(resolve)); });
  const written = new Map<string, string>();
  const data = { setData: (type: string, text: string) => { written.set(type, text); },
    getData: (type: string) => written.get(type) ?? '' } as unknown as DataTransfer;
  fireEvent.copy(input, { clipboardData: data });
  expect(data.getData('text/plain')).toBe('Selected text');
  expect(data.getData('text/html')).toBe('');
  await waitFor(() => expect(onCopy).toHaveBeenCalledTimes(1));
  expect(onError).not.toHaveBeenCalled();
});


const otherWords = (event: Event) => { (event as ClipboardEvent).clipboardData!.setData('text/plain', 'Words of the page'); };
for (const [page, onCopy, refuses] of [
  ['a page that leaves copies alone', undefined, false],
  ['a page that puts words of its own into a copy', otherWords, false],
  ['a page that adds html of its own to plain words', (event: Event) => { (event as ClipboardEvent).clipboardData!.setData('text/html', '<p>Other</p>'); }, false],
  ['a page that puts words of its own into a copy and keeps the event to itself', (event: Event) => { otherWords(event); event.stopPropagation(); }, false],
  ['such a page, and a clipboard that refuses', otherWords, true],
] as const) {
  test(`the real worker editor deletes exactly the words the clipboard has before a letter typed behind a cut: ${page}`, async () => {
    surface.mockRestore();
    const held = new Map<string, string>(), command = document.execCommand;
    const before = (['clipboard', 'userActivation'] as const).map((name) => [name, Object.getOwnPropertyDescriptor(navigator, name)] as const);
    Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { writeText: async (text: string) => {
      if (refuses) throw new DOMException('Write permission denied.', 'NotAllowedError');
      held.clear();
      held.set('text/plain', text);
    } } });
    Object.defineProperty(navigator, 'userActivation', { configurable: true, value: { isActive: true } });
    if (onCopy) document.addEventListener('copy', onCopy);
    restorers.push(() => {
      document.execCommand = command;
      if (onCopy) document.removeEventListener('copy', onCopy);
      for (const [name, descriptor] of before) if (descriptor) Object.defineProperty(navigator, name, descriptor); else Reflect.deleteProperty(navigator, name);
    });
    const view = render(<DocxEditor {...peerlessProps} showToolbar={false} />);
    const input = await view.findByRole('textbox', { name: 'Document input' });
    input.focus();
    let copies = 0;
    document.execCommand = () => {
      copies += 1;
      fireEvent.copy(input, { clipboardData: { setData: (type: string, text: string) => { held.set(type, text); }, getData: (type: string) => held.get(type) ?? '' } });
      return true;
    };
    await act(async () => {
      fireEvent.keyDown(input, { key: 'a', ctrlKey: true });
      fireEvent.keyUp(input, { key: 'a', ctrlKey: true });
      fireEvent.cut(input);
      fireEvent(input, new InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'insertText', data: 'z' }));
    });
    const edits = () => requests.flatMap((request) => request.type === 'edit' && (request.command.kind === 'replaceSelection' || request.command.kind === 'insertText')
      ? [request.command.kind] : []);
    await waitFor(() => expect(edits()).toEqual(refuses ? ['insertText'] : ['replaceSelection', 'insertText']));
    expect([copies, Object.fromEntries(held)]).toEqual([1, { 'text/plain': refuses ? 'Words of the page' : 'Selected text' }]);
    view.unmount();
  });
}


test('unmount disposes the real worker editor clipboard subscription', async () => {
  surface.mockRestore();
  const create = clipboard.createClipboardPrefetch;
  const disposals: ReturnType<typeof mock>[] = [];
  const factory = spyOn(clipboard, 'createClipboardPrefetch').mockImplementation(options => {
    const prefetch = create(options);
    const dispose = mock(prefetch.dispose);
    disposals.push(dispose);
    return { ...prefetch, dispose };
  });
  restorers.push(() => factory.mockRestore());
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} />);
  await view.findByRole('textbox', { name: 'Document input' });
  await waitFor(() => expect(disposals).toHaveLength(1));
  view.unmount();
  expect(disposals[0]).toHaveBeenCalledTimes(1);
});
for (const readOnly of [false, true]) {
  test(`${readOnly ? 'viewer' : 'editor'} paged export uses the open layout and current render environment`, async () => {
    const ref = createRef<DocxEditorRef>();
    const element = (showHiddenText: boolean) => <DocxEditor {...peerlessProps} ref={ref} readOnly={readOnly}
      showHiddenText={showHiddenText} theme={{ colorScheme: { accent1: 'FF0000' } } as DocxEditorProps['theme']} />;
    const view = render(element(false));
    await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
    const init = requests.find(request => request.type === 'commandInit');
    if (!init || init.type !== 'commandInit') throw new Error('Expected worker initialization');
    view.rerender(element(true));
    const options = { revisionView: 'markup' as const, stories: ['body' as const], includeGeometry: true, maxFragments: 50 };
    const result = await ref.current!.exportStructuredWithPages(options);
    expect(result.ok).toBe(true);
    if (!result.ok) throw new Error(result.failure.message);
    expect(result.content.layout.pages).toHaveLength(2);
    const exported = requests.find(request => request.type === 'documentRead' && request.read.kind === 'exportStructuredWithPages');
    if (!exported || exported.type !== 'documentRead' || exported.read.kind !== 'exportStructuredWithPages') throw new Error('Expected worker export read');
    expect(exported.read.options).toEqual(options);
    const initial = JSON.parse(init.request.layoutInput);
    expect(JSON.parse(exported.read.currentRequest)).toEqual({ ...initial, renderEnv: { ...initial.renderEnv, showHiddenText: true } });
    expect(coreSession).not.toHaveBeenCalled();
  });
}

test('an out-of-memory worker reopens in a fresh worker from its checkpoint and replays the later edits', async () => {
  recoverSurface = true;
  const listening = new Set<unknown>();
  const onMemory = peerless.DocxSourceWorkerClient.prototype.onMemory;
  const memory = spyOn(peerless.DocxSourceWorkerClient.prototype, 'onMemory').mockImplementation(function (
    this: peerless.DocxSourceWorkerClient, listener) {
    const stop = onMemory.call(this, listener);
    listening.add(this);
    return () => { listening.delete(this); stop(); };
  });
  restorers.push(() => memory.mockRestore());
  const onError = mock((_error: Error) => {});
  const view = render(<DocxEditor {...peerlessProps} onError={onError} />);
  await waitFor(() => expect(binding).toBeDefined());
  const current = binding!;
  const [first] = workers;
  const kept = current.commands.submit({ kind: 'insertText', payload: { text: 'kept' } });
  if (kept.status !== 'submitted') throw new Error('edit not submitted');
  expect((await kept.ticket.ack).status).toBe('applied');
  await waitFor(() => expect(first!.checkpoints.at(-1)?.version).toBe(1));
  await act(async () => { await new Promise<void>((resolve) => setImmediate(resolve)); });
  const checkpoint = first!.checkpoints.at(-1)!;
  first!.outOfMemory = true;
  const replayed = current.commands.submit({ kind: 'insertText', payload: { text: ' replayed' } });
  if (replayed.status !== 'submitted') throw new Error('edit not submitted');
  expect((await replayed.ticket.ack).status).toBe('applied');
  expect(workers).toHaveLength(2);
  expect(workers[1]!.text).toBe('kept replayed');
  expect(current.session.state.version).toBe(2);
  const opens = requests.filter((request): request is Extract<DocxEngineWorkerRequest, { type: 'openSource' }> =>
    request.type === 'openSource');
  expect(opens.map(({ source }) => source.state)).toEqual([undefined, checkpoint.state]);
  expect(opens[1]!.source).toMatchObject({ fieldsInChanges: true });
  const inits = requests.filter((request): request is Extract<DocxEngineWorkerRequest, { type: 'commandInit' }> =>
    request.type === 'commandInit').map(({ request }) => request);
  expect(inits).toHaveLength(2);
  expect(inits[1]).toMatchObject({ session: inits[0]!.session, incarnation: 2, epoch: 1,
    version: checkpoint.version, throughSeq: checkpoint.throughSeq });
  expect(first!.terminate).toHaveBeenCalled();
  expect(listening.size).toBe(1);
  const options = surface.mock.calls.at(-1)![0].sessionOptions;
  expect(options.prepareGeometry(commandFrame(1))?.identity).toEqual({ session: inits[0]!.session, incarnation: 2, epoch: 1 });
  expect(onError).not.toHaveBeenCalled();
  view.unmount();
  expect(listening.size).toBe(0);

});

/** Inserts 'kept....' as that many edits, submitted at once because the editor would render after each of them. */
async function insertInEdits(count: number) {
  await act(async () => {
    const edits = Array.from({ length: count }, (_, index) => binding!.session.submit('insertText', { text: index === 0 ? 'kept' : '.' }).ack);
    for (const { status } of await Promise.all(edits)) expect(status).toBe('applied');
  });
}

test('the real paged editor recovers the full checkpoint document and fails on a second crash', async () => {
  surface.mockRestore();
  realSurface = true;
  const original = sessionHook.usePeerlessEditSession;
  const hook = spyOn(sessionHook, 'usePeerlessEditSession').mockImplementation(options => {
    const result = original(options);
    if (result.binding) binding = result.binding;
    return result;
  });
  restorers.push(() => hook.mockRestore());
  const ref = createRef<DocxEditorRef>();
  const onError = mock((_error: Error) => {});
  const view = render(<DocxEditor {...peerlessProps} ref={ref} onError={onError} showToolbar={false} />);
  await waitFor(() => expect(binding).toBeDefined());
  const first = workers[0]!;
  const expected = 'kept' + '.'.repeat(127);
  await insertInEdits(128);
  await waitFor(() => expect(first.checkpoints.length).toBeGreaterThan(0));
  await act(async () => { await new Promise<void>(resolve => setImmediate(resolve)); });
  first.outOfMemory = true;
  await act(async () => {
    const submitted = binding!.commands.submit({ kind: 'insertText', payload: { text: ' later' } });
    if (submitted.status !== 'submitted') throw new Error('edit not submitted');
    expect((await submitted.ticket.ack).status).toBe('applied');
  });
  expect(workers).toHaveLength(2);
  expect(workers[1]!.text).toBe(expected + ' later');
  await waitFor(() => expect(binding!.session.state.presentedThroughSeq).toBe(129));
  expect(new TextDecoder().decode((await ref.current!.save())!)).toBe(expected + ' later');
  expect(first.terminate).toHaveBeenCalledTimes(1);
  expect(onError).not.toHaveBeenCalled();
  workers[1]!.outOfMemory = true;
  await act(async () => { await binding!.session.submit('insertText', { text: ' second' }).ack.catch(() => {}); });
  await waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
  expect(onError.mock.calls[0]![0]).toMatchObject({ code: 'out-of-memory' });
  expect(workers).toHaveLength(2);
  expect(view.getByRole('alert')).toBeDefined();
});

const PASTE_PREFIX = 'kept' + '.'.repeat(126);

async function pasteOptionsSession() {
  surface.mockRestore();
  realSurface = true;
  const allowed = spyOn(clipboard, 'isPasteFragmentAllowed').mockImplementation(() => true);
  restorers.push(() => allowed.mockRestore());
  const original = sessionHook.usePeerlessEditSession;
  const hook = spyOn(sessionHook, 'usePeerlessEditSession').mockImplementation(options => {
    const result = original(options);
    if (result.binding) binding = result.binding;
    return result;
  });
  restorers.push(() => hook.mockRestore());
  await import('../pasteOptions/PasteOptionsControl');
  const onError = mock((_error: Error) => {});
  const view = render(<DocxEditor {...peerlessProps} onError={onError} showToolbar={false} />);
  await waitFor(() => expect(binding).toBeDefined());
  const first = workers[0]!;
  await insertInEdits(127);
  await act(async () => { await new Promise<void>(resolve => setImmediate(resolve)); });
  expect(first.text).toBe(PASTE_PREFIX);
  expect(first.checkpoints).toHaveLength(0);
  const textarea = view.container.querySelector<HTMLTextAreaElement>('textarea.paged-editor__input');
  if (!textarea) throw new Error('worker editor input is missing');
  const control = () => view.container.querySelector<HTMLElement>('[data-paste-options]');
  const bold: yrs.DocxClipboardFragment = { paragraphs: [{ text: 'Bold', runs: [{ text: 'Bold', format: { other: { bold: true } } }] }] };
  const html = clipboardHtml.clipboardFragmentHtml(bold);
  return {
    first, onError, textarea, control,
    async paste() {
      act(() => { fireEvent.paste(textarea, { clipboardData: { getData: (type: string) => type === 'text/html' ? html : 'Bold' } }); });
      await waitFor(() => expect(first.text).toBe(`${PASTE_PREFIX}Bold`));
      await waitFor(() => {
        const snapshot = binding!.viewStore.getSnapshot();
        expect(snapshot.workerSelection?.focus.offset).toBe(PASTE_PREFIX.length + 4);
        expect((snapshot.geometry?.coversThroughSeq ?? -1) >= snapshot.throughSeq).toBe(true);
      });
      await act(async () => { await new Promise<void>(resolve => setImmediate(resolve)); });
    },
    showCaret() {
      act(() => {
        const snapshot = binding!.viewStore.getSnapshot();
        const geometry = snapshot.geometry!;
        binding!.viewStore.installFrameGeometry({ ...geometry, frameEpoch: geometry.frameEpoch + 0.5,
          coversThroughSeq: snapshot.throughSeq, caret: { x: 10, y: 10, width: 1, height: 12 } });
      });
    },
    async offer() {
      this.showCaret();
      await waitFor(() => expect(control() !== null).toBe(true));
    },
  };
}

test('a worker restart while Paste Options are offered removes the control without an error, and typing afterwards is applied', async () => {
  const editor = await pasteOptionsSession();
  await editor.paste();
  await editor.offer();
  expect(requests.filter(request => request.type === 'checkpoint')).toHaveLength(0);
  const incarnation = binding!.viewStore.getSnapshot().identity.incarnation;
  editor.first.outOfMemory = true;
  await act(async () => { await binding!.session.submit('setReadOnly', { readOnly: false }).ack.catch(() => {}); });
  expect(workers).toHaveLength(2);
  await waitFor(() => {
    const snapshot = binding!.viewStore.getSnapshot();
    expect(snapshot.identity.incarnation).toBe(incarnation + 1);
    expect(snapshot.geometry?.identity.incarnation).toBe(incarnation + 1);
    expect(snapshot.version).toBe(128);
    expect(snapshot.workerSelection?.focus.offset).toBe(PASTE_PREFIX.length + 4);
  });
  editor.showCaret();
  await act(async () => { await new Promise<void>(resolve => setImmediate(resolve)); });
  expect(editor.control() !== null).toBe(false);
  act(() => {
    editor.textarea.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'insertText', data: 'x' }));
  });
  await waitFor(() => expect(workers[1]!.text).toBe(`${PASTE_PREFIX}Boldx`));
  expect(editor.onError).not.toHaveBeenCalled();
});

test('while a restarted worker is still opening the Paste Options control is gone and no choice reaches the new worker', async () => {
  const editor = await pasteOptionsSession();
  await editor.paste();
  await editor.offer();
  expect(requests.filter(request => request.type === 'checkpoint')).toHaveLength(0);
  const incarnation = binding!.viewStore.getSnapshot().identity.incarnation;
  holdInitial = true;
  editor.first.outOfMemory = true;
  let failed: Promise<unknown> = Promise.resolve();
  act(() => { failed = binding!.session.submit('setReadOnly', { readOnly: false }).ack.catch(() => {}); });
  await waitFor(() => expect(workers[1]?.pendingReplies.length ?? 0).toBeGreaterThan(0));
  await act(async () => { await new Promise<void>(resolve => setImmediate(resolve)); });
  expect(editor.control() !== null).toBe(false);
  const reopened = workers[1]!;
  await act(async () => {
    for (const response of reopened.pendingReplies.splice(0)) reopened.onmessage?.({ data: response } as MessageEvent<DocxEngineWorkerResponse>);
    await failed;
  });
  await waitFor(() => {
    const snapshot = binding!.viewStore.getSnapshot();
    expect(snapshot.identity.incarnation).toBe(incarnation + 1);
    expect(snapshot.geometry?.identity.incarnation).toBe(incarnation + 1);
    expect(snapshot.version).toBe(128);
    expect(snapshot.workerSelection?.focus.offset).toBe(PASTE_PREFIX.length + 4);
  });
  expect(requests.filter(request => request.type === 'edit' && request.command.kind === 'replacePasteFragment')).toHaveLength(0);
  expect(reopened.text).toBe(`${PASTE_PREFIX}Bold`);
  expect(editor.onError).not.toHaveBeenCalled();
});

test('after a worker restart a new paste offers Paste Options again and the choice is applied by the replacement worker', async () => {
  const editor = await pasteOptionsSession();
  await editor.paste();
  await editor.offer();
  expect(requests.filter(request => request.type === 'checkpoint')).toHaveLength(0);
  const incarnation = binding!.viewStore.getSnapshot().identity.incarnation;
  act(() => { editor.first.onerror?.({ message: 'Worker crashed' } as ErrorEvent); });
  await waitFor(() => expect(workers).toHaveLength(2));
  const reopened = workers[1]!;
  await waitFor(() => {
    const snapshot = binding!.viewStore.getSnapshot();
    expect(snapshot.identity.incarnation).toBe(incarnation + 1);
    expect(snapshot.geometry?.identity.incarnation).toBe(incarnation + 1);
    expect(snapshot.version).toBe(128);
    expect(snapshot.workerSelection?.focus.offset).toBe(PASTE_PREFIX.length + 4);
  });
  expect(editor.first.terminate).toHaveBeenCalled();
  expect(binding!.viewStore.getRecovering?.()).toBe(false);
  editor.showCaret();
  await act(async () => { await new Promise<void>(resolve => setImmediate(resolve)); });
  expect(editor.control() !== null).toBe(false);
  expect(reopened.text).toBe(`${PASTE_PREFIX}Bold`);
  const bold: yrs.DocxClipboardFragment = { paragraphs: [{ text: 'Bold', runs: [{ text: 'Bold', format: { other: { bold: true } } }] }] };
  const html = clipboardHtml.clipboardFragmentHtml(bold);
  act(() => { fireEvent.paste(editor.textarea, { clipboardData: { getData: (type: string) => type === 'text/html' ? html : 'Bold' } }); });
  await waitFor(() => expect(reopened.text).toBe(`${PASTE_PREFIX}BoldBold`));
  await waitFor(() => {
    const snapshot = binding!.viewStore.getSnapshot();
    expect(snapshot.identity.incarnation).toBe(incarnation + 1);
    expect(snapshot.workerSelection?.focus.offset).toBe(PASTE_PREFIX.length + 8);
    expect((snapshot.geometry?.coversThroughSeq ?? -1) >= snapshot.throughSeq).toBe(true);
  });
  await act(async () => { await new Promise<void>(resolve => setImmediate(resolve)); });
  await editor.offer();
  const replacements = () => requests.filter(request => request.type === 'edit' && request.command.kind === 'replacePasteFragment');
  expect(replacements()).toHaveLength(0);
  act(() => { fireEvent.click(editor.control()!.querySelector('button')!); });
  const textOnly = () => Array.from(editor.control()?.querySelectorAll('[role="menuitemradio"]') ?? [])
    .find((item) => item.textContent?.includes('Keep Text Only'));
  await waitFor(() => expect(textOnly() !== undefined).toBe(true));
  act(() => { fireEvent.click(textOnly()!); });
  await waitFor(() => expect(reopened.text).toBe(`${PASTE_PREFIX}Bold<plain>Bold`));
  const sent = replacements();
  expect(sent).toHaveLength(1);
  const command = sent[0]!.type === 'edit' ? sent[0]!.command : null;
  expect(command?.incarnation).toBe(incarnation + 1);
  expect((command?.payload as { plain?: boolean }).plain).toBe(true);
  expect(editor.first.text).toBe(`${PASTE_PREFIX}Bold`);
  expect(binding!.viewStore.getRecovering?.()).toBe(false);
  expect(editor.onError).not.toHaveBeenCalled();
});

test('a recovered worker receives plugin reservations versioned to its own document', async () => {
  surface.mockRestore();
  realSurface = true;
  documentVersions = true;
  const original = sessionHook.usePeerlessEditSession;
  const hook = spyOn(sessionHook, 'usePeerlessEditSession').mockImplementation(options => {
    const result = original(options);
    if (result.binding) binding = result.binding;
    return result;
  });
  restorers.push(() => hook.mockRestore());
  const plugin = defineDocxPlugin({ id: 'gap', createState: () => null, reservations: (context) => ({
    version: context.snapshot.version, items: [{ id: 'gap', kind: 'block', side: 'before', height: 20,
      anchor: { kind: 'paragraph', paragraph: { kind: 'session', sessionId: 'session', story: 'body', paraId: 'a' } } }] }) });
  const onError = mock((_error: Error) => {});
  render(<DocxEditor {...peerlessProps} plugins={[plugin]} onError={onError} showToolbar={false} />);
  await waitFor(() => expect(binding).toBeDefined());
  const sent = () => requests.flatMap(request => request.type === 'edit' && request.command.kind === 'setRenderEnvironment'
    ? [{ replay: !!request.command.replay, version: (request.command.payload as yrs.DocxCommandPayloads['setRenderEnvironment']).reservations?.version }] : []);
  await waitFor(() => expect(sent().at(-1)).toEqual({ replay: false, version: 'worker-1-0' }));
  workers[0]!.outOfMemory = true;
  await act(async () => {
    const submitted = binding!.commands.submit({ kind: 'insertText', payload: { text: 'kept' } });
    if (submitted.status !== 'submitted') throw new Error('edit not submitted');
    expect((await submitted.ticket.ack).status).toBe('applied');
  });
  expect(workers).toHaveLength(2);
  await waitFor(() => expect(sent().at(-1)).toEqual({ replay: false, version: 'worker-2-4' }));
  expect(onError).not.toHaveBeenCalled();
});

for (const mode of ['suggesting', 'viewing'] as const) {
  test(`picture drag and resize recheck permission when the mode changes to ${mode} before drop`, async () => {
    const view = render(<DocxEditor {...peerlessProps} mode="editing" />);
    await waitFor(() => expect(binding).toBeDefined());
    const pictures = surface.mock.calls.at(-1)![0].pictures!;
    expect(pictures.canMove()).toBe(true);
    view.rerender(<DocxEditor {...peerlessProps} mode={mode} />);
    expect(pictures.canMove()).toBe(false);
    await act(async () => {
      pictures.move({ kind: 'moveObject', payload: { handle: 'picture', expectVersion: 'v1', hOffsetEmu: 95250, vOffsetEmu: 190500 } });
      pictures.move({ kind: 'moveEmbed', payload: { handle: 'picture', expectVersion: 'v1', drop: {
        page: { pageId: '1', pageIndex: 0 }, x: 120, y: 40, frameEpoch: 1, layoutRevision: 1,
        clickCount: 1, modifiers: { shift: false, alt: false, ctrl: false, meta: false },
      } } });
      pictures.resize({ kind: 'resizeObject', payload: { handle: 'picture', expectVersion: 'v1', widthEmu: 95250, heightEmu: 190500 } });
      await Promise.resolve();
    });
    expect(requests.filter(request => request.type === 'edit' && ['moveObject', 'moveEmbed', 'resizeObject'].includes(request.command.kind))).toHaveLength(0);
  });
}

test('collaboration disables inline picture moves and keeps floating moves available', async () => {
  render(<DocxEditor {...peerlessProps} mode="editing" collaboration={{ onReplica() {} }} />);
  await waitFor(() => expect(binding).toBeDefined());
  await act(async () => { await binding!.session.flush(); });
  const pictures = surface.mock.calls.at(-1)![0].pictures!;
  expect(pictures.canMove()).toBe(true);
  expect(pictures.canMoveInline()).toBe(false);
  await act(async () => { pictures.move({ kind: 'moveEmbed', payload: { handle: 'picture', expectVersion: 'v1', drop: {
    page: { pageId: '1', pageIndex: 0 }, x: 120, y: 40, frameEpoch: 1, layoutRevision: 1,
    clickCount: 1, modifiers: { shift: false, alt: false, ctrl: false, meta: false },
  } } }); });
  expect(requests.filter(request => request.type === 'edit' && request.command.kind === 'moveEmbed')).toHaveLength(0);
  await act(async () => { pictures.move({ kind: 'moveObject', payload: { handle: 'picture', expectVersion: 'v1', hOffsetEmu: 95250, vOffsetEmu: 190500 } }); });
  await waitFor(() => expect(requests.some(request => request.type === 'edit' && request.command.kind === 'moveObject')).toBe(true));
});

for (const refused of [false, true]) {
  test(`an inline picture move uses command admission with a basis, is sent once and reports refusal: ${refused}`, async () => {
    const onError = mock((_error: Error) => {});
    render(<DocxEditor {...peerlessProps} mode="editing" onError={onError} />);
    await waitFor(() => expect(binding).toBeDefined());
    await act(async () => { await binding!.session.flush(); });
    const pictures = surface.mock.calls.at(-1)![0].pictures!;
    const payload = { handle: 'picture', expectVersion: 'v1', drop: {
      page: { pageId: '1', pageIndex: 0 }, x: 120, y: 40, frameEpoch: 1, layoutRevision: 1,
      clickCount: 1, modifiers: { shift: false, alt: false, ctrl: false, meta: false },
    } };
    workers[0]!.refuseNextEdit = refused;
    await act(async () => { pictures.move({ kind: 'moveEmbed', payload }); });
    await waitFor(() => expect(requests.some(request => request.type === 'edit' && request.command.kind === 'moveEmbed')).toBe(true));
    const request = requests.find(request => request.type === 'edit' && request.command.kind === 'moveEmbed')!;
    if (request.type !== 'edit') throw new Error('move was not submitted');
    expect(request.command).toMatchObject({ kind: 'moveEmbed', payload,
      basis: { epoch: workers[0]!.initial!.epoch, version: workers[0]!.initial!.version } });
    await act(async () => { await binding!.session.flush(); });
    if (refused) await waitFor(() => expect(onError.mock.calls.map(([error]) => error.message)).toEqual(['stale-version']));
    else expect(onError).not.toHaveBeenCalled();
    expect(requests.filter(request => request.type === 'edit' && request.command.kind === 'moveEmbed')).toHaveLength(1);
  });
}

function stubSearchMatch(query: string) {
  const post = FakeWorker.prototype.postMessage;
  const spy = spyOn(FakeWorker.prototype, 'postMessage').mockImplementation(function (this: FakeWorker, message) {
    if (!('id' in message) || message.type !== 'documentRead' || message.read.kind !== 'searchText') return post.call(this, message);
    requests.push(message);
    const response = { id: message.id, ok: true, read: { version: 'worker-version', value: {
      matches: [{ story: 'body', paraId: 'a', start: 0, displayFrom: 1, displayTo: 1 + query.length }], carried: -1 } } };
    queueMicrotask(() => this.onmessage?.({ data: response } as MessageEvent<DocxEngineWorkerResponse>));
  });
  restorers.push(() => spy.mockRestore());
}

function settled<T>(promise: Promise<T>) {
  return promise.then(value => value, (error: Error) => error.message);
}

test('the worker editor searches after a strict mode remount', async () => {
  stubSearchMatch('Hello');
  const ref = createRef<DocxEditorRef>();
  render(<StrictMode><DocxEditor {...peerlessProps} ref={ref} /></StrictMode>);
  await waitFor(() => expect(binding).toBeDefined());
  let found!: Promise<unknown>;
  await act(async () => {
    found = settled(ref.current!.search('Hello'));
    await found;
  });
  await expect(found).resolves.toEqual(expect.objectContaining({ query: 'Hello', total: 1, current: 0 }));
});

test('the worker editor runs commands after a strict mode remount', async () => {
  const ref = createRef<DocxEditorRef>();
  render(<StrictMode><DocxEditor {...peerlessProps} ref={ref} /></StrictMode>);
  await waitFor(() => expect(binding).toBeDefined());
  let result: unknown;
  await act(async () => { result = await ref.current!.commands.execute('editingMode', { mode: 'viewing' }); });
  expect(result).toMatchObject({ ok: true });
  await waitFor(() => expect(binding!.admission.getSnapshot().readOnly).toBe(true));
  expect(requests.some(request => request.type === 'edit' && request.command.kind === 'setReadOnly' &&
    (request.command.payload as { readOnly: boolean }).readOnly)).toBe(true);
});

test('the worker editor applies typing after a strict mode remount', async () => {
  surface.mockRestore();
  realSurface = true;
  const original = sessionHook.usePeerlessEditSession;
  const hook = spyOn(sessionHook, 'usePeerlessEditSession').mockImplementation(options => {
    const result = original(options);
    if (result.binding) binding = result.binding;
    return result;
  });
  restorers.push(() => hook.mockRestore());
  const onDocumentChange = mock(() => {});
  render(<StrictMode><DocxEditor {...peerlessProps} onDocumentChange={onDocumentChange} showToolbar={false} /></StrictMode>);
  await waitFor(() => expect(binding).toBeDefined());
  await act(async () => {
    const submitted = binding!.commands.submit({ kind: 'insertText', payload: { text: 'x' } });
    if (submitted.status !== 'submitted') throw new Error(`edit not submitted: ${JSON.stringify(submitted)}`);
    expect((await submitted.ticket.ack).status).toBe('applied');
  });
  expect(workers.filter(worker => worker.initial).at(-1)!.text).toBe('x');
  await waitFor(() => expect(onDocumentChange).toHaveBeenCalledTimes(1));
});

test('the worker editor completes layout after a strict mode remount', async () => {
  const ref = createRef<DocxEditorRef>();
  render(<StrictMode><DocxEditor {...peerlessProps} ref={ref} /></StrictMode>);
  await waitFor(() => expect(binding).toBeDefined());
  const view = binding!.viewStore.getSnapshot();
  view.geometry = { identity: view.identity, coversThroughSeq: view.throughSeq, frameEpoch: 1, layoutRevision: 1,
    pages: [], caret: null, selectionRects: [] };
  let complete!: Promise<number | string>;
  await act(async () => {
    complete = settled(ref.current!.whenLayoutComplete({ timeoutMs: 2000 }));
    await complete;
  });
  await expect(complete).resolves.toBe(0);
});

test('the worker editor keeps a search listener registered before a strict mode remount', async () => {
  stubSearchMatch('Hello');
  const listener = mock((_state: unknown) => {});
  const editor = createRef<DocxEditorRef>() as { current: DocxEditorRef | null };
  let registered = false;
  const attach = (instance: DocxEditorRef | null) => {
    editor.current = instance ?? editor.current;
    if (instance && !registered) {
      registered = true;
      instance.onSearchChange(listener);
    }
  };
  render(<StrictMode><DocxEditor {...peerlessProps} ref={attach} /></StrictMode>);
  await waitFor(() => expect(binding).toBeDefined());
  expect(registered).toBe(true);
  let found!: Promise<unknown>;
  await act(async () => {
    found = settled(editor.current!.search('Hello'));
    await found;
  });
  expect(listener).toHaveBeenCalledWith(expect.objectContaining({ query: 'Hello', total: 1 }));
  await expect(found).resolves.toEqual(expect.objectContaining({ total: 1 }));
});

test('the worker editor keeps change listeners registered before a strict mode remount', async () => {
  surface.mockRestore();
  realSurface = true;
  const original = sessionHook.usePeerlessEditSession;
  const hook = spyOn(sessionHook, 'usePeerlessEditSession').mockImplementation(options => {
    const result = original(options);
    if (result.binding) binding = result.binding;
    return result;
  });
  restorers.push(() => hook.mockRestore());
  const documentListener = mock((_change: unknown) => {});
  const selectionListener = mock((_selection: unknown) => {});
  let registered = false;
  const attach = (instance: DocxEditorRef | null) => {
    if (instance && !registered) {
      registered = true;
      instance.onDocumentChange(documentListener);
      instance.onSelectionChange(selectionListener);
    }
  };
  render(<StrictMode><DocxEditor {...peerlessProps} ref={attach} showToolbar={false} /></StrictMode>);
  await waitFor(() => expect(binding).toBeDefined());
  expect(registered).toBe(true);
  await act(async () => {
    const edit = binding!.commands.submit({ kind: 'insertText', payload: { text: 'x' } });
    if (edit.status === 'submitted') await edit.ticket.ack;
    const at = { story: 'body', paraId: 'a', offset: 0 };
    const select = binding!.commands.submit({ kind: 'select', payload: { selection: { anchor: at, focus: at } } });
    if (select.status === 'submitted') await select.ticket.ack;
  });
  await waitFor(() => expect(documentListener).toHaveBeenCalledWith(expect.objectContaining({ version: expect.any(String) })));
  await waitFor(() => expect(selectionListener).toHaveBeenCalledWith(expect.objectContaining({ hasSelection: true })));
});

test('a real unmount of the worker editor releases it within one task', async () => {
  const ref = createRef<DocxEditorRef>();
  const view = render(<DocxEditor {...peerlessProps} ref={ref} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const editor = ref.current!;
  holdInitial = true;
  let outcome = 'pending';
  act(() => { editor.loadDocumentBuffer(Uint8Array.of(8, 9)).catch((error: Error) => { outcome = error.message; }); });
  await waitFor(() => expect(requests.filter(({ type }) => type === 'commandInit')).toHaveLength(2));
  view.unmount();
  await Promise.resolve();
  expect(outcome).toBe('pending');
  await act(async () => { await new Promise<void>(resolve => setTimeout(resolve, 0)); });
  expect(outcome).toBe('Editor was closed');
  await expect(editor.commands.execute('editingMode', { mode: 'viewing' })).resolves
    .toMatchObject({ ok: false, failure: { code: 'editor-unavailable' } });
  await waitFor(() => expect(workers.at(-1)!.terminate).toHaveBeenCalled());
});

test('a plain mount opens the document once', async () => {
  const view = render(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  await act(async () => { await new Promise<void>(resolve => setTimeout(resolve, 0)); });
  expect(workers).toHaveLength(1);
  expect(requests.filter(({ type }) => type === 'openSource')).toHaveLength(1);
  expect(requests.filter(({ type }) => type === 'commandInit')).toHaveLength(1);
});

function focusPanelPlugin(id: string) {
  const seen: { context?: DocxPluginContext<null> } = {};
  const plugin = defineDocxPlugin<null>({ id, createState: () => null, panel: {
    title: 'Focus', placement: 'right', render: (props) => { seen.context = props.context; return <button data-testid={`${id}-button`} />; },
  } });
  return { plugin, seen };
}

function attachDocumentInput(root: HTMLElement) {
  const input = document.createElement('textarea');
  input.className = 'paged-editor__input';
  root.append(input);
  surface.mock.calls.at(-1)![0].inputRef!.current = input;
  return input;
}

test('worker plugins see the document input focus apart from focus in other editor UI', async () => {
  const { plugin, seen } = focusPanelPlugin('input-focus');
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} plugins={[plugin]} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const editorSurface = view.getByTestId('docx-worker-paged-editor');
  editorSurface.setAttribute('data-docx-worker-editor', 'true');
  const input = attachDocumentInput(editorSurface);
  const control = document.createElement('button');
  editorSurface.append(control);
  await waitFor(() => expect(seen.context).toBeDefined());
  expect(seen.context!.snapshot.inputFocused).toBe(false);
  await act(async () => { input.focus(); });
  await waitFor(() => expect(seen.context!.snapshot).toMatchObject({ focused: true, inputFocused: true }));
  await act(async () => { control.focus(); });
  await waitFor(() => expect(seen.context!.snapshot).toMatchObject({ focused: true, inputFocused: false }));
  await act(async () => { input.focus(); });
  await waitFor(() => expect(seen.context!.snapshot.inputFocused).toBe(true));
  await act(async () => { view.getByTestId('input-focus-button').focus(); });
  await waitFor(() => expect(seen.context!.snapshot).toMatchObject({ focused: false, inputFocused: false }));
});

test('focusDocument from a worker plugin focuses its editor’s own input and refuses while an editor dialog is open', async () => {
  const { plugin, seen } = focusPanelPlugin('focus-probe');
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} plugins={[plugin]} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const editorSurface = view.getByTestId('docx-worker-paged-editor');
  const decoy = document.createElement('textarea');
  decoy.className = 'paged-editor__input';
  editorSurface.append(decoy);
  const input = attachDocumentInput(editorSurface);
  const button = await waitFor(() => view.getByTestId('focus-probe-button'));
  const dialog = document.createElement('div');
  dialog.setAttribute('role', 'dialog');
  editorSurface.append(dialog);
  button.focus();
  expect(seen.context!.focusDocument()).toMatchObject({ ok: false, failure: { code: 'unsupported-policy' } });
  expect(document.activeElement).toBe(button);
  dialog.remove();
  expect(seen.context!.focusDocument()).toEqual({ ok: true });
  expect(document.activeElement).toBe(input);
});

test('a worker editor without plugins tracks no focus and commits nothing when its input takes focus', async () => {
  const track = spyOn(focusTracker, 'trackFocus');
  restorers.push(() => track.mockRestore());
  for (const plugins of [undefined, []]) {
    let commits = 0;
    const view = render(<Profiler id="editor" onRender={() => { commits += 1; }}>
      <DocxEditor {...peerlessProps} showToolbar={false} plugins={plugins} />
    </Profiler>);
    await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
    const input = attachDocumentInput(view.getByTestId('docx-worker-paged-editor'));
    await act(async () => { await new Promise<void>((resolve) => setTimeout(resolve, 0)); });
    const settled = commits;
    await act(async () => { input.focus(); });
    await act(async () => { input.blur(); });
    await act(async () => { await new Promise<void>((resolve) => setTimeout(resolve, 0)); });
    expect(commits).toBe(settled);
    expect(track).not.toHaveBeenCalled();
    view.unmount();
  }
  const { plugin } = focusPanelPlugin('tracked');
  const view = render(<DocxEditor {...peerlessProps} showToolbar={false} plugins={[plugin]} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const input = attachDocumentInput(view.getByTestId('docx-worker-paged-editor'));
  expect(track.mock.calls.some(([roots]) => roots().includes(input))).toBe(true);
});

test('worker initializes with Word tracked changes and resets the appearance in place', async () => {
  const view = render(<DocxEditor {...peerlessProps} trackedChanges={{ appearance: 'word' }} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const opened = requests.find((request) => request.type === 'commandInit');
  if (opened?.type !== 'commandInit') throw new Error('Worker did not initialize');
  expect(JSON.parse(opened.request.layoutInput).renderEnv.trackedChangeAppearance).toBe('word');

  view.rerender(<DocxEditor {...peerlessProps} />);
  await waitFor(() => expect(requests.find((request) =>
    request.type === 'edit' && request.command.kind === 'setRenderEnvironment'
  )).toMatchObject({ command: { payload: { trackedChangeAppearance: 'default' } } }));
  expect(requests.filter((request) => request.type === 'openSource')).toHaveLength(1);
});

test('worker keeps sending the default appearance after a refused reset from Word', async () => {
  const onError = mock(() => {});
  const view = render(<DocxEditor {...peerlessProps} onError={onError} />);
  await waitFor(() => expect(view.getByTestId('docx-worker-paged-editor').dataset.opened).toBe('true'));
  const opened = requests.find((request) => request.type === 'commandInit');
  if (opened?.type !== 'commandInit') throw new Error('Worker did not initialize');
  expect(JSON.parse(opened.request.layoutInput).renderEnv).not.toHaveProperty('trackedChangeAppearance');
  const appearances = () => requests.flatMap(request => {
    if (request.type !== 'edit' || request.command.kind !== 'setRenderEnvironment') return [];
    const payload = request.command.payload as yrs.DocxCommandPayloads['setRenderEnvironment'] &
      { trackedChangeAppearance?: 'word' | 'default' };
    return [payload.trackedChangeAppearance];
  });

  view.rerender(<DocxEditor {...peerlessProps} showHiddenText onError={onError} />);
  await waitFor(() => expect(appearances()).toEqual([undefined]));
  view.rerender(<DocxEditor {...peerlessProps} showHiddenText trackedChanges={{ appearance: 'word' }} onError={onError} />);
  await waitFor(() => expect(appearances()).toEqual([undefined, 'word']));
  workers[0]!.refuseNextEdit = true;
  view.rerender(<DocxEditor {...peerlessProps} showHiddenText onError={onError} />);
  await waitFor(() => expect(onError).toHaveBeenCalledWith(
    expect.objectContaining({ message: 'DOCX render environment was rejected: stale-version' }), { recoverable: true },
  ));
  expect(appearances()).toEqual([undefined, 'word', 'default']);
  view.rerender(<DocxEditor {...peerlessProps} onError={onError} />);
  await waitFor(() => expect(appearances()).toEqual([undefined, 'word', 'default', 'default']));
});

describe('FontOptionsPeerlessDocxEditor', () => {
  const changeWarning = 'DocxEditor font props changed after the document opened; the change applies at the next open through props.';
  const openCount = () => requests.filter(request => request.type === 'openSource').length;
  const commandInitCount = () => requests.filter(request => request.type === 'commandInit').length;
  const provider = (): FontProvider => ({
    resolve: mock(() => undefined),
    resolveFamily: () => undefined,
    resolveScriptFallback: () => undefined,
    resolveLastResort: () => async () => Uint8Array.of(1).buffer,
  });
  const appBytes = Uint8Array.of(1, 2, 3);

  async function settleFonts() {
    await act(async () => { await new Promise<void>(resolve => setTimeout(resolve, 50)); });
  }

  function observeFonts() {
    const warn = spyOn(console, 'warn').mockImplementation(() => {});
    const fetch = spyOnFontFetch(async () => new Response(appBytes));
    const measure = spyOn(measurement, 'createRustMeasureSource').mockImplementation(({ engine }) => {
      let faces: utils.EmbeddedFontFace[] = [];
      let chains: Record<string, number[]> = {};
      return {
        setCompat() {}, setEmbeddedFaces(_embedded, appFaces = []) { faces = appFaces; },
        async prepareFontRequirements(requirements) {
          chains = Object.fromEntries(requirements.map(({ key, family, bold, italic }) => [key, faces
            .filter(face => face.family === family && (face.weight === 'bold') === bold && (face.style === 'italic') === italic)
            .map(face => engine.registerFont(new Uint8Array(face.data), { family, bold, italic }))]));
          return true;
        },
        measurementConfigForRequirements: () => ({ fontChains: chains, defaults: { fontFamily: 'Calibri', fontSize: 11 },
          compat: { noLeading: false, doNotExpandShiftReturn: false }, authoritativeShaping: true }),
        coverageCheck: () => () => true, clear() {},
      };
    });
    const environments: yrs.DocxCommandPayloads['setFontEnvironment'][] = [];
    const post = FakeWorker.prototype.postMessage;
    const worker = spyOn(FakeWorker.prototype, 'postMessage').mockImplementation(function (this: FakeWorker, message) {
      if ('id' in message && message.type === 'edit' && message.command.kind === 'setFontEnvironment') {
        environments.push(structuredClone(message.command.payload as yrs.DocxCommandPayloads['setFontEnvironment']));
      }
      post.call(this, message);
    });
    restorers.push(() => warn.mockRestore(), () => fetch.mockRestore(), () => measure.mockRestore(), () => worker.mockRestore());
    return { warn, fetch, measure, environments };
  }

  afterEach(async () => {
    const { resetFontOptionsForTests } = await import('@betteroffice/fonts/options');
    resetFontOptionsForTests();
  });

  test('50 parent renders with inline font definitions and providers keep a single open', async () => {
    const { configureFonts } = await import('@betteroffice/fonts/options');
    configureFonts({ fontLoading: 'preload' });
    const { environments, fetch, measure } = observeFonts();
    const providers: FontProvider[] = [];
    function Parent({ revision }: { revision: number }) {
      const inlineProvider = provider();
      providers.push(inlineProvider);
      return <DocxEditor {...peerlessProps} documentName={String(revision)}
        fontSource={inlineProvider} fonts={[{ family: 'App Sans', src: '/app.ttf' }]} />;
    }

    const view = render(<Parent revision={0} />);
    await waitFor(() => expect(environments).toHaveLength(1));
    for (let revision = 1; revision <= 50; revision++) view.rerender(<Parent revision={revision} />);
    await settleFonts();
    expect(openCount()).toBe(1);
    expect(commandInitCount()).toBe(1);
    expect(fetch).toHaveBeenCalledTimes(1);
    expect(environments).toHaveLength(1);
    const selected = measure.mock.calls[0]?.[0].bundled;
    expect(selected).toBeFunction();
    expect(measure.mock.calls.every(([{ bundled }]) => bundled === selected)).toBe(true);
    const prepared = await (selected as unknown as () => Promise<FontProvider>)();
    prepared.resolve('Unconfigured Family', false, false);
    expect(providers[0]!.resolve).toHaveBeenCalledTimes(1);
    expect(providers.at(-1)!.resolve).not.toHaveBeenCalled();
  });

  test('a suspended fontSource transition leaves the first open in flight', async () => {
    const { PeerlessDocxEditor: FontOptionsPeerlessDocxEditor } = await import('./FontOptionsPeerlessDocxEditor');
    const { measure, warn } = observeFonts();
    holdInitial = true;
    const original = provider();
    const replacement = provider();
    const pending = new Promise<never>(() => {});
    const suspended = mock(() => {});
    let changeSource!: () => void;

    function Suspend({ changing }: { changing: boolean }) {
      if (changing) { suspended(); throw pending; }
      return null;
    }
    function Parent() {
      const [changing, setChanging] = useState(false);
      changeSource = () => startTransition(() => setChanging(true));
      return <Suspense fallback={<span>Suspended</span>}>
        <FontOptionsPeerlessDocxEditor {...peerlessProps} fontSource={changing ? replacement : original} />
        <Suspend changing={changing} />
      </Suspense>;
    }

    render(<Parent />);
    await waitFor(() => expect(workers[0]?.pendingReplies).toHaveLength(1));
    expect(binding).toBeUndefined();
    await act(async () => { changeSource(); });
    await waitFor(() => expect(suspended).toHaveBeenCalled());
    await act(async () => workers[0]!.onmessage?.({ data: workers[0]!.pendingReplies.shift()! } as MessageEvent<DocxEngineWorkerResponse>));
    await waitFor(() => expect(binding).toBeDefined());
    expect(openCount()).toBe(1);
    expect(commandInitCount()).toBe(1);
    expect(measure.mock.calls.length).toBeGreaterThan(0);
    for (const [{ bundled }] of measure.mock.calls) bundled?.resolve('App Sans', false, false);
    expect(original.resolve).toHaveBeenCalledTimes(measure.mock.calls.length);
    expect(replacement.resolve).not.toHaveBeenCalled();
    expect(warn).not.toHaveBeenCalled();
  });

  test('changing fontSource after open warns once and keeps the selected provider', async () => {
    const { fetch, measure, warn } = observeFonts();
    const original = provider();
    const replacement = provider();
    const fonts = [{ family: 'App Sans', src: new URL('https://fonts.example/app.ttf') }];
    const view = render(<DocxEditor {...peerlessProps} fontSource={original} fonts={fonts} />);
    await waitFor(() => expect(fetch).toHaveBeenCalledTimes(1));
    await waitFor(() => expect(binding).toBeDefined());
    view.rerender(<DocxEditor {...peerlessProps} fontSource={replacement} fonts={fonts} />);
    await act(async () => {});
    expect(warn.mock.calls).toEqual([[changeWarning]]);
    expect(fetch).toHaveBeenCalledTimes(1);
    expect(fetch.mock.calls[0]?.[0]).toBe(String(fonts[0]!.src));
    expect(measure.mock.calls.length).toBeGreaterThan(0);
    for (const [{ bundled }] of measure.mock.calls) bundled?.resolve('App Sans', false, false);
    expect(original.resolve).toHaveBeenCalledTimes(measure.mock.calls.length);
    expect(replacement.resolve).not.toHaveBeenCalled();
    expect(openCount()).toBe(1);
    expect(commandInitCount()).toBe(1);
  });

  test('a deprecated font provider used alone refreshes the open document', async () => {
    const { environments, measure, warn } = observeFonts();
    const view = render(<DocxEditor {...peerlessProps} />);
    await waitFor(() => expect(binding).toBeDefined());
    await act(async () => {});
    const before = environments.length;
    const measurementFontProvider = { resolve: () => undefined };
    view.rerender(<DocxEditor {...peerlessProps} measurementFontProvider={measurementFontProvider} />);
    await waitFor(() => expect(environments).toHaveLength(before + 1));
    expect(measure.mock.calls.at(-1)?.[0].bundled).toBe(measurementFontProvider);
    expect(warn).not.toHaveBeenCalled();
    expect(openCount()).toBe(1);
  });

  test('deprecated font props combined with a new font prop are read when a document opens', async () => {
    const { environments, measure, warn } = observeFonts();
    const first = { resolve: () => undefined };
    const next = { resolve: () => undefined };
    const view = render(<DocxEditor {...peerlessProps} fontLoading="on-demand" measurementFontProvider={first} preloadFontScripts={['arabic']} />);
    await waitFor(() => expect(binding).toBeDefined());
    await act(async () => {});
    const before = environments.length;
    view.rerender(<DocxEditor {...peerlessProps} fontLoading="on-demand" measurementFontProvider={next} preloadFontScripts={['hebrew']} />);
    await act(async () => {});
    expect(environments).toHaveLength(before);
    expect(measure.mock.calls.every(([options]) => options.bundled === first)).toBe(true);
    expect(openCount()).toBe(1);

    view.rerender(<DocxEditor documentBuffer={Uint8Array.of(4, 5, 6)} fontLoading="on-demand" measurementFontProvider={next} preloadFontScripts={['hebrew']} />);
    await waitFor(() => expect(measure.mock.calls.at(-1)?.[0].bundled).toBe(next));
    expect(openCount()).toBe(2);
    expect(warn.mock.calls.flat()).not.toContain(changeWarning);
  });

  test('a provider from configureFonts and string weights both work at open', async () => {
    const { configureFonts } = await import('@betteroffice/fonts/options');
    const { environments, measure } = observeFonts();
    const configured = provider();
    configureFonts({ fontSource: configured });
    const onError = mock(() => {});
    render(<DocxEditor {...peerlessProps} onError={onError} fonts={[{ family: 'App Sans', src: '/bold.ttf', weight: '700' }]} />);
    await waitFor(() => expect(environments.at(-1)?.faces).toMatchObject([{ weight: 'bold', style: 'normal' }]));
    expect(measure.mock.calls.at(-1)?.[0].bundled).toBe(configured);
    expect(onError).not.toHaveBeenCalled();
  });

  test('configureFonts changes apply on the next open without warning or remounting', async () => {
    const { configureFonts } = await import('@betteroffice/fonts/options');
    const { environments, fetch, warn } = observeFonts();
    const ref = createRef<DocxEditorRef>();
    const view = render(<DocxEditor {...peerlessProps} ref={ref} />);
    await waitFor(() => expect(binding).toBeDefined());
    const editor = ref.current;
    configureFonts({ fonts: [{ family: 'App Sans', src: '/configured.ttf' }] });
    view.rerender(<DocxEditor {...peerlessProps} ref={ref} documentName="Renamed" />);
    view.rerender(<DocxEditor {...peerlessProps} ref={ref} documentName="Renamed again" />);
    await act(async () => {});
    expect(openCount()).toBe(1);
    expect(fetch).not.toHaveBeenCalled();

    const nextDocument = Uint8Array.of(4, 5, 6);
    view.rerender(<DocxEditor documentBuffer={nextDocument} ref={ref} />);
    await waitFor(() => expect(environments.at(-1)?.faces[0]?.family).toBe('App Sans'));
    expect(openCount()).toBe(2);
    expect(commandInitCount()).toBe(2);
    expect(fetch.mock.calls.map(([url]) => url)).toEqual(['/configured.ttf']);
    expect(ref.current).toBe(editor);
    configureFonts({ fonts: [{ family: 'Other Sans', src: '/other.ttf' }] });
    view.rerender(<DocxEditor documentBuffer={nextDocument} ref={ref} documentName="Renamed again" />);
    await act(async () => {});
    expect(openCount()).toBe(2);
    expect(fetch).toHaveBeenCalledTimes(1);
    expect(warn).not.toHaveBeenCalled();
  });

  test('successive fontLoading changes warn once without any new request', async () => {
    const { fetch, warn } = observeFonts();
    const fonts = [{ family: 'App Sans', src: '/app.ttf' }];
    const view = render(<DocxEditor {...peerlessProps} fontLoading="on-demand" fonts={fonts} />);
    await waitFor(() => expect(fetch).toHaveBeenCalledTimes(1));
    await waitFor(() => expect(binding).toBeDefined());
    view.rerender(<DocxEditor {...peerlessProps} fontLoading="preload" fonts={fonts} />);
    expect(warn.mock.calls).toEqual([[changeWarning]]);
    view.rerender(<DocxEditor {...peerlessProps} fonts={fonts} />);
    await act(async () => {});
    expect(warn.mock.calls).toEqual([[changeWarning]]);
    expect(fetch).toHaveBeenCalledTimes(1);
    expect(openCount()).toBe(1);
  });

  test('legacy string-weight fonts refresh live without warning when supplied alone', async () => {
    const { environments, fetch, warn } = observeFonts();
    const view = render(<DocxEditor {...peerlessProps} fonts={[{ family: 'App Sans', src: '/regular.ttf', weight: '400' }]} />);
    await waitFor(() => expect(environments[0]?.faces).toMatchObject([{ weight: 'normal', style: 'normal' }]));
    view.rerender(<DocxEditor {...peerlessProps} fonts={[{ family: 'App Sans', src: '/bold.ttf', weight: '700' }]} />);
    await waitFor(() => expect(environments[1]?.faces).toMatchObject([{ weight: 'bold', style: 'normal' }]));
    expect(fetch.mock.calls.map(([url]) => url)).toEqual(['/regular.ttf', '/bold.ttf']);
    expect(warn).not.toHaveBeenCalled();
    expect(openCount()).toBe(1);
  });

  test('data-only fonts supply copied bytes without a fetch when supplied alone', async () => {
    const { environments, fetch, warn } = observeFonts();
    const data = Uint8Array.of(0, 1, 2, 3, 0).subarray(1, 4);
    render(<DocxEditor {...peerlessProps} fonts={[{ family: 'App Sans', data, weight: 'bold', style: 'italic' }]} />);
    await waitFor(() => expect(environments[0]?.faces).toEqual([
      { family: 'App Sans', data: appBytes, weight: 'bold', style: 'italic' },
    ]));
    expect(environments[0]!.chains['app sans|1|1']).toEqual([0]);
    expect(fetch).not.toHaveBeenCalled();
    expect(warn).not.toHaveBeenCalled();
    expect(openCount()).toBe(1);
  });

  test('fonts alone refresh for a new buffer and ignore a new inline array with the same buffer', async () => {
    const { environments, fetch, warn } = observeFonts();
    const data = appBytes.slice().buffer;
    const view = render(<DocxEditor {...peerlessProps} fonts={[{ family: 'App Sans', data }]} />);
    await waitFor(() => expect(environments).toHaveLength(1));

    view.rerender(<DocxEditor {...peerlessProps} fonts={[{ family: 'App Sans', data }]} />);
    await settleFonts();
    expect(environments).toHaveLength(1);

    view.rerender(<DocxEditor {...peerlessProps} fonts={[{ family: 'App Sans', data: data.slice(0) }]} />);
    await waitFor(() => expect(environments).toHaveLength(2));
    expect(environments[1]?.faces).toMatchObject([{ family: 'App Sans', data: appBytes }]);
    expect(fetch).not.toHaveBeenCalled();
    expect(warn).not.toHaveBeenCalled();
    expect(openCount()).toBe(1);
  });

  test('Google fonts report UnsupportedSource through onError and the editor still opens', async () => {
    const { FontOptionsError } = await import('@betteroffice/fonts/options');
    observeFonts();
    const onError = mock((_error: Error, _info?: DocxErrorInfo) => {});
    render(<DocxEditor {...peerlessProps} fontSource="google" onError={onError} />);
    await waitFor(() => expect(binding).toBeDefined());
    expect(onError).toHaveBeenCalledTimes(1);
    expect(onError.mock.calls[0]?.[0]).toBeInstanceOf(FontOptionsError);
    expect(onError.mock.calls[0]?.[0]).toMatchObject({ code: 'UnsupportedSource' });
    expect(onError.mock.calls[0]?.[1]).toEqual({ recoverable: true });
    expect(openCount()).toBe(1);
  });

  test('invalid options fail the open through onError and a new source can open', async () => {
    const { FontOptionsError } = await import('@betteroffice/fonts/options');
    observeFonts();
    const onError = mock((_error: Error) => {});
    const view = render(<DocxEditor {...peerlessProps} fontSource={{ bundled: { profile: 'lean' } }} onError={onError} />);
    await waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
    expect(onError.mock.calls[0]?.[0]).toBeInstanceOf(FontOptionsError);
    expect(onError.mock.calls[0]?.[0]).toMatchObject({ code: 'UnsupportedProfile' });
    expect(openCount()).toBe(0);
    view.rerender(<DocxEditor {...peerlessProps} fontSource="bundled" onError={onError} />);
    await act(async () => {});
    expect(onError).toHaveBeenCalledTimes(1);
    expect(openCount()).toBe(0);
    view.rerender(<DocxEditor documentBuffer={Uint8Array.of(2, 3, 4)} fontSource="bundled" onError={onError} />);
    await waitFor(() => expect(binding).toBeDefined());
    expect(openCount()).toBe(1);
  });
});
