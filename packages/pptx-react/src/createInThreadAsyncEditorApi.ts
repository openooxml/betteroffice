import { PRESENTATION_COMMAND_MUTATIONS, prepareCommandOperation, type PresentationCommandMutation } from '@betteroffice/pptx/worker';
import type { PptxFontFace } from '@betteroffice/pptx';
import type { PptxAsyncCollaborationOptions, PptxContentCollaborationOptions, PptxEditorApi } from './PptxEditor';
import { checkProposalPictureMedia } from './worker/peerlessObjectCommands';
import { PptxCommandAdmissionError } from './commands/createPptxCommandStore';
import type { PptxAsyncEditorApi, PptxAsyncEditorAccess } from './worker/createPeerlessEditorApi';

/** Without a clientId, each opened handle generates its own. */
export function asyncCollaboration(options?: PptxAsyncCollaborationOptions): PptxContentCollaborationOptions | undefined {
  if (!options) return;
  const { onReplica, ...rest } = options;
  return { ...rest, onReplica: (replica) => onReplica?.(replica ? {
    clientId: replica.clientId,
    encodeStateVector: async () => replica.encodeStateVector(),
    encodeStateAsUpdate: async (vector) => replica.encodeStateAsUpdate(vector),
    applyUpdate: async (update) => replica.applyUpdate(update),
    onUpdate: (listener) => replica.onUpdate(listener),
  } : null) };
}

export function createInThreadAsyncEditorApi(api: PptxEditorApi, readOnly: () => boolean,
  saved?: (bytes: Uint8Array) => void): PptxAsyncEditorApi {
  const handle = api.handle;
  async function read<T>(operation: () => T): Promise<T> {
    await api.flushPendingInput();
    return operation();
  }
  function requireWritable(): void {
    if (readOnly()) throw new PptxCommandAdmissionError('read-only');
  }
  const mutate = (mutation: PresentationCommandMutation) => read(() => {
    requireWritable();
    checkProposalPictureMedia(mutation);
    const operation = prepareCommandOperation(handle, mutation);
    if (!operation) throw new PptxCommandAdmissionError('invalid-arguments');
    handle.addUndoBoundary();
    const value = operation();
    handle.addUndoBoundary();
    api.refresh();
    return value;
  });
  const accessMethods = ['snapshot', 'story', 'searchText', 'listProposals', 'comments', 'previewProposal',
    'layoutSlide', 'layoutProposalSlide', 'layoutProposalDiffSlide', 'layoutProposalDiffSlideById', 'proposalSlideStrip', 'encodeStateVector', 'encodeStateAsUpdate',
    'exportStructured', 'exportMarkdown'] as const;
  const operations = Object.fromEntries(accessMethods.map((method) => [
    method, (...args: unknown[]) => read(() => Reflect.apply(handle[method], handle, args)),
  ]));
  const mutations = Object.fromEntries(PRESENTATION_COMMAND_MUTATIONS.map((method) => [
    method, (...args: unknown[]) => mutate({ method, args } as PresentationCommandMutation),
  ]));
  const register = (face: PptxFontFace, fallback: boolean) => read(() => {
    requireWritable();
    if (typeof face?.family === 'string' && !/[^\s\u0085]/u.test(face.family)) {
      throw new PptxCommandAdmissionError('invalid-arguments');
    }
    let id: number;
    try { id = fallback ? handle.registerFallbackFont(face) : handle.registerFont(face); }
    catch (error) {
      const cause = error instanceof Error && 'cause' in error ? error.cause : undefined;
      if (typeof cause === 'string' && (cause.startsWith('font error: font parse error: ') ||
        /^font error: font is missing required table (head|hhea|OS\/2)$/.test(cause))) {
        throw new PptxCommandAdmissionError('invalid-arguments');
      }
      throw error;
    }
    api.refresh();
    return id;
  });
  const access = Object.freeze({ ...operations, ...mutations,
    version: api.version, readContent: api.readContent, findText: api.findText,
    validateEdits: api.validateEdits, applyEdits: api.applyEdits,
    registerFont: (face: PptxFontFace) => register(face, false),
    registerFallbackFont: (face: PptxFontFace) => register(face, true),
  }) as PptxAsyncEditorAccess;
  const navigate = (slide: number) => read(() => api.goToSlide(slide));
  const save = () => read(() => { const bytes = api.save(); saved?.(bytes); return bytes; });
  return {
    commands: api.commands,
    get hydrated() { return true; },
    failure: undefined,
    whenHydrated: api.flushPendingInput,
    handleAsync: () => read(() => access),
    save,
    saveAsync: save,
    recoverySave: () => read(() => ({ bytes: api.save(), recovery: true as const, throughSeq: 0, version: handle.version() })),
    flushPendingInput: api.flushPendingInput,
    version: api.version,
    readContent: api.readContent,
    findText: api.findText,
    exportStructured: access.exportStructured,
    exportMarkdown: access.exportMarkdown,
    validateEdits: api.validateEdits,
    applyEdits: api.applyEdits,
    getPositionAtPoint: (x, y) => read(() => api.getPositionAtPoint(x, y)),
    clearSelection: () => read(api.clearSelection),
    selectText: (target) => read(() => api.selectText(target)),
    goToSlide: navigate,
    goToSlideAsync: navigate,
    refresh: () => read(api.refresh),
    refreshProposals: () => read(api.refreshProposals),
    focus: api.focus,
  };
}
