import { PRESENTATION_COMMAND_ACCESS_METHODS, PRESENTATION_COMMAND_MUTATIONS, prepareCommandOperation, presentationMetadata, type PresentationCommandMutation } from '@betteroffice/pptx/worker';
import { isDirectMutation, prepareDirectMutation } from '../../../shared/pptxCommandArguments';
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

export function createInThreadAsyncEditorApi(api: PptxEditorApi, readOnly: () => boolean, requireActive: () => void,
  saved?: (bytes: Uint8Array) => void): PptxAsyncEditorApi {
  const handle = api.handle;
  async function read<T>(operation: () => T | PromiseLike<T>): Promise<T> {
    await api.flushPendingInput();
    return operation();
  }
  function requireWritable(): void {
    if (readOnly()) throw new PptxCommandAdmissionError('read-only');
  }
  const mutate = async (mutation: PresentationCommandMutation) => {
    const direct = isDirectMutation(mutation.method);
    if (direct) {
      requireActive();
      requireWritable();
    }
    const prepared = prepareDirectMutation(mutation) ?? mutation;
    return read(() => {
      if (direct) requireActive();
      requireWritable();
      checkProposalPictureMedia(prepared);
      if (prepared.method === 'addPicture' || prepared.method === 'addTextBox' || prepared.method === 'addShape' ||
          prepared.method === 'addLine' || prepared.method === 'setSlideLayout') {
        const [slideId] = prepared.args;
        if (typeof slideId === 'string' && !presentationMetadata(handle).slides.some((slide) => slide.id === slideId)) {
          throw new PptxCommandAdmissionError('target-changed');
        }
      }
      const operation = prepareCommandOperation(handle, prepared);
      if (!operation) throw new PptxCommandAdmissionError('invalid-arguments');
      handle.addUndoBoundary();
      const result = operation();
      handle.addUndoBoundary();
      api.refresh();
      return result;
    });
  };
  const operations = Object.fromEntries(PRESENTATION_COMMAND_ACCESS_METHODS.map((method) => [
    method, (...args: unknown[]) => read(() => Reflect.apply(handle[method], handle, args)),
  ])) as Pick<PptxAsyncEditorAccess, (typeof PRESENTATION_COMMAND_ACCESS_METHODS)[number]>;
  const mutations = Object.fromEntries(PRESENTATION_COMMAND_MUTATIONS.map((method) => [
    method, (...args: unknown[]) => mutate({ method, args } as PresentationCommandMutation),
  ])) as Pick<PptxAsyncEditorAccess, (typeof PRESENTATION_COMMAND_MUTATIONS)[number]>;
  const register = (face: PptxFontFace, fallback: boolean) => read(() => {
    requireWritable();
    if (typeof face?.family === 'string' && !/[^\s\u0085]/u.test(face.family)) {
      throw new PptxCommandAdmissionError('invalid-arguments');
    }
    const id = fallback ? handle.registerFallbackFont(face) : handle.registerFont(face);
    api.refresh();
    return id;
  });
  const access: PptxAsyncEditorAccess = Object.freeze({ ...operations, ...mutations,
    version: api.version, readContent: api.readContent, findText: api.findText,
    validateEdits: api.validateEdits, applyEdits: api.applyEdits,
    renderPng: (...args: Parameters<PptxAsyncEditorAccess['renderPng']>) => read(() => handle.renderPng(...args)),
    registerFont: (face: PptxFontFace) => register(face, false),
    registerFallbackFont: (face: PptxFontFace) => register(face, true),
  });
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
