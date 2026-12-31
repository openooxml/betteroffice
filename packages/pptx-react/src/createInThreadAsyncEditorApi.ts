import { PRESENTATION_COMMAND_ACCESS_METHODS, PRESENTATION_COMMAND_MUTATIONS, prepareCommandOperation, type PresentationCommandMutation } from '@betteroffice/pptx/worker';
import { isDirectMutation, prepareDirectMutation } from '@betteroffice/shared/pptxCommandArguments';
import type { PptxFontFace, SavePresentationOptions } from '@betteroffice/pptx';
import type { PptxAsyncCollaborationOptions, PptxContentCollaborationOptions, PptxEditorApi } from './PptxEditor';
import { guardedSaves } from './guardedSaves';
import { checkProposalPictureMedia, copyExportFaceBytes, proposalSnapshot, proposeChanges } from './worker/peerlessObjectCommands';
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
  async function read<T>(operation: () => T | PromiseLike<T>): Promise<T> {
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
  const mutateDirect = async (mutation: PresentationCommandMutation) => {
    requireWritable();
    return mutate(prepareDirectMutation(mutation)!);
  };
  const methods = PRESENTATION_COMMAND_ACCESS_METHODS.filter((method) => method !== 'replaceExportFace');
  const operations = Object.fromEntries(methods.map((method) => [
    method, (...args: unknown[]) => read(() => Reflect.apply(handle[method], handle, args)),
  ])) as Pick<PptxAsyncEditorAccess, (typeof methods)[number]>;
  const mutations = Object.fromEntries(PRESENTATION_COMMAND_MUTATIONS.map((method) => isDirectMutation(method) ? [
    method, (...args: unknown[]) => mutateDirect({ method, args } as PresentationCommandMutation),
  ] : [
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
    replaceExportFace: async (family: string, bytes: Uint8Array) => {
      const snapshot = copyExportFaceBytes(bytes);
      return read(() => handle.replaceExportFace(family, snapshot));
    },
    renderPng: (...args: Parameters<PptxAsyncEditorAccess['renderPng']>) => read(() => handle.renderPng(...args)),
    registerFont: (face: PptxFontFace) => register(face, false),
    registerFallbackFont: (face: PptxFontFace) => register(face, true),
  });
  const navigate = (slide: number) => read(() => api.goToSlide(slide));
  const positionAtPoint = (x: number, y: number) => read(() => api.getPositionAtPoint(x, y));
  const save = async (options?: SavePresentationOptions) => {
    const snapshot = options ? structuredClone(options) : undefined;
    return read(() => {
      const bytes = snapshot === undefined ? api.save() : guardedSaves.get(handle)!(snapshot);
      saved?.(bytes);
      return bytes;
    });
  };
  return {
    commands: api.commands,
    get hydrated() { return true; },
    failure: undefined,
    whenHydrated: api.flushPendingInput,
    handleAsync: () => read(() => access),
    save,
    saveAsync: () => save(),
    recoverySave: () => read(() => ({ bytes: api.save(), recovery: true as const, throughSeq: 0, version: handle.version() })),
    flushPendingInput: api.flushPendingInput,
    version: api.version,
    readContent: api.readContent,
    findText: api.findText,
    exportStructured: access.exportStructured,
    exportMarkdown: access.exportMarkdown,
    mediaBytes: access.mediaBytes,
    renderPng: access.renderPng,
    proposeChanges: (request) => proposeChanges(access, request),
    readProposals: () => read(() => proposalSnapshot(handle.version(), handle.listProposals())),
    validateEdits: api.validateEdits,
    applyEdits: api.applyEdits,
    getPositionAtPoint: positionAtPoint,
    readPositionAtPoint: positionAtPoint,
    clearSelection: () => read(api.clearSelection),
    selectText: (target) => read(() => api.selectText(target)),
    goToSlide: navigate,
    goToSlideAsync: navigate,
    refresh: () => read(api.refresh),
    refreshProposals: () => read(api.refreshProposals),
    focus: api.focus,
  };
}
