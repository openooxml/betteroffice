import { useCallback, useRef } from 'react';
import { toast } from 'sonner';
import type { Comment } from '@betteroffice/docx/types/content';
import { readDocxFileFromInput, type DocxInput } from '@betteroffice/docx/utils';
import {
  DocxWorkerSaveUnavailableError,
  editorSaveKeptUnchanged,
  editorSaveStructureDropped,
  saveEditorDocument,
  type YrsSession,
} from '@betteroffice/docx/yrs';
import { openPrintWindow } from '@betteroffice/docx';
import {
  rasterizeDisplayListPages,
  type DisplayList,
  type ImageResolver,
} from '@betteroffice/docx/layout/render';
import type { PagedEditorRef } from '../PagedEditor';
import { flushedSession } from '../editorBatches';
import { oversizedPicture } from '../internals/pictureSize';
import {
  awaitWorkerOpenReplica,
  requestWorkerOpenReplica,
  workerOpenDocumentHeld,
  workerOpenReplicaStarted,
} from '../internals/workerOpenReplica';
import { workerOpenSave, type WorkerOpenSave } from '../internals/workerOpenSave';
import { isWorkerViewer } from '../internals/workerViewer';
import { registeredWorkerProposalAuthority, hasEditorWorkerProposalRounds } from '../internals/workerProposalAuthority';
import type { DocxEditorProps, DocxEditorSaveInfo } from '../../DocxEditor';
import { useTranslation } from '../../../i18n';
import { useFailedSaveNotice } from '../internals/useFailedSaveNotice';
import { isWorkerEngineTrap } from '../../../../../../shared/office-session/trap';
import type { DocxImageInsert, DocxSaveOutcome } from './useDocxCommands';

const INSERT_IMAGE_MAX_WIDTH_PX = 612;

/**
 * Saves in the document's worker; null when the save falls back to the main
 * thread. A viewer has no main-thread copy, so it saves in its worker or not at all.
 */
function saveInWorker(
  pagedEditorRef: React.RefObject<PagedEditorRef | null>,
  session: YrsSession,
  viewer: boolean,
  comments: Comment[],
  assertCurrent: () => void,
  experimentalWorkerOpen: boolean
): ReturnType<typeof saveWithWorker> | null {
  const saver = workerOpenSave(session);
  if (!saver || (!viewer && !saver.available())) {
    if (viewer) throw new DocxWorkerSaveUnavailableError('No document worker');
    return null;
  }
  return saveWithWorker(pagedEditorRef, session, saver, viewer, comments, assertCurrent, experimentalWorkerOpen);
}

async function saveWithWorker(
  pagedEditorRef: React.RefObject<PagedEditorRef | null>,
  session: YrsSession,
  saver: WorkerOpenSave,
  viewer: boolean,
  comments: Comment[],
  assertCurrent: () => void,
  experimentalWorkerOpen: boolean
): Promise<{ buffer: ArrayBuffer; info?: DocxEditorSaveInfo } | null> {
  let info: DocxEditorSaveInfo | undefined;
  let peer: YrsSession | undefined;
  if (!viewer && workerOpenReplicaStarted(session)) {
    await awaitWorkerOpenReplica(session);
    peer = (await flushedSession(pagedEditorRef, experimentalWorkerOpen)).session;
    assertCurrent();
  }
  if (!viewer && saver.sourceReplaced?.()) return null;
  const task = () => {
    assertCurrent();
    if (!viewer && !saver.available()) {
      throw new DocxWorkerSaveUnavailableError('No document worker');
    }
    return saver.save(comments, peer, report => { info = report; });
  };
  try {
    const authority = hasEditorWorkerProposalRounds(session) ? null : registeredWorkerProposalAuthority(session);
    const buffer = await (authority ? authority.save(task) : task());
    assertCurrent();
    return { buffer, info };
  } catch (error) {
    assertCurrent();
    if (viewer || !(error instanceof DocxWorkerSaveUnavailableError)) throw error;
    return null;
  }
}

function toFileIOError(error: unknown, fallbackMessage: string): Error {
  return error instanceof Error ? error : new Error(fallbackMessage);
}

// Page-break CSS for the print popup. The core `openPrintWindow` already zeros
// the page margins; these rules put one canvas raster per printed sheet.
// — never `document.write` / `innerHTML` — per the print security contract in
// the repo security guidelines.
const PRINT_CANVAS_CSS =
  '* { margin: 0; padding: 0; }\n' +
  'body { background: #fff; }\n' +
  'img.print-page { display: block; width: 100%; break-after: page; }\n' +
  'img.print-page:last-child { break-after: auto; }\n' +
  '@page { margin: 0; size: auto; }';

// Resolves once fonts + images have settled (usually well under the cap), with
// a hard timeout so a browser that never resolves `fonts.ready`/`decode()`
// still prints.
function settled(w: Window, images: HTMLImageElement[]): Promise<void> {
  const loaded = Promise.all([
    w.document.fonts?.ready ?? Promise.resolve(),
    ...images.map((img) => img.decode().catch(() => undefined)),
  ]).then(() => undefined, () => undefined);
  return Promise.race([loaded, new Promise<void>((resolve) => setTimeout(resolve, 2000))]);
}

/** Fills `w` with display-list pages as PNG images without interpolating data into markup. */
async function renderDisplayListPages(
  w: Window,
  displayList: DisplayList,
  resolveImage: ImageResolver,
  fontFamilies: ReadonlyMap<string, string> | undefined
): Promise<void> {
  const style = w.document.createElement('style');
  style.textContent = PRINT_CANVAS_CSS;
  w.document.head.appendChild(style);
  const canvases = await rasterizeDisplayListPages(displayList, { resolveImage, fontFamilies });
  const images: HTMLImageElement[] = [];
  for (const canvas of canvases) {
    try {
      const img = w.document.createElement('img');
      img.className = 'print-page';
      img.src = canvas.toDataURL('image/png');
      w.document.body.appendChild(img);
      images.push(img);
    } catch {
      // Skip an unexpectedly tainted page without exposing markup.
    }
  }
  await settled(w, images);
}

/** A print window opened during a user gesture, filled once the document has settled. */
export interface DocxPrintJob {
  /** Renders `displayList` into the reserved window and waits for its pages to load. */
  prepare(displayList: DisplayList): Promise<void>;
  /** Prints the prepared pages; false when the reserved window was closed first. */
  print(): boolean;
  cancel(): void;
}

/**
 * File-IO surface of the editor: save (to buffer), download, print, open
 * a DOCX from disk, insert an image from disk. The two file <input> refs
 * live here too because they're hidden inputs whose `click()` is wrapped
 * by the trigger callbacks.
 *
 * Image insertion targets the authoritative body Yrs selection.
 */
export function useFileIO({
  pagedEditorRef,
  shared = false,
  experimentalWorkerOpen = false,
  viewerSession,
  resolveImage,
  shownImageResolver,
  fontFamilies,
  comments,
  documentName,
  onSave,
  onSaveRequest,
  downloadOnSave = true,
  onOpen,
  onError,
  onPrint,
  onDocumentNameChange,
  loadBuffer,
  focusActiveEditor,
}: {
  pagedEditorRef: React.RefObject<PagedEditorRef | null>;
  shared?: boolean;
  experimentalWorkerOpen?: boolean;
  viewerSession?: boolean;
  resolveImage: ImageResolver;
  /** The resolver of the frame published last; print reads it once its display list settles. */
  shownImageResolver?: () => ImageResolver;
  /** The CSS family each document font family paints browser text with, where they differ. */
  fontFamilies?: ReadonlyMap<string, string>;
  comments: Comment[];
  documentName: string | undefined;
  onSave: ((buffer: ArrayBuffer, info?: { keptUnchanged?: { structure: number; paragraphs: unknown[] }; structureDropped?: unknown[] }) => void) | undefined;
  onSaveRequest?: DocxEditorProps['onSaveRequest'];
  downloadOnSave?: boolean;
  onOpen: ((file: File) => void | Promise<void>) | undefined;
  onError: ((error: Error) => void) | undefined;
  onPrint: (() => void) | undefined;
  onDocumentNameChange: ((name: string) => void) | undefined;
  loadBuffer: (buffer: DocxInput) => Promise<void>;
  focusActiveEditor: () => void;
}) {
  const { t } = useTranslation();
  const { show: showFailedSave, clear: clearFailedSave } = useFailedSaveNotice();
  const imageInputRef = useRef<HTMLInputElement>(null);
  const imageInsertRef = useRef<DocxImageInsert | null>(null);
  const docxInputRef = useRef<HTMLInputElement>(null);
  const saveRequestRef = useRef<Promise<DocxSaveOutcome> | null>(null);
  const viewerSessionRef = useRef(viewerSession);
  viewerSessionRef.current = viewerSession;

  const handleSave = useCallback(
    async (command = false): Promise<ArrayBuffer | null> => {
      const initialSession = pagedEditorRef.current?.getYrsSession();
      try {
        if (!pagedEditorRef.current) return null;
        const viewer = (!!initialSession && workerOpenDocumentHeld(initialSession)) ||
          (viewerSessionRef.current ?? isWorkerViewer(pagedEditorRef.current));
        const assertCurrent = () => {
          if (pagedEditorRef.current?.getYrsSession() !== initialSession) {
            throw new Error('The document changed while saving');
          }
        };
        if (initialSession) {
          const pending = saveInWorker(pagedEditorRef, initialSession, viewer, comments, assertCurrent, experimentalWorkerOpen);
          const inWorker = pending && (await pending);
          if (inWorker) {
            if (inWorker.info) onSave?.(inWorker.buffer, inWorker.info);
            else onSave?.(inWorker.buffer);
            return inWorker.buffer;
          }
          if (!viewer && workerOpenSave(initialSession)) {
            await requestWorkerOpenReplica(initialSession);
            assertCurrent();
          }
        }
        const authority = initialSession && hasEditorWorkerProposalRounds(initialSession)
          ? registeredWorkerProposalAuthority(initialSession) : null;
        if (authority) {
          const task = async (): Promise<ArrayBuffer | null> => {
            const { editor, session } = await flushedSession(pagedEditorRef, experimentalWorkerOpen);
            assertCurrent();
            if (session.isDisplayOnly?.()) throw new Error('The document is still opening');
            const projected = editor.getDocument();
            if (!projected) return null;
            const buffer = await saveEditorDocument(session, projected, comments);
            if (pagedEditorRef.current?.getYrsSession() !== session) {
              throw new Error('The document changed while saving');
            }
            projected.originalBuffer = buffer;

            return buffer;
          };
          const buffer = await authority.save(task);
          if (buffer && initialSession) onSave?.(buffer, { keptUnchanged: editorSaveKeptUnchanged(initialSession), structureDropped: editorSaveStructureDropped(initialSession) });
          else if (buffer) onSave?.(buffer);
          return buffer;
        }
        const { editor, session } = await flushedSession(pagedEditorRef, experimentalWorkerOpen);
        assertCurrent();
        if (session.isDisplayOnly?.()) throw new Error('The document is still opening');
        const projected = editor.getDocument();
        if (!projected) return null;
        const buffer = await saveEditorDocument(session, projected, comments);
        if (pagedEditorRef.current?.getYrsSession() !== session) {
          throw new Error('The document changed while saving');
        }
        projected.originalBuffer = buffer;

        onSave?.(buffer, { keptUnchanged: editorSaveKeptUnchanged(session), structureDropped: editorSaveStructureDropped(session) });
        return buffer;
      } catch (error) {
        onError?.(pagedEditorRef.current?.getYrsSession() !== initialSession
          ? new Error('The document changed while saving')
          : toFileIOError(error, t('editor.failedToSave')));
        if (command && pagedEditorRef.current?.getYrsSession() === initialSession && !isWorkerEngineTrap(error)) {
          showFailedSave(t('editor.failedToSave'));
        }
        return null;
      }
    },
    [pagedEditorRef, comments, onSave, onError, experimentalWorkerOpen, t, showFailedSave]
  );

  const reservePrint = useCallback((): DocxPrintJob => {
    const w = openPrintWindow('Print', '');
    return {
      async prepare(displayList) {
        if (w && !w.closed) {
          await renderDisplayListPages(
            w,
            displayList,
            shownImageResolver?.() ?? resolveImage,
            fontFamilies
          );
        }
      },
      print() {
        if (!w) {
          window.print();
        } else {
          if (w.closed) return false;
          w.focus();
          w.print();
          w.close();
        }
        onPrint?.();
        return true;
      },
      cancel() {
        if (w && !w.closed) w.close();
      },
    };
  }, [resolveImage, shownImageResolver, fontFamilies, onPrint]);

  const handleDownloadDocument = useCallback((): Promise<DocxSaveOutcome> => {
    if (saveRequestRef.current) return saveRequestRef.current;
    const session = pagedEditorRef.current?.getYrsSession();
    const pending = Promise.resolve().then(async (): Promise<DocxSaveOutcome> => {
      if (onSaveRequest && (await onSaveRequest()) !== true) return 'requested';
      if (session !== pagedEditorRef.current?.getYrsSession()) {
        throw new Error('The document changed during the save request');
      }
      const buffer = await handleSave(true);
      if (!buffer) return 'failed';
      clearFailedSave();
      if (!downloadOnSave) return 'saved';
      const blob = new Blob([buffer], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      });
      const url = URL.createObjectURL(blob);
      const a = window.document.createElement('a');
      a.href = url;
      a.download = `${(documentName?.trim() || 'document').replace(/\.docx$/i, '')}.docx`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(url), 0);
      return 'saved';
    }).catch((error): DocxSaveOutcome => {
      onError?.(toFileIOError(error, t('editor.failedToSave')));
      if (pagedEditorRef.current?.getYrsSession() === session && !isWorkerEngineTrap(error)) showFailedSave(t('editor.failedToSave'));
      return 'failed';
    }).finally(() => {
      if (saveRequestRef.current === pending) saveRequestRef.current = null;
    });
    saveRequestRef.current = pending;
    return pending;
  }, [handleSave, documentName, downloadOnSave, onSaveRequest, onError, pagedEditorRef, t]);

  const handleOpenDocument = useCallback(() => {
    docxInputRef.current?.click();
  }, []);

  const handleDocxFileChange = useCallback(
    async (event: React.ChangeEvent<HTMLInputElement>) => {
      if (onOpen) {
        const input = event.currentTarget;
        const file = input.files?.[0];
        input.value = '';
        if (!file) return;

        try {
          await onOpen(file);
        } catch (error) {
          onError?.(toFileIOError(error, 'Failed to open document'));
        }
        return;
      }

      try {
        const result = await readDocxFileFromInput(event.nativeEvent);
        if (!result) return;
        await loadBuffer(result.buffer);
        onDocumentNameChange?.(result.name);
      } catch (error) {
        onError?.(toFileIOError(error, 'Failed to open document'));
      }
    },
    [loadBuffer, onDocumentNameChange, onError, onOpen]
  );

  /** Opens the picker; `insert` stays with the file chosen in it through decoding. */
  const handleInsertImageClick = useCallback((insert?: DocxImageInsert) => {
    imageInsertRef.current = insert ?? null;
    imageInputRef.current?.click();
  }, []);

  const handleImageFileChange = useCallback(
    (e: React.ChangeEvent<HTMLInputElement>) => {
      const file = e.target.files?.[0];
      const insert = imageInsertRef.current;
      imageInsertRef.current = null;
      // Reset the input so the same file can be selected again
      e.target.value = '';
      if (!file) return;

      const reader = new FileReader();
      reader.onload = () => {
        const dataUrl = reader.result;
        if (typeof dataUrl !== 'string') return;
        if (shared && oversizedPicture(dataUrl)) {
          toast(t('commands.reasons.commandFailed'));
          return;
        }
        const image = new Image();
        image.onload = () => {
          let width = image.naturalWidth;
          let height = image.naturalHeight;
          if (width > INSERT_IMAGE_MAX_WIDTH_PX) {
            height = Math.round(height * (INSERT_IMAGE_MAX_WIDTH_PX / width));
            width = INSERT_IMAGE_MAX_WIDTH_PX;
          }
          const picture = {
            src: dataUrl,
            alt: file.name,
            width,
            height,
            wrapType: 'inline',
            displayMode: 'inline',
            distTop: 0,
            distBottom: 0,
            distLeft: 0,
            distRight: 0,
          };
          if (insert) {
            void insert(picture).then((result) => {
              if (result.ok && result.status === 'executed') focusActiveEditor();
            });
            return;
          }
          const inserted = pagedEditorRef.current?.applyYrsCommand({
            type: 'insertImage',
            image: picture,
          });
          if (inserted) focusActiveEditor();
        };
        image.onerror = () => onError?.(new Error('Failed to decode image'));
        image.src = dataUrl;
      };
      reader.onerror = () => onError?.(reader.error ?? new Error('Failed to read image'));
      reader.readAsDataURL(file);
    },
    [focusActiveEditor, onError, pagedEditorRef, shared, t]
  );

  return {
    imageInputRef,
    docxInputRef,
    handleSave,
    reservePrint,
    handleDownloadDocument,
    handleOpenDocument,
    handleDocxFileChange,
    handleInsertImageClick,
    handleImageFileChange,
    clearFailedSave,
  };
}
