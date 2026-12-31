import { engineProgress } from '../utils/engineProgress';
import type { Comment } from '../types/content';
import type { Document } from '../types/document';
import { newPictureIds } from '../docx/rustSaveWriter';
import {
  DirtyProjectionStories,
  mergeDocxHostMetadata,
  saveEditorDocument,
  type EditorSaveRecord,
} from './editorSave';
import type { YrsSession } from './index';
import { fieldsInChangesSessions } from './fieldsInChanges';
import { workerSavedSessions } from './sessionInternals';
import { shareWrittenFiles } from './writtenFiles';
import { wrapOpenedEditSession } from './yrsSessionFacade';
import type { EditSession } from './wasm/index';
import { yrsToDocument } from './yrsToDocument';

/** Earlier saves of the worker's document and the projection the next one starts from. @internal */
export interface ResidentSaveRecord extends EditorSaveRecord {
  base?: Document;
}

/** `saveEditorDocument` for the worker: a save that fails leaves the pictures of `document` the ids they had. @internal */
export async function saveWorkerDocument(
  session: YrsSession, document: Document, comments: Comment[], record: ResidentSaveRecord, yieldSave?: () => Promise<void>
): Promise<ArrayBuffer> {
  workerSavedSessions.add(session);
  const pictureIds = newPictureIds(document);
  try {
    return await saveEditorDocument(session, document, comments, record, yieldSave);
  } catch (error) {
    pictureIds.restore();
    throw error;
  }
}

/** Saves peer marks when supplied, otherwise worker marks; clears worker marks on success. @internal */
export async function saveResidentDocument(
  raw: EditSession,
  clientId: number,
  source: Uint8Array,
  hostJson: string,
  host: Document | undefined,
  comments: Comment[],
  record: ResidentSaveRecord,
  dirty: DirtyProjectionStories,
  stories?: readonly string[],
  yieldSave?: () => Promise<void>
): Promise<ArrayBuffer> {
  if (yieldSave) await yieldSave();
  const opened = wrapOpenedEditSession(raw, clientId, source, hostJson);
  if (fieldsInChangesSessions.has(raw)) fieldsInChangesSessions.add(opened.session);
  shareWrittenFiles(raw, opened.session);
  if (yieldSave) await yieldSave();
  const base = record.base ?? opened.session.materializeDocx();
  engineProgress();
  if (!base?.originalBuffer) throw new Error('The document worker holds no opened package');
  if (yieldSave) await yieldSave();
  const pending = dirty.capture();
  const selected = new DirtyProjectionStories();
  for (const story of stories ?? pending.stories) selected.add(story);
  const projected = yrsToDocument(
    opened.session,
    mergeDocxHostMetadata(base, host ?? opened.host.document),
    selected.projectionOptions()
  );
  engineProgress();
  const buffer = await saveWorkerDocument(opened.session, projected, comments, record, yieldSave);
  projected.originalBuffer = buffer;
  record.base = projected;
  pending.clear();
  return buffer;
}
