import { engineProgress } from '../utils/engineProgress';
import type { Comment } from '../types/content';
import type { Document, Endnote, Footnote } from '../types/document';
import { newPictureIds } from '../docx/rustSaveWriter';
import { dirtyProjectionStory } from './dirtyProjectionStories';
import {
  DirtyProjectionStories,
  mergeDocxHostMetadata,
  saveEditorDocument,
  type EditorSaveRecord,
} from './editorSave';
import type { YrsSession } from './index';
import { restoreSavedListIds, savedListIds } from './listDefinitionSave';
import { fieldsInChangesSessions } from './fieldsInChanges';
import { headerFooterStory, workerSavedSessions } from './sessionInternals';
import { wrapOpenedEditSession } from './yrsSessionFacade';
import type { EditSession } from './wasm/index';
import { yrsToDocument } from './yrsToDocument';

/** Earlier saves of the worker's document and the projection the next one starts from. @internal */
export interface ResidentSaveRecord extends EditorSaveRecord {
  base?: Document;
  /** The ids the last save gave to created lists. */
  listIds?: object;
  /** An app's document left out a header, footer or note: later saves go on from the last file. */
  partial?: boolean;
}

/** Changed stories whose header, footer or note no save has listed since. */
const unwrittenStories = new WeakMap<ResidentSaveRecord, readonly string[]>();

/**
 * Keeps the headers, footers and notes a save left out in the document the next save starts from, and returns their stories.
 * A header or footer that names the file of a written one holds what was written there.
 */
function keepPartsLeftOut(saved: Document, base: Document, opened: Document, session: YrsSession): string[] {
  const live = new Set(session.storyIds()), kept: string[] = [], next = { ...saved.package };
  /** The path of a part, by the engine's own rule. */
  const file = (id: string) => {
    const target = opened.package.relationships?.get(id)?.target?.replaceAll('\\', '/');
    const path = target?.startsWith('/') ? [] : ['word'];
    for (const step of target?.split('/') ?? []) if (step === '..') path.pop(); else if (step && step !== '.') path.push(step);
    return target && path.join('/');
  };
  for (const kind of ['headers', 'footers'] as const) for (const [id, part] of base.package[kind] ?? []) {
    const story = headerFooterStory(session, id);
    if (next[kind]?.has(id) || !live.has(story)) continue;
    const written = [...saved.package[kind] ?? []].find(([other]) => file(other) && file(other) === file(id));
    next[kind] = new Map([...next[kind] ?? [], [id, written ? { ...part, content: written[1].content } : part]]);
    if (!written) kept.push(story);
  }
  const notesLeftOut = <T extends Footnote | Endnote>(notes: T[] | undefined, before: T[] | undefined, prefix: string) => {
    const left = before?.filter(({ id }) => !notes?.some(note => note.id === id)) ?? [];
    kept.push(...left.map(({ id }) => `${prefix}${id}`));
    return left.length ? [...notes ?? [], ...left] : notes;
  };
  next.footnotes = notesLeftOut(next.footnotes, base.package.footnotes, 'fn:');
  next.endnotes = notesLeftOut(next.endnotes, base.package.endnotes, 'en:');
  if (kept.length || next.headers !== saved.package.headers || next.footers !== saved.package.footers) saved.package = next;
  return kept;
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
  if (record.listIds) restoreSavedListIds(opened.session, record.listIds);
  if (yieldSave) await yieldSave();
  const base = record.base ?? opened.session.materializeDocx();
  engineProgress();
  if (!base?.originalBuffer) throw new Error('The document worker holds no opened package');
  if (yieldSave) await yieldSave();
  const pending = dirty.capture();
  const selected = new DirtyProjectionStories();
  for (const story of stories ?? pending.stories) selected.add(story);
  // Without a story every one is read.
  const unwritten = unwrittenStories.get(record) ?? [];
  if (selected.projectionOptions()) for (const story of unwritten) selected.add(story);
  const options = selected.projectionOptions();
  const projected = yrsToDocument(
    opened.session,
    mergeDocxHostMetadata(base, host ?? opened.host.document),
    options
  );
  engineProgress();
  const buffer = await saveWorkerDocument(opened.session, projected, comments, record, yieldSave);
  projected.originalBuffer = buffer;
  const changed = options?.storyIds ?? new Set([...pending.stories.map(dirtyProjectionStory), ...unwritten]);
  unwrittenStories.set(record, keepPartsLeftOut(projected, base, opened.host.document, opened.session).filter(story => changed.has(story)));
  record.base = projected;
  record.listIds = savedListIds(opened.session);
  pending.clear();
  return buffer;
}
