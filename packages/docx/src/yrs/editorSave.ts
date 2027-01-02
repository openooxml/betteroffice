/** The editor's save: the session projected with its host's metadata and comments. @internal */

import { isEngineTrap } from '../../../../shared/office-session/trap';
import { engineProgress } from '../utils/engineProgress';
import { createDocx } from '../docx/rezip';
import { injectReplyRangeMarkers, injectTCReplyRangeMarkers } from '../docx/injectReplyRangeMarkers';
import { writeDocumentWithRust } from '../docx/rustSaveFacade';
import { unzipContainer } from '../docx/wasm';
import { holdsPassages, partOf, readModelSaveDirectory, readModelSaveMember, replaceModelSaveMember } from '../docx/modelSave';
import { partText, rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import type { Comment } from '../types/content';
import type { Document, Endnote, Footnote, HeaderFooter, Section } from '../types/document';
import { addsOnlyFootnotes, editorSaveKeys } from './editorSaveKeys';
import type { YrsSession } from './index';
import { dirtyProjectionStory } from './dirtyProjectionStories';
import { mainDocumentPart } from './headerFooterSave';
import { resolvedRelationshipTarget } from './listDefinitionSave';
import { checkedSaveModel, type SaveModel } from './commentRangeCheck';
import { crossingWrittenWhole, withCrossingFallback } from './crossStoryComments';
import { keepWrittenFile, sameBytes } from './writtenFiles';
import { partsWithStrayCommentMarks } from './commentMarkParts';
import { withWatermarkLine } from './watermarkLine';
import { captureSessionSave, untouchedParts, writeSessionSave, writeSessionSaveInternal, type DocxSavedDocument, type DocxSessionSave } from './saveYrsDocx';
import { sessionSourcePackage } from './sessionInternals';
import { carryGate, refuseUnavailableTables } from './tableUnavailable';
import { ownProjectedParagraphs, stableStringify, yrsToDocument } from './yrsToDocument';

export {
  DirtyProjectionStories,
  dirtyProjectionStory,
  EditorDirtyStories,
  proposalProjectionStories,
  serialWorkerSaves,
} from './dirtyProjectionStories';

/** What the editor's earlier saves of a session leave for its next save. @internal */
export interface EditorSaveRecord {
  commentIds?: ReadonlyMap<number, string>;
  /** The last save wrote every part; the next one does too unless the document is as it was opened again. */
  full: boolean;
  /** The document of the next save names every header, footer and note there is. */
  complete?: boolean;
  /** The bytes the last save wrote from the source package. */
  saved?: ArrayBuffer;
  /** Paragraphs the last save wrote as their source bytes, see `DocxSavedDocument.keptUnchanged`. */
  keptUnchanged?: DocxSavedDocument['keptUnchanged'];
  structureDropped?: DocxSavedDocument['structureDropped'];
}

const records = new WeakMap<YrsSession, EditorSaveRecord>();

/** The bytes the last save of each record wrote. */
const lastFiles = new WeakMap<EditorSaveRecord, ArrayBuffer>();
/** Those whose saves wrote every part once and no longer do. */
const returned = new WeakSet<EditorSaveRecord>();

function sessionRecord(session: YrsSession): EditorSaveRecord {
  let record = records.get(session);
  if (!record) {
    record = { full: false };
    records.set(session, record);
  }
  return record;
}

function mergeHeaderFooterMaps(
  full: Map<string, HeaderFooter> | undefined,
  host: Map<string, HeaderFooter> | undefined
): Map<string, HeaderFooter> | undefined {
  if (host === undefined) return undefined;
  return new Map(
    [...host].map(([relationshipId, metadata]) => {
      const existing = full?.get(relationshipId);
      return [relationshipId, existing ? { ...metadata, content: existing.content } : metadata];
    })
  );
}

function mergeNotes<T extends Footnote | Endnote>(
  full: T[] | undefined,
  host: T[] | undefined
): T[] | undefined {
  if (host === undefined) return undefined;
  return host.map((metadata) => {
    const existing = full?.find((note) => note.id === metadata.id);
    return existing ? { ...existing, ...metadata, content: existing.content } : metadata;
  });
}

function mergeSections(
  full: Section[] | undefined,
  host: Section[] | undefined
): Section[] | undefined {
  if (host === undefined) return undefined;
  return host.map((metadata, index) => {
    const existing =
      full?.find((section) => section.id !== undefined && section.id === metadata.id) ??
      full?.[index];
    return existing ? { ...metadata, content: existing.content } : metadata;
  });
}

/** @internal */
export function mergeDocxHostMetadata(full: Document, host: Document): Document {
  const fullPackage = full.package;
  const hostPackage = host.package;
  return {
    ...full,
    contractVersion: host.contractVersion ?? full.contractVersion,
    originalBuffer: full.originalBuffer ?? host.originalBuffer,
    warnings: host.warnings,
    package: {
      ...fullPackage,
      contractVersion: hostPackage.contractVersion ?? fullPackage.contractVersion,
      styles: hostPackage.styles,
      theme: hostPackage.theme,
      settings: hostPackage.settings,
      fontTable: hostPackage.fontTable,
      relationships: hostPackage.relationships,
      headers: mergeHeaderFooterMaps(fullPackage.headers, hostPackage.headers),
      footers: mergeHeaderFooterMaps(fullPackage.footers, hostPackage.footers),
      footnotes: mergeNotes(fullPackage.footnotes, hostPackage.footnotes),
      endnotes: mergeNotes(fullPackage.endnotes, hostPackage.endnotes),
      document: {
        ...fullPackage.document,
        sections: mergeSections(fullPackage.document.sections, hostPackage.document.sections),
        finalSectionProperties: hostPackage.document.finalSectionProperties,
        comments: hostPackage.document.comments,
      },
    },
  };
}

/** Host metadata read by `mergeDocxHostMetadata`. @internal */
export function hostSaveMetadata(host: Document): Document {
  const pkg = host.package;
  return {
    contractVersion: host.contractVersion,
    warnings: host.warnings,
    package: {
      contractVersion: pkg.contractVersion,
      styles: pkg.styles,
      theme: pkg.theme,
      settings: pkg.settings,
      fontTable: pkg.fontTable,
      relationships: pkg.relationships,
      headers: pkg.headers,
      footers: pkg.footers,
      footnotes: pkg.footnotes,
      endnotes: pkg.endnotes,
      document: {
        content: [],
        sections: pkg.document.sections,
        finalSectionProperties: pkg.document.finalSectionProperties,
        comments: pkg.document.comments,
      },
    },
  };
}

/**
 * Header, footer and note parts a save of every part can write from the opened file like any other save:
 * they are `planned`, and the relationships that lead to them are those of `opened`.
 */
function unchangedStoryParts(opened: string, now: string, planned: ReadonlySet<string>, bodyPart: string): ReadonlySet<string> {
  type Metadata = Record<'headers' | 'footers' | 'relationships', [string, { target?: string }][]> & Record<'footnotes' | 'endnotes', unknown>;
  const before = JSON.parse(opened) as Metadata;
  const after = JSON.parse(now) as Metadata;
  const entry = (entries: Metadata['relationships'], id: string) => entries.find(([key]) => key === id)?.[1];
  // The shared part list does not keep the order of an entry's keys.
  const same = (a: unknown, b: unknown) => stableStringify(a) === stableStringify(b);
  const parts = new Set<string>();
  const changed = new Set<string>();
  for (const kind of ['headers', 'footers'] as const) {
    for (const id of new Set([...before[kind], ...after[kind]].map(([key]) => key))) {
      const was = entry(before.relationships, id);
      const is = entry(after.relationships, id);
      const unchanged = same(was, is) && same(entry(before[kind], id), entry(after[kind], id));
      for (const link of [was, is]) {
        try { if (link?.target) (unchanged ? parts : changed).add(resolvedRelationshipTarget(bodyPart, link.target).toLowerCase()); } catch { continue; }
      }
    }
  }
  for (const kind of ['footnotes', 'endnotes'] as const) if (same(before[kind], after[kind])) parts.add(`word/${kind}.xml`);
  return new Set([...parts].filter(part => planned.has(part) && !changed.has(part)));
}

/**
 * `document` with Word's separators where the last note of the opened file is gone and there are none.
 * A notes part is only written while it holds an entry, so without them the note would stay in it.
 */
function withSeparatorsOfEmptiedNotes(document: Document, opened: string): Document {
  const before = JSON.parse(opened) as Record<'footnotes' | 'endnotes', unknown[]>;
  const { package: pkg } = document;
  const separators = <T extends 'footnote' | 'endnote'>(type: T) => (['separator', 'continuationSeparator'] as const).map((noteType, index) => ({
    type, id: index - 1, noteType, content: [],
    verbatimXml: `<w:${type} w:type="${noteType}" w:id="${index - 1}"><w:p><w:r><w:${noteType}/></w:r></w:p></w:${type}>`,
  }));
  return { ...document, package: { ...pkg,
    ...(before.footnotes.length && pkg.footnotes?.length === 0 && !pkg.footnoteSeparators?.length ? { footnoteSeparators: separators('footnote') } : {}),
    ...(before.endnotes.length && pkg.endnotes?.length === 0 && !pkg.endnoteSeparators?.length ? { endnoteSeparators: separators('endnote') } : {}),
  } };
}

const FIELD_MARK = /<(?:[\w.-]+:)?(?:fldChar\s[^>]*\b(begin|end)\b|(fldSimple)\s|fldData(?:\s[^>]*)?>([^<]*)<)|<\/(?:[\w.-]+:)?p>/g;

/** What a save takes of a field from the file it starts from: its data, and the lines it goes on over. */
interface SavedField { data: string; lines: number }
const NO_FIELD: SavedField = { data: '', lines: 0 };
const fileFields = new WeakMap<ArrayBuffer, Map<string, SavedField[]>>();

/** Stands for a data of some kilobytes, so that no file keeps its text alive. */
function digestOf(data: string): string {
  let hash = 2166136261;
  for (let at = 0; at < data.length; at += 1) hash = Math.imul(hash ^ data.charCodeAt(at), 16777619);
  return `${data.length}:${hash >>> 0}`;
}

function fieldsIn(xml: string): SavedField[] {
  const fields: SavedField[] = [], open: SavedField[] = [];
  for (const [, mark, simple, data] of xml.matchAll(FIELD_MARK)) {
    if (mark === 'end') open.pop();
    else if (mark || simple) {
      const field = { data: '', lines: 0 };
      fields.push(field);
      if (mark) open.push(field);
    } else if (data === undefined) for (const field of open) field.lines += 1;
    else {
      // A save may end the lines of a data in another way.
      const plain = data.replace(/\s|&#\w+;/g, ''), field = fields.at(-1);
      if (plain && field) field.data += digestOf(plain);
    }
  }
  return fields;
}

/** The fields of the parts of `file` that hold one with data or over several lines. */
function fieldsOf(file: ArrayBuffer): Map<string, SavedField[]> {
  let found = fileFields.get(file);
  if (!found) {
    found = new Map();
    const directory = readModelSaveDirectory(file);
    let unpacked: Record<string, Uint8Array> | undefined;
    const parts = () => unpacked ??= unzipContainer(new Uint8Array(file));
    for (const path of [...directory?.keys() ?? Object.keys(parts())].sort()) {
      if (!path.endsWith('.xml')) continue;
      const member = directory?.get(path);
      const fields = fieldsIn(partText((member && readModelSaveMember(new DataView(file), member)) ?? parts()[path]) ?? '');
      if (fields.some(({ data, lines }) => data || lines)) found.set(path, fields);
    }
    fileFields.set(file, found);
  }
  return found;
}

type Parts = ReadonlySet<string> | undefined;
/** Whether both files hold the same fields, `but` for those parts. */
const sameFields = (a: ArrayBuffer, b: ArrayBuffer, but: Parts) => JSON.stringify([...fieldsOf(a)].filter(([path]) => !but?.has(path))) === JSON.stringify([...fieldsOf(b)].filter(([path]) => !but?.has(path)));

/** Whether a field of `file` lacks data it has in `other`, a file of the same text, or ends in another line, `but` for those parts. */
function losesFields(file: ArrayBuffer, other: ArrayBuffer, but: Parts): boolean {
  const own = fieldsOf(file), there = fieldsOf(other);
  return [...new Set([...own.keys(), ...there.keys()])].some(path => {
    if (but?.has(path)) return false;
    const fields = own.get(path) ?? [], others = there.get(path) ?? [];
    return (fields.length > others.length ? fields : others).some((_, at) => {
      const { data, lines } = others[at] ?? NO_FIELD, field = fields[at] ?? NO_FIELD;
      return (data !== '' && data !== field.data) || lines !== field.lines;
    });
  });
}

/** Nothing for a save another way can still write. */
function unlessTrap(error: unknown): undefined {
  if (isEngineTrap(error)) throw error;
}

/**
 * `file`, which started from the opened one, with every header and footer the document no longer names as `last`, the file of the
 * save before, held it: the part stays in the package, and the opened one can hold words somebody took out. Undefined where more
 * than its text changed.
 */
function withLastWords(file: ArrayBuffer, last: ArrayBuffer, opened: string, now: string, bodyPart: string): ArrayBuffer | undefined {
  type Metadata = Record<'headers' | 'footers' | 'relationships', [string, { target?: string }][]>;
  const paths = ({ headers, footers, relationships }: Metadata) => {
    const named = new Set([...headers, ...footers].map(([id]) => id));
    return new Set(relationships.flatMap(([id, { target }]) => {
      if (!named.has(id) || !target) return [];
      try { return [resolvedRelationshipTarget(bodyPart, target)]; } catch { return []; }
    }));
  };
  const listed = paths(JSON.parse(now) as Metadata);
  let result: ArrayBuffer = file;
  for (const path of paths(JSON.parse(opened) as Metadata)) {
    if (listed.has(path)) continue;
    const words = partOf(last, path), links = path.replace(/([^/]*)$/, '_rels/$1.rels');
    if (!words || sameBytes(words.slice().buffer, partOf(result, path)?.slice().buffer ?? new ArrayBuffer(0))) continue;
    if (partText(partOf(last, links)) !== partText(partOf(result, links))) return undefined;
    result = replaceModelSaveMember(result, path, words) ??
      rezipPartsToArrayBuffer(new Map(Object.entries(unzipContainer(new Uint8Array(result)))).set(path, words));
  }
  return result;
}

/** Settings of a section the document model does not hold. */
const UNMODELED_SETTING = /<(w:(?:textDirection|formProt|noEndnote|rtlGutter|printerSettings|sectPrChange)|(?!w:)[\w.-]+:[\w.-]+)\b/g;
const closingSettings = new WeakMap<ArrayBuffer, string[]>();

/**
 * `file`, which started from the opened one, with every header of `unedited` that differs from the opened one in a new text
 * watermark alone: as it is there, and the line of the mark.
 */
function withWatermarkLines(file: ArrayBuffer, source: ArrayBuffer, opened: string, now: string, unedited: ReadonlySet<string>, bodyPart: string): ArrayBuffer {
  type Metadata = { headers: [string, { watermark?: { kind: string } | null }][]; relationships: [string, { target?: string }][] };
  const before = JSON.parse(opened) as Metadata, { headers, relationships } = JSON.parse(now) as Metadata;
  let result = file;
  for (const [id, header] of headers) {
    const was = before.headers.find(([key]) => key === id)?.[1], target = relationships.find(([key]) => key === id)?.[1].target;
    if (!was || was.watermark || header.watermark?.kind !== 'text' || !target) continue;
    if (stableStringify({ ...was, watermark: undefined }) !== stableStringify({ ...header, watermark: undefined })) continue;
    const path = resolvedRelationshipTarget(bodyPart, target), links = path.replace(/([^/]*)$/, '_rels/$1.rels');
    if (!unedited.has(path.toLowerCase()) || partText(partOf(source, links)) !== partText(partOf(file, links))) continue;
    const words = withWatermarkLine(partText(partOf(source, path)) ?? '', partText(partOf(file, path)) ?? '');
    if (words === undefined) continue;
    const bytes = toBytes(words);
    result = replaceModelSaveMember(result, path, bytes) ??
      rezipPartsToArrayBuffer(new Map(Object.entries(unzipContainer(new Uint8Array(result)))).set(path, bytes));
  }
  return result;
}

/** What the closing section of `file` holds that the document model does not. */
function unmodeledSettings(file: ArrayBuffer, bodyPart: string): string[] {
  let found = closingSettings.get(file);
  if (!found) {
    const xml = partText(partOf(file, bodyPart)) ?? '';
    // A tracked change of the section holds a section of its own.
    const at = xml.indexOf('<w:sectPr', Math.max(xml.lastIndexOf('</w:p>'), xml.lastIndexOf('</w:tbl>')));
    found = at < 0 ? [] : [...xml.slice(at).matchAll(UNMODELED_SETTING)].map(([, name]) => name!);
    closingSettings.set(file, found);
  }
  return found;
}

/** Whether the closing section of `file` lacks a setting the document model does not hold and `other` has. */
function losesSettings(file: ArrayBuffer, other: ArrayBuffer, bodyPart: string): boolean {
  const held = unmodeledSettings(other, bodyPart);
  return held.length > 0 && held.some(name => !unmodeledSettings(file, bodyPart).includes(name));
}

/** The shared part list does not keep the order of an entry's keys. */
const sameMetadata = (a: string, b: string) => a === b || stableStringify(JSON.parse(a)) === stableStringify(JSON.parse(b));

/** Writes the editor's document, through the session save when it has one. */
async function writeEditorDocument(
  document: Document,
  session: YrsSession,
  capture: DocxSessionSave | null,
  comments: Comment[],
  injectedMarkers: boolean,
  saves: EditorSaveRecord,
  yieldSave?: () => Promise<void>,
  /** The save writes every part whatever the document is like. */
  whole = false
): Promise<ArrayBuffer> {
  refuseUnavailableTables(session, document);
  const original = document.originalBuffer;
  if (!original || !capture) {
    const bytes = original ? (await writeDocumentWithRust(document, original)).buffer : await createDocx(document);
    saves.keptUnchanged = undefined;
    saves.structureDropped = undefined;
    return bytes;
  }
  const source = sessionSourcePackage(session);
  const keys = editorSaveKeys(document, comments);
  const bodyPart = capture.identities.paragraphs
    .find(({ session: anchor, source }) => anchor?.story === 'body' && source)
    ?.source?.partUri.slice(1);
  engineProgress();
  const footnotesAdded = source !== null && keys.metadata !== source.keys.metadata && addsOnlyFootnotes(document, source.keys.metadata);
  // Beside other parts that changed, lines of an edited one with passages that only some people may edit are not taken from the opened file.
  const guarded = () => !!capture.plan.splicedParts?.some(({ part }) =>
    !capture.plan.patchedParts.some(unedited => unedited.part === part) && holdsPassages(source!.buffer, part));
  // What made a save write every part is undone, and that save started from the opened file.
  const back = !whole && source !== null && saves.full && saves.complete && original === saves.saved &&
    (footnotesAdded || sameMetadata(keys.metadata, source.keys.metadata)) && !guarded();
  if (
    !source || whole ||
    (!back && (
      (keys.metadata !== source.keys.metadata && !footnotesAdded) ||
      saves.full ||
      (original !== saves.saved && !sameBytes(original, source.buffer))
    ))
  ) {
    saves.full = true;
    // A complete document needs nothing an earlier save wrote, so its save starts from the opened file.
    const opened = source && saves.complete && (original === saves.saved || sameBytes(original, source.buffer)) && !guarded() ? source : undefined;
    const body = (bodyPart ?? (opened && mainDocumentPart(opened.buffer)))?.toLowerCase();
    const planned = new Set([...capture.plan.patchedParts, ...capture.plan.splicedParts ?? []].map(({ part }) => part.toLowerCase()));
    // Such a text stays as it is where writing it would lose something, and with it what was formatted.
    const anew = capture.plan.wholeParts?.some(({ part }) => part.toLowerCase() === body);
    const stray = opened && partsWithStrayCommentMarks(opened.buffer);
    const kept = opened && new Set([...unchangedStoryParts(opened.keys.metadata, keys.metadata, planned, body!)].filter(part => !stray!.has(part)));
    let result = opened && await writeSessionSaveInternal(session, withSeparatorsOfEmptiedNotes(document, opened.keys.metadata), capture,
      opened.buffer, {}, part => (part.toLowerCase() === body && !injectedMarkers) || kept!.has(part.toLowerCase()), 'check', part => (part.toLowerCase() === body && !anew) || kept!.has(part.toLowerCase()), yieldSave, true, true).catch(unlessTrap);
    const untouched = result && untouchedParts.get(result.bytes);
    // Only the opened file can have brought what the model does not hold of a field or of the closing section.
    const fields = result && fieldsOf(opened!.buffer).size > 0 && !sameFields(original, result.bytes.buffer as ArrayBuffer, untouched);
    const main = bodyPart ?? (opened && mainDocumentPart(opened.buffer));
    const settings = result && main && original === saves.saved && losesSettings(result.bytes.buffer as ArrayBuffer, original, main);
    // The worker saves from a session of its own each time, which does not know the file of the last one.
    const keepLast = async () => { if (original === lastFiles.get(saves)) await keepWrittenFile(session, { bytes: new Uint8Array(original) }); };
    if (result && (fields || settings)) {
      await keepLast();
      // Whether that is a loss or somebody's edit tells the same text written from the last file.
      const other = await writeSessionSaveInternal(session, document, capture, original, {}, () => false, 'check', () => false, yieldSave,
        sameBytes(original, opened!.buffer)).catch(unlessTrap);
      if (!other || losesFields(result.bytes.buffer as ArrayBuffer, other.bytes.buffer as ArrayBuffer, untouched) ||
        (settings && losesSettings(result.bytes.buffer as ArrayBuffer, other.bytes.buffer as ArrayBuffer, main!))) result = undefined;
    }
    if (result && main && original === saves.saved) {
      const bytes = withLastWords(result.bytes.buffer as ArrayBuffer, original, opened!.keys.metadata, keys.metadata, main);
      result = bytes && { ...result, bytes: new Uint8Array(bytes) };
    }
    if (result && main && !injectedMarkers) {
      const unedited = new Set(capture.plan.patchedParts.map(({ part }) => part.toLowerCase()));
      const bytes = withWatermarkLines(result.bytes.buffer as ArrayBuffer, opened!.buffer, opened!.keys.metadata, keys.metadata, unedited, main);
      result = { ...result, bytes: new Uint8Array(bytes) };
    }
    if (!result) await keepLast();
    const isFromOpened = result !== undefined;
    result ??= await writeSessionSave(session, document, capture, original, {}, () => false, false, () => false, yieldSave);
    const { bytes, keptUnchanged, structureDropped } = result;
    const written = bytes.buffer as ArrayBuffer;
    lastFiles.set(saves, written);
    saves.saved = isFromOpened ? written : undefined;
    saves.keptUnchanged = keptUnchanged;
    saves.structureDropped = structureDropped;
    return written;
  }
  if (back) returned.add(saves);
  saves.full = false;
  const commentsChanged = keys.comments !== source.keys.comments;
  const patches = (part: string): boolean =>
    (!commentsChanged || part !== 'word/comments.xml') &&
    (!injectedMarkers || (bodyPart !== undefined && part !== bodyPart)) &&
    (!footnotesAdded || part !== 'word/footnotes.xml');
  // What was formatted is in the files of the saves that wrote every part, and stays in those after them.
  const formatted = returned.has(saves), anew = new Set(formatted ? capture.plan.wholeParts?.map(({ part }) => part) : []);
  // The next save of a complete document starts from the opened file, not from this one.
  const splices = (part: string): boolean => (!footnotesAdded || part !== 'word/footnotes.xml') && !anew.has(part);
  const { bytes, keptUnchanged, structureDropped } = await (saves.complete
    ? writeSessionSaveInternal(session, document, capture, source.buffer, {}, patches, true, splices, yieldSave, true, formatted)
    : writeSessionSave(session, document, capture, source.buffer, {}, patches, true, splices, yieldSave));
  const saved = bytes.buffer as ArrayBuffer;
  // The files before the return can hold data of a field that only a save from the last one still finds a place for.
  if (returned.has(saves) && original === saves.saved && fieldsOf(source.buffer).size > 0 && !sameFields(original, saved, untouchedParts.get(bytes))) {
    return writeEditorDocument(document, session, capture, comments, injectedMarkers, saves, yieldSave, true);
  }
  saves.saved = saved;
  lastFiles.set(saves, saved);
  saves.keptUnchanged = keptUnchanged;
  saves.structureDropped = structureDropped;
  return saved;
}

/**
 * Paragraphs the session's last editor save wrote as their source bytes although their run
 * formatting changed, because writing them would have dropped structure; absent when none were.
 */
export function editorSaveKeptUnchanged(session: YrsSession): DocxSavedDocument['keptUnchanged'] {
  return records.get(session)?.keptUnchanged;
}

/** Story parts the session's last editor save wrote whole with less structure, see `DocxSavedDocument.structureDropped`. */
export function editorSaveStructureDropped(session: YrsSession): DocxSavedDocument['structureDropped'] {
  return records.get(session)?.structureDropped;
}

/**
 * `document` with the comments a save writes, the stories they are anchored
 * in projected again with them: the editor projects its host's comments.
 * With replies, its body paragraphs are its own for their range markers.
 */
function withSavedComments(
  document: Document,
  session: YrsSession,
  comments: Comment[],
  record?: EditorSaveRecord,
  fallback: ReadonlyMap<number, string> = new Map()
): SaveModel {
  const commentIds = record?.commentIds;
  const base: Document = {
    ...document,
    package: { ...document.package, document: { ...document.package.document, comments } },
  };
  carryGate(document, base);
  const storyIds = new Set<string>(fallback.values());
  for (const comment of comments) {
    try {
      for (const anchor of session.resolveComment(commentIds?.get(comment.id) ?? String(comment.id))) {
        storyIds.add(dirtyProjectionStory(anchor.story));
      }
    } catch {
      // Replies and comments whose anchors are gone hold no range.
    }
  }
  const saved = storyIds.size > 0
    ? withCrossingFallback(session, new Set(fallback.keys()), () => yrsToDocument(session, base, {
      storyIds,
      ...(commentIds?.size ? { commentIds } : {}),
    }))
    : base;
  const whole = new Map(
    [...crossingWrittenWhole(document), ...crossingWrittenWhole(saved)].filter(([id]) => !fallback.has(id))
  );
  if (!comments.some((comment) => comment.parentId != null)) return { document: saved, whole };
  const body = saved.package.document;
  const owned: Document = {
    ...saved,
    package: {
      ...saved.package,
      document: { ...body, content: ownProjectedParagraphs(body.content) },
    },
  };
  carryGate(saved, owned);
  return { document: owned, whole };
}

/**
 * Saves `projected`, the editor's projection of `session`, with the host's
 * `comments`. `record` holds the earlier saves; the session's own by default.
 * @internal
 */
export async function saveEditorDocument(
  session: YrsSession,
  projected: Document,
  comments: Comment[],
  record?: EditorSaveRecord,
  yieldSave?: () => Promise<void>
): Promise<ArrayBuffer> {
  if (yieldSave) await yieldSave();
  let identities: DocxSessionSave['identities'] | undefined;
  if (yieldSave && projected.originalBuffer) {
    identities = session.paragraphIdentities();
    engineProgress();
    await yieldSave();
  }
  const capture = projected.originalBuffer ? captureSessionSave(session, identities) : null;
  engineProgress();
  if (yieldSave) await yieldSave();
  const { document, injected } = checkedSaveModel((fallback) => {
    const model = withSavedComments(projected, session, comments, record, fallback);
    engineProgress();

    // Inject commentRangeStart/End for reply comments that share the parent's range.
    // Pages/Word require every comment (including replies) to have range markers in document.xml.
    const injectedReplies = injectReplyRangeMarkers(model.document.package.document.content, comments);
    // Also inject range markers for comments that reply to tracked changes.
    const injectedTCReplies = injectTCReplyRangeMarkers(model.document.package.document.content, comments);
    return { ...model, injected: injectedReplies || injectedTCReplies };
  });

  engineProgress();
  return writeEditorDocument(
    document,
    session,
    capture,
    comments,
    injected,
    record ?? sessionRecord(session),
    yieldSave
  );
}
