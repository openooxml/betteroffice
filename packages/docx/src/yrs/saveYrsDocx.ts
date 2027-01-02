import { DocxSectionError, sectionPropertiesEqual } from './sections';
import { preloadOpcWasm, rezipContainer, unzipContainer } from '../docx/wasm';
/** Session save that reports where each saved paragraph can be found after reopening. */

import { engineProgress } from '../utils/engineProgress';
import type { RepackOptions } from '../docx/rezip';
import {
  headerFooterAliasOf,
  isWrittenByCanonical,
  markHeaderFooterAlias,
} from '../docx/headerFooterAliasProjection';
import { readModelSaveDirectory, readModelSaveMember } from '../docx/modelSave';
import type { RustParagraphIds } from '../docx/rustSaveFacade';
import { newPictureIds, writeDocumentWithRustOrdinals } from '../docx/rustSaveWriter';
import { parseDocumentWithRust } from '../docx/rustParseFacade';
import { preloadParseWasm } from '../docx/parseWasm';
import { holdsPassages, partOf, replaceModelSaveMember } from '../docx/modelSave';
import { serializeSectionProperties } from '../docx/serializer';
import type { Comment, Paragraph, Watermark } from '../types/content';
import type { BlockContent, Document, ParagraphContent, SectionProperties } from '../types/document';
import type { YrsCommentInfo, YrsSession } from './index';
import { partsWithStrayCommentMarks } from './commentMarkParts';
import { checkedProjection } from './commentRangeCheck';
import { resolveCommentMedia } from './hostMedia';
import { editorSaveKeys, noteSeparatorKeys } from './editorSaveKeys';
import { fieldsInChangesSessions } from './fieldsInChanges';
import { withAddedFootnotes, withoutUnusedFootnotes } from './addedFootnotes';
import { modelReferences } from './noteSave';
import { correctedHeadersFooters, endsInSectionBreak, lackingReferences, listedSections, mainDocument, mainDocumentPart, removedHeadersFooters, withLivingHeadersFooters } from './headerFooterSave';
import { openedSections, withoutInheritedReferences } from './inheritedReferences';
import { savedCommentIds } from './residentCommentProjection';
import type { ResidentPartMetadata } from './residentParts';
import { withSectionsAsNow } from './savedSections';
import { sectionSavePlanTestSeam, type SectionPlanInputObserver } from './sectionSavePlanTestSeam';
import { breaksInTheirPlaces, breaksUntold, toldBreaks } from './breakPlaces';
import { savedBreaks, type WrittenAnew } from './savedBreaks';
import { fileDigest, keepWrittenFile, sameBytes, writtenFiles } from './writtenFiles';
import { headerFooterStory, sessionMaterializedSource, sessionPartMetadata, sessionSourceNoteSeparators, sessionSourcePackage, workerSavedSessions } from './sessionInternals';
import { refuseUnavailableTables } from './tableUnavailable';
import type {
  DocxParagraphIdentitySnapshot,
  DocxParagraphSavePlan,
  DocxPersistedParagraphAnchor,
  DocxSessionParagraphAnchor,
  DocxSourceParagraphAnchor,
} from './paragraphIdentity';
import {
  assertCommentBookmarkReplacement, projectedSessionKey, restoreBlockBookmarks, yrsToDocument,
} from './yrsToDocument';
import {
  createdListReferences, plannedListDefinitions, RelationshipTargetError, resolvedRelationshipTarget, withCreatedListIds,
  writeListDefinitionParts,
  writeStylesPart,
} from './listDefinitionSave';
import { missingTableStyles, withStyle } from './tableStyleSave';

/** A saved paragraph's session anchor and the persisted anchor that resolves to it once reopened. */
export interface DocxSavedParagraph {
  session: DocxSessionParagraphAnchor;
  persisted: DocxPersistedParagraphAnchor;
}

const KEPT_UNCHANGED = 'DOCX_KEPT_UNCHANGED structure ';
const KEPT_PARAGRAPHS = 'DOCX_KEPT_PARAGRAPHS ';
const STRUCTURE_DROPPED = 'DOCX_STRUCTURE_DROPPED ';

/** A story part written with fewer structural elements than its source, see {@link DocxSavedDocument.structureDropped}. */
export interface DocxDroppedStructure {
  part: string;
  dropped: string[];
  /** Surviving paragraphs with a Word paragraph ID that hold less, up to 200 per part. */
  paragraphs: Array<{ ordinal: number; paraId: string; text: string; dropped: string[] }>;
}

/** A paragraph a save wrote as its source bytes, see {@link DocxSavedDocument.keptUnchanged}. */
export interface DocxKeptParagraph {
  part: string;
  ordinal: number;
  paraId?: string;
  /** The start of the paragraph's text. */
  text: string;
  /** `part` when no safe paragraph splice applied and the whole part kept its source bytes. */
  scope: 'paragraph' | 'part';
  /** The source elements writing it would have dropped. */
  dropped: string[];
}

export interface DocxSavedDocument {
  bytes: Uint8Array;
  /**
   * Every session paragraph the bytes hold with a Word paragraph ID, in
   * document order. Stories that share a part are views of its paragraphs:
   * each view the part holds is listed, and its persisted anchor resolves to
   * the first story's view once reopened.
   */
  paragraphs: DocxSavedParagraph[];
  /**
   * Saved paragraphs whose Word paragraph ID the live session reassigned
   * while the save was written, such as by a duplicate repair after a remote
   * update: their persisted anchor finds them in these bytes, not in the
   * live session.
   */
  conflicts: DocxSavedParagraph[];
  /**
   * Paragraphs written as their source bytes although their run formatting changed, because
   * writing them from the session would have dropped structure the source holds (a hyperlink,
   * smart tag, field, drawing alternate). The session still shows their new formatting; the
   * saved file keeps the old. Absent when there are none.
   */
  keptUnchanged?: { structure: number; paragraphs: DocxKeptParagraph[] };
  /**
   * Story parts this save had to write whole, which hold fewer structural elements than their
   * source, such as after an edit to a table's rows that no paragraph splice can record. The edits
   * may account for them, as a deleted row does. Any part that holds fewer foreign
   * elements, XML comments or processing instructions than its source is listed too, the last
   * two as `#comment` and `#processing-instruction` in `dropped`. Absent when no part lost any.
   */
  structureDropped?: DocxDroppedStructure[];
}

/** @internal */
export interface DocxCommentSaveIdentity {
  id: number;
  paraId?: string;
  durableId?: string;
}

/** @internal */
export interface DocxCommentSaveBaseline {
  bytes: Uint8Array;
  comments: readonly YrsCommentInfo[];
}

export interface DocxSaveOptions extends RepackOptions {
  /** @internal */
  useLocalProvenance?: boolean;
  /** @internal */
  commentIdentities?: ReadonlyMap<string, DocxCommentSaveIdentity>;
  /** @internal */
  commentBaseline?: DocxCommentSaveBaseline;
  /** @internal */
  commentDeletion?: boolean;
}

function storyBlocks(document: Document): BlockContent[][] {
  const pkg = document.package;
  const headerFooterBlocks = [pkg.headers, pkg.footers].flatMap((entries) =>
    entries
      ? [...entries].flatMap(([, part]) =>
          isWrittenByCanonical(part, entries) ? [] : [part.content]
        )
      : []
  );
  return [
    pkg.document.content,
    ...headerFooterBlocks,
    ...(pkg.footnotes ?? []).map((note) => note.content),
    ...(pkg.endnotes ?? []).map((note) => note.content),
  ];
}

const COMMENTS_PART = 'word/comments.xml';
const FOOTNOTES_PART = 'word/footnotes.xml';
const COMMENT_SOURCE_PARTS = [COMMENTS_PART, 'word/commentsExtended.xml', 'word/commentsIds.xml', 'word/commentsExtensible.xml', 'word/_rels/comments.xml.rels', '[Content_Types].xml', 'word/_rels/document.xml.rels', 'docProps/core.xml'];

function commentSourceBuffer(original: ArrayBuffer, baseline: Uint8Array): ArrayBuffer {
  const parts = unzipContainer(new Uint8Array(original));
  const saved = unzipContainer(baseline);
  for (const path of COMMENT_SOURCE_PARTS) {
    if (saved[path]) parts[path] = saved[path];
    else delete parts[path];
  }
  // The save writes an added part itself while the document still needs it.
  const added = Object.keys(saved).filter((path) => /^word\/[^/]*\.xml$/.test(path) && !parts[path]);
  for (const path of added.length ? ['[Content_Types].xml', 'word/_rels/document.xml.rels'] : []) {
    const xml = new TextDecoder().decode(parts[path]).replace(/<(?:Override|Relationship)\b[^>]*>/g, (tag) =>
      added.some((part) => tag.includes(`PartName="/${part}"`) || tag.includes(`Target="${part.slice('word/'.length)}"`)) ? '' : tag);
    parts[path] = new TextEncoder().encode(xml);
  }
  return Uint8Array.from(rezipContainer(parts)).buffer;
}

function commentBlocks(body: unknown): BlockContent[] | undefined {
  return Array.isArray(body) && body.every(entry =>
    entry && ['paragraph', 'table', 'blockSdt', 'rawXml'].includes(entry.type)
  ) ? body as BlockContent[] : undefined;
}

function commentContent(body: unknown): Paragraph[] {
  const blocks = commentBlocks(body);
  if (blocks && blocks.length > 0) {
    return blocks.filter((block): block is Paragraph => block.type === 'paragraph');
  }
  const text = typeof body === 'string' ? body : '';
  return [
    {
      type: 'paragraph',
      formatting: {},
      content: text ? [{ type: 'run', formatting: {}, content: [{ type: 'text', text }] }] : [],
    },
  ];
}

function commentBodyKey(body: unknown): string | undefined {
  return JSON.stringify(body, (_key, value: unknown) => {
    if (!value || typeof value !== 'object' || Array.isArray(value)) return value;
    return Object.fromEntries(Object.entries(value).sort(([left], [right]) => left < right ? -1 : left > right ? 1 : 0));
  });
}

function savedComments(
  session: YrsSession,
  base: Document,
  identities?: ReadonlyMap<string, DocxCommentSaveIdentity>,
  baseline?: readonly YrsCommentInfo[]
): { comments: Comment[]; sessionIds: Map<number, string>; changed: boolean } {
  const source = base.package.document.comments ?? [];
  const listed = session.listComments();
  resolveCommentMedia(listed, (token) => session.mediaDataUrl(token));
  const ids = savedCommentIds(source.map((comment) => comment.id), listed,
    identities && new Map([...identities].map(([id, identity]) => [id, identity.id])));
  const held = new Map(listed.map((comment) => [comment.id, comment]));
  const prior = structuredClone([...(baseline ?? [])]);
  resolveCommentMedia(prior, (token) => session.mediaDataUrl(token));
  const previous = new Map(prior.map(comment => [comment.id, comment]));
  const aliases = new Map<number, string>(identities && [...identities].map(([id, identity]) => [identity.id, id]));
  const sessionId = (comment: Comment) => aliases.get(comment.id) ?? String(comment.id);
  let retained: Set<string> | undefined;
  if (source.some(comment => !held.has(sessionId(comment)))) {
    const read = session.exportStructured({ revisionView: 'markup', stories: ['comments'], maxBlocks: 1_000_000, maxBytes: 67_108_864 });
    if (!read.ok || read.content.truncated) throw new Error('The remaining source comments could not be read for saving');
    retained = new Set(read.content.stories.flatMap(story => story.comment ? [story.comment.id] : []));
  }
  let changed = false;
  const parentOf = (parentId: string | null) => {
    if (parentId === null) return undefined;
    const id = ids.get(parentId);
    if (id !== undefined) return id;
    const numeric = Number(parentId);
    return Number.isFinite(numeric) && String(numeric) === parentId ? numeric : undefined;
  };
  const comments = source.filter(comment => {
    if (!retained || retained.has(sessionId(comment))) return true;
    changed = true;
    return false;
  }).map((comment) => {
    const key = sessionId(comment);
    const entry = held.get(key);
    const before = previous.get(key);
    held.delete(key);
    if (!entry || (!entry.author && !entry.date && entry.body == null &&
      !entry.done && entry.parentId === null)) return comment;
    const priorBody = before ? before.body : comment.blockContent ?? comment.content;
    const bodyChanged = entry.body != null && commentBodyKey(entry.body) !== commentBodyKey(priorBody);
    const author = before && entry.author === before.author ? comment.author : entry.author;
    const date = entry.date === (before?.date ?? comment.date ?? '') ? comment.date : entry.date || undefined;
    const parentId = parentOf(entry.parentId);
    if (!bodyChanged && author === comment.author && date === comment.date &&
      entry.done === (comment.done ?? false) && parentId === comment.parentId) return comment;
    changed = true;
    if (bodyChanged) assertCommentBookmarkReplacement(comment.blockContent ?? comment.content);
    const content = bodyChanged ? commentContent(entry.body) : undefined;
    const blocks = commentBlocks(entry.body) ?? content ?? [];
    const restored = content ? restoreBlockBookmarks(blocks, comment.blockContent ?? comment.content, `comment:${comment.id}`) : blocks;
    return {
      ...comment, author, date, done: entry.done, parentId,
      ...(comment.status === undefined ? {} : { status: entry.done ? 'resolved' as const : 'active' as const }),
      ...(content ? { content, blockContent: restored === blocks ? undefined : restored } : {}),
    };
  });
  const sessionIds = new Map([...ids].filter(([id, numeric]) => id !== String(numeric)).map(([id, numeric]) => [numeric, id]));
  for (const entry of held.values()) {
    changed = true;
    const id = ids.get(entry.id)!;
    const identity = identities?.get(entry.id);
    if (String(id) !== entry.id) sessionIds.set(id, entry.id);
    comments.push({
      id,
      ...(identity?.paraId ? { paraId: identity.paraId } : {}),
      ...(identity?.durableId ? { durableId: identity.durableId } : {}),
      author: entry.author,
      done: entry.done,
      parentId: parentOf(entry.parentId),
      ...(entry.date ? { date: entry.date } : {}),
      content: commentContent(entry.body),
    });
  }
  return { comments, sessionIds, changed };
}

/** The session paragraphs a projection writes with a Word paragraph ID. */
function savedParagraphs(
  document: Document,
  identities: DocxParagraphIdentitySnapshot
): DocxSavedParagraph[] {
  const byKey = new Map(
    identities.paragraphs.flatMap((identity) =>
      identity.session ? [[identity.session.paraId, identity] as const] : []
    )
  );
  const saved: DocxSavedParagraph[] = [];
  const visit = (blocks: readonly BlockContent[]): void => {
    for (const block of blocks) {
      if (block.type === 'table') {
        for (const row of block.rows) for (const cell of row.cells) visit(cell.content);
      } else if (block.type === 'blockSdt') {
        visit(block.content);
      } else if (block.type === 'paragraph' && block.paraId) {
        const key = projectedSessionKey(block);
        const identity = key === undefined ? undefined : byKey.get(key);
        if (!identity?.session || !identity.persisted) continue;
        saved.push({
          session: identity.session,
          persisted: { ...identity.persisted, paraId: block.paraId },
        });
      }
    }
  };
  for (const blocks of storyBlocks(document)) visit(blocks);
  return saved;
}

/**
 * `blocks` with each paragraph, in table cells and block content controls
 * too, replaced by `map`'s result and dropped where it is `null`; the same
 * array when nothing changes.
 */
function mapParagraphs(
  blocks: BlockContent[],
  map: (paragraph: Paragraph) => Paragraph | null
): BlockContent[] {
  const kept: BlockContent[] = [];
  let changed = false;
  for (const block of blocks) {
    let next: BlockContent | null = block;
    if (block.type === 'paragraph') {
      next = map(block);
    } else if (block.type === 'table') {
      const rows = block.rows.map((row) => {
        const cells = row.cells.map((cell) => {
          const content = mapParagraphs(cell.content, map);
          return content === cell.content ? cell : { ...cell, content };
        });
        return cells.every((cell, index) => cell === row.cells[index]) ? row : { ...row, cells };
      });
      if (rows.some((row, index) => row !== block.rows[index])) next = { ...block, rows };
    } else if (block.type === 'blockSdt') {
      const content = mapParagraphs(block.content, map);
      if (content !== block.content) next = { ...block, content };
    }
    changed ||= next !== block;
    if (next) kept.push(next);
  }
  return changed ? kept : blocks;
}

/** `document` with `map` applied to the paragraphs of every story; see {@link mapParagraphs}. */
function mapStoryParagraphs(
  document: Document,
  map: (paragraph: Paragraph) => Paragraph | null
): Document {
  const withContent = <T extends { content: BlockContent[] }>(owner: T): T => {
    const content = mapParagraphs(owner.content, map);
    return content === owner.content ? owner : { ...owner, content };
  };
  const pkg = document.package;
  const parts = (stories: typeof pkg.headers) =>
    stories && new Map(
      [...stories].map(([id, part]) => {
        const projected = withContent(part);
        const canonicalRId = headerFooterAliasOf(part);
        if (projected !== part && canonicalRId !== undefined) {
          markHeaderFooterAlias(projected, canonicalRId);
        }
        return [id, projected] as const;
      })
    );
  return {
    ...document,
    package: {
      ...pkg,
      document: withContent(pkg.document),
      headers: parts(pkg.headers),
      footers: parts(pkg.footers),
      footnotes: pkg.footnotes?.map(withContent),
      endnotes: pkg.endnotes?.map(withContent),
    },
  };
}

/** `document` without the editor-only paragraphs the session has not authored into. */
function withoutSyntheticParagraphs(
  document: Document,
  identities: DocxParagraphIdentitySnapshot
): Document {
  const synthetic = new Set(
    identities.paragraphs.flatMap(({ origin, session }) =>
      origin === 'synthetic' && session ? [session.paraId] : []
    )
  );
  if (synthetic.size === 0) return document;
  return mapStoryParagraphs(document, (paragraph) => {
    const key = projectedSessionKey(paragraph);
    const empty = paragraph.content.every(node =>
      node.type === 'run' && node.content.every(content =>
        content.type === 'break' && (content.breakType === 'page' || content.breakType === 'column')
      )
    );
    return empty && key !== undefined && synthetic.has(key)
      ? null
      : paragraph;
  });
}

/**
 * `document` with each paragraph of a spliced part marked with the source occurrence it was seeded from, and with the
 * content `breaksPlaced` has for those whose breaks the document holds elsewhere, or without as many breaks at its front.
 */
function withSourceOrdinals(
  document: Document,
  parts: NonNullable<DocxParagraphSavePlan['splicedParts']>,
  origins: ReadonlyMap<string, FieldOrigins>,
  breaksPlaced: ReadonlyMap<string, ParagraphContent[] | number>
): Document {
  const ordinals = new Map(
    parts.flatMap(({ paragraphs }) => paragraphs.map(([ordinal, key]) => [key, ordinal] as const))
  );
  if (ordinals.size === 0 && origins.size === 0 && breaksPlaced.size === 0) return document;
  return mapStoryParagraphs(document, (paragraph) => {
    const key = projectedSessionKey(paragraph) ?? '';
    const sourceOrdinal = ordinals.get(key) ?? paragraph.sourceOrdinal;
    const fieldOrigins = origins.get(key);
    const placed = breaksPlaced.get(key);
    const content = typeof placed === 'number' ? paragraph.content.slice(placed) : placed;
    return fieldOrigins === undefined && paragraph.sourceOrdinal === sourceOrdinal && content === undefined
      ? paragraph
      : {
          ...paragraph,
          ...(content && { content }),
          ...(sourceOrdinal === undefined ? {} : { sourceOrdinal }),
          ...(fieldOrigins && { fieldOrigins }),
        };
  });
}

type TouchedParts = Array<NonNullable<RustParagraphIds['touchedParts']>[number] & { opened?: string; names?: LineNames }>;
/** What the plan calls the lines written without an ID, in the order they are written, by the note they stand in. */
type LineNames = Array<[note: string | null, names: Array<string | null>]>;

/** `touched` with the names of the lines `document` is written with, for a part where the plan goes by them. */
function withLineNames(touched: TouchedParts, document: Document, bodyPart: string | undefined): TouchedParts {
  const pkg = document.package;
  let boxed = false;
  // A block kept as XML is written with the lines it holds, and a cell without one gets one.
  const names = (content: BlockContent[]): Array<string | null> => content.flatMap((block): Array<string | null> => {
    if (block.type === 'table') return block.rows.flatMap(({ cells }) => cells.flatMap((cell) =>
      cell.content.every((inner) => inner.type === 'rawXml' && /^\s*<w:bookmark(?:Start|End)\b/.test(inner.xml)) ? [null] : names(cell.content)));
    if (block.type === 'blockSdt') return names(block.content);
    boxed ||= block.type === 'rawXml' && block.xml.includes('txbxContent');
    if (block.type === 'rawXml') return Array.from(block.xml.matchAll(/<w:p[\s/>]/g), () => null);
    const key = projectedSessionKey(block);
    return [block.paraId || key === undefined ? null : `#${key}`];
  });
  // Lines in a text box are no lines of the story: with one in such a block none has a name.
  const named = (note: string | null, content: BlockContent[]): LineNames => {
    boxed = false;
    const lines = names(content);
    return boxed ? [] : [[note, lines]];
  };
  const written = (part: string): LineNames => {
    if (part === bodyPart) return named(null, pkg.document.content);
    const related = [...pkg.relationships ?? []].filter(([, { target }]) => partPath(target) === part.toLowerCase());
    const [story] = related.flatMap(([id]) => pkg.headers?.get(id) ?? pkg.footers?.get(id) ?? []);
    if (story) return named(null, story.content);
    const relation = related[0]?.[1];
    const notes = relation?.type.endsWith('/footnotes') ? pkg.footnotes : relation?.type.endsWith('/endnotes') ? pkg.endnotes : undefined;
    return (notes ?? []).flatMap(({ id, content }) => named(String(id), content));
  };
  return touched.map((entry) => {
    const { unedited = [], lines } = entry;
    const called = [...unedited, ...lines?.edited ?? []].map(([, name]) => name).concat(lines?.made ?? []);
    return called.some((name) => name.startsWith('#')) ? { ...entry, names: written(entry.part) } : entry;
  });
}

/** The text of one part of `file`, whose pictures stay as they are packed. Notes are in the part the main document links. */
function partText(file: ArrayBuffer, part: string): string | null {
  const notes = /^word\/((?:foot|end)notes)\.xml$/.exec(part)?.[1];
  const member = readModelSaveDirectory(file)?.get((notes && mainDocument(file).partOf(notes)) ?? part);
  const bytes = (member && readModelSaveMember(new DataView(file), member)) ?? unzipContainer(new Uint8Array(file))[part];
  return bytes ? new TextDecoder().decode(bytes) : null;
}

/** Which fields of an opened part those of a line are. */
type FieldOrigins = { part: string; fields: unknown[] };

/**
 * The plan of a write, with the text watermark each opened header had, for a save over an earlier one's file, and the
 * opened parts that field origins name, with their text for such a save.
 */
type SavePlan = RustParagraphIds & {
  openedWatermarks?: Array<[string, Watermark | null]>;
  openedFields?: Array<[part: string, xml: string | null]>;
};

/**
 * `touched`, which names paragraphs by their place in the source, for `written`, a file of the
 * same session, where they may stand elsewhere: every paragraph whose ID is not known as one
 * nobody touched. One without an ID keeps its place. What nobody is shown comes back from the
 * `opened` file, whose paragraphs the rest of each entry names.
 */
function touchedInWritten(
  touched: TouchedParts, written: ArrayBuffer, { paragraphs }: DocxParagraphIdentitySnapshot, opened?: ArrayBuffer
): TouchedParts {
  const files = unzipContainer(new Uint8Array(written));
  // What was edited since the opening says nothing of what was edited since that file.
  return touched.map(({ part, touched, ...shown }) => {
    const source = opened && Object.keys(shown).length ? partText(opened, part) : null;
    const entry = { part, touched, ...(source === null ? {} : { ...shown, opened: source }) };
    if (entry.touched.length === 0) return entry;
    const edited = new Set(entry.touched), same = new Set<string>();
    for (const { source, ooxmlParaId } of paragraphs) {
      if (ooxmlParaId && source?.partUri === `/${entry.part}` && !edited.has(source.paragraphOrdinal)) {
        same.add(ooxmlParaId.toUpperCase());
      }
    }
    const tags = [...new TextDecoder().decode(files[entry.part]).matchAll(/<w:p(?=[\s/>])[^>]*>/g)];
    const ids = tags.map(([tag]) => /\s(?:[\w.-]+:)?paraId\s*=\s*(["'])(.*?)\1/.exec(tag)?.[2]?.toUpperCase());
    const isTouched = (id: string | undefined, place: number) => id === undefined ? edited.has(place) : !same.has(id);
    return { ...entry, touched: ids.flatMap((id, place) => isTouched(id, place) ? [place] : []) };
  });
}

/** Source ordinals in the body writer's paragraph traversal order. */
function wholeBodySourceOrdinals(document: Document, identities: DocxParagraphIdentitySnapshot) {
  const { packageSha256 } = identities;
  if (!packageSha256) return undefined;
  const byKey = new Map<string, DocxSourceParagraphAnchor | null>();
  for (const { session, source } of identities.paragraphs) {
    if (!session) continue;
    const key = session.paraId;
    byKey.set(key, !byKey.has(key) && source && source.packageSha256 === packageSha256 ? source : null);
  }
  let part: string | undefined;
  let conflictingParts = false;
  const ordinals: Array<number | null> = [];
  mapParagraphs(document.package.document.content, (paragraph) => {
    const key = projectedSessionKey(paragraph);
    const source = key === undefined ? undefined : byKey.get(key);
    if (source) {
      const path = source.partUri.replace(/^\//, '');
      part ??= path;
      conflictingParts ||= part !== path;
    }
    ordinals.push(source && !paragraph.paraId ? source.paragraphOrdinal : null);
    return paragraph;
  });
  if (part && !conflictingParts && ordinals.some(ordinal => ordinal !== null)) {
    return { part, packageSha256, ordinals };
  }
}

/** The identities and paragraph ID plan a session save applies. @internal */
export interface DocxSessionSave {
  identities: DocxParagraphIdentitySnapshot;
  plan: DocxParagraphSavePlan;
}

/** Captures a save of `session`, in the task that projects the saved document. @internal */
export function captureSessionSave(
  session: YrsSession,
  identities: DocxParagraphIdentitySnapshot = session.paragraphIdentities()
): DocxSessionSave {
  return captureSessionSaveInternal(session, false, identities);
}

function captureSessionSaveInternal(
  session: YrsSession,
  useLocalProvenance = false,
  identities: DocxParagraphIdentitySnapshot = session.paragraphIdentities()
): DocxSessionSave {
  engineProgress();
  const plan = useLocalProvenance ? session.paragraphSavePlanWithLocalProvenance() : session.paragraphSavePlan();
  engineProgress();
  return { identities, plan };
}

function sectionSaveMetadata(document: Document): string {
  const pkg = document.package;
  const keys = editorSaveKeys({ ...document, package: { ...pkg, document: {
    ...pkg.document, sections: undefined, finalSectionProperties: undefined,
  } } });
  return JSON.stringify({
    keys, numbering: pkg.numbering, settings: pkg.settings, styles: pkg.styles,
    theme: pkg.theme, fontTable: pkg.fontTable, properties: pkg.properties,
    background: pkg.background, customRootBindings: pkg.document.customRootBindings,
    commentAuthors: pkg.document.commentAuthors,
    footnoteSeparators: pkg.footnoteSeparators, endnoteSeparators: pkg.endnoteSeparators,
  }, (_key, value) => value instanceof Map ? [...value] : value);
}

const MODELED_SECTION_CHILDREN = new Set(['headerReference', 'footerReference', 'footnotePr', 'endnotePr', 'type', 'pgSz', 'pgMar', 'paperSrc', 'pgBorders', 'lnNumType', 'pgNumType', 'cols', 'vAlign', 'titlePg', 'bidi', 'docGrid']);

/** Whether every `sectPr` in `xml` holds only children the document model carries, so an ordinary save rewrites them whole. */
function sectionsModeled(xml: string): boolean {
  let depth = 0;
  let prefix = '';
  for (const [, close, name, empty] of xml.matchAll(/<(\/?)([\w.-]+(?::[\w.-]+)?)(?:[^>"']|"[^"]*"|'[^']*')*?(\/?)>/g)) {
    const [space, local] = name!.includes(':') ? name!.split(':') as [string, string] : ['', name!];
    if (depth === 0) {
      if (local === 'sectPr' && !close && !empty) { depth = 1; prefix = space; }
      continue;
    }
    if (close) { depth -= 1; continue; }
    if (depth === 1 && (space !== prefix || !MODELED_SECTION_CHILDREN.has(local))) return false;
    if (!empty) depth += 1;
  }
  return true;
}

/**
 * Section edits the save composes into the source body part, or no `plan`
 * when only the ordinary save, writing the body from the model, can carry
 * them. `lossy` marks an added boundary that only the composer can write
 * without dropping section XML the document model does not carry, and
 * `strict` boundaries placed after a structural edit in a body holding
 * paragraphs the model does not list, which the ordinary save would rewrite.
 * Undefined when the session changed no section.
 */
async function sectionSavePlan(
  session: YrsSession, output: Document, capture: DocxSessionSave, originalBuffer: ArrayBuffer,
  observeInput?: SectionPlanInputObserver, source = sessionMaterializedSource(session)
): Promise<{ plan?: NonNullable<RustParagraphIds['sectionEdits']>; lossy: boolean; strict?: boolean } | undefined> {
  if (!source) {
    observeInput?.(source, []);
    return undefined;
  }
  const plannedSplices = [...(capture.plan.splicedParts ?? []), ...(capture.plan.sectionSplicedParts ?? [])];
  const sourceParagraphs: Paragraph[] = [];
  const outputParagraphs: Paragraph[] = [];
  const visit = (blocks: readonly BlockContent[], paragraphs: Paragraph[]) => {
    for (const block of blocks) {
      if (block.type === 'paragraph') paragraphs.push(block);
      else if (block.type === 'table') for (const row of block.rows) for (const cell of row.cells) visit(cell.content, paragraphs);
      else if (block.type === 'blockSdt') visit(block.content, paragraphs);
    }
  };
  visit(source.package.document.content, sourceParagraphs);
  visit(output.package.document.content, outputParagraphs);
  const body = new Set(source.package.document.content.filter(block => block.type === 'paragraph'));
  const byOrdinal = new Map(sourceParagraphs.map((paragraph, index) => [paragraph.sourceOrdinal ?? index, paragraph]));
  const donors = sourceParagraphs.flatMap((paragraph, index) => body.has(paragraph) && paragraph.sectionProperties ? [{ ordinal: paragraph.sourceOrdinal ?? index, properties: paragraph.sectionProperties }] : []);
  const structural = plannedSplices.some(part => part.inserted?.length || part.removed?.length);
  const contiguous = sourceParagraphs.every((paragraph, index) => (paragraph.sourceOrdinal ?? index) === index);
  const originalByKey = new Map(capture.identities.paragraphs.flatMap(identity => identity.session && identity.source && identity.session.story === 'body' ? [[identity.session.paraId, identity.source.paragraphOrdinal] as const] : []));
  const sections = session.listSections?.() ?? [];
  const sectionChanges = sections.some(section => {
    const before = section.closingParagraphId === 'final' ? source.package.document.finalSectionProperties ?? {}
      : byOrdinal.get(originalByKey.get(section.closingParagraphId) ?? -1)?.sectionProperties;
    return !sectionPropertiesEqual(before, section.authored);
  });
  if (!sectionChanges) {
    observeInput?.(source, sections);
    return undefined;
  }
  const edits: NonNullable<RustParagraphIds['sectionEdits']>['edits'] = [];
  const bodyParagraphs = output.package.document.content.filter(block => block.type === 'paragraph');
  const sourcePositions = new Map<object, number>();
  let legacy = false;
  let addedBoundary = false;
  const partUri = capture.identities.paragraphs.find(identity => identity.session?.story === 'body' && identity.source)?.source?.partUri;
  const part = partUri?.replace(/^\//, '') ?? 'word/document.xml';
  await preloadOpcWasm();
  const bytes = unzipContainer(new Uint8Array(originalBuffer))[part];
  observeInput?.(source, sections, bytes);
  const lossy = () => addedBoundary && !(bytes instanceof Uint8Array && sectionsModeled(new TextDecoder().decode(bytes)));
  const ordinary = (message: string) => {
    if (lossy()) throw new DocxSectionError('unsupported', message);
    return { lossy: false };
  };
  const supported = new Set(['orientation', 'pageWidth', 'pageHeight', 'marginTop', 'marginBottom', 'marginLeft', 'marginRight', 'headerDistance', 'footerDistance', 'gutter', 'sectionStart']);
  const changed = (before: object, after: object): Record<string, unknown> | undefined => {
    const patch: Record<string, unknown> = {};
    for (const key of new Set([...Object.keys(before), ...Object.keys(after)])) {
      const a = (before as Record<string, unknown>)[key];
      const b = (after as Record<string, unknown>)[key];
      if (sectionPropertiesEqual(a, b)) continue;
      if (!supported.has(key) || b === undefined) return undefined;
      patch[key] = b;
    }
    return patch;
  };
  for (const block of output.package.document.content) {
    if (block.type !== 'paragraph' || !block.sectionProperties) continue;
    const key = projectedSessionKey(block);
    const ordinal = key === undefined ? undefined : originalByKey.get(key);
    const prior = ordinal === undefined ? undefined : byOrdinal.get(ordinal)?.sectionProperties;
    if (prior && sectionPropertiesEqual(prior, block.sectionProperties)) continue;
    addedBoundary ||= !prior;
    const at = outputParagraphs.indexOf(block);
    const following = outputParagraphs.slice(at).map(p => originalByKey.get(projectedSessionKey(p) ?? '')).find(ordinal => ordinal !== undefined);
    const preceding = outputParagraphs.slice(0, at).reverse().map(p => originalByKey.get(projectedSessionKey(p) ?? '')).find(ordinal => ordinal !== undefined);
    let donor = prior ? { ordinal: ordinal!, properties: prior } : donors.find(donor => following !== undefined && donor.ordinal >= following);
    let properties = changed(donor?.properties ?? source.package.document.finalSectionProperties ?? {}, block.sectionProperties);
    if (!properties && ordinal === undefined && preceding !== undefined) {
      const previous = donors.find(donor => donor.ordinal === preceding);
      const inherited = previous && changed(previous.properties, block.sectionProperties);
      if (inherited) { donor = previous; properties = inherited; }
    }
    if (!properties) { legacy = true; continue; }
    const edit = { paragraph: bodyParagraphs.indexOf(block), bodyParagraphs: bodyParagraphs.length, donor: donor?.ordinal ?? null, properties };
    edits.push(edit);
    if (!structural) sourcePositions.set(edit, ordinal ?? at);
  }
  const final = output.package.document.finalSectionProperties ?? {};
  if (!sectionPropertiesEqual(final, source.package.document.finalSectionProperties ?? {})) {
    const properties = changed(source.package.document.finalSectionProperties ?? {}, final);
    if (!properties) legacy = true;
    else edits.push({ paragraph: null, donor: null, properties });
  }
  if (legacy) return ordinary('Cannot safely compose section patches with legacy section properties');
  if (edits.length === 0) return undefined;
  if (!(bytes instanceof Uint8Array)) return ordinary('Section source part is unavailable');
  const digest = await crypto.subtle.digest('SHA-256', Uint8Array.from(bytes).buffer);
  const knownParts = new Set([part, ...capture.identities.paragraphs.flatMap(identity => identity.source ? [identity.source.partUri.replace(/^\//, '')] : []), ...plannedSplices.map(part => part.part)]);
  const onlySections = capture.identities.paragraphs.every(identity => !identity.session || identity.source !== null || identity.origin === 'synthetic') && sectionSaveMetadata(source) === sectionSaveMetadata(output) && capture.plan.assignments.length === 0 && capture.plan.patchedParts.every(part => part.paraIds.length === 0) && [...knownParts].every(path => {
    if (capture.plan.patchedParts.some(part => part.part === path)) return true;
    const splice = plannedSplices.find(part => part.part === path);
    return splice !== undefined && path === part && !splice.inserted?.length && !splice.removed?.length && !splice.tablePatches?.length && splice.changed.every(ordinal => splice.sectionOnly?.includes(ordinal)) && !toldBreaks(splice).breaks?.lines.length;
  });
  const placed = onlySections ? edits.map(edit => {
    const paragraph = sourcePositions.get(edit);
    return paragraph === undefined ? edit : { paragraph, donor: edit.donor, properties: edit.properties };
  }) : edits;
  return { plan: { onlySections, sha256: Array.from(new Uint8Array(digest), byte => byte.toString(16).padStart(2, '0')).join(''), edits: placed }, lossy: lossy(), strict: structural && !contiguous && edits.some(edit => edit.paragraph !== null) };
}

interface SectionBeside { opened: SectionProperties | undefined; now: SectionProperties | undefined }

/** Every section of `document` beside what it was in the opened `source`, the closing one last, and whether those are all there are. */
function sectionsBeside(document: Document, source: Readonly<Document>, identities: DocxParagraphIdentitySnapshot): { sections: SectionBeside[]; told: boolean; changed: boolean } {
  const { closing } = openedSections(source, identities);
  // The editor names in every section the headers and footers it takes over.
  const { content, finalSectionProperties: now } = withoutInheritedReferences(document, () => source, identities).package.document;
  const sections: SectionBeside[] = content.flatMap(block => block.type === 'paragraph' && block.sectionProperties
    ? [{ opened: closing.get(projectedSessionKey(block) ?? '')?.properties, now: block.sectionProperties }] : []);
  const told = sections.length === closing.size && sections.every(({ opened }) => opened);
  sections.push({ opened: source.package.document.finalSectionProperties, now });
  return { sections, told, changed: sections.some(({ opened, now }) => !sectionPropertiesEqual(now ?? {}, opened ?? {})) };
}

/** `saved`, whose `part` has the lines of the opened file, with the sections of the document. Undefined where they cannot be told there. */
async function withSectionsOf(saved: ArrayBuffer, part: string, sections: readonly SectionBeside[]): Promise<ArrayBuffer | undefined> {
  await Promise.all([preloadOpcWasm(), preloadParseWasm()]);
  const xml = withSectionsAsNow(new TextDecoder().decode(partOf(saved, part)),
    sections.map(({ opened, now }) => ({ opened: serializeSectionProperties(opened), now: serializeSectionProperties(now) })));
  if (xml === undefined) return undefined;
  const bytes = new TextEncoder().encode(xml);
  return replaceModelSaveMember(saved, part, bytes) ?? rezipContainer({ ...unzipContainer(new Uint8Array(saved)), [part]: bytes }).slice().buffer;
}

sectionSavePlanTestSeam.reference = {
  plan: sectionSavePlan, metadata: sectionSaveMetadata, withoutSynthetic: withoutSyntheticParagraphs,
};

/**
 * Writes `document`, projected from `session` when `capture` was taken, and
 * records the Word paragraph IDs the bytes hold as saved. `patches` selects
 * the planned parts written as `originalBuffer`'s bytes with IDs patched in,
 * and `splices` the story parts written as its bytes with only the
 * paragraphs that need it re-serialized; each selects none unless
 * `originalBuffer` is the session's source package.
 * @internal
 */
export async function writeSessionSave(
  session: YrsSession,
  document: Document,
  capture: DocxSessionSave,
  originalBuffer: ArrayBuffer,
  options: DocxSaveOptions = {},
  patches: (part: string) => boolean = () => true,
  skipMutations = false,
  splices: (part: string) => boolean = patches,
  yieldSave?: () => Promise<void>
): Promise<DocxSavedDocument> {
  const source = sessionSourcePackage(session)?.buffer;
  const own = source !== undefined && sameBytes(originalBuffer, source);
  return keepWrittenFile(session, await writeSessionSaveInternal(
    session, document, capture, originalBuffer, options, patches, skipMutations, splices, yieldSave, own
  ));
}

/** `reported`, and what the `lines` written anew hold less than their source. */
function withLostLines(reported: readonly DocxDroppedStructure[], lines: readonly DocxKeptParagraph[]): DocxDroppedStructure[] {
  const all = new Map(reported.map(entry => [entry.part, { ...entry, paragraphs: [...entry.paragraphs] }]));
  for (const { part, ordinal, paraId, text, dropped } of lines) {
    const entry = all.get(part) ?? { part, dropped: [], paragraphs: [] };
    entry.dropped = [...new Set([...entry.dropped, ...dropped])];
    if (paraId && !entry.paragraphs.some(paragraph => paragraph.ordinal === ordinal)) entry.paragraphs.push({ ordinal, paraId, text, dropped });
    all.set(part, entry);
  }
  return [...all.values()];
}

/** The parts a written file holds as in its source, but for the sections of the text. @internal */
export const untouchedParts = new WeakMap<Uint8Array, ReadonlySet<string>>();

/** `writeSessionSave` that can also check the new pictures of a save without giving `document` its ids. @internal */
export async function writeSessionSaveInternal(
  session: YrsSession,
  document: Document,
  capture: DocxSessionSave,
  originalBuffer: ArrayBuffer,
  options: DocxSaveOptions = {},
  patches: (part: string) => boolean = () => true,
  skipMutations: boolean | 'check' = false,
  splices: (part: string) => boolean = patches,
  yieldSave?: () => Promise<void>,
  /** Whether `originalBuffer` is the source, the file the plan names paragraphs of. */
  own = !options.commentDeletion,
  /** Whether a line of which only the formatting changed is written as it is now even where it loses something the model does not hold. */
  formatted = false
): Promise<DocxSavedDocument> {
  refuseUnavailableTables(session, document);
  let source: { document: ReturnType<typeof sessionMaterializedSource> } | undefined;
  const materialized = () => (source ??= { document: sessionMaterializedSource(session) }).document;
  if (yieldSave) await yieldSave();
  engineProgress();
  const output = withoutSyntheticParagraphs(document, capture.identities);
  engineProgress();
  const openedBuffer = sessionSourcePackage(session)?.buffer;
  const sourceBuffer = openedBuffer ?? originalBuffer;
  const files = writtenFiles(session);
  const bodyPart = capture.identities.paragraphs.find(identity => identity.session?.story === 'body' && identity.source)?.source?.partUri.replace(/^\//, '') ?? mainDocumentPart(sourceBuffer);
  const separators = noteSeparatorKeys(document);
  let sourceSeparators: ReturnType<typeof noteSeparatorKeys> | null | undefined;
  const rewritten = (part: string): boolean => {
    if (options.commentDeletion) return false;
    const kind = (['footnotes', 'endnotes'] as const).find(
      (name) => part.replace(/^\//, '') === `word/${name}.xml`
    );
    if (!kind) return false;
    if (sourceSeparators === undefined) {
      sourceSeparators = sessionSourceNoteSeparators(session);
      engineProgress();
    }
    return sourceSeparators?.[kind] !== separators[kind];
  };
  const unspliced = (capture.plan.splicedParts ?? [])
    .filter((entry) => !(splices(entry.part) && !rewritten(entry.part)) && (entry.paragraphPatches?.length || entry.legacyParagraphs?.length))
    .map((entry) => ({ part: entry.part, ordinals: entry.changed }));
  if (unspliced.length) {
    console.debug('DOCX_MINIMAL_PATCH unspliced paragraphs', unspliced);
  }
  // A table that cannot be written alone has its part written from the model, as one without a plan.
  const plannedSplices = [...(capture.plan.splicedParts ?? []), ...(capture.plan.sectionSplicedParts ?? [])];
  const rewritesTable = ({ tablePatches }: (typeof plannedSplices)[number]) => tablePatches?.some(({ whole }) => whole) ?? false;
  let tablesAlone = true;
  const splicesFor = (edits: RustParagraphIds['sectionEdits']) =>
    [...(capture.plan.splicedParts ?? []), ...(edits ? capture.plan.sectionSplicedParts ?? [] : [])].filter((entry) =>
      ((splices(entry.part) && !rewritten(entry.part)) || (edits && entry.part === bodyPart && entry.sha256 === edits.sha256)) &&
      (tablesAlone || !rewritesTable(entry))
    );
  const sectionPlan = options.commentDeletion ? undefined : await (
    sectionSavePlanTestSeam.hook?.check(session, output, capture, sourceBuffer)
    ?? sectionSavePlan(session, output, capture, sourceBuffer, undefined, materialized())
  );
  if (yieldSave) await yieldSave();
  engineProgress();
  const refuse = (message: string) => new DocxSectionError('unsupported', message);
  const opened = skipMutations === 'check' && !options.commentDeletion ? materialized() : null;
  let beside = opened ? sectionsBeside(output, opened, capture.identities) : undefined;
  // Lines of the source bring its sections, which have to be told to be written as they are now.
  let keepsBody = beside ? beside.told || (sectionPlan === undefined && !beside.changed) : sectionPlan === undefined && (skipMutations !== 'check' || !!options.commentDeletion);
  // Where its sections cannot be set in the lines of an edited text with passages that only some people may edit, it is written from the document.
  if ((sectionPlan || beside?.changed) && !capture.plan.patchedParts.some(({ part }) => part === bodyPart) && holdsPassages(sourceBuffer, bodyPart)) {
    beside = undefined;
    keepsBody = sectionPlan === undefined;
  }
  const defined = session.createdListDefinitions?.() ?? [];
  const references = defined.length ? createdListReferences(output) : undefined;
  const inUse = references
    ? new Set([...(session.listDefinitionKeysInUse?.() ?? defined.map(definition => definition.key)), ...references.keys])
    : undefined;
  const created = defined.filter(definition => inUse?.has(definition.key));
  if (created.length) await Promise.all([preloadOpcWasm(), preloadParseWasm()]);
  // The file of an earlier save no longer holds the comments deleted before it, the text of the model can still hold their marks.
  const left = output.package.document.comments && new Set(output.package.document.comments.map(comment => comment.id));
  const deletedComments = left ? (sessionSourcePackage(session)?.keys.commentIds ?? []).filter(id => !left.has(id)) : [], deletedCommentIds = deletedComments.map(String);
  // Lines of the source keep the marks of comments as they are there, and those of one whose ID a number does not hold exactly are not found.
  if ((formatted || beside?.changed) && (deletedComments.some(id => !Number.isSafeInteger(id)) || partsWithStrayCommentMarks(sourceBuffer).has(bodyPart.toLowerCase()))) keepsBody = false;
  /** Lines of the source, by part and ordinal, to be written as they are now. */
  const anew = new Set<string>();
  /** How many breaks at the front of a line stand in the source of the one before, where the plan does not tell them. */
  let twice: WrittenAnew['twice'] | undefined;
  const write = async (sectionEdits: RustParagraphIds['sectionEdits']) => {
    const modelBody = (part: string) => !keepsBody && !sectionEdits && part === bodyPart;
    const spliced = splicesFor(sectionEdits).filter(({ part }) => !modelBody(part));
    const whole = (capture.plan.wholeParts ?? []).filter(({ part }) => splices(part) && !rewritten(part) && !(part === bodyPart && (modelBody(part) || sectionEdits || beside?.changed)));
    const { pageNumbers } = capture.plan;
    const patched = capture.plan.patchedParts.filter(({ part }) => patches(part) && !rewritten(part) && (part !== bodyPart || (keepsBody && !sectionEdits)));
    // A part nobody edited is named too when it is written from the model all the same.
    const { uneditedParts = [] } = capture.plan as { uneditedParts?: Array<Pick<TouchedParts[number], 'part' | 'unedited'>> };
    const inSource = [
      ...(capture.plan.touchedParts ?? []),
      ...capture.plan.patchedParts.filter((entry) => !patched.includes(entry) && !spliced.some(({ part }) => part === entry.part))
        .map(({ part }) => ({ part, touched: [], ...uneditedParts.find((entry) => entry.part === part) })),
    ];
    let touched: TouchedParts = [];
    if (own || (sectionEdits && openedBuffer)) touched = inSource;
    else if (files.size && files.has((await fileDigest(originalBuffer)) ?? '')) {
      await preloadOpcWasm();
      touched = touchedInWritten(inSource, originalBuffer, capture.identities, openedBuffer);
    }
    const plan: SavePlan = {
      ...(options.commentBaseline ? {
        removedCommentIds: [...new Set([
          ...(materialized()?.package.document.comments ?? []).map(comment => String(comment.id)),
          ...[...(options.commentIdentities?.values() ?? [])].map(identity => String(identity.id)),
        ])].filter(id => !output.package.document.comments?.some(comment => String(comment.id) === id)),
      } : deletedCommentIds.length ? { removedCommentIds: deletedCommentIds } : {}),
      ...(sectionEdits ? { sectionEdits } : {}),
      assignments: capture.plan.assignments,
      ...(whole.length ? { wholeParts: whole.map(({ part, sha256, changed }) => ({ part, sha256, changed })) } : {}),
      ...(touched.length ? { touchedParts: touched } : {}),
      ...(pageNumbers ? { pageNumbers } : {}),
      patchedParts: patched,
      ...(spliced.length === 0
        ? {}
        : {
            splicedParts: spliced.map((entry) => {
              const { part, sha256, paragraphs, changed, sectionOnly, inserted, removed, replaced, paragraphPatches, legacyParagraphs, tablePatches, formatOnly, stayed } = entry;
              const kept = <T>(entries: T[], ordinal: (entry: T) => number) =>
                (sectionEdits || (keepsBody && beside?.told)) && part === bodyPart ? entries.filter(entry => !sectionOnly?.includes(ordinal(entry))) : entries;
              return {
                part,
                sha256,
                paragraphs: paragraphs.map(([ordinal]) => ordinal),
                changed: kept(anew.size ? [...new Set([...changed, ...paragraphs.flatMap(([ordinal]) => anew.has(`${part} ${ordinal}`) ? [ordinal] : [])])].sort((left, right) => left - right) : changed, ordinal => ordinal),
                ...(inserted?.length ? { inserted } : {}),
                ...(removed?.length ? { removed } : {}),
                ...(replaced?.length ? { replaced } : {}),
                ...(paragraphPatches === undefined ? {} : { paragraphPatches: kept(paragraphPatches, patch => patch.ordinal) }),
                ...(legacyParagraphs === undefined ? {} : { legacyParagraphs: kept(legacyParagraphs, legacy => legacy.ordinal) }),
                ...(tablePatches === undefined ? {} : { tablePatches }),
                ...(stayed?.length ? { stayed } : {}),
                ...toldBreaks(entry),
                ...(formatOnly?.length ? { formatOnly: kept(formatOnly, ordinal => ordinal).filter(ordinal => !anew.has(`${part} ${ordinal}`)) } : {}),
              };
            }),
          }),
    };
    const source = options.commentDeletion && options.commentBaseline ? Uint8Array.from(options.commentBaseline.bytes).buffer
      : options.commentBaseline ? commentSourceBuffer(sectionEdits ? sourceBuffer : originalBuffer, options.commentBaseline.bytes)
        : sectionEdits ? sourceBuffer : originalBuffer;
    if (source !== openedBuffer && output.package.headers?.size) {
      plan.openedWatermarks = [...(materialized()?.package.headers ?? [])]
        .map(([id, { watermark }]) => [id, watermark?.kind === 'text' ? watermark : null]);
    }
    const listPlan = created.length
      ? plannedListDefinitions(
        session, created, unzipContainer(new Uint8Array(source)), materialized()?.package.numbering,
        references?.numIds, () => (openedBuffer === undefined ? undefined : unzipContainer(new Uint8Array(openedBuffer)))
      )
      : undefined;
    const lists = listPlan?.definitions ?? [];
    const planned = [...spliced, ...plan.patchedParts].some(({ part }) => part === bodyPart);
    const written = (!planned || skipMutations === 'check') && !sectionEdits && workerSavedSessions.has(session)
      ? withoutInheritedReferences(output, materialized, capture.identities)
      : output;
    const { fieldOrigins = [] } = capture.plan as { fieldOrigins?: Array<[key: string, origins: FieldOrigins]> };
    if (fieldOrigins.length) {
      const opened = own || source === openedBuffer ? undefined : openedBuffer;
      if (opened) await preloadOpcWasm();
      plan.openedFields = [...new Set(fieldOrigins.map(([, { part }]) => part))].map((part) => [part, opened ? partText(opened, part) : null]);
    }
    const modelled = withSourceOrdinals(written, spliced, new Map(fieldOrigins), twice ?? breaksInTheirPlaces(written, capture.plan));
    if (plan.touchedParts) plan.touchedParts = withLineNames(plan.touchedParts, written, bodyPart);
    const bodyOrdinals = planned
      ? undefined
      : wholeBodySourceOrdinals(written, capture.identities);
    const numIds = new Map(lists.map(definition => [definition.key, definition.numId]));
    const { buffer, warnings } = await writeDocumentWithRustOrdinals(
      lists.length ? withCreatedListIds(modelled, numIds) : modelled,
      source, options, undefined, undefined, plan, skipMutations, yieldSave, bodyOrdinals, fieldsInChangesSessions.has(session)
    );
    let structure = 0;
    const keptParagraphs: DocxKeptParagraph[] = [], listed: DocxKeptParagraph[] = [];
    const structureDropped: DocxDroppedStructure[] = [];
    for (const warning of warnings) {
      if (warning.startsWith(KEPT_UNCHANGED)) {
        for (const count of Object.values(JSON.parse(warning.slice(KEPT_UNCHANGED.length)) as Record<string, number>)) structure += count;
      } else if (warning.startsWith(STRUCTURE_DROPPED)) {
        structureDropped.push(...JSON.parse(warning.slice(STRUCTURE_DROPPED.length)) as DocxDroppedStructure[]);
      } else if (warning.startsWith(KEPT_PARAGRAPHS)) {
        for (const paragraph of JSON.parse(warning.slice(KEPT_PARAGRAPHS.length)) as DocxKeptParagraph[]) {
          const key = [...spliced, ...whole].find(({ part }) => part === paragraph.part)?.paragraphs.find(([ordinal]) => ordinal === paragraph.ordinal)?.[1];
          keptParagraphs.push({ ...paragraph, ...(key ? { paraId: key } : {}) });
          listed.push(paragraph);
        }
      } else if (warning.startsWith('DOCX_MINIMAL_PATCH replace counts')) {
        console.debug(warning);
      } else if (warning.startsWith('SmartArt ') || warning.startsWith('Drawing run ')) {
        console.warn(warning);
      }
    }
    return { buffer, plan, structure, keptParagraphs, listed, structureDropped, lists, listPlan };
  };
  const attempt = async () => {
    let sectionEdits = sectionPlan?.plan;
    if (sectionEdits && !sectionEdits.onlySections && !splicesFor(sectionEdits).some(({ part }) => part === bodyPart)) {
      if (sectionPlan?.lossy) throw refuse('Cannot safely compose sections with this document edit');
      sectionEdits = undefined;
    }
    // A save of changed sections starts from the opened file, which has no id an earlier save gave.
    const pictureIds = sectionEdits && sourceBuffer !== originalBuffer && workerSavedSessions.has(session) ? newPictureIds(output) : undefined;
    pictureIds?.withdraw();
    try {
      return await write(sectionEdits);
    } catch (error) {
      pictureIds?.restore();
      if (!sectionEdits || error instanceof RelationshipTargetError) throw error;
      if (sectionPlan?.lossy) throw refuse(error instanceof Error ? error.message : String(error));
      if (sectionPlan?.strict) throw refuse('Cannot safely locate section boundaries after this structural edit');
      return await write(undefined);
    }
  };
  let result = await attempt().catch((error: unknown) => {
    if (!plannedSplices.some(rewritesTable)) throw error;
    tablesAlone = false;
    return attempt();
  });
  // Where the plan does not tell the breaks, a paragraph with the text it was opened with keeps its source, also when a break went from it or came to it.
  const breaks = !keepsBody || result.plan.sectionEdits || !breaksUntold(capture.plan) || !splicesFor(undefined).some(({ part }) => part === bodyPart)
    ? undefined
    : savedBreaks(session, document, materialized(), capture.plan, bodyPart, originalBuffer);
  if (breaks && !breaks.holds(result.buffer)) {
    const lines = breaks.paragraphs.map(ordinal => `${bodyPart} ${ordinal}`);
    for (const line of lines) anew.add(line);
    twice = breaks.twice;
    const again = await write(undefined).catch(() => undefined);
    if (again && breaks.better(again.buffer, result.buffer)) result = again;
    else {
      for (const line of lines) anew.delete(line);
      twice = undefined;
    }
  }
  const writeWhole = (): ReturnType<typeof write> => {
    keepsBody = false;
    twice = undefined;
    return write(undefined);
  };
  // Beside other sections, and once they are taken back, the whole text may be written: it has every break.
  const mayWriteWhole = formatted || !!(sectionPlan || beside?.changed), missesBreaks = () => !!breaks && !breaks.holds(result.buffer);
  if (mayWriteWhole && (breaks === null || missesBreaks())) result = await writeWhole();
  // A text with other sections is written as it is now, and so are its lines. Where only its sections are set, its lines stay, not those of a header.
  const onlySections = !!result.plan.sectionEdits, isAnew = ({ part }: { part: string }) => part === bodyPart ? !onlySections && (formatted || !!beside?.changed) : formatted;
  let lost = result.listed.filter(isAnew);
  // A save lists the first lines it kept, not all of them.
  if (lost.length || ((formatted || beside?.changed) && result.structure > result.listed.length)) {
    for (const spliced of (capture.plan.splicedParts ?? []).filter(isAnew)) for (const ordinal of spliced.formatOnly ?? []) anew.add(`${spliced.part} ${ordinal}`);
    const before = result;
    result = await write(result.plan.sectionEdits);
    // A line written from the document leaves its break to the next one, which can be written without it.
    if (missesBreaks()) {
      if (mayWriteWhole) result = await writeWhole();
      else [result, lost] = [before, []];
    }
  }
  if (beside?.changed && !result.plan.sectionEdits && [...result.plan.patchedParts ?? [], ...result.plan.splicedParts ?? []].some(({ part }) => part === bodyPart)) {
    const buffer = await withSectionsOf(result.buffer, bodyPart, beside.sections);
    result = buffer ? { ...result, buffer } : await writeWhole();
  }
  const { buffer, plan, structure, keptParagraphs, lists, listPlan } = result, structureDropped = withLostLines(result.structureDropped, lost);
  if (yieldSave) await yieldSave();
  const paragraphs = savedParagraphs(output, capture.identities);
  let bytes: Uint8Array = new Uint8Array(buffer);
  if (Object.keys(session.styleLanguages?.() ?? {}).length) {
    const parts = unzipContainer(bytes);
    const source = parts['word/styles.xml'];
    if (!source) throw new Error('Language edits require a styles part');
    parts['word/styles.xml'] = new TextEncoder().encode(session.patchStyleLanguagesXml(new TextDecoder().decode(source)));
    bytes = rezipContainer(parts);
  }
  if (lists.length) {
    const parts = unzipContainer(bytes);
    if (writeListDefinitionParts(parts, lists)) bytes = rezipContainer(parts);
  }
  const tableStyles = missingTableStyles(document, storyBlocks(output));
  if (tableStyles.length) {
    const parts = unzipContainer(bytes);
    writeStylesPart(parts, xml => tableStyles.reduce((styles, [styleId, definition]) => withStyle(styles, styleId, definition), xml));
    bytes = rezipContainer(parts);
  }
  engineProgress();
  const held = session.writtenParagraphIds(bytes);
  engineProgress();
  const heldSets = new Map(Object.entries(held).map(([part, ids]) => [part, new Set(ids)]));
  const isWritten = (partUri: string, paraId: string) =>
    heldSets.get(partUri)?.has(paraId.toUpperCase()) ?? false;
  const written = paragraphs.filter(({ persisted }) =>
    isWritten(persisted.story.partUri, persisted.paraId)
  );
  const stale = new Set(
    session
      .recordSavedParagraphIds([
        ...written.map(
          ({ session: anchor, persisted }) => [anchor.paraId, persisted.paraId] as const
        ),
        ...plan.assignments
          .filter(({ part, paraId }) => isWritten(`/${part}`, paraId))
          .map(({ part, ordinal, paraId }) => [`/${part}#${ordinal}`, paraId] as const),
      ])
      .map(([owner, paraId]) => `${owner}\u0000${paraId}`)
  );
  const isStale = ({ session: anchor, persisted }: DocxSavedParagraph) =>
    stale.has(`${anchor.paraId}\u0000${persisted.paraId}`);
  listPlan?.commit();
  untouchedParts.set(bytes, new Set((plan.patchedParts ?? []).map(({ part }) => part)));
  return {
    bytes,
    paragraphs: written.filter((paragraph) => !isStale(paragraph)),
    conflicts: written.filter(isStale),
    ...(structure > 0 ? { keptUnchanged: { structure, paragraphs: keptParagraphs } } : {}),
    ...(structureDropped.length > 0 ? { structureDropped } : {}),
  };
}

const headerFooterReferences = (sections: readonly (SectionProperties | undefined)[]): string[] =>
  sections.flatMap((section) => [...(section?.headerReferences ?? []), ...(section?.footerReferences ?? [])].map(({ rId }) => rId));

/** The settings each section of the body of `document` has itself. */
const authoredSections = ({ package: { document } }: Document): (SectionProperties | undefined)[] =>
  [...document.content.map((block) => block.type === 'paragraph' ? block.sectionProperties : undefined), document.finalSectionProperties];

/** The headers and footers the sections of `session` name and the opened `document` neither holds nor names. */
function addedHeaderFooterReferences(session: YrsSession, source: Document): Set<string> {
  const { headers, footers, document } = source.package;
  const opened = new Set([...(headers?.keys() ?? []), ...(footers?.keys() ?? []),
    ...headerFooterReferences([...authoredSections(source), ...(document.sections ?? []).map(({ properties }) => properties)])]);
  return new Set(headerFooterReferences((session.listSections?.() ?? []).map(({ authored }) => authored)).filter((id) => !opened.has(id)));
}

const partPath = (target: string | undefined): string | undefined => {
  try { return target && resolvedRelationshipTarget('word/document.xml', target).toLowerCase(); } catch { return undefined; }
};

/**
 * `document` with the headers and footers the shared document lists and the opened file lacks. The list may hold only
 * part of what the file has, so one whose id or part the file already uses is left out.
 */
function withAddedHeadersFooters(document: Document, listed: ResidentPartMetadata): Document {
  const { headers, footers, relationships } = document.package;
  const related = new Map(listed.relationships);
  const taken = new Set([...(relationships?.values() ?? [])].map(({ target, targetMode }) => targetMode === 'External' ? undefined : partPath(target)));
  const free = ([id]: [string, unknown]) => {
    const path = partPath(related.get(id)?.target);
    return !relationships?.has(id) && path !== undefined && !taken.has(path);
  };
  const addedHeaders = (listed.headers ?? []).filter(free);
  const addedFooters = (listed.footers ?? []).filter(free);
  const added = [...addedHeaders, ...addedFooters].map(([id]) => [id, related.get(id)!] as const);
  if (!added.length) return document;
  return { ...document, package: { ...document.package,
    headers: new Map([...(headers ?? []), ...addedHeaders]),
    footers: new Map([...(footers ?? []), ...addedFooters]),
    relationships: new Map([...(relationships ?? []), ...added]),
  } };
}

/**
 * What the finished file of `session` lacks at this moment: the references of its sections to the headers and footers that `listed` shows in
 * them and the opened `source` does not have, and which headers and footers of `source` were removed. Null when nothing.
 */
function headerFooterChanges(session: YrsSession, source: Document, listed: ResidentPartMetadata) {
  if (endsInSectionBreak(source)) return null;
  const { headers, footers } = source.package;
  const hasText = (rId: string) => session.hasStory(headerFooterStory(session, rId));
  const added = new Set([...(listed.headers ?? []), ...(listed.footers ?? [])].map(([id]) => id).filter((id) => !headers?.has(id) && !footers?.has(id)));
  const removed = removedHeadersFooters({ headers, footers }, withLivingHeadersFooters({
    headers: listed.headers && new Map(listed.headers), footers: listed.footers && new Map(listed.footers),
  }, { headers, footers }, hasText), hasText);
  for (const id of added) if (!hasText(id)) removed.add(id);
  const lacking = added.size ? lackingReferences((session.listSections?.() ?? []).slice(0, -1),
    listedSections(listed.body), added, hasText) : null;
  return removed.size || lacking ? { removed, lacking } : null;
}

/**
 * Saves a session opened from DOCX bytes and reports each saved paragraph's
 * persisted anchor, read from the same projection the bytes are written
 * from and kept only where the written part holds its Word paragraph ID.
 * Parts whose stories are unchanged since the session opened keep
 * their source bytes, paragraph IDs aside. The comments the session holds
 * are saved with their anchors, replies and resolution. A source paragraph without a
 * Word paragraph ID saves without one unless the host called
 * `persistParagraphIds()` first; the IDs a save writes are recorded as
 * saved, so they keep them against unsaved claims from other replicas, once
 * reconciled with the live session.
 */
export async function saveYrsDocx(
  session: YrsSession,
  options: DocxSaveOptions = {}
): Promise<DocxSavedDocument> {
  let base = session.materializeDocx();
  if (!base?.originalBuffer) {
    throw new Error('saveYrsDocx requires a session opened from DOCX bytes');
  }
  const listed = sessionPartMetadata(session);
  const opened = base;
  const added = listed && addedHeaderFooterReferences(session, base);
  if (listed) base = withAddedHeadersFooters(base, listed);
  const beforeNotes = base;
  base = withAddedFootnotes(base, opened, session.storyIds());
  if (options.commentDeletion && !options.commentBaseline) throw new Error('Comment deletion requires a saved comment baseline');
  let capture = captureSessionSaveInternal(session, options.useLocalProvenance);
  if (options.commentBaseline) {
    await Promise.all([preloadOpcWasm(), preloadParseWasm()]);
    const source = options.commentDeletion ? Uint8Array.from(options.commentBaseline.bytes).buffer
      : commentSourceBuffer(base.originalBuffer!, options.commentBaseline.bytes);
    const saved = parseDocumentWithRust(source, {
      parseHeadersFooters: false, parseNotes: false, detectVariables: false, includeCanonical: false,
    }).document.package.document.comments;
    base = { ...base, package: { ...base.package, document: { ...base.package.document, comments: saved } } };
    capture = { ...capture, plan: { ...capture.plan,
      assignments: capture.plan.assignments.filter(entry => entry.part !== COMMENTS_PART),
      patchedParts: capture.plan.patchedParts.filter(entry => entry.part !== COMMENTS_PART),
      splicedParts: capture.plan.splicedParts?.filter(entry => entry.part !== COMMENTS_PART),
      wholeParts: capture.plan.wholeParts?.filter(entry => entry.part !== COMMENTS_PART),
    } };
    if (options.commentDeletion) {
      capture.plan = {
        assignments: [],
        patchedParts: Object.keys(unzipContainer(options.commentBaseline.bytes))
          .filter(part => part.endsWith('.xml') && part !== COMMENTS_PART).map(part => ({ part, paraIds: [] })),
      };
    }
  }
  const comments = savedComments(session, base, options.commentIdentities, options.commentBaseline?.comments);
  if (options.commentBaseline && !comments.changed && base.package.document.comments) {
    capture.plan.patchedParts.push({ part: COMMENTS_PART, paraIds: [] });
  }
  const projectionBase = comments.changed
    ? {
        ...base,
        package: {
          ...base.package,
          document: { ...base.package.document, comments: comments.comments },
        },
      }
    : base;
  const projected = checkedProjection(session, () =>
    yrsToDocument(session, projectionBase, { commentIds: comments.sessionIds })
  );
  const document = base === beforeNotes ? projected
    : withoutUnusedFootnotes(projected, opened, modelReferences(projected.package.document.content));
  const footnotesAdded = (document.package.footnotes?.length ?? 0) > (opened.package.footnotes?.length ?? 0);
  // Read with the text, because the document can change while the file is written. Deleting a comment writes the last saved file, whose sections
  // name the new ones, and the model puts removed ones back into it.
  const now = options.commentBaseline ? sessionPartMetadata(session) : listed;
  const changes = listed ? headerFooterChanges(session, opened, listed) : null;
  // A header that came while the save waited has no part in the file.
  const named = now === listed || !now ? added : new Set([...(added ?? []), ...addedHeaderFooterReferences(session, opened)]);
  const saved = await keepWrittenFile(session, await writeSessionSaveInternal(
    session,
    document,
    capture,
    base.originalBuffer!,
    options,
    (part) => (!comments.changed || part !== COMMENTS_PART) && (!footnotesAdded || part !== FOOTNOTES_PART),
    // The next save starts from the opened file again, which has none of the ids this one gives.
    'check'
  ));
  if (!named?.size && !changes) return saved;
  const file = Uint8Array.from(saved.bytes).buffer;
  const corrected = correctedHeadersFooters(file, named ?? new Set(), changes?.removed, options.commentDeletion ? null : changes?.lacking);
  if (corrected.missing) console.warn('Saved without an added header or footer whose part is missing');
  if (corrected.file === file) return saved;
  const digest = await fileDigest(corrected.file);
  if (digest) writtenFiles(session).add(digest);
  return { ...saved, bytes: new Uint8Array(corrected.file) };
}
