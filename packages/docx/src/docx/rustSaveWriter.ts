import { engineProgress } from '../utils/engineProgress';
import type { BlockContent, Document, Hyperlink, Image, Run } from '../types/document';
import { visitTrackedControlContent, visitWrittenRuns } from '../utils/trackedControlContent';
import { headerFooterSaveEntries } from './headerFooterAliasProjection';
import {
  PARAGRAPH_PATCH_WRITER_VERSION,
  paragraphPatchWriterVersionWire,
  preloadParseWasm,
  takesSaveMessages,
  writeDocxS13MessageWire,
  writeDocxS13WithWarningsWire,
} from './parseWasm';
import type { RustParagraphIds, RustSaveDeterminism, RustSaveOptions, RustSaveResult, RustSelectiveSave } from './rustSaveFacade';
import { withSessionRevisionIds } from './sessionRevisionIds';
import { writeSaveMessage } from './saveMessage';
import { collectParts, headerFooterFilename, partText } from './rezip/parts';
import { preloadOpcWasm, unzipContainer } from './wasm';

/** States different even pages, a setting of the whole document, when no section does. */
function withStatedEvenPages({ document, settings }: Document['package']): Document['package']['document'] {
  const states = (blocks: BlockContent[]): boolean => blocks.some(block =>
    block.type === 'paragraph' ? block.sectionProperties?.evenAndOddHeaders !== undefined
      : block.type === 'blockSdt' && states(block.content));
  if (!settings || document.finalSectionProperties?.evenAndOddHeaders !== undefined || states(document.content)) return document;
  return {
    ...document,
    finalSectionProperties: { ...document.finalSectionProperties, evenAndOddHeaders: settings.evenAndOddHeaders === true },
  };
}

async function sha256Hex(bytes: Uint8Array): Promise<string> {
  const digest = await crypto.subtle.digest('SHA-256', Uint8Array.from(bytes).buffer);
  return Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, '0')).join('');
}

export async function writeDocumentWithRustOrdinals(
  document: Document,
  originalBuffer: ArrayBuffer,
  options: RustSaveOptions = {},
  selective?: RustSelectiveSave,
  determinism?: RustSaveDeterminism,
  paragraphIds?: RustParagraphIds,
  skipMutations: boolean | 'check' = false,
  yieldSave?: () => Promise<void>,
  bodySourceOrdinals?: { part: string; packageSha256: string; ordinals: Array<number | null> },
  fieldsInChanges = false
): Promise<RustSaveResult> {
  await Promise.all([preloadOpcWasm(), preloadParseWasm()]);
  if (yieldSave) await yieldSave();
  for (const part of paragraphIds?.splicedParts ?? []) {
    if (part.changed.length && paragraphPatchWriterVersionWire() !== PARAGRAPH_PATCH_WRITER_VERSION) {
      throw new Error(
        `DOCX_MINIMAL_PATCH [INVALID_PLAN] ${part.part} p#?: ` +
        'paragraphPatchWriterVersion must report PARAGRAPH_PATCH_WRITER_VERSION=1'
      );
    }
  }
  const fixed =
    determinism ??
    ({
      seed: await sha256Hex(new Uint8Array(originalBuffer)),
      now: new Date().toISOString(),
    } satisfies RustSaveDeterminism);
  validateDeterminism(fixed);
  if (yieldSave) await yieldSave();

  const pkg = document.package;
  const request = {
    determinism: fixed,
    document: withStatedEvenPages(pkg),
    headerEntries: headerFooterSaveEntries(pkg.headers),
    footerEntries: headerFooterSaveEntries(pkg.footers),
    footnotes: pkg.footnotes ?? [],
    endnotes: pkg.endnotes ?? [],
    footnoteSeparators: pkg.footnoteSeparators ?? [],
    endnoteSeparators: pkg.endnoteSeparators ?? [],
    relationshipEntries: [...(pkg.relationships?.entries() ?? [])],
    ...(pkg.numbering === undefined ? {} : { numbering: pkg.numbering }),
    options: {
      updateModifiedDate: options.updateModifiedDate ?? true,
      ...(options.modifiedBy === undefined ? {} : { modifiedBy: options.modifiedBy }),
    },
    ...(selective === undefined
      ? {}
      : {
          selective: {
            changedParaIds: [...selective.changedParaIds],
            ...(selective.sourceParagraphs === undefined
              ? {}
              : { sourceParagraphs: selective.sourceParagraphs }),
          },
        }),
    ...(paragraphIds === undefined ? {} : { paragraphIds }),
  };
  engineProgress();
  const tellsItsJson = assertSafeSaveTree(request, 'save');
  engineProgress();
  const json = () =>
    JSON.stringify(
      fieldsInChanges ? [request, bodySourceOrdinals ?? null, true] : bodySourceOrdinals ? [request, bodySourceOrdinals] : request
    );
  const readKept = (): string[] => {
    const parts = unzipContainer(new Uint8Array(originalBuffer));
    return (paragraphIds?.patchedParts ?? []).map(({ part }) => partText(parts[part]) ?? '');
  };
  const kept = skipMutations === 'check' ? readKept : undefined;
  let wire = withSessionRevisionIds(
    request,
    () => (tellsItsJson ? undefined : writeSaveMessage(request, bodySourceOrdinals, fieldsInChanges)) ?? json(),
    kept
  );
  engineProgress();
  if (yieldSave) await yieldSave();
  if (typeof wire !== 'string' && !takesSaveMessages()) wire = withSessionRevisionIds(request, json, kept);
  const original = new Uint8Array(originalBuffer);
  const { bytes, warnings: reported } =
    typeof wire === 'string' ? writeDocxS13WithWarningsWire(wire, original) : writeDocxS13MessageWire(wire, original);
  engineProgress();
  const buffer = exactArrayBuffer(bytes);
  if (yieldSave) await yieldSave();
  const told: NewPictures = new Map();
  const warnings = reported.filter((warning) => {
    if (!warning.startsWith(NEW_PICTURES)) return true;
    for (const [part, pictures] of JSON.parse(warning.slice(NEW_PICTURES.length)) as [string, [number, string | null][]][]) told.set(part, pictures);
    return false;
  });
  if (!selective && skipMutations !== true) {
    const lost = applyRustSaveMutations(document, buffer, told, skipMutations === 'check');
    if (lost.length) warnings.push(`DOCX_STRUCTURE_DROPPED ${JSON.stringify(lost.map((part) => ({ part, dropped: ['w:drawing'], paragraphs: [] })))}`);
  }
  return { buffer, determinism: fixed, warnings: [...(document.warnings ?? []), ...warnings] };
}

const NEW_PICTURES = 'DOCX_NEW_PICTURES ';
/** For each part, by the path of its relationships: how long the address of each new picture is, and the id the save gave it. */
type NewPictures = Map<string, [length: number, id: string | null][]>;

/** Applies saved relationship IDs to bound model nodes unless `checkOnly`. Returns the parts with a new picture the save says nothing of. */
function applyRustSaveMutations(
  document: Document,
  savedBuffer: ArrayBuffer,
  told: NewPictures,
  checkOnly = false
): string[] {
  const savedParts = checkOnly ? {} : unzipContainer(new Uint8Array(savedBuffer));
  const lost: string[] = [];

  for (const part of collectParts(document)) {
    const images = collectNewImages(part.blocks);
    const given = told.get(part.relsPath) ?? [];
    if (images.length > given.length) lost.push(part.relsPath.replace('_rels/', '').replace(/\.rels$/, ''));
    if (checkOnly) continue;
    if (images.length === given.length && images.every(({ src }, index) => src!.length === given[index]![0])) {
      images.forEach((image, index) => {
        const id = given[index]![1];
        if (id === null) return;
        image.rId = id;
        numberedPictures.add(image);
      });
    }

    const savedRelationships = partText(savedParts[part.relsPath]) ?? '';
    const savedHyperlinks = relationshipTags(savedRelationships).filter(
      (tag) =>
        relationshipAttribute(tag, 'Type')?.endsWith('/hyperlink') &&
        relationshipAttribute(tag, 'TargetMode') === 'External'
    );
    for (const hyperlink of collectExternalHyperlinks(part.blocks)) {
      if (!hyperlink.href) {
        if (!relationshipForId(savedRelationships, hyperlink.rId)) hyperlink.rId = undefined;
        continue;
      }
      const match = savedHyperlinks.find(
        (tag) => decodeXmlEntities(relationshipAttribute(tag, 'Target') ?? '') === hyperlink.href
      );
      const id = match && relationshipAttribute(match, 'Id');
      if (id) hyperlink.rId = id;
    }
  }

  if (checkOnly) return lost;
  const headers = document.package.headers;
  const relationships = document.package.relationships;
  if (!headers || !relationships) return lost;
  for (const [ownerId, header] of headers) {
    const watermark = header.watermark;
    if (!watermark || watermark.kind !== 'picture') continue;
    const owner = relationships.get(ownerId);
    if (!owner?.target) continue;
    const filename = headerFooterFilename(owner.target).replace(/^word\//, '');
    const relsPath = `word/_rels/${filename}.rels`;
    const savedRelationships = partText(savedParts[relsPath]) ?? '';
    if (relationshipForId(savedRelationships, watermark.relId)) continue;
    const mediaFilename = watermark.mediaPath?.split('/').pop();
    const match = relationshipTags(savedRelationships).find((tag) => {
      if (!relationshipAttribute(tag, 'Type')?.endsWith('/image')) return false;
      const target = relationshipAttribute(tag, 'Target')?.split('/').pop();
      return mediaFilename ? target === mediaFilename : true;
    });
    const id = match && relationshipAttribute(match, 'Id');
    if (id) watermark.relId = id;
  }
  return lost;
}

/** Pictures a save gave their id. Only the file it wrote has that id. */
const numberedPictures = new WeakSet<Image>();

/** The new pictures of `document` with the ids saves gave them: `withdraw` takes the ids back, `restore` sets them as they are now. */
export function newPictureIds(document: Document): { withdraw(): void; restore(): void } {
  const pictures = collectParts(document)
    .flatMap(({ blocks }) => collectNewImages(blocks, (image) => !image.rId || numberedPictures.has(image)))
    .map((image) => ({ image, rId: image.rId }));
  return {
    withdraw: () => { for (const { image } of pictures) image.rId = ''; },
    restore: () => { for (const { image, rId } of pictures) image.rId = rId; },
  };
}

function collectNewImages(blocks: BlockContent[], wanted = (image: Image) => !image.rId): Image[] {
  const images: Image[] = [];
  const visitRun = (run: Run): void => {
    for (const content of run.content) {
      if (
        content.type === 'drawing' &&
        content.image.src &&
        wanted(content.image)
      ) {
        images.push(content.image);
      }
    }
  };
  for (const block of blocks) {
    if (block.type === 'paragraph') {
      for (const content of block.content) visitWrittenRuns(content, visitRun);
    } else if (block.type === 'table') {
      for (const row of block.rows) {
        for (const cell of row.cells) images.push(...collectNewImages(cell.content, wanted));
      }
    } else if (block.type === 'blockSdt') {
      images.push(...collectNewImages(block.content, wanted));
    }
  }
  return images;
}

function collectExternalHyperlinks(blocks: BlockContent[]): Hyperlink[] {
  const hyperlinks: Hyperlink[] = [];
  for (const block of blocks) {
    if (block.type === 'paragraph') {
      for (const content of block.content) {
        if (content.type === 'hyperlink' && (content.href || content.rId) && !content.anchor) {
          hyperlinks.push(content);
        }
        if (content.type !== 'run') {
          visitTrackedControlContent(content, (node) => {
            if (node.type === 'hyperlink' && (node.href || node.rId) && !node.anchor) {
              hyperlinks.push(node);
            }
          });
        }
      }
    } else if (block.type === 'table') {
      for (const row of block.rows) {
        for (const cell of row.cells) hyperlinks.push(...collectExternalHyperlinks(cell.content));
      }
    } else if (block.type === 'blockSdt') {
      hyperlinks.push(...collectExternalHyperlinks(block.content));
    }
  }
  return hyperlinks;
}

function relationshipTags(xml: string): string[] {
  return [...xml.matchAll(/<Relationship\b[^>]*\/?>/g)].map((match) => match[0]);
}

function relationshipAttribute(tag: string, name: string): string | undefined {
  return tag.match(new RegExp(`\\b${name}="([^"]*)"`))?.[1];
}

function relationshipForId(xml: string, id: string | undefined): string | undefined {
  if (!id) return undefined;
  return relationshipTags(xml).find((tag) => relationshipAttribute(tag, 'Id') === id);
}

function decodeXmlEntities(value: string): string {
  return value
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, decimal: string) => String.fromCodePoint(Number(decimal)))
    .replace(/&#x([0-9A-Fa-f]+);/g, (_, hexadecimal: string) =>
      String.fromCodePoint(parseInt(hexadecimal, 16))
    )
    .replace(/&amp;/g, '&');
}

function validateDeterminism(value: RustSaveDeterminism): void {
  if (!/^[0-9a-f]{64}$/i.test(value.seed)) {
    throw new TypeError('Rust save determinism seed must be a SHA-256 hex digest');
  }
  if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/.test(value.now)) {
    throw new TypeError('Rust save clock must be a UTC ISO-8601 millisecond timestamp');
  }
}

const FORBIDDEN_KEYS = new Set(['__proto__', 'constructor', 'prototype']);

/** Whether a value of the tree says itself, by `toJSON`, how JSON reads it. */
export function assertSafeSaveTree(value: unknown, path: string, active = new WeakSet<object>()): boolean {
  let tellsItsJson = false;
  const segments: Array<string | number> = [];
  const currentPath = (): string => {
    let result = path;
    for (const segment of segments) {
      result += typeof segment === 'number' ? `[${segment}]` : `.${segment}`;
    }
    return result;
  };
  const visit = (value: unknown): void => {
    if (value === null || typeof value !== 'object') return;
    if (active.has(value)) throw new TypeError(`${currentPath()} contains a cycle`);
    active.add(value);
    if (typeof (value as { toJSON?: unknown }).toJSON === 'function') tellsItsJson = true;
    if (Array.isArray(value)) {
      const length = value.length;
      for (let index = 0; index < length; index += 1) {
        if (!(index in value)) continue;
        segments.push(index);
        visit(value[index]);
        segments.pop();
      }
    } else {
      for (const key of Object.keys(value)) {
        if (FORBIDDEN_KEYS.has(key)) throw new TypeError(`${currentPath()} contains forbidden key ${key}`);
        segments.push(key);
        visit((value as Record<string, unknown>)[key]);
        segments.pop();
      }
    }
    active.delete(value);
  };
  visit(value);
  return tellsItsJson;
}

function exactArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  const buffer = new ArrayBuffer(bytes.byteLength);
  new Uint8Array(buffer).set(bytes);
  return buffer;
}
