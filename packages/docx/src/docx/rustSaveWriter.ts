import { engineProgress } from '../utils/engineProgress';
import type { BlockContent, Document, HeaderFooter, Hyperlink, Image, Run } from '../types/document';
import { visitTrackedControlContent } from '../utils/trackedControlContent';
import { isWrittenByCanonical } from './headerFooterAliasProjection';
import {
  PARAGRAPH_PATCH_WRITER_VERSION,
  paragraphPatchWriterVersionWire,
  preloadParseWasm,
  writeDocxS13WithWarningsWire,
} from './parseWasm';
import { RELATIONSHIP_TYPES } from './relsParser';
import type {
  RustParagraphIds,
  RustSaveDeterminism,
  RustSaveOptions,
  RustSaveResult,
  RustSelectiveSave,
} from './rustSaveFacade';
import { withSessionRevisionIds } from './sessionRevisionIds';
import { partText } from './rezip/parts';
import { preloadOpcWasm, unzipContainer } from './wasm';

const SVG_BLIP_EXTENSION_URI = '{96DAC541-7B7A-43D3-8B79-37D633B846F1}';
const STRICT_OFFICE_DOCUMENT_TYPE =
  'http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument';

export interface SavedPictureRelationships {
  /** Relationship the picture's `a:blip` embeds, or its `svgBlip` when that is the only one. */
  primary: string;
  /** `asvg:svgBlip` relationship Office stores beside a raster fallback. */
  svg?: string;
}

function headerFooterSaveEntries(
  entries: Map<string, HeaderFooter> | undefined
): Array<[string, HeaderFooter]> {
  return entries
    ? [...entries].filter(([, part]) => !isWrittenByCanonical(part, entries))
    : [];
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
  skipMutations = false,
  yieldSave?: () => Promise<void>,
  bodySourceOrdinals?: { part: string; packageSha256: string; ordinals: Array<number | null> }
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
    document: pkg.document,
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
  assertSafeSaveTree(request, 'save');
  engineProgress();
  const wire = withSessionRevisionIds(request, () =>
    JSON.stringify(bodySourceOrdinals ? [request, bodySourceOrdinals] : request)
  );
  engineProgress();
  if (yieldSave) await yieldSave();
  const { bytes, warnings } = writeDocxS13WithWarningsWire(wire, new Uint8Array(originalBuffer));
  engineProgress();
  const buffer = exactArrayBuffer(bytes);
  if (yieldSave) await yieldSave();
  if (!selective && !skipMutations) applyRustSaveMutations(document, originalBuffer, buffer, paragraphIds);
  return { buffer, determinism: fixed, warnings: [...(document.warnings ?? []), ...warnings] };
}

interface SavePart {
  partPath: string;
  relsPath: string;
  blocks: BlockContent[];
  imageBlocks: BlockContent[];
}

function relationshipPartPath(partPath: string): string {
  const slash = partPath.lastIndexOf('/');
  return slash >= 0
    ? `${partPath.slice(0, slash)}/_rels/${partPath.slice(slash + 1)}.rels`
    : `_rels/${partPath}.rels`;
}

function resolveRelativePartPath(basePart: string, target: string): string {
  const clean = decodeXmlEntities(target);
  if (clean.startsWith('/')) return clean.replace(/^\/+/, '');
  const slash = basePart.lastIndexOf('/');
  const baseParts = slash >= 0 ? basePart.slice(0, slash).split('/') : [];
  for (const segment of clean.split('/')) {
    if (!segment || segment === '.') continue;
    if (segment === '..') baseParts.pop();
    else baseParts.push(segment);
  }
  return baseParts.join('/');
}

function resolveDocumentPartPath(
  savedParts: Record<string, Uint8Array>,
  originalParts: Record<string, Uint8Array>
): string {
  const rootRels = partText(savedParts['_rels/.rels'] ?? originalParts['_rels/.rels']) ?? '';
  const officeDocRel = relationshipTags(rootRels).find((tag) => {
    const type = relationshipAttribute(tag, 'Type');
    return (
      (type === RELATIONSHIP_TYPES.officeDocument || type === STRICT_OFFICE_DOCUMENT_TYPE) &&
      relationshipAttribute(tag, 'TargetMode') !== 'External'
    );
  });
  const target = officeDocRel && relationshipAttribute(officeDocRel, 'Target');
  if (target) {
    const resolved = resolveRelativePartPath('', target);
    if (resolved) return resolved;
  }
  return 'word/document.xml';
}

function collectSaveParts(doc: Document, documentPath: string): SavePart[] {
  const parts: SavePart[] = [
    {
      partPath: documentPath,
      relsPath: relationshipPartPath(documentPath),
      blocks: doc.package.document.content,
      imageBlocks: doc.package.document.content,
    },
  ];

  const addNotesPart = (
    partPath: string,
    relsPath: string,
    separators: { content: BlockContent[]; verbatimXml?: string }[] | undefined,
    notes: { content: BlockContent[]; verbatimXml?: string }[] | undefined
  ) => {
    const all = [...(separators ?? []), ...(notes ?? [])];
    const blocks = all.flatMap((note) => note.content);
    if (blocks.length === 0) return;
    const imageBlocks = all
      .filter((note) => note.verbatimXml === undefined)
      .flatMap((note) => note.content);
    parts.push({ partPath, relsPath, blocks, imageBlocks });
  };

  addNotesPart(
    'word/footnotes.xml',
    'word/_rels/footnotes.xml.rels',
    doc.package.footnoteSeparators,
    doc.package.footnotes
  );
  addNotesPart(
    'word/endnotes.xml',
    'word/_rels/endnotes.xml.rels',
    doc.package.endnoteSeparators,
    doc.package.endnotes
  );

  const rels = doc.package.relationships;
  if (!rels) return parts;

  const addHeaderFooterParts = (map: Map<string, HeaderFooter> | undefined, type: string) => {
    if (!map) return;
    for (const [rId, hf] of map.entries()) {
      if (isWrittenByCanonical(hf, map)) continue;
      const rel = rels.get(rId);
      if (!rel || rel.type !== type || !rel.target || rel.targetMode === 'External') continue;
      const partPath = resolveRelativePartPath(documentPath, rel.target);
      parts.push({
        partPath,
        relsPath: relationshipPartPath(partPath),
        blocks: hf.content,
        imageBlocks: hf.content,
      });
    }
  };

  addHeaderFooterParts(doc.package.headers, RELATIONSHIP_TYPES.header);
  addHeaderFooterParts(doc.package.footers, RELATIONSHIP_TYPES.footer);

  return parts;
}

/** Applies saved relationship IDs to bound model nodes. */
export function applyRustSaveMutations(
  document: Document,
  originalBuffer: ArrayBuffer,
  savedBuffer: ArrayBuffer,
  paragraphIds?: RustParagraphIds
): void {
  const originalParts = unzipContainer(new Uint8Array(originalBuffer));
  const savedParts = unzipContainer(new Uint8Array(savedBuffer));
  const documentPath = resolveDocumentPartPath(savedParts, originalParts);
  const patchedParts = new Set(
    (paragraphIds?.patchedParts ?? [])
      .filter((entry) => entry.part !== 'word/comments.xml')
      .map((entry) => (entry.part === 'word/document.xml' ? documentPath : entry.part))
      .filter((partPath) => !paragraphIds?.sectionEdits || partPath !== documentPath)
  );

  for (const part of collectSaveParts(document, documentPath)) {
    const originalRelationships = partText(originalParts[part.relsPath]) ?? '';
    const savedRelationships = partText(savedParts[part.relsPath]) ?? '';
    if (!patchedParts.has(part.partPath)) {
      const originalIds = new Set(
        relationshipTags(originalRelationships).map((tag) => relationshipAttribute(tag, 'Id'))
      );
      const newImageIds = new Set(
        relationshipTags(savedRelationships)
          .filter((tag) => relationshipAttribute(tag, 'Type')?.endsWith('/image'))
          .map((tag) => relationshipAttribute(tag, 'Id'))
          .filter((id): id is string => !!id && !originalIds.has(id))
      );
      const savedPartXml = partText(savedParts[part.partPath]) ?? '';
      const newPictures = savedPictureRelationships(savedPartXml).filter((picture) =>
        newImageIds.has(picture.primary)
      );
      assignNewImageRelationships(collectNewImages(part.imageBlocks), newPictures, part.relsPath);
    }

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

  const headers = document.package.headers;
  const relationships = document.package.relationships;
  if (!headers || !relationships) return;
  for (const [ownerId, header] of headers) {
    const watermark = header.watermark;
    if (!watermark || watermark.kind !== 'picture') continue;
    const owner = relationships.get(ownerId);
    if (!owner?.target) continue;
    const headerPartPath = resolveRelativePartPath(documentPath, owner.target);
    const relsPath = relationshipPartPath(headerPartPath);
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
}

function svgBlipRelationship(blipBody: string): string | undefined {
  for (const extLst of blipBody.matchAll(
    /<((?:[A-Za-z_][\w.-]*:)?)extLst(?=[\s>])(?![^>]*\/>)[^>]*>([\s\S]*?)<\/\1extLst>/g
  )) {
    for (const ext of extLst[2].matchAll(
      /<((?:[A-Za-z_][\w.-]*:)?)ext(?=[\s>])(?![^>]*\/>)([^>]*)>([\s\S]*?)<\/\1ext>/g
    )) {
      const uri = ext[2].match(/(?:^|\s)uri="([^"]*)"/)?.[1];
      if (!uri || uri.toUpperCase() !== SVG_BLIP_EXTENSION_URI) continue;
      const svgBlip = ext[3].match(/<(?:[A-Za-z_][\w.-]*:)?svgBlip(?=[\s/>])[^>]*>/)?.[0];
      const svg = relationshipAttribute(svgBlip ?? '', 'embed') || undefined;
      if (svg) return svg;
    }
  }
  return undefined;
}

export function savedPictureRelationships(xml: string): SavedPictureRelationships[] {
  const pictures: SavedPictureRelationships[] = [];
  for (const block of xml.matchAll(
    /<((?:[A-Za-z_][\w.-]*:)?)pic(?=[\s>])(?![^>]*\/>)[^>]*>[\s\S]*?<\/\1pic>/g
  )) {
    const blipMatch = block[0].match(
      /<((?:[A-Za-z_][\w.-]*:)?)blip(?=[\s/>])(?:([^>]*\/>)|([^>]*)>([\s\S]*?)<\/\1blip>)/
    );
    if (!blipMatch) continue;
    const blipTag =
      blipMatch[2] !== undefined
        ? `<${blipMatch[1]}blip${blipMatch[2]}`
        : `<${blipMatch[1]}blip${blipMatch[3] ?? ''}>`;
    const blipBody = blipMatch[4] ?? '';
    // An empty `r:embed` is no embed, so an SVG-only blip still resolves.
    const primary = relationshipAttribute(blipTag, 'embed') || undefined;
    const svg = blipBody ? svgBlipRelationship(blipBody) : undefined;
    const embed = primary ?? svg;
    if (embed) pictures.push(svg ? { primary: embed, svg } : { primary: embed });
  }
  return pictures;
}

export function assignNewImageRelationships(
  images: Image[],
  pictures: SavedPictureRelationships[],
  relsPath: string
): void {
  const mismatch =
    `Rust save image mutation mismatch in ${relsPath}: ` +
    `${images.length} model images, ${pictures.length} pictures`;
  if (images.length > pictures.length) throw new Error(mismatch);
  for (const [index, image] of images.entries()) {
    const picture = pictures[index];
    if (!picture) throw new Error(mismatch);
    image.rId = picture.primary;
    // An SVG-only picture repeats its one relationship, matching the model
    // shape a reader produces and keeping the extension on a later save.
    if (picture.svg) image.svgRelationshipId = picture.svg;
    else delete image.svgRelationshipId;
  }
}

function collectNewImages(blocks: BlockContent[]): Image[] {
  const images: Image[] = [];
  const visitRun = (run: Run): void => {
    for (const content of run.content) {
      if (
        content.type === 'drawing' &&
        content.image.src?.startsWith('data:') &&
        !content.image.rId
      ) {
        images.push(content.image);
      }
    }
  };
  for (const block of blocks) {
    if (block.type === 'paragraph') {
      for (const content of block.content) {
        if (content.type === 'run') visitRun(content);
        else if (
          content.type === 'insertion' ||
          content.type === 'deletion' ||
          content.type === 'moveFrom' ||
          content.type === 'moveTo'
        ) {
          for (const inline of content.content) {
            if (inline.type === 'run') visitRun(inline);
            else visitTrackedControlContent(inline, (node) => {
              if (node.type === 'run') visitRun(node);
            }, false, true);
          }
        } else {
          visitTrackedControlContent(content, (node) => {
            if (node.type === 'run') visitRun(node);
          });
        }
      }
    } else if (block.type === 'table') {
      for (const row of block.rows) {
        for (const cell of row.cells) images.push(...collectNewImages(cell.content));
      }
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
  return tag.match(new RegExp(`(?:^|[\\s<])(?:[A-Za-z_][\\w.-]*:)?${name}="([^"]*)"`))?.[1];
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

export function assertSafeSaveTree(value: unknown, path: string, active = new WeakSet<object>()): void {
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
}

function exactArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  const buffer = new ArrayBuffer(bytes.byteLength);
  new Uint8Array(buffer).set(bytes);
  return buffer;
}
