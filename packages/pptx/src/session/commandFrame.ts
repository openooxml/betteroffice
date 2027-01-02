import { metafileImageBytes } from '../render/browserImage';
import { transferable, type TransferResult } from '@betteroffice/shared/office-session/protocol';
import { MAX_TIFF_BYTES, isTiff } from '@betteroffice/shared/media';
import { mixedLetters } from '@betteroffice/shared/pptxLineLetters';
import { graphemeBoundaries } from '@betteroffice/shared/textSelection';
import type { ShapeRect, SlideDisplayList, SlidePrimitive } from '../types';
import {
  decodeTiffImage, presentationDisplayListJson, presentationShapeRectPreview, type PresentationHandle,
} from '../wasm/loader';
import type { PresentationCommandFrame } from './commandProtocol';
import type { MetafileSvg } from './metafileSvg';
import { frameAssetIds } from './frame';

type FrameTags = Omit<PresentationCommandFrame, 'displayList' | 'media'>;
type FrameMetafiles = Pick<MetafileSvg, 'ready' | 'convert'>;

/** Lays out one slide as the command frame paints it, with caret stops on grapheme boundaries. */
export function parseCommandDisplayList(handle: PresentationHandle, slideIndex: number): SlideDisplayList {
  const list = JSON.parse(presentationDisplayListJson(handle, slideIndex)) as SlideDisplayList;
  normalizeCaretStops(list.primitives);
  return list;
}

export function parseCommandShapeRectPreview(
  handle: PresentationHandle, slideId: string, shapeId: string, rect: ShapeRect,
): SlideDisplayList {
  const list = presentationShapeRectPreview(handle, slideId, shapeId, rect);
  normalizeCaretStops(list.primitives);
  return list;
}

function normalizeCaretStops(primitives: SlidePrimitive[]): void {
  for (const primitive of primitives) {
    if (primitive.kind === 'textBox') {
      const text = primitive.paragraphs.map((paragraph) => paragraph.runs.map((run) => run.text).join('')).join('\n');
      const boundaries = [...graphemeBoundaries(text)];
      let boundaryIndex = 0;
      for (const line of primitive.lines) {
        const stops = [...line.caretStops].sort((left, right) => left.position - right.position);
        while (boundaryIndex < boundaries.length && boundaries[boundaryIndex]! < line.start) boundaryIndex++;
        const normalized: typeof stops = [];
        const letters = mixedLetters(line);
        let stopIndex = 0;
        for (let index = boundaryIndex; index < boundaries.length && boundaries[index]! <= line.end; index++) {
          const position = boundaries[index]!;
          while (stopIndex < stops.length && stops[stopIndex]!.position < position) stopIndex++;
          const after = stops[stopIndex];
          const before = stops[stopIndex - 1];
          if (after?.position === position) normalized.push(after);
          else if (before && after) {
            const letter = letters?.find(({ start }) => start === before.position);
            const [from, to] = letter ? (letter.rtl ? [letter.right, letter.left] : [letter.left, letter.right]) : [before.x, after.x];
            normalized.push({ position, x: from + (to - from) * (position - before.position) / (after.position - before.position) });
          }
        }
        line.caretStops = normalized;
      }
    } else if (primitive.kind === 'table' || primitive.kind === 'chart') normalizeCaretStops(primitive.primitives);
  }
}

export function buildCommandFrame(
  handle: PresentationHandle, tags: FrameTags, sentMedia: ReadonlySet<string>, parsed?: (list: SlideDisplayList) => void, cached?: SlideDisplayList,
  metafiles?: FrameMetafiles, pendingMetafiles?: Set<string>, extracted?: Map<string, Uint8Array>,
): TransferResult<PresentationCommandFrame> {
  const list = cached ?? parseCommandDisplayList(handle, tags.slideIndex);
  parsed?.(list);
  const displayList = new TextEncoder().encode(JSON.stringify(list)).buffer;
  const media = commandFrameMedia(handle, list, sentMedia, metafiles, pendingMetafiles, extracted);
  return transferable({ ...tags, displayList, media },
    [displayList, ...media.map(({ bytes }) => bytes)]);
}

export function commandFrameMedia(
  handle: PresentationHandle, list: SlideDisplayList, sentMedia: ReadonlySet<string>,
  metafiles?: FrameMetafiles, pendingMetafiles?: Set<string>, extracted?: Map<string, Uint8Array>,
): PresentationCommandFrame['media'] {
  const media: PresentationCommandFrame['media'] = [];
  for (const assetId of frameAssetIds(list)) {
    if (sentMedia.has(assetId)) continue;
    let bytes: Uint8Array;
    try { bytes = commandFrameMediaBytes(handle, assetId, metafiles, pendingMetafiles); } catch { continue; }
    extracted?.set(assetId, bytes);
    media.push({ assetId, bytes: new Uint8Array(bytes).buffer });
  }
  return media;
}

export function commandFrameMediaBytes(
  handle: PresentationHandle, assetId: string, metafiles?: FrameMetafiles, pendingMetafiles?: Set<string>,
): Uint8Array {
  let bytes = handle.mediaBytes(assetId);
  if (isTiff(bytes) && bytes.byteLength <= MAX_TIFF_BYTES) {
    try { bytes = decodeTiffImage(bytes); } catch {}
  }
  const source = bytes;
  return metafileImageBytes(source, () => {
    if (metafiles?.ready()) return metafiles.convert(assetId, source);
    pendingMetafiles?.add(assetId);
    return undefined;
  });
}
