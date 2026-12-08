import type { DisplayList, DrawCmd, Rect, TextCmd } from '../../../packages/xlsx/src/display-list/types';
import { paintDisplayList, type PictureSource } from '../../../packages/xlsx/src/render/canvas2d';
import { fontString } from '../../../packages/xlsx/src/render/fontString';
import type { ScriptFontDisplayList } from '../../../shared/office-session/xlsxScriptFonts';
import { runPieces, textWithNumberFormatParts } from '../../../shared/office-session/xlsxTextRuns';

type FontRegistration = [family: string, source: string | ArrayBuffer, descriptors?: FontFaceDescriptors];
export type XlsxRgba = Pick<ImageData, 'width' | 'height' | 'data'>;

interface CapturedFrame {
  displayList: DisplayList;
  mergedRanges: readonly unknown[];
  provisional?: true;
  request: {
    dpr: number;
    zoom: number;
    sheet: number;
    width: number;
    height: number;
    viewport: { x: number; y: number; width: number; height: number };
  };
}

export interface XlsxFrameReplay {
  width: number;
  height: number;
  scale: number;
  attributes: CanvasRenderingContext2DSettings;
  displayListJson: string;
  scriptFonts: [string, string[]][];
  images: [string, ImageBitmap][];
  fonts: FontRegistration[];
}

declare global {
  interface Window {
    __captureXlsxFrame?: (canvas: HTMLCanvasElement, frame: CapturedFrame | null, list: ScriptFontDisplayList,
      context: CanvasRenderingContext2D, resolveImage: (assetId: string) => PictureSource | null) => void;
  }
}

function scriptKey(command: TextCmd) {
  return JSON.stringify([command.chart, command.fontFamily, command.bold === true, command.italic === true,
    textWithNumberFormatParts(command)]);
}

function scriptFontsFor(list: ScriptFontDisplayList): XlsxFrameReplay['scriptFonts'] {
  const families = list.cellScriptFamilies;
  if (!families) return [];
  const entries = new Map<string, string[]>();
  for (const command of list.commands) {
    if (command.op !== 'text') continue;
    for (const text of runPieces(command)?.map((piece) => piece.cmd) ?? [command]) {
      const fallbacks = families(text);
      if (fallbacks?.length) entries.set(scriptKey(text), [...fallbacks]);
    }
  }
  return [...entries];
}

export function installXlsxFrameCapture() {
  const registrations = new WeakMap<FontFace, FontRegistration>();
  const fontEntries = () => [...(document.fonts as unknown as Iterable<FontFace>)];
  const NativeFontFace = window.FontFace;
  const previousCapture = window.__captureXlsxFrame;
  window.FontFace = new Proxy(NativeFontFace, {
    construct(target, args: ConstructorParameters<typeof FontFace>, newTarget) {
      const [family, source, descriptors] = args;
      const face = Reflect.construct(target, args, newTarget) as FontFace;
      const bytes = ArrayBuffer.isView(source) ? new Uint8Array(source.buffer, source.byteOffset, source.byteLength).slice().buffer
        : typeof source === 'string' ? source : source.slice(0);
      registrations.set(face, [family, bytes, descriptors && { ...descriptors }]);
      return face;
    },
  });

  const paints = new WeakMap<HTMLCanvasElement, {
    frame: CapturedFrame;
    list: ScriptFontDisplayList;
    context: CanvasRenderingContext2D;
    images: Map<string, ImageBitmap>;
    picturesReady: boolean;
    fontsLoaded: boolean;
    faces: { face: FontFace; status: FontFaceLoadStatus; registration?: FontRegistration }[];
    scriptFonts: XlsxFrameReplay['scriptFonts'];
  }>();
  window.__captureXlsxFrame = (canvas, frame, list, context, resolveImage) => {
    if (!frame || list.commands !== frame.displayList.commands) throw new Error('Canvas paint differs from source.painted');
    const images = new Map<string, ImageBitmap>();
    let picturesReady = true;
    for (const command of list.commands) {
      if (command.op !== 'image' || images.has(command.assetId)) continue;
      const image = resolveImage(command.assetId);
      if (image instanceof ImageBitmap) images.set(command.assetId, image);
      else picturesReady = false;
    }
    const faces = fontEntries().map((face) => ({ face, status: face.status, registration: registrations.get(face) }));
    paints.set(canvas, { frame, list, context, images, picturesReady, faces, scriptFonts: scriptFontsFor(list),
      fontsLoaded: document.fonts.status === 'loaded' });
  };

  return {
    latest: (canvas: HTMLCanvasElement) => paints.get(canvas),
    snapshot(canvas: HTMLCanvasElement) {
      const paint = paints.get(canvas);
      if (!paint?.picturesReady || !paint.fontsLoaded || canvas.dataset.defaultFonts !== 'settled' || document.fonts.status !== 'loaded') {
        throw new Error('The XLSX canvas has no settled frame');
      }
      const currentFaces = fontEntries();
      if (currentFaces.length !== paint.faces.length || paint.faces.some(({ face, status }, i) =>
        face !== currentFaces[i] || status !== face.status)) {
        throw new Error('Document fonts changed after the XLSX canvas painted');
      }
      const fonts = paint.faces.map(({ face, status, registration }) => {
        if (!registration || status !== 'loaded') throw new Error(`Cannot replay the page font ${face.family}`);
        return registration;
      });
      const { frame, context, images, scriptFonts } = paint;
      const { width, height } = canvas;
      const replay: XlsxFrameReplay = {
        width, height, scale: frame.request.dpr * frame.request.zoom,
        attributes: context.getContextAttributes(), displayListJson: JSON.stringify(frame.displayList),
        scriptFonts, images: [...images], fonts,
      };
      const families = new Map(scriptFonts);
      return {
        frame, replay, page: context.getImageData(0, 0, width, height),
        fontFor: (command: TextCmd) => fontString(command, (cmd) => families.get(scriptKey(cmd))),
      };
    },
    dispose() {
      window.FontFace = NativeFontFace;
      window.__captureXlsxFrame = previousCapture;
    },
  };
}

export function replayXlsxFrame(replay: XlsxFrameReplay, inspect?: (context: OffscreenCanvasRenderingContext2D) => void): ImageData {
  const { width, height, attributes, scale, displayListJson } = replay;
  const context = new OffscreenCanvas(width, height).getContext('2d', attributes);
  if (!context) throw new Error('OffscreenCanvas 2D context is unavailable');
  const list = JSON.parse(displayListJson) as ScriptFontDisplayList;
  const scriptFonts = new Map(replay.scriptFonts);
  if (scriptFonts.size) list.cellScriptFamilies = (command) => scriptFonts.get(scriptKey(command));
  const images = new Map(replay.images);
  paintDisplayList(context as unknown as CanvasRenderingContext2D, list, scale, undefined,
    { resolveImage: (assetId) => images.get(assetId) });
  const pixels = context.getImageData(0, 0, width, height);
  inspect?.(context);
  return pixels;
}

function fractionalClipMask(list: DisplayList, scale: number, width: number, height: number) {
  const mask = new Uint8Array(width * height);
  const edges = new Set<string>();
  const mark = (vertical: boolean, fixed: number, start: number, end: number) => {
    if (Number.isInteger(fixed)) return;
    const key = `${vertical}/${fixed}/${start}/${end}`;
    if (edges.has(key)) return;
    edges.add(key);
    const acrossMax = vertical ? width : height;
    const alongMax = vertical ? height : width;
    const across = Math.floor(fixed);
    if (across < 0 || across >= acrossMax) return;
    for (let along = Math.max(0, Math.floor(start)); along < Math.min(alongMax, Math.ceil(end)); along++) {
      mask[vertical ? along * width + across : across * width + along] = 1;
    }
  };
  const add = ({ x, y, w, h }: Rect) => {
    if (!(w > 0 && h > 0)) return;
    const left = x * scale;
    const right = (x + w) * scale;
    const top = y * scale;
    const bottom = (y + h) * scale;
    mark(true, left, top, bottom);
    mark(true, right, top, bottom);
    mark(false, top, left, right);
    mark(false, bottom, left, right);
  };
  add({ x: 0, y: 0, w: list.width, h: list.height });
  for (const command of list.commands) if (command.clip) add(command.clip);
  return mask;
}

function commandBounds(command: DrawCmd): Rect | undefined {
  switch (command.op) {
    case 'text': return command.clip ?? command.rotationBox;
    case 'line': {
      const pad = Math.max(command.width, command.rail ?? 0) / 2;
      return { x: Math.min(command.x1, command.x2) - pad, y: Math.min(command.y1, command.y2) - pad,
        w: Math.abs(command.x2 - command.x1) + 2 * pad, h: Math.abs(command.y2 - command.y1) + 2 * pad };
    }
    case 'path': {
      let left = Infinity;
      let top = Infinity;
      let right = -Infinity;
      let bottom = -Infinity;
      const include = (x: number, y: number) => {
        left = Math.min(left, x);
        top = Math.min(top, y);
        right = Math.max(right, x);
        bottom = Math.max(bottom, y);
      };
      for (const segment of command.commands) {
        if (segment.type === 'close') continue;
        include(segment.x, segment.y);
        if (segment.type === 'quad') include(segment.cpx, segment.cpy);
        if (segment.type === 'cubic') {
          include(segment.cp1x, segment.cp1y);
          include(segment.cp2x, segment.cp2y);
        }
      }
      const pad = (command.stroke?.width ?? 0) / 2;
      return { x: left - pad, y: top - pad, w: right - left + 2 * pad, h: bottom - top + 2 * pad };
    }
    default: return command;
  }
}

export function compareXlsxPixels(a: XlsxRgba, b: XlsxRgba, clip?: { list: DisplayList; scale: number; label?: string }) {
  if (a.width !== b.width || a.height !== b.height || a.data.length !== a.width * a.height * 4 ||
    b.data.length !== a.data.length) throw new Error('RGBA buffer sizes differ');
  const allowed = clip && fractionalClipMask(clip.list, clip.scale, a.width, a.height);
  const commands = clip?.list.commands.map((command, index) => ({ command, index, bounds: commandBounds(command) }));
  let differingPixels = 0;
  let maxChannelDelta = 0;
  let unexpectedPixels = 0;
  let strokePixels = 0;
  let otherPixels = 0;
  let maxStrokeChannelDelta = 0;
  let firstUnexpected: { x: number; y: number } | null = null;
  for (let offset = 0; offset < a.data.length; offset += 4) {
    let delta = 0;
    for (let channel = offset; channel < offset + 4; channel++) {
      delta = Math.max(delta, Math.abs(a.data[channel]! - b.data[channel]!));
    }
    if (!delta) continue;
    differingPixels++;
    maxChannelDelta = Math.max(maxChannelDelta, delta);
    const pixel = offset / 4;
    if (allowed?.[pixel]) continue;
    unexpectedPixels++;
    const x = pixel % a.width;
    const y = Math.floor(pixel / a.width);
    firstUnexpected ??= { x, y };
    let stroke = false;
    if (clip && commands) {
      const covers = (rect: Rect) => rect.x * clip.scale < x + 1 && (rect.x + rect.w) * clip.scale > x &&
        rect.y * clip.scale < y + 1 && (rect.y + rect.h) * clip.scale > y;
      const covering = commands.filter(({ command, bounds }) => bounds && covers(bounds) && (!command.clip || covers(command.clip)));
      const foreground = covering.filter(({ command }, index) => command.op !== 'fillRect' || index === covering.length - 1);
      stroke = foreground.some(({ command }) => command.op === 'line' || command.op === 'path');
      if (clip.label && unexpectedPixels <= 5) {
        const labels = foreground.map(({ command, index }) =>
          `${index}:${command.op}${command.op === 'text' ? ` ${JSON.stringify(command.text)}` : ''}`);
        console.log(`${clip.label} unexpected pixel (${x}, ${y}) commands=${labels.join(', ') || 'none'}`);
      }
    }
    if (stroke) {
      strokePixels++;
      maxStrokeChannelDelta = Math.max(maxStrokeChannelDelta, delta);
    } else {
      otherPixels++;
    }
  }
  return { differingPixels, maxChannelDelta, unexpectedPixels, firstUnexpected, strokePixels, otherPixels, maxStrokeChannelDelta };
}
