import type { DisplayList } from '../../packages/xlsx/src/display-list/types';
import type { PaintedTextRun } from './xlsxTextRuns';

export const xlsxSessionPaint = Symbol.for('betteroffice.xlsx.sessionPaint');
export const xlsxPaintScriptFamilies = Symbol.for('betteroffice.xlsx.paintScriptFamilies');
const xlsxPaintFont = Symbol.for('betteroffice.xlsx.paintFont');

export interface XlsxPaintFont {
  family: string;
  descriptors: FontFaceDescriptors;
  bytes: ArrayBuffer;
}

type RegisteredPaintFace = XlsxPaintFont & { owner?: XlsxSessionPaint };

export function xlsxSessionPaintEnabled(): boolean {
  return (globalThis as Record<symbol, unknown>)[xlsxSessionPaint] === true;
}

export function recordXlsxPaintFont(face: FontFace, registration: RegisteredPaintFace): void {
  Object.defineProperty(face, xlsxPaintFont, { value: registration });
}

export function xlsxPaintFontOf(face: FontFace): RegisteredPaintFace | undefined {
  return (face as unknown as Record<symbol, RegisteredPaintFace>)[xlsxPaintFont];
}

export interface XlsxSessionPaintRequest {
  id: number;
  width: number;
  height: number;
  scale: number;
  attributes: CanvasRenderingContext2DSettings;
  faces: number[];
  addedFaces: [number, XlsxPaintFont][];
  scriptFamilies: [string, string][];
  textStyles: [index: number, cssFontFamily: string | undefined, runs?: PaintedTextRun[]][];
  images: string[];
}

export interface XlsxSessionPaintPixels {
  width: number;
  height: number;
  data: Uint8ClampedArray<ArrayBuffer>;
  fontBytes: number;
}

export interface XlsxSessionPaint {
  paint(list: DisplayList, request: XlsxSessionPaintRequest, transfer: ArrayBuffer[]): Promise<void>;
  pixels(id: number): Promise<XlsxSessionPaintPixels>;
}

export function xlsxSessionPaintOf(session: object): XlsxSessionPaint | undefined {
  return (session as Record<symbol, XlsxSessionPaint>)[xlsxSessionPaint];
}
