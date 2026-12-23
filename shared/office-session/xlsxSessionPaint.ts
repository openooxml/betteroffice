import type { DisplayList } from '../../packages/xlsx/src/display-list/types';
import type { PaintedTextRun } from './xlsxTextRuns';

export const xlsxSessionPaint = Symbol.for('betteroffice.xlsx.sessionPaint');
export const xlsxPaintScriptFamilies = Symbol.for('betteroffice.xlsx.paintScriptFamilies');
const xlsxPaintFont = Symbol.for('betteroffice.xlsx.paintFont');

export type XlsxPaintFont = {
  family: string;
  descriptors: FontFaceDescriptors;
} & ({ bytes: ArrayBuffer } | { source: string });

type RegisteredPaintFace = Extract<XlsxPaintFont, { bytes: ArrayBuffer }> & { transfer?: true };
type SharedPaintFonts = { users: number; faces: WeakMap<FontFace, RegisteredPaintFace> };
const paintGlobals = globalThis as Record<symbol, SharedPaintFonts | undefined>;

export function xlsxSessionPaintEnabled(): boolean {
  return (globalThis as Record<symbol, unknown>)[xlsxSessionPaint] === true;
}

function retainXlsxPaintFonts() {
  const shared = paintGlobals[xlsxPaintFont] ??= { users: 0, faces: new WeakMap() };
  shared.users++;
  let scoped = new WeakMap<FontFace, RegisteredPaintFace>();
  let disposed = false;
  return {
    get: (face: FontFace) => disposed ? undefined : scoped.get(face) ?? shared.faces.get(face),
    set(face: FontFace, registration: RegisteredPaintFace) {
      if (!disposed) scoped.set(face, registration);
    },
    dispose() {
      if (disposed) return;
      disposed = true;
      scoped = new WeakMap();
      if (--shared.users === 0) {
        shared.faces = new WeakMap();
        delete paintGlobals[xlsxPaintFont];
      }
    },
  };
}

function registerPaintFont(
  face: FontFace, registration: RegisteredPaintFace, owner?: XlsxSessionPaint,
): void {
  if (owner) owner.fonts.set(face, registration);
  else paintGlobals[xlsxPaintFont]?.faces.set(face, registration);
}

export const recordXlsxPaintFont = Object.assign(registerPaintFont, {
  retain: retainXlsxPaintFonts,
  active: () => paintGlobals[xlsxPaintFont] !== undefined,
});

export function xlsxPaintFontOf(face: FontFace, owner?: XlsxSessionPaint): RegisteredPaintFace | undefined {
  return owner ? owner.fonts.get(face) : paintGlobals[xlsxPaintFont]?.faces.get(face);
}

export interface XlsxSessionPaintRequest {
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
  loadedFamilies: string[];
}

export interface XlsxSessionPaint {
  fonts: ReturnType<typeof retainXlsxPaintFonts>;
  paint(list: DisplayList, request: XlsxSessionPaintRequest, transfer: ArrayBuffer[]): Promise<XlsxSessionPaintPixels>;
}

export function xlsxSessionPaintOf(session: object): XlsxSessionPaint | undefined {
  return (session as Record<symbol, XlsxSessionPaint>)[xlsxSessionPaint];
}
