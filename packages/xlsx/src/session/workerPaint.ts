import type { XlsxPaintFont, XlsxSessionPaintPixels, XlsxSessionPaintRequest } from '../../../../shared/office-session/xlsxSessionPaint';
import { cellScriptFamilies, type ScriptFontDisplayList } from '../../../../shared/office-session/xlsxScriptFonts';
import type { DisplayList, TextCmd } from '../display-list/types';
import { paintDisplayList } from '../render/canvas2d';
import { createSheetPictures } from '../render/pictures';

export type WorkbookSessionPaintMethods = {
  paintSessionFrame(epoch: number, request: XlsxSessionPaintRequest): void;
  sessionFramePixels(id: number): XlsxSessionPaintPixels;
};

type FontSet = Pick<FontFaceSet, 'add' | 'delete'>;
type FontGroup = { ids: number[]; alias: string; faces: FontFace[] };
const familyKey = (name: string) => name.trim().replace(/^(['"])(.*)\1$/, '$2').toLowerCase();
const genericFamily = /^(serif|sans-serif|monospace|cursive|fantasy|system-ui|ui-(serif|sans-serif|monospace|rounded)|emoji|math|fangsong)$/i;
const MAX_FRAMES = 12;

class WorkerFonts {
  private readonly inputs = new Map<number, XlsxPaintFont>();
  private readonly groups = new Map<string, FontGroup>();
  private revision = 0;
  private disposed = false;

  constructor(private readonly fontSet: FontSet, private readonly session: string) {}

  async setEnvironment(ids: number[], added: XlsxSessionPaintRequest['addedFaces']): Promise<void> {
    for (const [id, source] of added) this.inputs.set(id, source);
    const active = new Set(ids);
    for (const id of this.inputs.keys()) if (!active.has(id)) this.inputs.delete(id);
    const byFamily = new Map<string, number[]>();
    for (const id of ids) {
      const source = this.inputs.get(id);
      if (!source) throw new Error(`Missing XLSX worker font ${id}`);
      const key = familyKey(source.family);
      const group = byFamily.get(key);
      if (group) group.push(id);
      else byFamily.set(key, [id]);
    }
    const next = new Map<string, FontGroup>();
    await Promise.all([...byFamily].map(async ([key, ids]) => {
      const current = this.groups.get(key);
      if (current && current.ids.length === ids.length && current.ids.every((id, i) => id === ids[i])) return;
      const alias = `bo-xlsx-worker-font-${this.session}-v${++this.revision}`;
      const faces = await Promise.all(ids.map((id) => {
        const { bytes, descriptors } = this.inputs.get(id)!;
        return new FontFace(alias, bytes, descriptors).load();
      }));
      next.set(key, { ids, alias, faces });
    }));
    if (this.disposed) throw new Error('XLSX worker font session is disposed');
    for (const [key, group] of this.groups) {
      if (byFamily.has(key) && !next.has(key)) continue;
      for (const face of group.faces) this.fontSet.delete(face);
      this.groups.delete(key);
    }
    for (const key of byFamily.keys()) {
      const group = next.get(key);
      if (!group) continue;
      for (const face of group.faces) this.fontSet.add(face);
      this.groups.set(key, group);
    }
  }

  resolveFamilies = (families: string): string => families.replace(/(?:[^,"']+|"(?:\\.|[^"\\])*"|'(?:\\.|[^'\\])*')+/g,
    (family) => {
      if (genericFamily.test(family.trim())) return family;
      const key = familyKey(family).replace(/\\(["'\\])/g, '$1');
      const alias = this.groups.get(key)?.alias;
      return alias ? `"${alias}"` : family;
    });

  get byteLength(): number {
    let bytes = 0;
    for (const input of this.inputs.values()) bytes += input.bytes.byteLength;
    return bytes;
  }

  dispose(): void {
    this.disposed = true;
    for (const group of this.groups.values()) for (const face of group.faces) this.fontSet.delete(face);
    this.groups.clear();
    this.inputs.clear();
  }
}

export class WorkbookSessionPainter {
  private readonly frames = new Map<number, string>();
  private readonly fonts: WorkerFonts;
  private readonly pictures: ReturnType<typeof createSheetPictures>;
  private disposed = false;
  private latest?: { id: number; context: OffscreenCanvasRenderingContext2D; fontBytes: number };

  constructor(fontSet: FontSet, mediaBytes: (id: string) => Uint8Array, session: string) {
    this.fonts = new WorkerFonts(fontSet, session);
    this.pictures = createSheetPictures(mediaBytes);
  }

  remember(epoch: number, json: string): void {
    this.frames.set(epoch, json);
    if (this.frames.size > MAX_FRAMES) this.frames.delete(this.frames.keys().next().value!);
  }

  async paint(epoch: number, request: XlsxSessionPaintRequest): Promise<void> {
    await this.fonts.setEnvironment(request.faces, request.addedFaces);
    const json = this.frames.get(epoch);
    if (json === undefined) throw new Error(`XLSX worker frame ${epoch} expired`);
    this.frames.delete(epoch);
    this.frames.set(epoch, json);
    const list = JSON.parse(json) as DisplayList;
    for (const [index, cssFontFamily, runs] of request.textStyles) {
      const command = list.commands[index];
      if (command?.op === 'text') Object.assign(command, { cssFontFamily, runs });
    }
    const scriptMap = new Map(request.scriptFamilies);
    const canvas = new OffscreenCanvas(request.width, request.height);
    const context = canvas.getContext('2d', request.attributes);
    if (!context) throw new Error('XLSX worker OffscreenCanvas 2D context is unavailable');
    const requestedImages = new Set(request.images);
    const images = await this.pictures.loadAll(requestedImages);
    if (this.disposed) throw new Error('XLSX worker paint session is disposed');
    const paint: ScriptFontDisplayList = { ...list,
      cellScriptFamilies: Object.assign((command: TextCmd) => cellScriptFamilies(command, scriptMap),
        { resolveFamilies: this.fonts.resolveFamilies }),
    };
    paintDisplayList(context as unknown as CanvasRenderingContext2D, paint, request.scale, undefined,
      { resolveImage: (id) => requestedImages.has(id) ? images(id) : null });
    this.latest = { id: request.id, context, fontBytes: this.fonts.byteLength };
  }

  pixels(id: number): XlsxSessionPaintPixels {
    const paint = this.latest;
    if (!paint || paint.id !== id) throw new Error(`No pixels for XLSX worker paint ${id}`);
    const { width, height } = paint.context.canvas;
    const { data } = paint.context.getImageData(0, 0, width, height);
    return { width, height, data, fontBytes: paint.fontBytes };
  }

  dispose(): void {
    this.disposed = true;
    this.fonts.dispose();
    this.pictures.dispose();
    this.frames.clear();
    this.latest = undefined;
  }
}
