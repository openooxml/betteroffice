import type { XlsxPaintFont, XlsxSessionPaintPixels, XlsxSessionPaintRequest } from '@betteroffice/shared/office-session/xlsxSessionPaint';
import { cellScriptFamilies, type ScriptFontDisplayList } from '@betteroffice/shared/office-session/xlsxScriptFonts';
import type { DisplayList, TextCmd } from '../display-list/types';
import { paintDisplayList } from '../render/canvas2d';
import { drawnSizes } from '../render/drawnSize';
import { createSheetPictures } from '../render/pictures';

export type WorkbookSessionPaintMethods = {
  paintSessionFrame(frame: ArrayBuffer, request: XlsxSessionPaintRequest): XlsxSessionPaintPixels;
};

type FontSet = Pick<FontFaceSet, 'add' | 'delete'>;
type FontGroup = { ids: number[]; alias: string; faces: FontFace[] };
const familyKey = (name: string) => name.trim().replace(/^(['"])(.*)\1$/s, '$2').trim().replace(/\s+/g, ' ').toLowerCase();
const genericFamily = /^(serif|sans-serif|monospace|cursive|fantasy|system-ui|ui-(serif|sans-serif|monospace|rounded)|emoji|math|fangsong)$/i;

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
      const loaded = await Promise.all(ids.map(async (id) => {
        const input = this.inputs.get(id)!;
        if ('bytes' in input) return new FontFace(alias, input.bytes, input.descriptors).load();
        try { return await new FontFace(alias, input.source, input.descriptors).load(); }
        catch { return undefined; }
      }));
      const faces = loaded.filter((face) => face !== undefined);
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

  resolveFont(value: string): string {
    const split = value.indexOf('px ');
    if (split < 0) return value;
    const at = split + 3;
    return value.slice(0, at) + value.slice(at).replace(/(?:[^,"']+|"(?:\\.|[^"\\])*"|'(?:\\.|[^'\\])*')+/g,
      (family) => {
        if (genericFamily.test(family.trim())) return family;
        const key = familyKey(family).replace(/\\(["'\\])/g, '$1');
        const group = this.groups.get(key);
        return group?.faces.length ? `"${group.alias}"` : family;
      });
  }

  get byteLength(): number {
    let bytes = 0;
    for (const input of this.inputs.values()) if ('bytes' in input) bytes += input.bytes.byteLength;
    return bytes;
  }

  get loadedFamilies(): string[] {
    return [...this.groups].filter(([, group]) => group.faces.length).map(([key]) => key);
  }

  dispose(): void {
    this.disposed = true;
    for (const group of this.groups.values()) for (const face of group.faces) this.fontSet.delete(face);
    this.groups.clear();
    this.inputs.clear();
  }
}

export class WorkbookSessionPainter {
  private readonly decoder = new TextDecoder();
  private readonly fonts: WorkerFonts;
  private readonly pictures: ReturnType<typeof createSheetPictures>;
  private disposed = false;
  private pending: Promise<unknown> = Promise.resolve();

  constructor(fontSet: FontSet, mediaBytes: (id: string) => Uint8Array, session: string) {
    this.fonts = new WorkerFonts(fontSet, session);
    this.pictures = createSheetPictures(mediaBytes);
  }

  paint(frame: ArrayBuffer, request: XlsxSessionPaintRequest): Promise<XlsxSessionPaintPixels> {
    const result = this.pending.then(async () => {
      await new Promise<void>((resolve) => setTimeout(resolve, 0));
      return this.paintFrame(frame, request);
    });
    this.pending = result.then(() => {}, () => {});
    return result;
  }

  private async paintFrame(frame: ArrayBuffer, request: XlsxSessionPaintRequest): Promise<XlsxSessionPaintPixels> {
    if (this.disposed) throw new Error('XLSX worker paint session is disposed');
    await this.fonts.setEnvironment(request.faces, request.addedFaces);
    const list = JSON.parse(this.decoder.decode(frame)) as DisplayList;
    for (const [index, cssFontFamily, runs] of request.textStyles) {
      const command = list.commands[index];
      if (command?.op === 'text') Object.assign(command, { cssFontFamily, runs });
    }
    const scriptMap = new Map(request.scriptFamilies);
    const canvas = new OffscreenCanvas(request.width, request.height);
    const context = canvas.getContext('2d', request.attributes);
    if (!context) throw new Error('XLSX worker OffscreenCanvas 2D context is unavailable');
    const font = Object.getOwnPropertyDescriptor(context, 'font') ??
      Object.getOwnPropertyDescriptor(Object.getPrototypeOf(context), 'font');
    const setFont = font?.set;
    if (!setFont) throw new Error('XLSX worker canvas font setter is unavailable');
    Object.defineProperty(context, 'font', {
      get: font?.get,
      set: (value: string) => setFont.call(context, this.fonts.resolveFont(value)),
    });
    const requestedImages = new Set(request.images);
    const images = await this.pictures.loadAll(requestedImages, drawnSizes(list, request.scale));
    if (this.disposed) throw new Error('XLSX worker paint session is disposed');
    const paint: ScriptFontDisplayList = { ...list,
      cellScriptFamilies: (command: TextCmd) => cellScriptFamilies(command, scriptMap),
    };
    paintDisplayList(context as unknown as CanvasRenderingContext2D, paint, request.scale, undefined,
      { resolveImage: (id) => requestedImages.has(id) ? images(id) : null });
    const { width, height } = canvas;
    const { data } = context.getImageData(0, 0, width, height);
    return { width, height, data, fontBytes: this.fonts.byteLength, loadedFamilies: this.fonts.loadedFamilies };
  }

  dispose(): void {
    this.disposed = true;
    this.fonts.dispose();
    this.pictures.dispose();
  }
}
