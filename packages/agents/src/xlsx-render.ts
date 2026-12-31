import { loadCanvas } from '#agents-engines';
import { engineFor } from './handle-engine';
import { createFontProvider, type BundledFontSource } from '@betteroffice/fonts';
import type { DisplayList, Viewport, WorkbookHandle } from '@betteroffice/xlsx';

export async function renderXlsxRange(
  handle: WorkbookHandle,
  sheet: number,
  range: string,
  viewport: Viewport,
  scale: number,
  provider?: BundledFontSource,
): Promise<Uint8Array> {
  const { createCanvas, GlobalFonts } = await loadCanvas();
  const { module } = await engineFor(handle, 'xlsx');
  provider ??= createFontProvider(undefined, { decoder: module.decodeFontFace });
  const active = handle.sheetInfo().activeSheet;
  let list: DisplayList;
  let fonts: ReturnType<WorkbookHandle['renderPngFonts']>;
  try {
    if (sheet !== active) handle.setActiveSheet(sheet);
    do { list = handle.displayList(viewport); } while (list.conditionalPending);
    fonts = handle.renderPngFonts({ sheet, range }, { scale });
  } finally {
    if (sheet !== active) handle.setActiveSheet(active);
  }
  const requests = new Map(fonts.map(font => [JSON.stringify(font), font]));
  const familyOf = (cmd: { chart?: boolean; fontFamily?: string }) => (cmd.chart ? cmd.fontFamily?.split(',')[0]?.trim().replace(/^(['"])(.*)\1$/, '$2') : cmd.fontFamily) || 'sans-serif';
  const runFont = (cmd: { chart?: boolean; fontFamily?: string; bold?: boolean; italic?: boolean }, run: { fontFamily?: string; bold?: boolean; italic?: boolean }) =>
    ({ family: run.fontFamily ?? familyOf(cmd), bold: run.bold ?? cmd.bold === true, italic: run.italic ?? cmd.italic === true });
  for (const cmd of list.commands) {
    if (cmd.op !== 'text') continue;
    for (const font of [runFont(cmd, {}), ...(cmd.runs ?? []).map(run => runFont(cmd, run))]) requests.set(JSON.stringify(font), font);
  }
  const aliases = new Map<string, string[]>();
  for (const [key, font] of requests) {
    let own: ArrayBuffer | undefined;
    try { own = await provider.resolve(font.family, font.bold, font.italic)?.(); } catch {}
    const faces = own ? [own] : await fallbackFaces(provider, font);
    const names = new Set<string>();
    for (const face of faces) {
      const alias = await previewFace(GlobalFonts, face);
      if (alias) names.add(alias);
    }
    if (names.size) aliases.set(key, [...names]);
  }
  const styled = (names: string[], rest = 'sans-serif') =>
    ({ fontFamily: names[0], cssFontFamily: [...names.map(name => `"${name}"`), rest].join(', ') });
  const painted = { ...list, commands: list.commands.map(cmd => {
    if (cmd.op !== 'text') return cmd;
    const names = aliases.get(JSON.stringify(runFont(cmd, {})));
    const runs = cmd.runs?.map(run => {
      const font = runFont(cmd, run);
      const face = aliases.get(JSON.stringify(font));
      return face ? { ...run, ...styled(face) } : names ? { ...run, fontFamily: font.family } : run;
    });
    if (!names) return runs ? { ...cmd, runs } : cmd;
    return { ...cmd, ...styled(names, (cmd.chart && cmd.fontFamily?.split(',').slice(1).join(',')) || undefined), ...(runs ? { runs } : {}) };
  }) };
  const canvas = createCanvas(Math.ceil(Math.fround(Math.fround(viewport.width) * Math.fround(scale))), Math.ceil(Math.fround(Math.fround(viewport.height) * Math.fround(scale))));
  const ctx = canvas.getContext('2d');
  module.paintDisplayList(ctx as unknown as CanvasRenderingContext2D, painted, scale);
  ctx.globalCompositeOperation = 'destination-over';
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  return new Uint8Array(await canvas.encode('png'));
}

/** Word's last resort for a font, then the face behind it for the characters it lacks. Fails only when neither loads. */
async function fallbackFaces(provider: BundledFontSource, { family, bold, italic }: { family: string; bold: boolean; italic: boolean }): Promise<ArrayBuffer[]> {
  const [last, glyph] = await Promise.allSettled([
    (async () => provider.resolveLastResort(family, bold, italic, 'word')())(),
    (async () => provider.resolveGlyphFallback?.(family, bold, italic, 'word')?.())(),
  ]);
  const behind = glyph.status === 'fulfilled' && glyph.value ? [glyph.value] : [];
  if (last.status === 'fulfilled') return [last.value, ...behind];
  if (behind.length) return behind;
  throw last.reason;
}

const previewFaces = new Map<string, string>();

/** The family a face's bytes are registered under: one alias per distinct face file, registered once per process and never removed, so concurrent renders and the host's own fonts never affect each other. */
async function previewFace(fonts: { register(font: Buffer, alias?: string): unknown }, bytes: ArrayBuffer): Promise<string | undefined> {
  const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', bytes));
  const hash = Array.from(digest.subarray(0, 12), byte => byte.toString(16).padStart(2, '0')).join('');
  let alias = previewFaces.get(hash);
  if (alias) return alias;
  alias = `BetterOffice Preview ${hash}`;
  if (!fonts.register(Buffer.from(bytes), alias)) return undefined;
  previewFaces.set(hash, alias);
  return alias;
}


/** The size the engine gives a range: its edges and the scaled extent in 32-bit floats, as the native and wasm engines compute them. */
export function rangeExtent(first: { x: number; y: number }, last: { x: number; y: number; w: number; h: number }, scale: number) {
  const f = Math.fround;
  const width = f(f(last.x + last.w) - f(first.x));
  const height = f(f(last.y + last.h) - f(first.y));
  return { width, height, pixelWidth: Math.ceil(f(width * f(scale))), pixelHeight: Math.ceil(f(height * f(scale))) };
}
