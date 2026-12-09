import type { DisplayList, PictureSource, TextCmd } from '@betteroffice/xlsx';
import { xlsxPaintFontOf, xlsxPaintScriptFamilies, type XlsxSessionPaint, type XlsxSessionPaintPixels,
  type XlsxSessionPaintRequest } from '../../../../shared/office-session/xlsxSessionPaint';
import type { ScriptFontDisplayList } from '../../../../shared/office-session/xlsxScriptFonts';
import type { PaintedTextRun } from '../../../../shared/office-session/xlsxTextRuns';

export const xlsxSessionPaintPixels = new WeakMap<HTMLCanvasElement, () => Promise<XlsxSessionPaintPixels>>();

export function mirrorSessionPaint(session: XlsxSessionPaint) {
  const ids = new WeakMap<FontFace, number>();
  let active = new Set<number>();
  let nextFace = 0;
  let nextPaint = 0;

  return (canvas: HTMLCanvasElement, context: CanvasRenderingContext2D, original: DisplayList, painted: ScriptFontDisplayList,
    scale: number, resolveImage: (id: string) => PictureSource | null): void => {
    try {
      const faces: number[] = [];
      const addedFaces: XlsxSessionPaintRequest['addedFaces'] = [];
      const transfer = new Set<ArrayBuffer>();
      for (const face of document.fonts as unknown as Iterable<FontFace>) {
        const registration = xlsxPaintFontOf(face);
        if (!registration || (registration.owner && registration.owner !== session)) continue;
        let id = ids.get(face);
        if (id === undefined) { id = ++nextFace; ids.set(face, id); }
        faces.push(id);
        if (active.has(id)) continue;
        const { family, bytes, descriptors, owner } = registration;
        addedFaces.push([id, { family, bytes, descriptors }]);
        if (owner) transfer.add(bytes);
      }
      const textStyles: XlsxSessionPaintRequest['textStyles'] = [];
      if (painted.commands !== original.commands) for (const [index, command] of painted.commands.entries()) {
        if (command.op !== 'text' || command === original.commands[index]) continue;
        const { cssFontFamily, runs } = command as TextCmd & { cssFontFamily?: string; runs?: PaintedTextRun[] };
        textStyles.push([index, cssFontFamily, runs]);
      }
      const images = new Set<string>();
      for (const command of painted.commands) {
        if (command.op === 'image' && !images.has(command.assetId) && resolveImage(command.assetId)) images.add(command.assetId);
      }
      const id = ++nextPaint;
      const pending = session.paint(original, { id, width: canvas.width, height: canvas.height, scale,
        attributes: context.getContextAttributes(), faces, addedFaces, textStyles, images: [...images],
        scriptFamilies: [...(painted[xlsxPaintScriptFamilies] ?? [])],
      }, [...transfer]);
      active = new Set(faces);
      void pending.catch(() => {});
      xlsxSessionPaintPixels.set(canvas, async () => {
        const [, pixels] = await Promise.all([pending, session.pixels(id)]);
        return pixels;
      });
    } catch (error) {
      xlsxSessionPaintPixels.set(canvas, () => Promise.reject(error));
    }
  };
}
