import type { DisplayList, PictureSource, TextCmd } from '@betteroffice/xlsx';
import { xlsxPaintFontOf, xlsxPaintScriptFamilies, type XlsxSessionPaint, type XlsxSessionPaintPixels,
  type XlsxPaintFont, type XlsxSessionPaintRequest } from '@betteroffice/shared/office-session/xlsxSessionPaint';
import type { ScriptFontDisplayList } from '@betteroffice/shared/office-session/xlsxScriptFonts';
import type { PaintedTextRun } from '@betteroffice/shared/office-session/xlsxTextRuns';

type PaintPixels = XlsxSessionPaintPixels & { transferredBytes: number; copiedBytes: number };
export const xlsxSessionPaintPixels = new WeakMap<HTMLCanvasElement, () => Promise<PaintPixels>>();
const familyKey = (name: string) => name.trim().replace(/^(['"])(.*)\1$/s, '$2').trim().replace(/\s+/g, ' ').toLowerCase();

function cssFaces(loadedFamilies: ReadonlySet<string>): XlsxPaintFont[] {
  const faces: XlsxPaintFont[] = [];
  function readRules(rules: CSSRuleList, base: string): void {
    for (const rule of Array.from(rules)) {
      if (rule instanceof CSSFontFaceRule) {
        const family = rule.style.getPropertyValue('font-family');
        if (!loadedFamilies.has(familyKey(family))) continue;
        const source = rule.style.getPropertyValue('src').replace(/url\(\s*(?:"([^"]*)"|'([^']*)'|([^)]*))\s*\)/gi,
          (_, double, single, unquoted) => `url(${JSON.stringify(new URL(double ?? single ?? unquoted.trim(), base).href)})`);
        if (!source) continue;
        const descriptors: FontFaceDescriptors = {};
        for (const [css, key] of [
          ['font-style', 'style'], ['font-weight', 'weight'], ['font-stretch', 'stretch'], ['unicode-range', 'unicodeRange'],
          ['font-feature-settings', 'featureSettings'], ['font-variation-settings', 'variationSettings'],
          ['ascent-override', 'ascentOverride'], ['descent-override', 'descentOverride'], ['line-gap-override', 'lineGapOverride'],
        ] as const) {
          const value = rule.style.getPropertyValue(css);
          if (value) Object.assign(descriptors, { [key]: value });
        }
        faces.push({ family, source, descriptors });
      } else if (rule instanceof CSSImportRule) {
        if (rule.styleSheet && (!rule.media.mediaText || matchMedia(rule.media.mediaText).matches)) readSheet(rule.styleSheet);
      } else if (rule instanceof CSSGroupingRule &&
        (!(rule instanceof CSSMediaRule) || matchMedia(rule.conditionText).matches) &&
        (!(rule instanceof CSSSupportsRule) || CSS.supports(rule.conditionText))) {
        readRules(rule.cssRules, base);
      }
    }
  }
  function readSheet(sheet: CSSStyleSheet): void {
    if (sheet.disabled || (sheet.media.mediaText && !matchMedia(sheet.media.mediaText).matches)) return;
    let rules: CSSRuleList;
    try { rules = sheet.cssRules; } catch { return; }
    readRules(rules, sheet.href ?? document.baseURI);
  }
  for (const sheet of [...Array.from(document.styleSheets), ...(document.adoptedStyleSheets ?? [])]) readSheet(sheet);
  return faces;
}

export function mirrorSessionPaint(session: XlsxSessionPaint) {
  const ids = new WeakMap<FontFace, number>();
  let cssIds = new Map<string, number>();
  let active = new Set<number>();
  let nextFace = 0;
  let transferredBytes = 0;
  let copiedBytes = 0;

  return (canvas: HTMLCanvasElement, context: CanvasRenderingContext2D, original: DisplayList, painted: ScriptFontDisplayList,
    scale: number, resolveImage: (id: string) => PictureSource | null): void => {
    try {
      const faces: number[] = [];
      const addedFaces: XlsxSessionPaintRequest['addedFaces'] = [];
      const transfer: ArrayBuffer[] = [];
      const registered = [...(document.fonts as unknown as Iterable<FontFace>)];
      const loadedFamilies = new Set<string>();
      for (const face of registered) if (face.status === 'loaded' && !xlsxPaintFontOf(face, session)) {
        loadedFamilies.add(familyKey(face.family));
      }
      const nextCssIds = new Map<string, number>();
      if (loadedFamilies.size) for (const face of cssFaces(loadedFamilies)) {
        const key = JSON.stringify(face);
        const id = cssIds.get(key) ?? ++nextFace;
        if (nextCssIds.has(key)) continue;
        nextCssIds.set(key, id);
        faces.push(id);
        if (!active.has(id)) addedFaces.push([id, face]);
      }
      for (const face of registered) {
        const registration = xlsxPaintFontOf(face, session);
        if (!registration) continue;
        let id = ids.get(face);
        if (id === undefined) { id = ++nextFace; ids.set(face, id); }
        faces.push(id);
        if (active.has(id)) continue;
        const { family, descriptors } = registration;
        const bytes = registration.transfer ? registration.bytes.slice(0) : registration.bytes;
        addedFaces.push([id, { family, bytes, descriptors }]);
        if (registration.transfer) { transferredBytes += bytes.byteLength; transfer.push(bytes); }
        else copiedBytes += bytes.byteLength;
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
      const sent = { transferredBytes, copiedBytes };
      const pending = session.paint(original, { width: canvas.width, height: canvas.height, scale,
        attributes: context.getContextAttributes(), faces, addedFaces, textStyles, images: [...images],
        scriptFamilies: [...(painted[xlsxPaintScriptFamilies] ?? [])],
      }, transfer).then((pixels) => ({ ...pixels, transferredBytes: sent.transferredBytes, copiedBytes: sent.copiedBytes }));
      active = new Set(faces);
      cssIds = nextCssIds;
      void pending.catch(() => {});
      xlsxSessionPaintPixels.set(canvas, () => pending);
    } catch (error) {
      xlsxSessionPaintPixels.set(canvas, () => Promise.reject(error));
    }
  };
}
