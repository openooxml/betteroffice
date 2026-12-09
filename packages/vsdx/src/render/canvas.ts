import type { Affine, PageDisplayList, PagePrimitive, Paint, PlaceholderPrimitive, ShapePrimitive, ShapeShadow, Stroke, TextBoxPrimitive, TextRun } from '../types';
import { glyphSources, resolveGlyphs, textFallbacks, visitTextFragments } from './text';

export type CanvasImageResolver = (assetId: string) => CanvasImageSource | Promise<CanvasImageSource | null> | null;
export interface PaintPageOptions { resolveImage?: CanvasImageResolver; signal?: AbortSignal; outlineMissingImages?: boolean; textFace?: (run: TextRun) => TextFace | undefined; }
/** The face an export paints a run with: its installed family and its underline metrics in ems. */
export interface TextFace { family: string; underlinePosition: number; underlineThickness: number; }
export interface PageCanvasLike { width: number; height: number; style: { width: string; height: string }; }
export function sizeCanvasForPage(canvas: PageCanvasLike, list: Pick<PageDisplayList, 'width' | 'height'>, dpr: number, scale = 1): number {
  const cssWidth = list.width * scale, cssHeight = list.height * scale;
  const effective = effectiveDprForSurface(cssWidth, cssHeight, dpr);
  canvas.width = Math.max(1, Math.floor(cssWidth * effective)); canvas.height = Math.max(1, Math.floor(cssHeight * effective));
  canvas.style.width = `${cssWidth}px`; canvas.style.height = `${cssHeight}px`;
  return effective;
}
/** Conservative backing-store side limit. */
export const MAX_CANVAS_DIMENSION = 8192;
/** 128 MiB RGBA budget per canvas. */
export const MAX_CANVAS_AREA = MAX_CANVAS_DIMENSION * 4096;
/** Clamp DPR to the backing-store budgets. */
export function effectiveDprForSurface(cssWidth: number, cssHeight: number, dpr: number): number {
  const requested = Number.isFinite(dpr) && dpr > 0 ? dpr : 1;
  if (!Number.isFinite(cssWidth) || !Number.isFinite(cssHeight) || cssWidth <= 0 || cssHeight <= 0) {
    throw new RangeError('Canvas dimensions must be finite and positive');
  }
  const bySide = Math.min(MAX_CANVAS_DIMENSION / cssWidth, MAX_CANVAS_DIMENSION / cssHeight);
  return Math.min(requested, bySide, Math.sqrt(MAX_CANVAS_AREA / cssWidth / cssHeight));
}
export interface ModelPoint { x: number; y: number; }
export function canvasPointToModel(paintTransform: Affine, x: number, y: number, scale = 1): ModelPoint {
  const determinant = paintTransform.a * paintTransform.d - paintTransform.b * paintTransform.c;
  if (!Number.isFinite(determinant) || determinant === 0) throw new Error('VSDX paint transform is not invertible');
  if (!Number.isFinite(scale) || scale <= 0) throw new Error('VSDX canvas scale must be a positive number');
  const px = x / scale - paintTransform.e, py = y / scale - paintTransform.f;
  return { x: (paintTransform.d * px - paintTransform.c * py) / determinant + 0, y: (paintTransform.a * py - paintTransform.b * px) / determinant + 0 };
}
export function modelPointToCanvas(paintTransform: Affine, x: number, y: number, scale = 1): ModelPoint {
  if (!Number.isFinite(scale) || scale <= 0) throw new Error('VSDX canvas scale must be a positive number');
  return { x: (paintTransform.a * x + paintTransform.c * y + paintTransform.e) * scale + 0, y: (paintTransform.b * x + paintTransform.d * y + paintTransform.f) * scale + 0 };
}
const paintRequests = new WeakMap<CanvasRenderingContext2D, object>();
export async function paintPage(ctx: CanvasRenderingContext2D, list: PageDisplayList, dpr = 1, scale = 1, options: PaintPageOptions = {}): Promise<void> {
  if (list.contractVersion !== 7) throw new Error(`unsupported VSDX display-list contract version ${list.contractVersion}`);
  const request = {};
  paintRequests.set(ctx, request);
  const images = new Map<string, CanvasImageSource | null>();
  const pending = new Map<string, Promise<void>>();
  const collect = (primitives: PagePrimitive[], depth: number) => {
    if (depth >= 256) throw new Error('VSDX primitive nesting exceeds 256');
    for (const primitive of primitives) {
      if (primitive.kind === 'group') collect(primitive.primitives, depth + 1);
      if (primitive.kind === 'image' && !pending.has(primitive.assetId)) {
        pending.set(primitive.assetId, Promise.resolve(options.resolveImage?.(primitive.assetId) ?? null).then(source => { images.set(primitive.assetId, source); }));
      }
    }
  };
  collect(list.primitives, 0);
  await Promise.all(pending.values());
  if (options.signal?.aborted || paintRequests.get(ctx) !== request) return;
  const text: TextPaint = {
    outlines: glyphSources.exports.get(ctx),
    fallback: () => textFallbacks.set(list, (textFallbacks.get(list) ?? 0) + 1),
  };
  ctx.save();
  try { ctx.setTransform(dpr * scale, 0, 0, dpr * scale, 0, 0); ctx.clearRect(0, 0, list.width, list.height); const device = { a: dpr * scale, b: 0, c: 0, d: dpr * scale }; for (const primitive of [...list.primitives].sort((a, b) => a.zOrder - b.zOrder)) paintPrimitive(ctx, primitive, list.paintTransform, images, device, text, options.outlineMissingImages, options.textFace); }
  finally { ctx.restore(); }
}
interface TextPaint { outlines: ReturnType<typeof glyphSources.exports.get>; fallback(): void; }
function paintPrimitive(ctx: CanvasRenderingContext2D, primitive: PagePrimitive, paintTransform: Affine, images: Map<string, CanvasImageSource | null>, device: Linear, text: TextPaint, outlineMissing = false, textFace?: (run: TextRun) => TextFace | undefined): void {
  ctx.save();
  try {
    const transform = 'transform' in primitive ? primitive.transform ?? identity() : identity(); ctx.transform(paintTransform.a, paintTransform.b, paintTransform.c, paintTransform.d, paintTransform.e, paintTransform.f); ctx.transform(transform.a, transform.b, transform.c, transform.d, transform.e, transform.f);
    const linear = compose(compose(device, paintTransform), transform);
    switch (primitive.kind) {
      case 'shape': paintShape(ctx, primitive, linear); break;
      case 'image': { const source = images.get(primitive.assetId); if (source) { ctx.translate(0, 2 * primitive.y + primitive.height); ctx.scale(1, -1); ctx.drawImage(source, primitive.x, primitive.y, primitive.width, primitive.height); } else if (outlineMissing) strokePlaceholder(ctx, primitive); break; }
      case 'textBox': paintTextBox(ctx, primitive, text, Math.hypot(linear.a, linear.b), textFace); break;
      case 'placeholder': paintPlaceholder(ctx, primitive, text.fallback); break;
      case 'group': for (const child of [...primitive.primitives].sort((a, b) => a.zOrder - b.zOrder)) paintPrimitive(ctx, child, identity(), images, linear, text, outlineMissing, textFace); break;
    }
  } finally { ctx.restore(); }
}
function identity(): Affine { return { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }; }
interface Linear { a: number; b: number; c: number; d: number; }
function compose(outer: Linear, inner: Linear): Linear {
  return { a: outer.a * inner.a + outer.c * inner.b, b: outer.b * inner.a + outer.d * inner.b, c: outer.a * inner.c + outer.c * inner.d, d: outer.b * inner.c + outer.d * inner.d };
}
function paintShape(ctx: CanvasRenderingContext2D, shape: ShapePrimitive, linear: Linear): void { ctx.beginPath(); for (const command of shape.path) { if (command.type === 'move') ctx.moveTo(Number(command.x), Number(command.y)); else if (command.type === 'line') ctx.lineTo(Number(command.x), Number(command.y)); else if (command.type === 'quad') ctx.quadraticCurveTo(Number(command.cpx), Number(command.cpy), Number(command.x), Number(command.y)); else if (command.type === 'cubic') ctx.bezierCurveTo(Number(command.cp1x), Number(command.cp1y), Number(command.cp2x), Number(command.cp2y), Number(command.x), Number(command.y)); else if (command.type === 'close') ctx.closePath(); } if (shape.shadow) castShadow(ctx, shape.shadow, linear); if (shape.fill) { ctx.fillStyle = paintStyle(ctx, shape.fill, shapeBounds(shape.path)); ctx.fill(); if (shape.shadow) clearShadow(ctx); } if (shape.stroke) stroke(ctx, shape.stroke); }
/** Canvas shadow offsets and blur ignore the transform, so they are mapped to device pixels here. */
function castShadow(ctx: CanvasRenderingContext2D, shadow: ShapeShadow, linear: Linear): void {
  const determinant = Math.abs(linear.a * linear.d - linear.b * linear.c);
  ctx.shadowColor = shadow.color;
  ctx.shadowOffsetX = linear.a * shadow.offsetXIn + linear.c * shadow.offsetYIn;
  ctx.shadowOffsetY = linear.b * shadow.offsetXIn + linear.d * shadow.offsetYIn;
  ctx.shadowBlur = shadow.blurIn * Math.sqrt(determinant);
}
function clearShadow(ctx: CanvasRenderingContext2D): void { ctx.shadowColor = 'rgba(0, 0, 0, 0)'; ctx.shadowOffsetX = 0; ctx.shadowOffsetY = 0; ctx.shadowBlur = 0; }
function shapeBounds(path: ShapePrimitive['path']): { x: number; y: number; width: number; height: number } {
  let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
  for (const command of path) for (const key of ['x', 'y', 'cpx', 'cpy', 'cp1x', 'cp1y', 'cp2x', 'cp2y'] as const) {
    const value = Number(command[key]);
    if (!Number.isFinite(value)) continue;
    if (key === 'y' || key === 'cpy' || key === 'cp1y' || key === 'cp2y') { if (value < minY) minY = value; if (value > maxY) maxY = value; }
    else { if (value < minX) minX = value; if (value > maxX) maxX = value; }
  }
  if (!Number.isFinite(minX) || !Number.isFinite(minY) || !Number.isFinite(maxX) || !Number.isFinite(maxY)) return { x: 0, y: 0, width: 0, height: 0 };
  return { x: minX, y: minY, width: maxX - minX, height: maxY - minY };
}
function paintStyle(ctx: CanvasRenderingContext2D, paint: Paint, box: { x: number; y: number; width: number; height: number }): string | CanvasGradient {
  if (paint.kind === 'solid') return paint.color;
  const first = paint.stops[0]?.color ?? '#000000';
  if (paint.stops.length === 0) return first;
  const radians = ((paint.angleDeg ?? 0) * Math.PI) / 180;
  const centerX = box.x + box.width / 2, centerY = box.y + box.height / 2;
  const cos = Math.cos(radians), sin = Math.sin(radians);
  const radius = (Math.abs(box.width * cos) + Math.abs(box.height * sin)) / 2;
  if (!Number.isFinite(radius) || radius === 0) return first;
  const gradient = ctx.createLinearGradient(centerX - cos * radius, centerY - sin * radius, centerX + cos * radius, centerY + sin * radius);
  for (const stop of paint.stops) gradient.addColorStop(Math.max(0, Math.min(1, stop.position)), stop.color);
  return gradient;
}
function stroke(ctx: CanvasRenderingContext2D, value: Stroke): void { ctx.strokeStyle = value.color; ctx.lineWidth = value.width; ctx.setLineDash(value.dashed ? [Math.max(3, value.width * 2), Math.max(2, value.width)] : []); ctx.stroke(); }
function paintTextBox(ctx: CanvasRenderingContext2D, text: TextBoxPrimitive, paint: TextPaint, device: number, textFace?: (run: TextRun) => TextFace | undefined): void {
  const cache = paint.outlines ? undefined : glyphSources.textBoxes.get(text)?.cache;
  ctx.translate(0, 2 * text.y + text.height); ctx.scale(1, -1); ctx.textBaseline = 'top';
  visitTextFragments(text, (run, line, start, value, glyphs) => {
    if (glyphs) {
      const outlines = paint.outlines ? paint.outlines.get(glyphs) : resolveGlyphs(cache, glyphs);
      if (outlines) {
        ctx.fillStyle = glyphs.color;
        for (const [index, outline] of outlines.entries()) {
          if (!outline.path) continue;
          const glyph = glyphs.glyphs[index], scale = glyphs.sizeIn / outline.upem;
          ctx.save();
          ctx.transform(scale, 0, glyphs.syntheticItalic ? 0.21 * scale : 0, -scale, glyph.x, glyph.y);
          ctx.fill(outline.path);
          ctx.restore();
        }
        if (glyphs.underline) {
          const { x, y, width, height } = glyphs.underline;
          const thickness = Math.max(height, device > 0 ? 0.5 / device : 0);
          ctx.fillRect(x, y + (height - thickness) / 2, width, thickness);
        }
        return;
      }
    }
    const fallback = value();
    if (!fallback) return;
    const x = line.caretStops.find(stop => stop.position === start)?.x ?? line.x;
    paintTextRun(ctx, run, textFace?.(run), fallback, x, line.y, paint.fallback);
  });
}
const TEXT_UNITS_PER_INCH = 96;
function paintTextRun(ctx: CanvasRenderingContext2D, run: TextRun, face: TextFace | undefined, value: string, x: number, y: number, fallback: () => void): void {
  ctx.save();
  ctx.scale(1 / TEXT_UNITS_PER_INCH, 1 / TEXT_UNITS_PER_INCH);
  const size = run.sizeIn * TEXT_UNITS_PER_INCH, left = x * TEXT_UNITS_PER_INCH, top = y * TEXT_UNITS_PER_INCH;
  ctx.font = canvasFontFor(face ? { ...run, family: face.family } : run, size);
  (ctx as CanvasRenderingContext2D & { textRendering?: string }).textRendering = 'geometricPrecision';
  ctx.fillStyle = run.color;
  const spacing = Number.isFinite(run.letterSpacing) ? run.letterSpacing * TEXT_UNITS_PER_INCH : 0;
  const plain = ctx.measureText(value);
  fillSpacedText(ctx, value, left, top, spacing, fallback);
  if (run.underline) {
    const width = plain.width + spacing * Math.max(1, [...value].length);
    const position = face?.underlinePosition ?? DEFAULT_UNDERLINE_POSITION_EM, thickness = face?.underlineThickness ?? DEFAULT_UNDERLINE_THICKNESS_EM;
    const matrix = typeof ctx.getTransform === 'function' ? ctx.getTransform() : undefined;
    const device = matrix ? Math.hypot(matrix.a, matrix.b) : 1;
    const height = Math.max(thickness * size, device > 0 ? 0.5 / device : 0);
    const baseline = top + (typeof plain.alphabeticBaseline === 'number' ? -plain.alphabeticBaseline : size * BASELINE_EM);
    if (width > 0) ctx.fillRect(left, baseline - position * size - height / 2, width, height);
  }
  ctx.restore();
}
const BASELINE_EM = 0.8, DEFAULT_UNDERLINE_POSITION_EM = -0.1, DEFAULT_UNDERLINE_THICKNESS_EM = 0.05;
function fillSpacedText(ctx: CanvasRenderingContext2D, value: string, x: number, y: number, spacing: number, fallback: () => void): void {
  if (spacing === 0) { fillFallbackText(ctx, value, x, y, fallback); return; }
  const spaced = ctx as unknown as { letterSpacing?: unknown };
  if (typeof spaced.letterSpacing === 'string') {
    spaced.letterSpacing = `${spacing}px`;
    fillFallbackText(ctx, value, x, y, fallback);
    return;
  }
  let pen = x;
  for (const glyph of value) { fillFallbackText(ctx, glyph, pen, y, fallback); pen += ctx.measureText(glyph).width + spacing; }
}
function fillFallbackText(ctx: CanvasRenderingContext2D, value: string, x: number, y: number, fallback: () => void): void {
  fallback();
  ctx.fillText(value, x, y);
}
/** The canvas font string a text run paints with. */
export function canvasFontFor(run: Pick<TextRun, 'family' | 'bold' | 'italic'>, sizePx: number): string { return `${run.italic ? 'italic ' : ''}${run.bold ? 'bold ' : ''}${sizePx}px ${quote(run.family)}`; }
function quote(family: string): string { return family.includes(' ') ? JSON.stringify(family) : family; }
function strokePlaceholder(ctx: CanvasRenderingContext2D, value: { x: number; y: number; width: number; height: number }): void {
  const matrix = (ctx as CanvasRenderingContext2D & { getTransform?: () => DOMMatrix }).getTransform?.();
  const devicePerInch = matrix ? Math.hypot(matrix.a, matrix.b) : 0;
  const pixel = 1 / TEXT_UNITS_PER_INCH;
  ctx.strokeStyle = '#8a94a6'; ctx.lineWidth = devicePerInch > 0 ? Math.max(pixel, 1 / devicePerInch) : pixel; ctx.setLineDash([4 * pixel, 3 * pixel]); ctx.strokeRect(value.x, value.y, value.width, value.height); ctx.setLineDash([]);
}
const PLACEHOLDER_LABEL_IN = 10 / 72;
function paintPlaceholder(ctx: CanvasRenderingContext2D, value: PlaceholderPrimitive, fallback: () => void): void {
  strokePlaceholder(ctx, value);
  if (!value.reason) return;
  ctx.save();
  ctx.translate(value.x, value.y);
  ctx.scale(1 / TEXT_UNITS_PER_INCH, -1 / TEXT_UNITS_PER_INCH);
  ctx.font = `${PLACEHOLDER_LABEL_IN * TEXT_UNITS_PER_INCH}px sans-serif`;
  (ctx as CanvasRenderingContext2D & { textRendering?: string }).textRendering = 'geometricPrecision';
  ctx.textBaseline = 'alphabetic';
  ctx.fillStyle = '#5d6675';
  fillFallbackText(ctx, value.reason, 0, PLACEHOLDER_LABEL_IN * 0.8 * TEXT_UNITS_PER_INCH, fallback);
  ctx.restore();
}
