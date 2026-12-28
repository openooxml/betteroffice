import type { GlyphCache, GlyphOutline } from '@betteroffice/shared/glyphCache';
import type { PageDisplayList, PositionedLine, TextBoxPrimitive, TextRun } from '../types';

type GlyphRun = NonNullable<PositionedLine['glyphRuns']>[number];

export const glyphSources = {
  lines: new WeakMap<PositionedLine, { cache?: GlyphCache }>(),
  exports: new WeakMap<CanvasRenderingContext2D, ReadonlyMap<GlyphRun, GlyphOutline[]>>(),
};
export const textFallbacks = new WeakMap<PageDisplayList, number>();

export function resolveGlyphs(cache: GlyphCache | undefined, run: GlyphRun): GlyphOutline[] | undefined {
  if (!cache) return undefined;
  try { return run.glyphs.map(glyph => cache.get(run.fontId, glyph.id, run.syntheticBold)); }
  catch { return undefined; }
}

export function visitTextFragments(
  text: TextBoxPrimitive,
  visit: (run: TextRun, line: PositionedLine, start: number, value: () => string, glyphs?: GlyphRun) => void,
): void {
  const encoder = new TextEncoder();
  const decoder = new TextDecoder();
  let offset = 0;
  const runs = text.paragraphs.flatMap(paragraph => paragraph.runs.map(run => {
    const bytes = encoder.encode(run.text);
    const start = offset;
    offset += bytes.length;
    return { run, bytes, start, end: offset };
  }));
  let next = 0;
  for (const line of text.lines) {
    const glyphs = line.glyphRuns ?? [];
    let glyphIndex = 0;
    while (runs[next] && runs[next].end <= line.start) next++;
    for (let index = next; index < runs.length && runs[index].start < line.end; index++) {
      const { run, bytes, start: runStart, end: runEnd } = runs[index];
      let start = Math.max(line.start, runStart);
      const end = Math.min(line.end, runEnd);
      const emit = (from: number, to: number, glyphRun?: GlyphRun) => {
        if (from >= to) return;
        visit(run, line, from, () => {
          const value = decoder.decode(bytes.subarray(from - runStart, to - runStart));
          return glyphs.length ? value.replace(/[\t\n\r]/g, '') : value;
        }, glyphRun);
      };
      while (glyphIndex < glyphs.length && glyphs[glyphIndex].start < end) {
        const glyphRun = glyphs[glyphIndex++];
        if (glyphRun.start < start || glyphRun.end > end || glyphRun.end <= glyphRun.start) continue;
        emit(start, glyphRun.start);
        emit(glyphRun.start, glyphRun.end, glyphRun);
        start = glyphRun.end;
      }
      emit(start, end);
    }
  }
}
