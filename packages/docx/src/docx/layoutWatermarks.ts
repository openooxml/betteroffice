import type { Document, HeaderFooter, SectionProperties, Watermark } from '../types/document';

type HeaderMark = Pick<HeaderFooter, 'watermark'> & {
  watermarkBox?: { widthPt: number; heightPt: number; paint?: HeaderMark };
};

export function withoutWatermarkPaint(header: HeaderFooter): HeaderFooter {
  const { watermarkBox: box } = header as HeaderMark;
  if (!box?.paint) return header;
  const { paint: _paint, ...geometry } = box;
  const { watermarkBox: _box, ...rest } = header as HeaderFooter & HeaderMark;
  const saved = box.widthPt > 0 ? { ...header, watermarkBox: geometry } : rest;
  return saved;
}

/** The stored `header`, painted as the `opened` one while it still holds the same mark. */
export function withWatermarkPaint(header: HeaderFooter, opened: HeaderFooter | undefined): HeaderFooter {
  const box = (opened as HeaderMark | undefined)?.watermarkBox;
  if (!opened || !box?.paint) return header;
  const mark = (part: HeaderFooter) => {
    const { watermark, watermarkBox } = part as HeaderMark;
    return JSON.stringify([watermark, watermarkBox].map(value => Object.entries(value ?? {}).sort()));
  };
  if (mark(header) !== mark(withoutWatermarkPaint(opened))) return header;
  const painted = { ...header, watermarkBox: box };
  return painted;
}

export function layoutWatermarks(
  doc: Document | null | undefined,
  sections: { sectionId?: string; properties: SectionProperties }[] = [],
  watermark?: Watermark
) {
  const entries: [string, Watermark][] = [];
  const skipped = new Set<string>();
  const key = (mark: Watermark) => mark.kind === 'text'
    ? JSON.stringify([mark.text, mark.font, mark.color, mark.layout, mark.semitransparent, mark.fontSize])
    : 'picture:' + (mark.mediaPath ?? mark.relId);
  for (const [id, header] of doc?.package.headers ?? []) {
    if (!header.watermark) continue;
    const paint = (header as HeaderMark).watermarkBox?.paint;
    if (paint) skipped.add(key(header.watermark));
    const mark: HeaderMark = paint ?? header;
    if (!mark.watermark) continue;
    const box = mark.watermarkBox;
    const visible = box ? { ...mark.watermark, box } : mark.watermark;
    entries.push([id, visible]);
  }
  const blocked = (mark?: Watermark) => mark && skipped.size > 0 && skipped.has(key(mark));
  return {
    sections: skipped.size ? sections.map(section => blocked(section.properties.watermark)
      ? { ...section, properties: { ...section.properties, watermark: undefined } }
      : section) : sections,
    watermark: blocked(watermark) ? undefined : watermark,
    headerWatermarks: entries.length ? Object.fromEntries(entries) : undefined,
  };
}
