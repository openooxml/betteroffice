import type {
  DocxClipboardFragment,
  DocxClipboardRun,
  DocxFragmentSegment,
  DocxTableFragment,
  YrsInlineFormatDelta,
} from '@betteroffice/docx/yrs';

/** @internal The three variants a paste can be re-applied as. */
export type PasteFormattingOption = 'keep-source' | 'merge' | 'text-only';

const KEPT_FORMAT_KEYS = ['bold', 'italic', 'underline', 'strike'] as const;
type EmphasisKeys = readonly (typeof KEPT_FORMAT_KEYS)[number][];

/** As in Word, emphasis stays only where it sets a part of the pasted text apart. A paste with a table keeps all of it. */
function partialEmphasis({ paragraphs }: DocxClipboardFragment): EmphasisKeys {
  if (paragraphs.some(({ tables }) => tables?.length)) return KEPT_FORMAT_KEYS;
  const texts = paragraphs.flatMap(({ text, runs }) => runs ?? [{ text }] as DocxClipboardRun[]).filter(({ text }) => text.trim());
  return KEPT_FORMAT_KEYS.filter(key => {
    const marked = texts.filter(({ format }) => format?.other?.[key]).length;
    return marked > 0 && marked < texts.length;
  });
}

function mergeFormat(format: YrsInlineFormatDelta | undefined): YrsInlineFormatDelta | undefined {
  if (!format) return undefined;
  const kept: YrsInlineFormatDelta = {};
  for (const key of KEPT_FORMAT_KEYS) {
    const value = format[key] ?? format.other?.[key];
    if (value) Object.assign(kept, { [key]: value });
  }
  return Object.keys(kept).length > 0 ? kept : undefined;
}

function mergeRunFormat(format: YrsInlineFormatDelta | undefined, keys: EmphasisKeys): YrsInlineFormatDelta {
  const kept: Record<string, unknown> = {};
  for (const key of keys) {
    const value = format?.other?.[key];
    if (value !== undefined) kept[key] = value;
  }
  return { other: kept };
}

function mergeAttributes(attributes: Record<string, unknown> | undefined): Record<string, unknown> | undefined {
  if (!attributes) return undefined;
  const kept: Record<string, unknown> = {};
  for (const key of [...KEPT_FORMAT_KEYS, 'hyperlink']) {
    if (attributes[key] !== undefined && attributes[key] !== null && attributes[key] !== false) kept[key] = attributes[key];
  }
  return Object.keys(kept).length > 0 ? kept : undefined;
}

function mergeSegment(segment: DocxFragmentSegment): DocxFragmentSegment {
  switch (segment.kind) {
    case 'text': {
      const format = mergeFormat(segment.format);
      const attributes = mergeAttributes(segment.attributes);
      return {
        kind: 'text',
        text: segment.text,
        ...(attributes ? { attributes } : {}),
        ...(format ? { format } : {}),
      };
    }
    case 'pilcrow': {
      const properties = segment.properties ? { ...segment.properties } : undefined;
      if (properties) {
        delete properties.pStyle;
        delete properties.styleId;
        delete properties.pStyleId;
      }
      const attributes = mergeAttributes(segment.attributes);
      return {
        kind: 'pilcrow',
        ...(properties && Object.keys(properties).length > 0 ? { properties } : {}),
        ...(attributes ? { attributes } : {}),
      };
    }
    case 'table':
      return {
        kind: 'table',
        table: mergeTable(segment.table),
        ...(segment.attributes ? { attributes: { ...segment.attributes } } : {}),
      };
    default:
      return { ...segment };
  }
}

function mergeTable(table: DocxTableFragment): DocxTableFragment {
  return {
    tblPr: { ...table.tblPr },
    grid: [...table.grid],
    rows: table.rows.map(row => ({
      trPr: { ...row.trPr },
      cells: row.cells.map(cell => ({
        tcPr: { ...cell.tcPr },
        content: cell.content.map(mergeSegment),
        ...(cell.shading !== undefined ? { shading: cell.shading } : {}),
      })),
    })),
  };
}

function cloneFragment(fragment: DocxClipboardFragment): DocxClipboardFragment {
  return structuredClone(fragment) as DocxClipboardFragment;
}

/**
 * @internal Merge-formatting variant of a pasted fragment: hyperlinks survive, and
 * bold, italic, underline and strikethrough that mark a part of the text; font
 * family, size, colour, highlight and paragraph style are dropped so the
 * destination paragraph's formatting applies.
 */
export function mergeFormattingFragment(fragment: DocxClipboardFragment): DocxClipboardFragment {
  const source = cloneFragment(fragment);
  const keys = partialEmphasis(source);
  return {
    paragraphs: source.paragraphs.map(paragraph => ({
      ...(paragraph.tables ? { tables: paragraph.tables.map(mergeTable) } : {}),
      text: paragraph.text,
      ...(paragraph.inlines ? { inlines: paragraph.inlines } : {}),
      ...(paragraph.runs
        ? {
            runs: paragraph.runs.map(run => ({
              text: run.text,
              format: mergeRunFormat(run.format, keys),
              ...(run.href ? { href: run.href } : {}),
              ...(run.href && run.tooltip ? { tooltip: run.tooltip } : {}),
            })),
          }
        : {}),
    })),
  };
}

/** @internal Whether a fragment carries any formatting a paste variant could change. */
export function clipboardFragmentHasFormatting(fragment: DocxClipboardFragment | null): boolean {
  if (!fragment) return false;
  const segmentHas = (segment: DocxFragmentSegment): boolean => {
    if (segment.kind === 'text') {
      return (segment.format !== undefined && Object.keys(segment.format).length > 0) ||
        (segment.attributes !== undefined && Object.keys(segment.attributes).length > 0);
    }
    if (segment.kind === 'table') return segment.table.rows.some(row => row.cells.some(cell => cell.content.some(segmentHas)));
    return false;
  };
  return fragment.paragraphs.some(paragraph =>
    (paragraph.tables ?? []).length > 0 ||
    (paragraph.inlines ?? []).some(inline => 'image' in inline) ||
    (paragraph.runs ?? []).some(run => run.href !== undefined || Object.keys(run.format?.other ?? {}).length > 0) ||
    (paragraph.tables ?? []).some(table => table.rows.some(row => row.cells.some(cell => cell.content.some(segmentHas)))));
}
