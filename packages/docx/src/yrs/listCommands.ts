import type { YrsAuthor, YrsParagraphAttrs, YrsSession, YrsStoryRange } from './index';
import { paragraphRuns, writeParagraphRun } from './paragraphRuns';

/** The attributes that take a paragraph off its list. @internal */
export const LIST_OFF_ATTRS: Readonly<YrsParagraphAttrs> = Object.freeze({
  numPr: null, listIsBullet: null, listNumFmt: null, listMarker: null, listLevelNumFmts: null, listAbstractNumId: null,
  listStartOverride: null, listMarkerFontFamily: null, listMarkerSuffix: null, listMarkerHidden: null, listMarkerBold: null,
  listMarkerItalic: null, listMarkerColor: null, listMarkerFontSize: null, other: Object.freeze({ listDef: null, listLevelIndents: null }),
});

/** Whether a paragraph with `properties` is on a list. */
function isOnList(properties: Readonly<Record<string, unknown>>): boolean {
  const numPr = properties.numPr;
  const numId = numPr !== null && typeof numPr === 'object' ? (numPr as { numId?: unknown }).numId : undefined;
  return typeof numId === 'number' && numId !== 0;
}

/** Whether a paragraph with `properties` is on a list shown as `kind`. */
function isOnListOfKind(properties: Readonly<Record<string, unknown>>, kind: 'bullet' | 'numbered'): boolean {
  if (!isOnList(properties)) return false;
  const bullet = properties.listIsBullet === true || properties.listNumFmt === 'bullet';
  return bullet === (kind === 'bullet');
}

/** Whether the style of a paragraph with `properties` numbers it. */
function isNumberedByStyle(properties: Readonly<Record<string, unknown>>): boolean {
  const original = properties._originalFormatting;
  const fromStyle = properties.numPrFromStyle
    ?? (original !== null && typeof original === 'object' ? (original as { numPrFromStyle?: unknown }).numPrFromStyle : undefined);
  const numId = fromStyle !== null && typeof fromStyle === 'object' ? (fromStyle as { numId?: unknown }).numId : undefined;
  return typeof numId === 'number' && numId !== 0;
}

/**
 * The attributes that take a paragraph with `properties` off its list: `LIST_OFF_ATTRS`, and for a
 * paragraph its style numbers the `numId` 0 that keeps it off that numbering in the saved file.
 * `styleNumbers` is the engine's answer for the style the paragraph has now; without it the flag
 * stored on the paragraph when the file was read decides.
 * @internal
 */
export function listOffAttrs(properties: Readonly<Record<string, unknown>>, styleNumbers?: boolean): YrsParagraphAttrs {
  return (styleNumbers ?? isNumberedByStyle(properties)) ? { ...LIST_OFF_ATTRS, numPr: { numId: 0, ilvl: 0 } } : LIST_OFF_ATTRS;
}

/**
 * Bullets or Numbering over the paragraphs of `range`, or of each range of selected table cells: every
 * paragraph off its list when the first of each range is on a list of `kind`, otherwise the first onto
 * the list `ensureListDefinition` gives it and the others onto that list after it.
 * @internal
 */
export function applyListToggle(
  engine: Pick<YrsSession, 'paragraphs' | 'selectionContext' | 'ensureListDefinition' | 'setParagraphAttrs' | 'storySegments'>
    & Partial<Pick<YrsSession, 'paragraphStyleNumbers'>>,
  range: YrsStoryRange | readonly YrsStoryRange[],
  kind: 'bullet' | 'numbered',
  suggesting?: YrsAuthor
): void {
  const ranges = 'story' in range ? [range] : range;
  const remove = ranges.every(target => isOnListOfKind(engine.selectionContext(target).paragraphProperties, kind));
  let first: YrsParagraphAttrs | undefined;
  let lead: string | undefined;
  // For a paragraph after the first, the engine's answer depends only on its list level, if it has one.
  const joined = new Map<unknown, YrsParagraphAttrs>();
  const done = new Set<string>();
  const runs = paragraphRuns(engine, (run) => writeParagraphRun(engine, run, suggesting));
  // The engine reads the list of the paragraphs in front.
  const ensure = (story: string, paraId: string, after?: string) => {
    runs.flush();
    return engine.ensureListDefinition(story, paraId, kind, after);
  };
  for (const { story, start: from, end: to } of ranges) {
    const paragraphs = engine.paragraphs(story);
    const start = paragraphs.findIndex(paragraph => paragraph.paraId === from.paraId);
    const end = paragraphs.findIndex(paragraph => paragraph.paraId === to.paraId);
    const styleNumbers = styleNumbering(engine, story);
    for (const [index, { paraId, properties }] of paragraphs.slice(start, end + 1).entries()) {
      // A range can lie in an earlier one.
      if (done.has(`${story} ${paraId}`)) continue;
      done.add(`${story} ${paraId}`);
      let attrs: YrsParagraphAttrs;
      if (remove) attrs = listOffAttrs(properties, styleNumbers(paraId, properties));
      else if (lead === undefined) {
        lead = paraId;
        attrs = first = ensure(story, paraId);
      } else if (properties.numPr == null) attrs = first!;
      else {
        const level = isOnList(properties) ? (properties.numPr as { ilvl?: unknown }).ilvl ?? 0 : JSON.stringify(properties.numPr);
        attrs = joined.get(level) ?? ensure(story, paraId, lead);
        joined.set(level, attrs);
      }
      runs.add(story, start + index, paraId, attrs);
      // A suggestion is decided paragraph by paragraph.
      if (suggesting) runs.flush();
    }
  }
  runs.flush();
}

/**
 * The engine's answer to whether a paragraph's current style numbers it, asked once for each style:
 * the answer depends on the style alone, and each question walks the story.
 */
function styleNumbering(
  engine: Partial<Pick<YrsSession, 'paragraphStyleNumbers'>>,
  story: string
): (paraId: string, properties: Readonly<Record<string, unknown>>) => boolean | undefined {
  const answers = new Map<unknown, boolean | undefined>();
  return (paraId, properties) => {
    const style = properties.pStyle ?? null;
    if (!answers.has(style)) answers.set(style, engine.paragraphStyleNumbers?.(story, paraId));
    return answers.get(style);
  };
}
