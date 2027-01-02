import type { YrsAuthor, YrsParagraphAttrs, YrsSession, YrsStoryRange } from './index';
import { listOffAttrs } from './listCommands';
import { paragraphRuns, type ParagraphRun } from './paragraphRuns';

/** What one step of indent changes in the paragraphs of `range`, in runs, and for a suggestion in each by itself. @internal */
export function planResidentListChanges(
  engine: Pick<YrsSession, 'paragraphs' | 'storySegments'> & Partial<Pick<YrsSession, 'paragraphStyleNumbers'>>, range: YrsStoryRange,
  action: { direction: 'increase' | 'decrease'; preserveNumbering?: boolean; suggesting?: YrsAuthor }
): ParagraphRun[] {
  const paragraphs = engine.paragraphs(range.story);
  const start = paragraphs.findIndex(p => p.paraId === range.start.paraId);
  const end = paragraphs.findIndex(p => p.paraId === range.end.paraId);
  const styleNumbers = new Map<unknown, boolean | undefined>();
  const changes: ParagraphRun[] = [];
  const runs = paragraphRuns(engine, (run) => { changes.push(run); });
  for (const [index, paragraph] of paragraphs.slice(start, end + 1).entries()) {
    const properties = paragraph.properties;
    const style = properties.pStyle ?? null;
    const numPr = properties.numPr as { numId?: number; ilvl?: number } | null | undefined;
    let attrs: YrsParagraphAttrs;
    if (numPr?.numId) {
      const level = numPr.ilvl ?? 0;
      if (action.direction === 'increase' && level >= 8) continue;
      if (action.direction === 'decrease' && level === 0 && action.preserveNumbering) continue;
      const off = action.direction === 'decrease' && level === 0;
      if (off && !styleNumbers.has(style)) styleNumbers.set(style, engine.paragraphStyleNumbers?.(range.story, paragraph.paraId));
      attrs = off
        ? listOffAttrs(properties, styleNumbers.get(style))
        : { numPr: { numId: numPr.numId, ilvl: level + (action.direction === 'increase' ? 1 : -1) } };
      attrs = { ...attrs, indentLeft: null, indentFirstLine: null, other: { ...attrs.other, hangingIndent: null } };
    } else {
      const current = typeof properties.indentLeft === 'number' && Number.isFinite(properties.indentLeft) ? properties.indentLeft : 0;
      const next = action.direction === 'increase' ? current + 720 : Math.max(0, current - 720);
      if (next === current) continue;
      attrs = { indentLeft: next };
    }
    runs.add(range.story, start + index, paragraph.paraId, attrs);
    if (action.suggesting) runs.flush();
  }
  runs.flush();
  return changes;
}
