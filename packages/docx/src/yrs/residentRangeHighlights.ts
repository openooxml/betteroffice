import type { YrsLoc, YrsStoryRange } from './index';
import type { ResidentEngineSession } from './residentEngineSession';
import { DisplayPositionIndex } from './displayPositionIndex';
import { commandSelectionRange } from './residentCommandAnchors';
import { type DisplayListRect } from '../layout/render/displayListQueries';
import { loadRustDisplayListQueryEngine } from '../layout/render/rustDisplayList';
import type { RetainedFrame } from '../layout/render/frameDelta';
import { residentDisplayListQueries } from './residentDisplayListQueries';

export interface DocxRangeHighlights {
  version: string;
  layoutRevision: number;
  frameEpoch: number;
  rects: Array<Array<DisplayListRect & { pageId: string }>>;
  unbuiltPages: number[];
}

/** Where a selection from `loc` is drawn from: in front of a block that leads the paragraph if `loc` is, or its text. */
function drawnFrom(index: DisplayPositionIndex, loc: YrsLoc, root: string): number | null {
  const text = index.positionOf(loc, root);
  const projection = index.projection(root);
  for (let at = (text ?? 0) - 1; projection && at >= 0; at--) {
    const edge = projection.blockBoundaryAt(at);
    const own = edge?.story === loc.story && edge.paraId === loc.paraId;
    if (at === text! - 1 && !(own && edge.offset > loc.offset)) break;
    if (own && edge.offset === loc.offset) return at;
  }
  return text;
}

export async function readResidentRangeHighlights(
  engine: ResidentEngineSession, frame: RetainedFrame, ranges: readonly YrsStoryRange[], layoutRevision: number
): Promise<DocxRangeHighlights> {
  await loadRustDisplayListQueryEngine();
  const index = new DisplayPositionIndex({ ...engine.geometryReader, selectionText: engine.selectionText });
  const queries = residentDisplayListQueries(engine, frame.displayList);
  const rects = ranges.map(range => {
    const resolved = commandSelectionRange(engine, {
      anchor: { story: range.story, ...range.start }, focus: { story: range.story, ...range.end },
    });
    if (!resolved || (resolved.start.paraId === resolved.end.paraId && resolved.start.offset === resolved.end.offset)) return [];
    const root = range.story === 'body' || range.story.startsWith('body:') ? 'body'
      : range.story.split(':').slice(0, 2).join(':');
    const from = drawnFrom(index, { ...resolved.start, story: range.story }, root);
    const to = index.positionOf({ ...resolved.end, story: range.story }, root);
    if (from === null || to === null || from >= to) return [];
    const [kind, id] = root.split(':');
    const found = root === 'body' ? queries.rangeRects(from, to)
      : kind === 'hf' ? [...queries.hfRangeRects('header', id!, from, to), ...queries.hfRangeRects('footer', id!, from, to)]
      : kind === 'fn' || kind === 'en' ? queries.noteRangeRects(kind === 'fn' ? 'footnote' : 'endnote', Number(id), from, to) : [];
    return found.map(rect => ({ ...rect, pageId: frame.pages[rect.pageIndex]!.pageId.toString() }));
  });
  const state = queries.sourceState();
  if (state.status === 'error') throw new Error(`Range highlight layout is unavailable: ${String(state.error)}`);
  return { version: engine.proposalEngine.version(), layoutRevision, frameEpoch: frame.frameEpoch, rects,
    unbuiltPages: frame.pages.filter(page => page.page.unbuilt).map(page => page.pageIndex) };
}
