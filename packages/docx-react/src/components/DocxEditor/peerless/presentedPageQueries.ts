import {
  createDisplayListQueries, displayPageRevision, displayPageNoteAnchorRevision,
  loadedRustDisplayListQueryEngine, type DisplayListRect, type DisplayPage, type DisplayListQueries, type RustDisplayListQueryEngine,
} from '@betteroffice/docx/layout/render';

export function createPresentedPageQueries() {
  type PageQueries = Pick<DisplayListQueries, 'hitTestRegions' | 'caretRect'> & {
    /**
     * The body text nearest to page-local `x`, `y` when one of its lines is level with that point: its caret, or the
     * nearest point of its letters where the caret is not known or not across the line, as in text that runs another way.
     */
    lineAt(x: number, y: number): { x: number; y: number; height: number } | null;
  };
  let presented: DisplayPage[] = [];
  let cached: {
    revisions: number[]; anchors: number[]; engine: RustDisplayListQueryEngine;
    queries: DisplayListQueries; pages: Map<DisplayPage, PageQueries>;
  } | null = null;
  const release = () => { cached?.queries.dispose(); cached = null; };
  const get = (page: DisplayPage): PageQueries | null => {
    const engine = loadedRustDisplayListQueryEngine();
    const index = presented.indexOf(page);
    if (!engine || page.unbuilt || index < 0) return null;
    if (cached && (cached.engine !== engine || presented.some((entry, slot) =>
      cached!.revisions[slot] !== displayPageRevision(entry) || cached!.anchors[slot] !== displayPageNoteAnchorRevision(entry)))) release();
    if (!cached) cached = {
      revisions: presented.map(displayPageRevision), anchors: presented.map(displayPageNoteAnchorRevision), engine,
      queries: createDisplayListQueries({ pages: presented }, engine), pages: new Map(),
    };
    const existing = cached.pages.get(page);
    if (existing) return existing;
    const queries = cached.queries;
    const rtlRanges = page.primitives.filter((primitive) =>
      ('rtl' in primitive && primitive.rtl) || (primitive.bidiLevel !== undefined && primitive.bidiLevel % 2 === 1))
      .map((primitive) => [primitive.fragmentDocStart ?? primitive.docStart, primitive.fragmentDocEnd ?? primitive.docEnd]);
    const covers = ([start, end]: (number | undefined)[], pos: number) => (start === undefined || pos >= start) && (end === undefined || pos <= end);
    const local: PageQueries = {
      hitTestRegions: (_pageIndex, x, y) => queries.hitTestRegions(index, x, y),
      caretRect(pos) {
        if (rtlRanges.some((range) => covers(range, pos))) return null;
        if (presented.length === 1) return queries.caretRect(pos);
        const first = queries.rangeRectsOnPages!(pos, pos + 1, index, index)[0];
        const rect = first ?? (pos > 0 ? queries.rangeRectsOnPages!(pos - 1, pos, index, index).at(-1) : undefined);
        if (!rect) return null;
        const { x, y, width, height, rotationDeg } = rect as typeof rect & { rotationDeg?: number };
        // Turned text has its caret across the line. A line turned to the left starts at the bottom.
        if (rotationDeg) return { pageIndex: 0, x, y: (rotationDeg < 0) === Boolean(first) ? y + height : y, width, height: width / 2 };
        return { ...rect, pageIndex: 0, x: first ? x : x + width, width: 0 };
      },
      lineAt(x, y) {
        const hit = queries.hitTestRegions(index, x, y);
        if (hit?.region !== 'body' || hit.pos === null) return null;
        const { pos } = hit;
        const caret = local.caretRect(pos);
        const level = (rect: DisplayListRect) => rect.pageIndex === 0 && rect.height > 0 && y >= rect.y && y < rect.y + rect.height;
        // A caret with a width lies across turned text.
        if (caret && !(caret.width > 0) && level(caret)) return { x: caret.x, y: caret.y, height: caret.height };
        const [start = pos - 1, end = pos + 1] = rtlRanges.find((range) => covers(range, pos)) ?? [];
        const letters = queries.rangeRectsOnPages!(Math.max(0, start), end, index, index).map((rect) => ({ ...rect, pageIndex: 0 })).filter(level)
          .map((rect) => ({ x: Math.min(Math.max(x, rect.x), rect.x + rect.width), y: rect.y, height: rect.height }));
        return letters.sort((a, b) => Math.abs(a.x - x) - Math.abs(b.x - x))[0] ?? null;
      },
    };
    cached.pages.set(page, local);
    return local;
  };
  const retain = (pages: readonly DisplayPage[]) => {
    const next = [...new Set(pages)].filter((page) => !page.unbuilt);
    if (next.length === presented.length && next.every((page, index) => page === presented[index])) return;
    release();
    presented = next;
  };
  return { get, retain, dispose: () => { release(); presented = []; } };
}
