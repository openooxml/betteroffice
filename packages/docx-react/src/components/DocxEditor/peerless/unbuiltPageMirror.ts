import type { DocxDocumentReadValues } from '@betteroffice/docx/yrs';

/** Estimated accessibility-tree nodes the unbuilt sections may add (sections, paragraphs, text, text lines). */
export const UNBUILT_MIRROR_AX_BUDGET = 30_000;
const READ_PAGES = 16;
const EDGE_NODES = 5;
const IDLE_TIMEOUT_MS = 1000;
const QUIET_MS = 300;
const TIMED_OUT_BUILD_BUDGET_MS = 8;

export type PageTexts = NonNullable<DocxDocumentReadValues['pageTexts']>;
export type MirrorPageText = PageTexts['pages'][number];
export type MirrorStamp = { frameEpoch: number; layoutRevision: number };
export type UnbuiltMirrorPage = { id: string; pageIndex: number; source: unknown; revision: number; unbuilt: boolean };
export type MirrorRange = { from: number; to: number; pending?: true };
export type UnbuiltMirrorSnapshot<T> = {
  sections: { pageIndex: number; value: T }[];
  ranges: MirrorRange[];
  nodeCount: number;
};
type RecordEntry<T> = { page: UnbuiltMirrorPage; stale: boolean; generation: number; nodes?: number; value?: T };
type MirrorIdleDeadline = Pick<IdleDeadline, 'timeRemaining'> & { didTimeout?: boolean };

export function scheduleUnbuiltMirrorIdle(run: (deadline: MirrorIdleDeadline) => void, now = () => performance.now()): () => void {
  if (typeof requestIdleCallback === 'function') {
    const id = requestIdleCallback(run, { timeout: IDLE_TIMEOUT_MS });
    return () => cancelIdleCallback(id);
  }
  const id = setTimeout(() => {
    const start = now();
    run({ timeRemaining: () => Math.max(0, 8 - (now() - start)) });
  }, 32);
  return () => clearTimeout(id);
}

export function createUnbuiltPageMirror<T>(options: {
  idle(run: (deadline: MirrorIdleDeadline) => void): () => void;
  query(pages: number[], stamp: MirrorStamp): Promise<PageTexts | null>;
  blocked(): boolean;
  build(page: MirrorPageText): { value: T; nodes: number };
  focusedPage(): number | null;
  publish(snapshot: UnbuiltMirrorSnapshot<T>): void;
  budget?: number;
  onError?(error: unknown): void;
}) {
  const budget = options.budget ?? UNBUILT_MIRROR_AX_BUDGET;
  const records = new Map<string, RecordEntry<T>>();
  let pages: readonly UnbuiltMirrorPage[] = [];
  let stamp: MirrorStamp = { frameEpoch: 0, layoutRevision: 0 };
  let identity = '';
  let center = 0;
  let enabled = false;
  let disposed = false;
  let inFlight = false;
  let cancel: (() => void) | null = null;
  let due: number | null = null;
  let lastBlocked = Number.NEGATIVE_INFINITY;
  let generation = 0;
  let queued: { text: MirrorPageText; record: RecordEntry<T>; generation: number; stamp: MirrorStamp }[] = [];
  let selected = new Set<number>();
  let last: UnbuiltMirrorSnapshot<T> = { sections: [], ranges: [], nodeCount: 0 };
  const publish = (next: UnbuiltMirrorSnapshot<T>) => {
    if (next.nodeCount === last.nodeCount && next.sections.length === last.sections.length && next.ranges.length === last.ranges.length &&
      next.sections.every((section, at) => section.pageIndex === last.sections[at]!.pageIndex && section.value === last.sections[at]!.value) &&
      next.ranges.every((range, at) => range.from === last.ranges[at]!.from && range.to === last.ranges[at]!.to &&
        range.pending === last.ranges[at]!.pending)) return;
    last = next;
    options.publish(next);
  };

  const current = (read: MirrorStamp) => read.frameEpoch === stamp.frameEpoch && read.layoutRevision === stamp.layoutRevision;
  const rangesFor = (indices: Set<number>): MirrorRange[] => {
    const ranges: MirrorRange[] = [];
    for (const page of pages) {
      if (!page.unbuilt || indices.has(page.pageIndex)) continue;
      const last = ranges.at(-1);
      if (last && last.to === page.pageIndex) last.to += 1;
      else ranges.push({ from: page.pageIndex + 1, to: page.pageIndex + 1 });
    }
    return ranges;
  };
  const windowFor = (limit: number) => {
    const indices = new Set<number>();
    if (!pages.length) return indices;
    const focused = options.focusedPage();
    const pinned = [...records.values()].find((record) => record.page.pageIndex === focused && record.value !== undefined);
    let nodes = pinned?.nodes ?? 0;
    if (pinned) indices.add(pinned.page.pageIndex);
    let unknown = 0;
    let left = Math.max(0, Math.min(pages.length - 1, center));
    let right = left + 1;
    let before = true;
    let after = true;
    while ((before && left >= 0) || (after && right < pages.length)) {
      const takeLeft = before && left >= 0 && (!after || right >= pages.length || center - left <= right - center);
      const at = takeLeft ? left-- : right++;
      const page = pages[at]!;
      const record = records.get(page.id);
      const cost = !page.unbuilt || indices.has(page.pageIndex) ? 0 : record?.nodes ?? 1;
      if (nodes + cost > limit || (page.unbuilt && record?.nodes === undefined && unknown >= READ_PAGES)) {
        if (takeLeft) before = false; else after = false;
        continue;
      }
      if (page.unbuilt) {
        if (record?.nodes === undefined) unknown += 1;
        indices.add(page.pageIndex);
      }
      nodes += cost;
    }
    return indices;
  };
  const refresh = () => {
    selected = enabled ? windowFor(budget) : new Set();
    let ranges = enabled ? rangesFor(selected) : [];
    let reserved = 0;
    while (ranges.length * EDGE_NODES > reserved) {
      reserved = ranges.length * EDGE_NODES;
      selected = windowFor(Math.max(0, budget - reserved));
      ranges = rangesFor(selected);
    }
    const sections: UnbuiltMirrorSnapshot<T>['sections'] = [];
    const publishedRanges: MirrorRange[] = [];
    let sectionNodes = 0;
    for (const page of pages) {
      const record = records.get(page.id);
      const isSelected = selected.has(page.pageIndex);
      if (record && !isSelected) record.value = undefined;
      if (record?.value !== undefined) {
        sections.push({ pageIndex: page.pageIndex, value: record.value });
        sectionNodes += record.nodes ?? 0;
      } else if (enabled && page.unbuilt) {
        const pending = isSelected ? true : undefined;
        const range = publishedRanges.at(-1);
        if (range && range.to === page.pageIndex && range.pending === pending) range.to += 1;
        else {
          const pageNumber = page.pageIndex + 1;
          publishedRanges.push(pending ? { from: pageNumber, to: pageNumber, pending } : { from: pageNumber, to: pageNumber });
        }
      }
    }
    publish({ sections, ranges: publishedRanges, nodeCount: publishedRanges.length * EDGE_NODES + sectionNodes });
  };
  const pending = () => [...records.values()].filter((record) => selected.has(record.page.pageIndex) &&
    (record.stale || record.value === undefined)).sort((a, b) => a.page.pageIndex - b.page.pageIndex);
  const hasWork = () => queued.length > 0 || pending().length > 0;
  const blocked = () => {
    if (!options.blocked()) return false;
    lastBlocked = performance.now();
    return true;
  };
  const schedule = (stalledAt?: number) => {
    if (disposed || !enabled || cancel || inFlight) return;
    if (!hasWork()) { due = null; return; }
    if (stalledAt !== undefined) due ??= stalledAt + IDLE_TIMEOUT_MS;
    cancel = options.idle(slice);
  };
  const slice = (deadline: MirrorIdleDeadline) => {
    cancel = null;
    if (disposed || !enabled) return;
    if (blocked()) { schedule(lastBlocked); return; }
    const now = performance.now();
    const forced = now - lastBlocked >= QUIET_MS && (deadline.didTimeout === true || (due !== null && now >= due));
    const buildUntil = forced ? now + TIMED_OUT_BUILD_BUDGET_MS : 0;
    let built = false;
    while (queued.length && (forced ? !built || performance.now() < buildUntil : deadline.timeRemaining() > 3)) {
      const item = queued.shift()!;
      if (!current(item.stamp) || item.record.generation !== item.generation ||
        records.get(item.record.page.id) !== item.record || !selected.has(item.text.pageIndex)) continue;
      const made = options.build(item.text);
      item.record.value = made.value;
      item.record.nodes = made.nodes;
      item.record.stale = false;
      built = true;
    }
    if (built) {
      due = null;
      refresh();
    }
    if (!queued.length && (forced ? !built : deadline.timeRemaining() > 3) && !blocked()) {
      const batch: RecordEntry<T>[] = [];
      for (const record of pending()) {
        if (batch.length === READ_PAGES || (!forced && deadline.timeRemaining() <= 3)) break;
        batch.push(record);
      }
      if (batch.length) {
        const readStamp = { ...stamp };
        const readIdentity = identity;
        const generations = batch.map((record) => record.generation);
        due = null;
        inFlight = true;
        void options.query(batch.map((record) => record.page.pageIndex), readStamp).then((answer) => {
          if (disposed || !enabled || identity !== readIdentity || !answer || !current(answer) || !current(readStamp)) return;
          queued = answer.pages.flatMap((text) => {
            const at = batch.findIndex((record) => record.page.pageIndex === text.pageIndex);
            return at < 0 ? [] : [{ text, record: batch[at]!, generation: generations[at]!, stamp: readStamp }];
          }).sort((a, b) => a.text.pageIndex - b.text.pageIndex);
        }).catch((error) => { if (!disposed) options.onError?.(error); }).finally(() => {
          inFlight = false;
          schedule();
        });
      }
    }
    schedule(built ? undefined : now);
  };
  return {
    resume() { disposed = false; },
    update(next: MirrorStamp & { identity: string; pages: readonly UnbuiltMirrorPage[]; center: number; enabled: boolean }) {
      if (disposed) return;
      if (identity !== next.identity || !next.enabled) { records.clear(); queued = []; due = null; }
      if (next.frameEpoch !== stamp.frameEpoch || next.layoutRevision !== stamp.layoutRevision) lastBlocked = performance.now();
      else blocked();
      identity = next.identity;
      stamp = { frameEpoch: next.frameEpoch, layoutRevision: next.layoutRevision };
      pages = next.pages;
      center = next.center;
      enabled = next.enabled;
      if (!enabled) {
        cancel?.(); cancel = null;
        due = null;
        selected.clear();
        publish({ sections: [], ranges: [], nodeCount: 0 });
        return;
      }
      const retained = new Set(pages.filter((page) => page.unbuilt).map((page) => page.id));
      for (const id of records.keys()) if (!retained.has(id)) records.delete(id);
      for (const page of pages) {
        if (!page.unbuilt) continue;
        const record = records.get(page.id);
        if (!record) records.set(page.id, { page, stale: true, generation: ++generation });
        else if (record.page.pageIndex !== page.pageIndex || record.page.source !== page.source || record.page.revision !== page.revision) {
          record.page = page;
          record.stale = true;
          record.generation = ++generation;
        }
      }
      refresh();
      if (due !== null && !hasWork()) due = null;
      schedule();
    },
    dispose() { disposed = true; cancel?.(); records.clear(); queued = []; due = null; },
  };
}
