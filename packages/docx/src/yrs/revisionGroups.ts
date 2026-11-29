import type { YrsRevisionInfo } from './index';

/**
 * One tracked change, grouped across every site that shares its revision id.
 *
 * @public
 */
export interface DocxRevision {
  id: string;
  kind: YrsRevisionInfo['kind'];
  author: string;
  date: string | null;
  /** The sites' previews joined, capped at 80 Unicode code points. */
  preview: string;
  ranges: YrsRevisionInfo['range'][];
}

export function groupRevisions(
  revisions: readonly YrsRevisionInfo[],
  excluded: ReadonlySet<string> = new Set()
): DocxRevision[] {
  const grouped = new Map<string, DocxRevision>();
  for (const revision of revisions) {
    if (excluded.has(revision.revisionId)) continue;
    const existing = grouped.get(revision.revisionId);
    if (existing) {
      existing.preview += revision.preview;
      existing.ranges.push(revision.range);
    } else {
      grouped.set(revision.revisionId, {
        id: revision.revisionId,
        kind: revision.kind,
        author: revision.author,
        date: revision.date || null,
        preview: revision.preview,
        ranges: [revision.range],
      });
    }
  }
  for (const revision of grouped.values()) {
    revision.preview = [...revision.preview].slice(0, 80).join('');
  }
  return [...grouped.values()];
}
