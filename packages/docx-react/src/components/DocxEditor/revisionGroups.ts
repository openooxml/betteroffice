import type { DocxDocumentReadValues, YrsRevisionInfo } from '@betteroffice/docx/yrs';

/**
 * One tracked change, grouped across every site that shares its revision id.
 *
 * @public
 */
export interface DocxRevision {
  id: string;
  /** The first site's kind; sites of one revision can have different kinds. */
  kind: YrsRevisionInfo['kind'];
  author: string;
  date: string | null;
  /** The sites' previews joined with a single space, capped at 80 Unicode code points. */
  preview: string;
  sites: { kind: YrsRevisionInfo['kind']; range: YrsRevisionInfo['range']; preview: string }[];
}

export function groupRevisions(
  revisions: readonly YrsRevisionInfo[],
  excluded: ReadonlySet<string> = new Set()
): DocxRevision[] {
  const grouped = new Map<string, DocxRevision>();
  for (const revision of revisions) {
    if (excluded.has(revision.revisionId)) continue;
    const site = { kind: revision.kind, range: revision.range, preview: revision.preview };
    const existing = grouped.get(revision.revisionId);
    if (existing) {
      existing.sites.push(site);
    } else {
      grouped.set(revision.revisionId, {
        id: revision.revisionId,
        kind: revision.kind,
        author: revision.author,
        date: revision.date || null,
        preview: revision.preview,
        sites: [site],
      });
    }
  }
  for (const revision of grouped.values()) {
    revision.preview = [...revision.sites.map((site) => site.preview).filter(Boolean).join(' ')].slice(0, 80).join('');
  }
  return [...grouped.values()];
}

export function groupReview(version: string, { revisions, comments }: DocxDocumentReadValues['readReview'], excluded?: ReadonlySet<string>) {
  return { version, revisions: groupRevisions(revisions, excluded), comments };
}
