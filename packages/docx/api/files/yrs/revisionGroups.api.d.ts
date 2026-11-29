// @betteroffice/docx declaration yrs/revisionGroups.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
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
export declare function groupRevisions(revisions: readonly YrsRevisionInfo[], excluded?: ReadonlySet<string>): DocxRevision[];
