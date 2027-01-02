// @betteroffice/docx declaration yrs/inputPositionMap.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { YrsLoc, YrsSession } from './index';
/** One native paragraph in the yrs-backed display-position projection. */
export interface YrsInputParagraphSpan {
    paraId: string;
    /** Offset units before the paragraph's pilcrow, as in `YrsParagraphLength.length`. */
    length: number;
    /** Block start emitted by the yrs display-position projection. */
    displayStart: number;
}
/**
 * Live converter between display-list positions and public yrs Locs.
 *
 * A native paragraph of length N occupies N+2 display positions (open token,
 * content, close token), so this map can be rebuilt directly from the live yrs
 * paragraph spans after every structural edit.
 */
export interface YrsInputPositionMap {
    story: string;
    paragraphs: readonly YrsInputParagraphSpan[];
}
export interface YrsInputParagraphSeed {
    paraId: string;
    length: number;
}
export declare function createYrsInputPositionMap(story: string, seeds: readonly YrsInputParagraphSeed[]): YrsInputPositionMap;
/** Convert a live yrs location to the position used by display-list geometry. */
export declare function yrsLocToDisplayPosition(map: YrsInputPositionMap, loc: YrsLoc): number;
/** Convert a display-list hit position to a paragraph-keyed yrs location. */
export declare function displayPositionToYrsLoc(map: YrsInputPositionMap, position: number): YrsLoc | null;
/** Compare two Locs in document order using one live map. */
export declare function compareYrsLocs(map: YrsInputPositionMap, a: YrsLoc, b: YrsLoc): number;
/**
 * @internal Where the text of `story` begins or ends. A header, a footer or a note may end with a table or a control, with no
 * paragraph behind it, or hold nothing else: then the edge is in there.
 */
export declare function storyEdge(read: Pick<YrsSession, 'storyIds' | 'storySegments'> & {
    spans(story: string): readonly {
        paraId: string;
        length: number;
    }[];
}, story: string, backward: boolean): YrsLoc | null;
