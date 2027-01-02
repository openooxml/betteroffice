// @betteroffice/docx declaration yrs/encodedSelection.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { CollaborationCursor } from '../collaboration/types';
import type { YrsKeptSelection, YrsLoc, YrsSession, YrsStandingSelection } from './index';
interface StickySelections {
    encode_sticky_selection(story: string, anchorPara: string, anchorOffset: number, headPara: string, headOffset: number): string;
    resolve_sticky_selection(story: string, anchor: Uint8Array, head: Uint8Array, age: number, clock: number): string;
}
export declare function encodeStickySelection(session: StickySelections, anchor: YrsLoc, head: YrsLoc): YrsKeptSelection;
export declare function resolveStickySelection(session: StickySelections, { anchor, head, since }: YrsKeptSelection): YrsStandingSelection | null;
type KeepsSelections = Pick<YrsSession, 'encodeStickyPosition' | 'encodeStickySelection' | 'resolveStickyPosition' | 'resolveStickySelection'>;
/** @internal Both ends of a selection, to come back to it with `keptSelection`. */
export declare function keepSelection(session: KeepsSelections, anchor: YrsLoc, head: YrsLoc): YrsKeptSelection;
/** @internal Where a selection from `keepSelection` stands now; what other peers put at the edges of a range since then is not part of it. */
export declare function keptSelection(session: KeepsSelections, kept: YrsKeptSelection): YrsStandingSelection | null;
/** A session's `encoded_selection()` JSON as binary sticky positions. */
export declare function decodeEncodedSelection(json: string): CollaborationCursor | null;
export {};
