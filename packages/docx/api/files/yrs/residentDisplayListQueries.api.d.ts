// @betteroffice/docx declaration yrs/residentDisplayListQueries.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import { createDisplayListQueries, type DisplayListQueries, type ResidentDisplayListQueryEngine } from '../layout/render/displayListQueries';
import type { RetainedFrame } from '../layout/render/frameDelta';
/** Pages a session's query engine keeps parsed in the wasm store; the others are parsed again when a query reads them. */
export declare const RESIDENT_QUERY_STORE_PAGES = 12;
/** The pages an engine drew last, and the epoch of their frame: 0 while no frame shows them. */
export interface DrawnPages extends Required<Omit<ResidentDisplayListQueryEngine, 'displayRangeRectsJson'>> {
    frameEpoch(): number;
}
type DrawnFrame = Pick<RetainedFrame, 'displayList' | 'frameEpoch'>;
/** The queries over the drawn `frame` for the session `owner`. */
export declare function residentDisplayListQueries(owner: object, frame: DrawnFrame, create?: typeof createDisplayListQueries): DisplayListQueries;
/** Closes the query engine of the session `owner` and the wasm store pages it holds. */
export declare function releaseResidentDisplayListQueries(owner: object): void;
/** The queries over the `frame` a caret moves in for the session `owner`. */
export declare function residentCaretQueries(owner: object, frame: DrawnFrame, create?: typeof createDisplayListQueries): DisplayListQueries;
export declare function releaseResidentCaretQueries(owner: object): void;
export {};
