/**
 * DOCX layout and measurement bindings.
 * External-asset pattern: see ./loadWasmAsset.ts
 * for the init contract and URL-geometry invariant.
 *
 * IMPORTANT: reach this module only via dynamic `import()` — its consumers are
 * the canvas renderer and the Rust measurement source, and those dynamic-import
 * seams await {@link preloadLayoutWasm} before first use.
 *
 * Requires a CSP that permits wasm compilation (`wasm-unsafe-eval`).
 */

import * as editGlue from './engineEdit';
import * as parseGlue from './engineParse';
import * as queryGlue from './engineQuery';
import { editWasmState } from './edit';
import type { WasmAsyncInput, WasmModuleState } from './loadWasmAsset';
import { parseWasmState } from './parse';
import { queryWasmState } from './query';
import { residentEngine } from './residentEngine';
import type { DisplayList } from '../layout/render/displayList';
import type { DisplayListPagesUpdate } from '../layout/render/displayListQueries';
import type { DisplayListDataEngine } from '../layout/render/rustDisplayList';

/**
 * Picked on first use and kept: the edit module when it is ready or that use preloads
 * an input, else the parse module. An editor's first frame waits for the edit module
 * either way: `createYrsSession` and `createResidentEngineSession` await it.
 */
let source: { state: WasmModuleState; glue: object } | undefined;
/** Answers display-list queries by message or, with `messages` null, by the JSON text functions of `json`. */
let querySource: {
  state: WasmModuleState; json: object | null; messages: DisplayListDataEngine | null;
} | undefined;

function queryEngine() {
  if (!querySource) {
    const engine = residentEngine();
    querySource = engine?.state.status() === 'ready'
      ? { state: engine.state, json: engine.glue, messages: null }
      : { state: queryWasmState, json: queryGlue.displayListJson(), messages: queryGlue.displayListMessages() };
  }
  return querySource;
}

function readyQueryEngine() {
  const engine = queryEngine();
  engine.state.ensure();
  return engine;
}

/** Load the display-list query engine. */
export function preloadDisplayListQueryWasm(): Promise<void> {
  return queryEngine().state.preload();
}

function layoutEngine() {
  if (!source) {
    const engine = residentEngine();
    source = engine?.state.status() === 'ready' ? engine : { state: parseWasmState, glue: parseGlue };
  }
  return source;
}

function layoutGlue(): typeof parseGlue {
  const engine = layoutEngine();
  engine.state.ensure();
  return engine.glue as typeof parseGlue;
}

/** Load + instantiate the engine wasm (browser path). Idempotent. */
export function preloadLayoutWasm(input?: WasmAsyncInput): Promise<void> {
  if (input !== undefined && !source) source = { state: editWasmState, glue: editGlue };
  const engine = layoutEngine();
  if (input !== undefined) querySource ??= { state: engine.state, json: engine.glue, messages: null };
  return engine.state.preload(input);
}

/**
 * Region-aware hit test over a display list: page-local point in,
 * `{"region":"body"|"header"|"footer","rId"?,"pos":n|null,"target":"text"|"image"|"none"}`
 * (or `"null"` for an out-of-range page) JSON out. Header/footer hits identify
 * the HF doc by `rId`; their `pos` refers to that doc, not the body doc.
 * `target` is what sits under the point, which is what a pointer cursor needs.
 */
export function hitTestRegionsJson(
  displayList: string,
  pageIndex: number,
  x: number,
  y: number
): string {
  const query = glueExport<(list: string, page: number, x: number, y: number) => string>('hit_test_regions_json');
  return query
    ? query(displayList, pageIndex, x, y)
    : overList(displayList, (handle) => hitTestRegionsByHandle(handle, pageIndex, x, y));
}

/**
 * Highlight rects for a body document range over a display list: JSON array of
 * `{pageIndex, x, y, width, height}` in page-local px. Body-only — HF doc
 * positions live in different docs and are never consulted.
 */
export function rangeRectsJson(displayList: string, from: number, to: number): string {
  const query = glueExport<(list: string, from: number, to: number) => string>('range_rects_json');
  return query
    ? query(displayList, from, to)
    : overList(displayList, (handle) => rangeRectsByHandle(handle, from, to));
}

/** @internal */
export function rangeRectsOnPagesJson(
  displayList: string,
  from: number,
  to: number,
  firstPage: number,
  lastPage: number
): string {
  const query = glueExport<RangeRectsOnPagesExport<string>>('range_rects_on_pages_json');
  if (query) return query(displayList, from, to, firstPage, lastPage);
  // Without a page to look at, the list is not read.
  return !(Math.floor(lastPage) >= Math.max(0, Math.ceil(firstPage)))
    ? '[]'
    : overList(displayList, (handle) => rangeRectsOnPagesByHandle(handle, from, to, firstPage, lastPage));
}

// ---------------------------------------------------------------------------
// session-handle query surface
//
// The JSON-arg queries above re-send the whole display list on every call and
// Rust re-parses it each time, which dominates the cost of click and drag
// paths. The session exports parse the list ONCE (`open_display_list` → a
// handle) and answer many queries by handle, reusing the same hit and range
// logic, so results are byte-identical and only the cost differs.
//
// These exports are OPTIONAL: the embedded wasm may not carry them. Every
// wrapper below throws when its export is missing, so callers feature-detect
// with `hasDisplayListSession()` / `hasDisplayListUpdate()` /
// `hasRangeRectsRegion()` and fall back to the JSON-arg path.
//
// `data` on a function is the same call with data in and out instead of JSON text.
// ---------------------------------------------------------------------------

type OpenDisplayListExport = (json: string) => number;
type CloseDisplayListExport = (handle: number) => void;
type UpdateDisplayListExport = (handle: number, update: string) => void;
type VerticalMoveJsonExport = (
  displayList: string,
  position: number,
  direction: string,
  goalX: number
) => string;
type RangeRectsOnPagesExport<T> = (
  source: T,
  from: number,
  to: number,
  firstPage: number,
  lastPage: number
) => string;
type RangeRectsRegionJsonExport = (
  displayList: string,
  region: string,
  rId: string,
  from: number,
  to: number
) => string;

function glueExport<T>(name: string): T | undefined {
  const fn = (readyQueryEngine().json as Record<string, unknown> | null)?.[name];
  return typeof fn === 'function' ? (fn as T) : undefined;
}

function requiredExport<T>(name: string): T {
  const fn = glueExport<T>(name);
  if (!fn) throw new Error(`${name} is not available in the embedded layout wasm yet`);
  return fn;
}

const messages = () => readyQueryEngine().messages;

type StoredQuery = Exclude<keyof DisplayListDataEngine, `${string}DisplayList`>;
type StoredCall<K extends StoredQuery> = (...args: Parameters<DisplayListDataEngine[K]>) => ReturnType<DisplayListDataEngine[K]>;
const BY_HANDLE: Record<StoredQuery, string> = {
  hitTestRegionsByHandle: 'hit_test_regions_by_handle',
  verticalMoveByHandle: 'vertical_move_by_handle',
  rangeRectsByHandle: 'range_rects_by_handle',
  rangeRectsOnPagesByHandle: 'range_rects_on_pages_by_handle',
  rangeRectsRegionByHandle: 'range_rects_region_by_handle',
};

/** Asks about a stored list; answers with JSON text, the engine's own where it writes one. */
function textByHandle<K extends StoredQuery>(name: K, ...args: Parameters<DisplayListDataEngine[K]>): string {
  const stored = messages();
  return stored
    ? JSON.stringify((stored[name] as StoredCall<K>)(...args))
    : requiredExport<(...args: Parameters<DisplayListDataEngine[K]>) => string>(BY_HANDLE[name])(...args);
}

/** Asks about a stored list; answers with data. */
const dataByHandle = <K extends StoredQuery>(name: K): StoredCall<K> => (...args) => {
  const stored = messages();
  return stored ? (stored[name] as StoredCall<K>)(...args) : JSON.parse(textByHandle(name, ...args));
};

/** Answers a query over a serialized list: an engine that reads no JSON is asked about the list stored for it. */
function overList(displayList: string, ask: (handle: number) => string): string {
  const handle = messages()?.openDisplayList(JSON.parse(displayList) as DisplayList, true) ?? openDisplayList(displayList);
  try {
    return ask(handle);
  } finally {
    closeDisplayList(handle);
  }
}

/**
 * True when the embedded layout wasm carries the session-handle query exports.
 * Callers gate the handle path on this and otherwise use the JSON-arg exports.
 */
export function hasDisplayListSession(): boolean {
  return messages() !== null || glueExport<OpenDisplayListExport>('open_display_list') !== undefined;
}

/** @internal */
export function hasRangeRectsOnPages(): boolean {
  return messages() !== null || (
    glueExport<RangeRectsOnPagesExport<string>>('range_rects_on_pages_json') !== undefined &&
    glueExport<RangeRectsOnPagesExport<number>>('range_rects_on_pages_by_handle') !== undefined
  );
}

/**
 * True when the embedded layout wasm carries the region-aware range-rect
 * exports (`range_rects_region_json` and its by-handle twin). Callers gate
 * header/footer selection and caret geometry on this and otherwise return
 * `[]`; probing avoids invoking — and so dropping the session handle over — an
 * absent export.
 */
export function hasRangeRectsRegion(): boolean {
  return messages() !== null || glueExport<RangeRectsRegionJsonExport>('range_rects_region_json') !== undefined;
}

/**
 * Parse a display list once and return the handle the by-handle queries reuse.
 * The caller owns it and must `closeDisplayList` it. Throws when the export is
 * absent or the JSON is malformed; the query facade catches that and stays on
 * the JSON-arg path.
 */
export function openDisplayList(displayList: string): number {
  return messages()?.openDisplayList(JSON.parse(displayList) as DisplayList) ??
    requiredExport<OpenDisplayListExport>('open_display_list')(displayList);
}
openDisplayList.data = (list: DisplayList): number =>
  messages()?.openDisplayList(list) ?? openDisplayList(JSON.stringify(list));

/** Drop a display-list handle so its parsed list is freed. No-op when the export is absent. */
export function closeDisplayList(handle: number): void {
  const stored = messages();
  if (stored) stored.closeDisplayList(handle);
  else glueExport<CloseDisplayListExport>('close_display_list')?.(handle);
}

/**
 * Apply a page-delta update to a stored display list, re-parsing only its
 * changed pages. Throws when the export is absent or the update is
 * inconsistent — the Rust side closes the handle on failure, so the facade's
 * fallback (a fresh `openDisplayList`) is always safe.
 */
export function updateDisplayList(handle: number, update: string): void {
  const stored = messages();
  if (!stored) {
    requiredExport<UpdateDisplayListExport>('update_display_list')(handle, update);
    return;
  }
  let next: DisplayListPagesUpdate;
  try {
    next = JSON.parse(update) as DisplayListPagesUpdate;
  } catch (error) {
    stored.closeDisplayList(handle);
    throw error;
  }
  stored.updateDisplayList(handle, next);
}
updateDisplayList.data = (handle: number, update: DisplayListPagesUpdate): void => {
  const stored = messages();
  if (stored) stored.updateDisplayList(handle, update);
  else updateDisplayList(handle, JSON.stringify(update));
};

/** True when the embedded layout wasm carries the page-delta update export. */
export function hasDisplayListUpdate(): boolean {
  return messages() !== null || glueExport<UpdateDisplayListExport>('update_display_list') !== undefined;
}

/**
 * Region-aware hit test against a stored display list (by handle). Throws when
 * the export is absent or the handle is unknown/closed — the facade catches it
 * and falls back to `hitTestRegionsJson`.
 */
export function hitTestRegionsByHandle(
  handle: number,
  pageIndex: number,
  x: number,
  y: number
): string {
  return textByHandle('hitTestRegionsByHandle', handle, pageIndex, x, y);
}
hitTestRegionsByHandle.data = dataByHandle('hitTestRegionsByHandle');

/**
 * Closest caret position on the adjacent visual line: `{"position","goalX"}`
 * JSON, or `"null"` when there is no line in that direction. `goalX` is the
 * page-local x the caret holds across successive moves.
 */
export function verticalMoveJson(
  displayList: string,
  position: number,
  direction: 'up' | 'down',
  goalX: number
): string {
  const query = glueExport<VerticalMoveJsonExport>('vertical_move_json');
  return query
    ? query(displayList, position, direction, goalX)
    : overList(displayList, (handle) => verticalMoveByHandle(handle, position, direction, goalX));
}

/** Resolve the closest caret position on the adjacent visual line by handle. */
export function verticalMoveByHandle(
  handle: number,
  position: number,
  direction: 'up' | 'down',
  goalX: number
): string {
  return textByHandle('verticalMoveByHandle', handle, position, direction, goalX);
}
verticalMoveByHandle.data = dataByHandle('verticalMoveByHandle');

/**
 * Highlight rects for a body document range against a stored display list (by handle).
 * Throws when the export is absent or the handle is unknown/closed.
 */
export function rangeRectsByHandle(handle: number, from: number, to: number): string {
  return textByHandle('rangeRectsByHandle', handle, from, to);
}
rangeRectsByHandle.data = dataByHandle('rangeRectsByHandle');

/** @internal */
export function rangeRectsOnPagesByHandle(
  handle: number,
  from: number,
  to: number,
  firstPage: number,
  lastPage: number
): string {
  return textByHandle('rangeRectsOnPagesByHandle', handle, from, to, firstPage, lastPage);
}
rangeRectsOnPagesByHandle.data = dataByHandle('rangeRectsOnPagesByHandle');

/**
 * Region-aware highlight rects: `region` is `"body" | "header" | "footer"`,
 * and `rId` scopes a header/footer to one part (empty string for body, or to
 * match any). `from`/`to` are positions in THAT region's document. Throws when
 * the export is absent, so the facade falls back to `[]`.
 */
export function rangeRectsRegionJson(
  displayList: string,
  region: string,
  rId: string,
  from: number,
  to: number
): string {
  const query = glueExport<RangeRectsRegionJsonExport>('range_rects_region_json');
  return query
    ? query(displayList, region, rId, from, to)
    : overList(displayList, (handle) => rangeRectsRegionByHandle(handle, region, rId, from, to));
}

/**
 * Region-aware highlight rects against a stored display list (by handle). Throws
 * when the export is absent or the handle is unknown/closed.
 */
export function rangeRectsRegionByHandle(
  handle: number,
  region: string,
  rId: string,
  from: number,
  to: number
): string {
  return textByHandle('rangeRectsRegionByHandle', handle, region, rId, from, to);
}
rangeRectsRegionByHandle.data = dataByHandle('rangeRectsRegionByHandle');

/** `{ measured, options, layout }` JSON in, `DisplayList` JSON out. Throws on inputs the Rust builder rejects. */
export function buildDisplayListJson(input: string): string {
  return layoutGlue().build_display_list_json(input);
}

/**
 * Register raw sfnt bytes with the measurement FontStore; returns the font id
 * that `measureParagraphJson` inputs reference in their `fontChains`. Throws
 * on malformed bytes (embedded fonts are attacker-controlled — the engine
 * rejects unparseable input at this boundary).
 */
export function registerMeasureFont(bytes: Uint8Array): number {
  return layoutGlue().register_measure_font(bytes);
}

/**
 * Register a measurement view of `base` carrying the vertical metrics and
 * advance pitch Word measures `family` with — for a face the host
 * substituted. Returns `base` unchanged for a family whose metrics the engine
 * does not know.
 */
export function registerSubstituteMeasureFont(base: number, family: string): number {
  return layoutGlue().register_substitute_measure_font(base, family);
}

/** Drop every registered measurement font (ids restart at 0). Callers must re-register before the next `measureParagraphJson`. */
export function clearMeasureFonts(): void {
  layoutGlue().clear_measure_fonts();
}

/**
 * Measurement input JSON in, `ParagraphExtent` JSON out. Throws with a
 * message starting `"UNSUPPORTED"` for blocks the Rust engine cannot measure
 * yet — the caller must fall back to browser measurement for that block.
 */
export function measureParagraphJson(input: string): string {
  return layoutGlue().measure_paragraph_json(input);
}

type OutlineGlyphExport = (
  fontId: number,
  glyphId: number,
  syntheticBold?: boolean
) => string;

// Optional like the session exports: when the embedded wasm has no
// `outline_glyph_json` this resolves to undefined, `outlineGlyphJson` throws,
// and the canvas backend paints the run with `fillText` instead.
function resolveOutlineGlyphExport(): OutlineGlyphExport | undefined {
  const fn = (layoutGlue() as unknown as Record<string, unknown>).outline_glyph_json;
  return typeof fn === 'function' ? (fn as OutlineGlyphExport) : undefined;
}

/**
 * Glyph outline for `(fontId, glyphId)` as JSON:
 * `{"upem":2048,"cmds":[{"t":"M",…},{"t":"L",…},{"t":"Q",…},{"t":"C",…},{"t":"Z"}]}`
 * — commands in font units, y-up per the font convention. `fontId` is a
 * measurement FontStore id from {@link registerMeasureFont}, `glyphId` a glyph
 * index from shaping. `syntheticBold` asks for the widened outlines the canvas
 * paints a regular face with. Throws when the export is absent or the glyph
 * cannot be extracted; the canvas backend catches that and paints the run via
 * `fillText`, so text is never invisible.
 */
export function outlineGlyphJson(
  fontId: number,
  glyphId: number,
  syntheticBold = false
): string {
  const outlineExport = resolveOutlineGlyphExport();
  if (!outlineExport) {
    throw new Error('outline_glyph_json is not available in the embedded layout wasm yet');
  }
  return outlineExport(fontId, glyphId, syntheticBold);
}
