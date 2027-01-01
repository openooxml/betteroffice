/* tslint:disable */
/* eslint-disable */

export function close_display_list(handle: number): void;

export function hit_test_regions_message(handle: number, page_index: number, x: number, y: number): Uint8Array;

/**
 * Stores the pages of a message and returns the handle the queries take. A list stored `apart`
 * evicts no other; its caller closes it.
 */
export function open_display_list_message(pages: Uint8Array, apart: boolean): number;

export function range_rects_message(handle: number, from: number, to: number): Uint8Array;

export function range_rects_on_pages_message(handle: number, from: number, to: number, first_page: number, last_page: number): Uint8Array;

export function range_rects_region_message(handle: number, region: string, part_id: string, from: number, to: number): Uint8Array;

/**
 * Applies the next pages to a stored list. `Err` closes the handle first.
 */
export function update_display_list_message(handle: number, update: Uint8Array): void;

export function vertical_move_message(handle: number, position: number, direction: string, goal_x: number): Uint8Array;

export type InitInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

export interface InitOutput {
    readonly __externref_table_dealloc: (a: number) => void;
    readonly __wbindgen_externrefs: WebAssembly.Table;
    readonly __wbindgen_free: (a: number, b: number, c: number) => void;
    readonly __wbindgen_malloc: (a: number, b: number) => number;
    readonly __wbindgen_realloc: (a: number, b: number, c: number, d: number) => number;
    readonly __wbindgen_start: () => void;
    readonly close_display_list: (a: number) => void;
    readonly hit_test_regions_message: (a: number, b: number, c: number, d: number) => [number, number, number, number];
    readonly memory: WebAssembly.Memory;
    readonly open_display_list_message: (a: number, b: number, c: number) => [number, number, number];
    readonly range_rects_message: (a: number, b: number, c: number) => [number, number, number, number];
    readonly range_rects_on_pages_message: (a: number, b: number, c: number, d: number, e: number) => [number, number, number, number];
    readonly range_rects_region_message: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number, number, number];
    readonly update_display_list_message: (a: number, b: number, c: number) => [number, number];
    readonly vertical_move_message: (a: number, b: number, c: number, d: number, e: number) => [number, number, number, number];
}

export type SyncInitInput = BufferSource | WebAssembly.Module;

/**
 * Instantiates the given `module`, which can either be bytes or
 * a precompiled `WebAssembly.Module`.
 *
 * @param {{ module: SyncInitInput }} module - Passing `SyncInitInput` directly is deprecated.
 *
 * @returns {InitOutput}
 */
export function initSync(module: { module: SyncInitInput } | SyncInitInput): InitOutput;

/**
 * If `module_or_path` is {RequestInfo} or {URL}, makes a request and
 * for everything else, calls `WebAssembly.instantiate` directly.
 *
 * @param {{ module_or_path: InitInput | Promise<InitInput> }} module_or_path - Passing `InitInput` directly is deprecated.
 *
 * @returns {Promise<InitOutput>}
 */
export default function __wbg_init (module_or_path?: { module_or_path: InitInput | Promise<InitInput> } | InitInput | Promise<InitInput>): Promise<InitOutput>;
