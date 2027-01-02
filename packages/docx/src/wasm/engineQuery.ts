import * as glue from './generated/query/docx_query.js';
import type { DisplayListDataEngine } from '../layout/render/rustDisplayList';
import { readAnswer, writePagesUpdate } from './queryWire';

export { default, initSync } from './generated/query/docx_query.js';

export const engineKind: 'wasm' | 'native' = 'wasm';

const stored: DisplayListDataEngine = {
  openDisplayList: ({ contractVersion, pages }, apart = false) => glue.open_display_list_message(
    writePagesUpdate({ contractVersion, total: pages.length, replace: pages.map((page, index) => [index, page]) }),
    apart
  ),
  updateDisplayList: (handle, update) => {
    let message: Uint8Array;
    try {
      message = writePagesUpdate(update);
    } catch (error) {
      glue.close_display_list(handle);
      throw error;
    }
    glue.update_display_list_message(handle, message);
  },
  closeDisplayList: glue.close_display_list,
  hitTestRegionsByHandle: (...args) => readAnswer('hit', glue.hit_test_regions_message(...args)),
  verticalMoveByHandle: (...args) => readAnswer('move', glue.vertical_move_message(...args)),
  rangeRectsByHandle: (...args) => readAnswer('rects', glue.range_rects_message(...args)),
  rangeRectsOnPagesByHandle: (...args) => readAnswer('rects', glue.range_rects_on_pages_message(...args)),
  rangeRectsRegionByHandle: (...args) => readAnswer('rects', glue.range_rects_region_message(...args)),
};

/** The engine's stored lists by Hyperfly message, or null where it takes and gives JSON text. */
export const displayListMessages = (): DisplayListDataEngine | null => stored;

/** The engine's functions that take and give JSON text, or null where it has none. */
export const displayListJson = (): object | null => null;
