import type { DisplayList, ImageCmd } from '../display-list/types';

/** The size a picture is painted at with its cropped parts, in the canvas's own pixels. */
export function drawnSize({ w, h, crop: { left = 0, top = 0, right = 0, bottom = 0 } = {} }: ImageCmd, scale: number): { width: number; height: number } {
  return { width: (w * scale) / (1 - left - right), height: (h * scale) / (1 - top - bottom) };
}

/** The size each picture of a list is painted at, the largest where it is painted more than once. */
export function drawnSizes(list: DisplayList, scale: number): Map<string, { width: number; height: number }> {
  const sizes = new Map<string, { width: number; height: number }>();
  for (const cmd of list.commands) {
    if (cmd.op !== 'image') continue;
    const [size, known] = [drawnSize(cmd, scale), sizes.get(cmd.assetId)];
    if (!known || size.width * size.height > known.width * known.height) sizes.set(cmd.assetId, size);
  }
  return sizes;
}
