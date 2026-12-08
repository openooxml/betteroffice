import type { ImagePrimitive, SlideDisplayList, SlidePrimitive } from '../types';

/** @internal */
export function* frameImages(primitives: readonly SlidePrimitive[]): IterableIterator<ImagePrimitive> {
  for (const primitive of primitives) {
    if (primitive.kind === 'image') yield primitive;
    else if (primitive.kind === 'chart' || primitive.kind === 'table') yield* frameImages(primitive.primitives);
  }
}

export function frameAssetIds(displayList: SlideDisplayList): Set<string> {
  const ids = new Set<string>();
  for (const image of frameImages(displayList.primitives)) {
    if (image.assetId) ids.add(image.assetId);
  }
  return ids;
}
