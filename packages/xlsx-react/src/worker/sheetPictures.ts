import type { PictureSource } from '@betteroffice/xlsx';

const IMAGE_TYPES: Record<string, string> = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp',
};

/**
 * A `resolveImage` that reads each picture's part once through `read`, decodes it and calls `repaint` when it is
 * ready. A format a canvas cannot decode, such as EMF, is not read.
 */
export function sheetPictures(
  read: (assetId: string) => Promise<ArrayBuffer>,
  repaint: () => void,
): (assetId: string) => PictureSource | null {
  const images = new Map<string, PictureSource | null>();
  return (assetId) => {
    if (images.has(assetId)) return images.get(assetId) ?? null;
    images.set(assetId, null);
    const type = IMAGE_TYPES[assetId.slice(assetId.lastIndexOf('.') + 1).toLowerCase()];
    if (type && typeof createImageBitmap === 'function') {
      void read(assetId)
        .then((bytes) => createImageBitmap(new Blob([bytes], { type })))
        .then((image) => { images.set(assetId, image); repaint(); }, () => {});
    }
    return null;
  };
}
