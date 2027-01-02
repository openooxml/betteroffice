import { keepQuarterTurn, storedBlob } from '@betteroffice/shared/cameraTag';
import { isEngineTrap } from '@betteroffice/shared/office-session/trap';

/** The pixels of a picture as the file stores them; its box alone turns them. */
export async function fetchStoredBitmap(url: string): Promise<ImageBitmap> {
  const { blob, quarterTurn } = await storedBlob(await (await fetch(url)).blob());
  return keepQuarterTurn(await createImageBitmap(blob), quarterTurn);
}

export function residentMediaImages(
  engine: { mediaDataUrl(token: string): string | null },
  hosted?: ReadonlyMap<string, ImageBitmap>,
) {
  const images = new Map<string, Promise<ImageBitmap | null>>();
  const resolve = (source: string): Promise<ImageBitmap | null> => {
    const decoded = hosted?.get(source);
    if (decoded) return Promise.resolve(decoded);
    let image = images.get(source);
    if (!image) {
      image = (async () => {
        const url = /^media:(0|[1-9]\d*)$/.test(source) ? engine.mediaDataUrl(source) : source;
        if (!url?.startsWith('data:image/')) return null;
        return fetchStoredBitmap(url);
      })().catch(error => {
        if (isEngineTrap(error)) throw error;
        return null;
      });
      images.set(source, image);
    }
    return image;
  };
  const close = async (): Promise<void> => {
    for (const result of await Promise.allSettled(images.values())) {
      if (result.status === 'fulfilled') result.value?.close();
    }
    images.clear();
  };
  return { resolve, close };
}
