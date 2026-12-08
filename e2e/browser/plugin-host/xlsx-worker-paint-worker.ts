import { replayXlsxFrame, type XlsxFrameReplay, type XlsxRgba } from './xlsx-frame-capture';

export type XlsxWorkerPaintReply = { pixels: XlsxRgba } | { error: string };

self.addEventListener('message', async ({ data }: MessageEvent<XlsxFrameReplay>) => {
  try {
    self.fonts.clear();
    const faces = await Promise.all(data.fonts.map(([family, source, descriptors]) =>
      new FontFace(family, source, descriptors).load()));
    for (const face of faces) self.fonts.add(face);
    await self.fonts.ready;
    const { width, height, data: rgba } = replayXlsxFrame(data);
    self.postMessage({ pixels: { width, height, data: rgba } } satisfies XlsxWorkerPaintReply,
      { transfer: [rgba.buffer as ArrayBuffer] });
  } catch (error) {
    self.postMessage({ error: String(error) } satisfies XlsxWorkerPaintReply);
  } finally {
    for (const [, image] of data.images) image.close();
  }
});
