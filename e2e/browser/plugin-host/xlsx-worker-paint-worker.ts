import { replayXlsxFrame, type XlsxFrameReplay, type XlsxRgba } from './xlsx-frame-capture';

export type XlsxWorkerPaintReply = { pixels: XlsxRgba } | { error: string };
const scope = self as unknown as {
  fonts: FontFaceSet;
  addEventListener(type: 'message', listener: (event: MessageEvent<XlsxFrameReplay>) => void): void;
  postMessage(message: XlsxWorkerPaintReply, options?: { transfer: Transferable[] }): void;
};

scope.addEventListener('message', async ({ data }) => {
  try {
    scope.fonts.clear();
    const faces = await Promise.all(data.fonts.map(([family, source, descriptors]) =>
      new FontFace(family, source, descriptors).load()));
    for (const face of faces) scope.fonts.add(face);
    await scope.fonts.ready;
    const { width, height, data: rgba } = replayXlsxFrame(data);
    scope.postMessage({ pixels: { width, height, data: rgba } },
      { transfer: [rgba.buffer as ArrayBuffer] });
  } catch (error) {
    scope.postMessage({ error: String(error) });
  } finally {
    for (const [, image] of data.images) image.close();
  }
});
