import { replayXlsxFrame, type XlsxFrameReplay, type XlsxRgba } from './xlsx-frame-capture';

export type XlsxWorkerPaintRequest = XlsxFrameReplay & { glyphProbe?: { text: string; font: string } };
export type XlsxWorkerPaintResult = { pixels: XlsxRgba; glyphMetrics?: { width: number; fontCheck: boolean } };
export type XlsxWorkerPaintReply = XlsxWorkerPaintResult | { error: string } | { stage: 'worker font loading' };
const scope = self as unknown as {
  fonts: FontFaceSet;
  addEventListener(type: 'message', listener: (event: MessageEvent<XlsxWorkerPaintRequest>) => void): void;
  postMessage(message: XlsxWorkerPaintReply, options?: { transfer: Transferable[] }): void;
};
const fontTimeout = 10_000;

async function withFontDeadline<T>(promise: Promise<T>, stage: string): Promise<T> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  try {
    return await Promise.race([promise, new Promise<never>((_, reject) => {
      timer = setTimeout(() => reject(new Error(`timed out after ${fontTimeout} ms`)), fontTimeout);
    })]);
  } catch (error) {
    throw new Error(`${stage}: ${error instanceof Error ? error.message : String(error)}`);
  } finally {
    clearTimeout(timer);
  }
}

scope.addEventListener('message', async ({ data }) => {
  try {
    scope.postMessage({ stage: 'worker font loading' });
    scope.fonts.clear();
    const faces = await Promise.all(data.fonts.map(([family, source, descriptors]) => {
      const kind = typeof source === 'string' ? 'CSS source' : 'binary source';
      return withFontDeadline(new FontFace(family, source, descriptors).load(), `worker font loading ${family} (${kind})`);
    }));
    for (const face of faces) scope.fonts.add(face);
    const unloaded = faces.find((face) => face.status !== 'loaded');
    if (unloaded) throw new Error(`worker font ${unloaded.family} is ${unloaded.status}`);
    let glyphMetrics: XlsxWorkerPaintResult['glyphMetrics'];
    const probe = data.glyphProbe;
    const { width, height, data: rgba } = replayXlsxFrame(data, probe && ((ctx) => {
      ctx.font = probe.font;
      glyphMetrics = { width: ctx.measureText(probe.text).width, fontCheck: scope.fonts.check(probe.font, probe.text) };
    }));
    scope.postMessage({ pixels: { width, height, data: rgba }, glyphMetrics },
      { transfer: [rgba.buffer as ArrayBuffer] });
  } catch (error) {
    scope.postMessage({ error: String(error) });
  } finally {
    for (const [, image] of data.images) image.close();
  }
});
