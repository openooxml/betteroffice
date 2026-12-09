import type { compareXlsxPixels } from './xlsx-frame-capture';

export type XlsxPaintFixture = 'charts' | 'sample' | 'showcase' | 'picture' | 'rtl';

declare global {
  interface Window {
    __xlsxWorkerPaint: Promise<{
      compare(zoom: number, scrolled: boolean): Promise<{
        dpr: number;
        zoom: number;
        viewport: { x: number; y: number };
        frozenChart: boolean;
        merges: number;
        hasText: boolean;
        fontFamily: string | null;
        glyphDiff: number;
        pictureRgba: number[];
        page: ReturnType<typeof compareXlsxPixels>;
        worker: ReturnType<typeof compareXlsxPixels>;
      }>;
      close(): void;
    }>;
  }
}
