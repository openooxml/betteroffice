import type { compareXlsxPixels } from './xlsx-frame-capture';

export type XlsxPaintFixture = 'charts' | 'sample' | 'showcase' | 'picture' | 'rtl' | 'mixed' | 'missing';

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
        fixtureText: boolean;
        fontBytes: number;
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
