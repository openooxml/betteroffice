export type AppFaceInput = { data: number[] } | { src: string } | 'control';
export type FontLoading = 'on-demand' | 'preload';

/** @internal */
export interface PptxPngProbe {
  appFacePng(face: AppFaceInput, fontLoading: FontLoading): Promise<string>;
  pictureRegions(): Promise<{ name: string; ink: number[]; match: number[] }[]>;
  replaceDuringExport(): Promise<{
    workerClosedBitmaps: number;
    pageBitmapClosed: boolean;
    listeners: number;
    oldExportRejected: boolean;
    newPixel: number[];
  }>;
}

declare global {
  interface Window { pptxPngProbe: PptxPngProbe }
}
