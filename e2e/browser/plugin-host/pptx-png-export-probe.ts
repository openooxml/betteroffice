/** @internal */
export interface PptxPngProbe {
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
