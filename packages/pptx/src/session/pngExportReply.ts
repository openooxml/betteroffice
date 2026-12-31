import { WorkerFontModuleUnavailableError } from '@betteroffice/shared/office-session/optionalFontPacks';
import { PngExportError } from '@betteroffice/shared/office-session/pngExportError';
import { deferReply, transferable } from '@betteroffice/shared/office-session/protocol';

/** @internal */
export function pngExportReply(rendered: Promise<Uint8Array>) {
  return deferReply<ArrayBuffer>(rendered.then((bytes) => {
    const buffer = bytes.buffer instanceof ArrayBuffer && bytes.byteOffset === 0 &&
      bytes.byteLength === bytes.buffer.byteLength ? bytes.buffer : new Uint8Array(bytes).buffer;
    return transferable(buffer, [buffer]);
  }, (error: unknown) => {
    if (error instanceof WorkerFontModuleUnavailableError) {
      throw new PngExportError('font-unavailable', error.message);
    }
    throw error;
  }));
}
