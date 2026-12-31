import {
  HOST_FONT_MAX_BYTES, type DefaultFontFace, type DefaultFontInstallRequest, type FontFaceLookup, type FontFaceLoadRequest,
} from '@betteroffice/shared/pptxDefaultFonts';

export function createCommandFontInstallation(send: (request: DefaultFontInstallRequest, transfer: Transferable[]) => void) {
  let nextId = 0;
  const pending = new Map<number, (installed: readonly number[]) => void>();
  return {
    install(faces: readonly DefaultFontFace[]): Promise<DefaultFontFace[]> {
      return new Promise((resolve) => {
        const id = ++nextId;
        const timer = setTimeout(() => finish([]), 5000);
        const finish = (installed: readonly number[]) => {
          if (!pending.delete(id)) return;
          clearTimeout(timer);
          resolve(faces.filter((_, index) => installed.includes(index)));
        };
        pending.set(id, finish);
        const copies = faces.map((face) => ({ ...face, bytes: face.bytes.slice(0) }));
        try { send({ id, faces: copies }, copies.map((face) => face.bytes)); }
        catch { finish([]); }
      });
    },
    receive(message: unknown): boolean {
      if (!message || typeof message !== 'object' || !('kind' in message) || message.kind !== 'pptx-default-fonts-installed') return false;
      if ('id' in message && typeof message.id === 'number' && 'installed' in message && Array.isArray(message.installed)) {
        pending.get(message.id)?.(message.installed.filter((index): index is number => Number.isSafeInteger(index) && index >= 0));
      }
      return true;
    },
    dispose(): void { for (const finish of pending.values()) finish([]); },
  };
}

/** Asks the main thread's font face loader for a face; a missing or late reply resolves null. */
export function createCommandFontFaceLoader(send: (request: FontFaceLoadRequest) => void) {
  let nextId = 0;
  const pending = new Map<number, {
    finish(bytes: ArrayBuffer | null, face?: Omit<DefaultFontFace, 'bytes'>): void;
    retry?: () => void;
  }>();
  return {
    load(request: FontFaceLookup, retryFace?: () => void): Promise<DefaultFontFace | null> {
      return new Promise((resolve) => {
        const id = ++nextId;
        const timer = setTimeout(() => finish(null), 5000);
        const finish = (bytes: ArrayBuffer | null, face?: Omit<DefaultFontFace, 'bytes'>) => {
          if (!pending.delete(id)) return;
          clearTimeout(timer);
          const { family, bold, italic } = request;
          resolve(bytes ? { family, bold, italic, ...face, bytes } : null);
        };
        pending.set(id, { finish, retry: retryFace });
        try { send({ ...request, id }); }
        catch { finish(null); }
      });
    },
    receive(message: unknown): boolean {
      if (!message || typeof message !== 'object' || !('kind' in message) || message.kind !== 'pptx-font-face') return false;
      if ('id' in message && typeof message.id === 'number') {
        const request = pending.get(message.id);
        if ('retry' in message && message.retry === true) { request?.retry?.(); return true; }
        const face = 'face' in message ? message.face as Partial<Omit<DefaultFontFace, 'bytes'>> | null : undefined;
        const metadata = typeof face?.family === 'string' && typeof face.bold === 'boolean' && typeof face.italic === 'boolean'
          ? { family: face.family, bold: face.bold, italic: face.italic,
            ...(face.kind === 'coverage' && { kind: face.kind }), ...(face.ownWeight === true && { ownWeight: true }),
            ...(typeof face.paintFamily === 'string' && { paintFamily: face.paintFamily }) }
          : undefined;
        request?.finish('bytes' in message && message.bytes instanceof ArrayBuffer &&
          message.bytes.byteLength && message.bytes.byteLength <= HOST_FONT_MAX_BYTES ? message.bytes : null, metadata);
      }
      return true;
    },
    dispose(): void { for (const { finish } of pending.values()) finish(null); },
  };
}
