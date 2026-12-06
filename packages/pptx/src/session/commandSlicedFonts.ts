import { PngExportError } from '../../../../shared/office-session/pngExportError';
import { slicedFacesSupported as browserSupportsSlicedFaces } from '../../../../shared/office-session/render/pptxSlicedFonts';
import { createSlicedCoverage, WHOLE_FONT_REVISION as WHOLE, type SlicedCoverageEntry } from '../../../../shared/office-session/slicedCoverage';
import { isImplicitFontCdnError, reportImplicitCdnFailure, type FontCdnReporter } from '../../../../shared/fontCdnDiagnostics';
import type { PaintFontCoverage } from '../render/canvas';

/** What the session needs from a progressive face. */
export interface SlicedFontFace {
  readonly revision: number;
  bytes(): ArrayBuffer;
  ensureText(text: string): Promise<number>;
  prefetch(text: string): void;
  chunksOf(text: string): number[];
  loadedChunks(): ReadonlySet<number>;
}

interface ExportFaceHandle {
  replaceExportFace(family: string, bytes: Uint8Array, keep?: (face: { id: number; bold?: boolean; italic?: boolean }) => boolean): void;
}

/** A face's drawable bytes for a realm that keeps its own copy; `bytes` is absent when `have` is still current. */
export interface SlicedFontRead {
  revision: number;
  bytes?: ArrayBuffer;
}

const FILL_BATCH = 48;
const FILL_QUIET_MS = 300;
const FILL_DELAY_MS = 1000;

/**
 * Sliced faces are verified in Chromium and Firefox. Safari, iOS browsers (all WebKit) and unknown engines
 * use whole faces.
 */
export function slicedFacesSupported(userAgent?: string): boolean {
  return browserSupportsSlicedFaces(userAgent);
}

type WholeFaceLoader = (() => Promise<ArrayBuffer>) & {
  slices?: { loadWholeForExport?: () => Promise<ArrayBuffer> };
  reportCdnFailure?: FontCdnReporter;
};

interface Entry {
  family: string;
  face: SlicedFontFace;
  revisions: SlicedCoverageEntry;
  whole: WholeFaceLoader;
}

const keyOf = (family: string) => family.trim().toLowerCase();
const styleOf = (bold: boolean, italic: boolean) => `${bold ? 1 : 0}|${italic ? 1 : 0}`;
const workerFonts = () => (globalThis as typeof globalThis & { fonts?: FontFaceSet }).fonts;

/**
 * The sliced faces of one session. A paint prepares its text first: the chunks it needs load, and when that
 * changed the face a new revision is installed under its own family name, because a canvas in a worker never sees
 * a replaced face under the same family. If a chunk cannot load the whole face takes over, so no glyph draws blank.
 */
export function createSlicedFontFaces(quietMs = FILL_QUIET_MS) {
  const entries = new Map<string, Entry>();
  const retired = new Map<string, { entry: Entry; hostFaces: number[] }>();
  const plain = new Map<string, Set<string>>();
  let disposed = false;
  const revisions = createSlicedCoverage({
    fontSet: workerFonts,
    revisionFamily: (family, revision) => revision === WHOLE ? `${family} whole` : `${family} r${revision}`,
    revisionLifetime: 'caller',
    canInstall: (key) => !disposed && entries.has(key),
  });
  let lastPaint = -Infinity;
  let fillTimer: ReturnType<typeof setTimeout> | undefined;
  const now = () => (globalThis as { performance?: { now(): number } }).performance?.now() ?? Date.now();
  const quiet = async () => {
    while (!disposed && now() - lastPaint < quietMs) await new Promise((resolve) => setTimeout(resolve, quietMs));
  };

  const replacementBytes = (entry: Entry) => entry.revisions.loadWhole().catch((error: unknown) => {
    if (isImplicitFontCdnError(error)) (entry.whole.reportCdnFailure ?? reportImplicitCdnFailure)(error);
    throw error;
  });
  async function present(entry: Entry, text: string): Promise<string | undefined> {
    try {
      await entry.face.ensureText(text);
    } catch (error) {
      if (isImplicitFontCdnError(error)) return;
      let bytes: ArrayBuffer;
      try { bytes = await replacementBytes(entry); } catch { return; }
      try { return await entry.revisions.installWhole(bytes); } catch { return; }
    }
    try { return await entry.revisions.publish(entry.face); } catch { return; }
  }

  const coverage: PaintFontCoverage = {
    async prepare(family, text) {
      const entry = entries.get(keyOf(family));
      if (!entry || disposed) return family;
      lastPaint = now();
      const covered = entry.revisions.coveredFamily(entry.face, text);
      if (covered !== undefined) return covered;
      const drawn = await present(entry, text);
      return drawn === undefined || drawn === entry.family ? family : drawn;
    },
    latest(family) {
      const entry = entries.get(keyOf(family));
      return entry?.revisions.latest()?.family;
    },
    covers: (family, bold, italic) => !plain.get(keyOf(family))?.has(styleOf(bold, italic)),
  };

  const fill = (text: string) => revisions.fill(text, entries.values(), quiet, FILL_BATCH);

  /** The complete bytes of `family` if they have already loaded. */
  function loadedWhole(family: string): ArrayBuffer | undefined {
    return (entries.get(keyOf(family)) ?? retired.get(keyOf(family))?.entry)?.revisions.loadedWhole();
  }

  /** Every sliced family with its complete bytes, for paints that do not prepare their text. Rejects if one cannot load. */
  function wholeFaces(names: readonly string[]): Promise<{ family: string; bytes: ArrayBuffer }[]> {
    return Promise.all(names.flatMap((family) => {
      const entry = entries.get(keyOf(family)) ?? retired.get(keyOf(family))?.entry;
      if (!entry) return [];
      return [entry.revisions.loadWhole().then((bytes) => ({ family: entry.family, bytes: bytes.slice(0) }), (error: unknown) => {
        const reason = error instanceof Error ? error.message : String(error);
        throw new PngExportError('font-unavailable', `${entry.family} could not load: ${reason}`);
      })];
    }));
  }

  /** Whether an export keeps this face of `family`: a host's, or a style that loaded whole. */
  function keepsExportFace(family: string, face: { id: number; bold?: boolean; italic?: boolean }): boolean {
    return retired.get(keyOf(family))?.hostFaces.includes(face.id) === true ||
      plain.get(keyOf(family))?.has(styleOf(face.bold === true, face.italic === true)) === true;
  }

  const families = () => [...entries.values()].map((entry) => entry.family);
  const exportFamilies = () => [...entries.values(), ...[...retired.values()].map(({ entry }) => entry)].map((entry) => entry.family);
  const plainStyles = (): string[] => [...entries.keys()].flatMap((key) => [...plain.get(key) ?? []].map((style) => `${key}|${style}`));

  return {
    coverage,
    fill,
    loadedWhole,
    wholeFaces,
    keepsExportFace,
    families,
    exportFamilies,
    plainStyles,
    supported: () => slicedFacesSupported(),
    /** What an acknowledgement carries, so a realm that paints too knows which families are sliced. */
    ack: () => ({ slicedFamilies: families(), slicedPlainStyles: plainStyles() }),
    /** Fills from `read` a moment after fonts land, once for any number of calls. */
    scheduleFill(read: () => string | undefined): void {
      if (fillTimer !== undefined || disposed || !entries.size) return;
      fillTimer = setTimeout(() => {
        fillTimer = undefined;
        if (disposed) return;
        try {
          const text = read();
          if (text !== undefined) void fill(text).catch(() => {});
        } catch {}
      }, FILL_DELAY_MS);
    },
    /** Upgrades a face that registered after its family's whole bytes loaded, whatever the ordering. */
    upgradeRegistered(handle: ExportFaceHandle, family: string): void {
      const whole = loadedWhole(family);
      if (whole) handle.replaceExportFace(family, new Uint8Array(whole), (kept) => keepsExportFace(family, kept));
    },
    /** Gives export whole faces by font id, and by family for text measured with browser fonts. Rejects if one cannot load. */
    async completeExport(handle: ExportFaceHandle) {
      const complete = new Set<string>();
      const byFamily: { family: string; bold: boolean; italic: boolean; bytes: Uint8Array }[] = [];
      for (;;) {
        const missing = exportFamilies().filter((family) => !complete.has(family));
        if (!missing.length) return byFamily;
        for (const { family, bytes } of await wholeFaces(missing)) {
          const whole = new Uint8Array(bytes);
          handle.replaceExportFace(family, whole, (face) => keepsExportFace(family, face));
          if (entries.has(keyOf(family))) byFamily.push({ family, bold: false, italic: false, bytes: whole });
        }
        for (const family of missing) complete.add(family);
      }
    },
    /** Whole faces of the families `have` lacks; one that cannot load is left out. */
    async wholeFonts(have: unknown) {
      const known = new Set(Array.isArray(have) ? have : []);
      const faces = await Promise.all(families().filter((family) => !known.has(family)).map(async (family) => {
        const entry = entries.get(keyOf(family));
        const bytes = await (entry ? replacementBytes(entry).then((whole) => whole.slice(0)) : undefined)?.catch(() => undefined);
        return bytes ? { family, bold: false, italic: false, bytes, kind: 'coverage' as const } : undefined;
      }));
      return faces.filter((face): face is NonNullable<typeof face> => face !== undefined);
    },
    add(family: string, face: SlicedFontFace, whole: () => Promise<ArrayBuffer>): void {
      const key = keyOf(family);
      if (disposed || entries.has(key)) return;
      const loader: WholeFaceLoader = whole;
      const entry = revisions.add(key, family, () => loader.slices?.loadWholeForExport?.() ?? loader());
      if (entry) entries.set(key, { family, face, whole, revisions: entry });
    },
    has: (family: string) => entries.has(keyOf(family)),
    prefetch(text: string): void { for (const entry of entries.values()) entry.face.prefetch(text); },
    /** The face with `text` loaded, for a realm that keeps its own copy at revision `have`. */
    read(family: string, text: string, have: number | null): Promise<SlicedFontRead | undefined> {
      const entry = entries.get(keyOf(family));
      if (!entry || disposed) return Promise.resolve(undefined);
      lastPaint = now();
      return (async () => {
        if (!entry.revisions.loadedWhole()) {
          try {
            const revision = await entry.face.ensureText(text);
            return revision === have ? { revision } : { revision, bytes: entry.face.bytes() };
          } catch (error) {
            if (isImplicitFontCdnError(error)) return undefined;
          }
        }
        const bytes = await replacementBytes(entry).catch((error: unknown) => {
          if (!isImplicitFontCdnError(error)) throw error;
        });
        if (!bytes) return undefined;
        return have === WHOLE ? { revision: WHOLE } : { revision: WHOLE, bytes: bytes.slice(0) };
      })();
    },
    /** The complete face, for paints that cannot wait on coverage. */
    whole(family: string): Promise<ArrayBuffer> | undefined {
      const entry = entries.get(keyOf(family));
      return entry && replacementBytes(entry).then((bytes) => bytes.slice(0));
    },
    /** Records a style of `family` that loaded as its own whole face, so it draws under its own name. */
    plain(family: string, bold: boolean, italic: boolean): void {
      const styles = plain.get(keyOf(family)) ?? new Set<string>();
      styles.add(styleOf(bold, italic));
      plain.set(keyOf(family), styles);
    },
    /** Stops slicing a family a host registered a face for; its older faces still need whole bytes to export. */
    forget(family: string, fontId: number): void {
      const key = keyOf(family);
      const replaced = retired.get(key);
      if (replaced) { replaced.hostFaces.push(fontId); return; }
      const entry = entries.get(key);
      if (!entry) return;
      entries.delete(key);
      retired.set(key, { entry, hostFaces: [fontId] });
      revisions.forget(key, workerFonts());
    },
    dispose(): void {
      disposed = true;
      if (fillTimer !== undefined) clearTimeout(fillTimer);
      revisions.dispose();
      entries.clear();
      retired.clear();
      plain.clear();
    },
  };
}
