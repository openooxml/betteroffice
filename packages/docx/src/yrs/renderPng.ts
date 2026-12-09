import { fontCdnCacheKey, pngFontCdnCacheKey } from '../../../../shared/office-session/fontCdnRuntime';
import { buildResidentRegionLayoutRequest, computeLayout, documentRenderEnv } from '../editor/computeLayout';
import { createRustMeasureSource, type BundledFontProvider, type ResidentFontRequirement } from '../layout/measure';
import { resolveCompleteFontSelection } from '../layout/measure/defaultFontProvider';
import type { BundledFontLoader, EmbeddedFaceInput } from '../layout/measure/fontRegistry';
import { fontUnavailable, pngPage, pngScale, type DocxPngFontFace, type DocxPngOptions, type DocxPngTarget } from '../layout/render/png';
import { openPagedDisplay } from '../layout/render/rustDisplayList';
import { extractEmbeddedFontFaces } from '../utils';
import { decodeFontFace } from '../wasm/fontDecoder';
import { engineKind, renderPng as renderEnginePng } from '../wasm/enginePng';
import { faceLoadFailure, recordProviderFaceLoads, untilAborted } from '../wasm/enginePngFonts';
import { createYrsSession, type YrsSession } from './index';
import { sessionMediaSources, sessionSourcePackage } from './sessionInternals';

const IDLE_RELEASE_MS = 30_000;
const exportFontRuntime = { decoder: decodeFontFace, strict: true };

interface Held {
  version: string;
  fontCdn: string;
  fonts: ReadonlyArray<DocxPngFontFace> | undefined;
  fontProvider: BundledFontProvider | undefined;
  laidOut: Promise<{ copy: YrsSession; display: ReturnType<typeof openPagedDisplay>; fontChains: Record<string, number[]> }>;
  users: number;
  stale: boolean;
}

function appFaces(fonts: ReadonlyArray<DocxPngFontFace> | undefined): EmbeddedFaceInput[] {
  return (fonts ?? []).map((face) => ({
    family: face.family, weight: face.bold ? 'bold' : 'normal', style: face.italic ? 'italic' : 'normal',
    data: face.bytes.slice().buffer as ArrayBuffer, subsetted: false,
  }));
}

function watchMissingFontPack(provider: BundledFontProvider, report: (error: Error) => void): BundledFontProvider {
  const loaders = new WeakMap<BundledFontLoader, BundledFontLoader>();
  const watch = (load: () => Promise<ArrayBuffer>) => async () => {
    try { return await load(); }
    catch (error) {
      if (error instanceof Error && 'code' in error && error.code === 'MissingFontPack') report(error);
      throw error;
    }
  };
  const wrap = (loader: BundledFontLoader | undefined) => {
    if (!loader) return undefined;
    let wrapped = loaders.get(loader);
    if (!wrapped) {
      wrapped = Object.assign(watch(loader), loader);
      if (loader.readOnlyBytes) wrapped.readOnlyBytes = watch(() => loader.readOnlyBytes!());
      loaders.set(loader, wrapped);
    }
    return wrapped;
  };
  const { resolveFamily, resolveScriptFallback, resolveGlyphFallback, resolveBaseLatin, resolveLastResort } = provider;
  return {
    resolve: (...args) => wrap(provider.resolve(...args)),
    ...(resolveFamily && { resolveFamily: (...args: Parameters<typeof resolveFamily>) => wrap(resolveFamily.apply(provider, args)) }),
    ...(resolveScriptFallback && { resolveScriptFallback: (...args: Parameters<typeof resolveScriptFallback>) => wrap(resolveScriptFallback.apply(provider, args)) }),
    ...(resolveGlyphFallback && { resolveGlyphFallback: (...args: Parameters<typeof resolveGlyphFallback>) => wrap(resolveGlyphFallback.apply(provider, args)) }),
    ...(resolveBaseLatin && { resolveBaseLatin: (...args: Parameters<typeof resolveBaseLatin>) => wrap(resolveBaseLatin.apply(provider, args)) }),
    ...(resolveLastResort && { resolveLastResort: (...args: Parameters<typeof resolveLastResort>) => wrap(resolveLastResort.apply(provider, args)) }),
  };
}

/**
 * Lays a replica of `session` out once per version with the editor's chain and
 * draws its pages. The replica opens from the session's own state, so it holds
 * the model the session has, and the session's retained layout stays untouched.
 */
export function createPngExporter(session: YrsSession) {
  let held: Held | undefined;
  let idle: ReturnType<typeof setTimeout> | undefined;
  let alive = true;

  const assertAlive = () => { if (!alive) throw new Error('YrsSession is destroyed'); };
  const free = (entry: Held) => { void entry.laidOut.then(({ copy }) => copy.destroy(), () => {}); };
  const release = () => {
    if (idle !== undefined) clearTimeout(idle);
    idle = undefined;
    if (!held) return;
    held.stale = true;
    if (held.users === 0) free(held);
    held = undefined;
  };

  async function layOut(state: Uint8Array, metadata: Uint8Array, media: string, source: ArrayBuffer, fonts: Held['fonts'], fontProvider: Held['fontProvider']): Promise<Held['laidOut'] extends Promise<infer T> ? T : never> {
    const copy = await createYrsSession();
    try {
      const bytes = new Uint8Array(source);
      const host = copy.openDocx(bytes, false, { mediaTokens: true });
      copy.bootstrapPeer(state, metadata, bytes, host, { mediaTokens: true });
      if (media) copy.loadMediaSources(media);
      copy.rebuildMediaSources();
      const document = copy.materializeDocx();
      if (!document) throw new Error('renderPng needs a session opened from DOCX bytes');
      const complete = fontProvider ? undefined : await resolveCompleteFontSelection(exportFontRuntime);
      const recorded = complete?.provider && !complete.configured
        ? await recordProviderFaceLoads(complete.provider, fonts) : undefined;
      const provider = fontProvider ?? complete?.provider;
      let missing: Error | undefined;
      const bundled = recorded?.provider ?? (provider && watchMissingFontPack(provider, error => { missing ??= error; }));
      const rejectFailedLoads = async () => {
        if (missing) throw missing;
        if (!recorded) return;
        await recorded.settled();
        const failed = faceLoadFailure(recorded.failures);
        if (failed) throw failed;
      };
      const measure = createRustMeasureSource({ engine: copy, bundled, baseLatinStandIn: engineKind !== 'native' });
      measure.setCompat(document.package.settings?.compatibilityFlags);
      measure.setEmbeddedFaces(await extractEmbeddedFontFaces(document), appFaces(fonts));
      const renderEnv = documentRenderEnv(document);
      const request = buildResidentRegionLayoutRequest(document, 0, renderEnv);
      const requirements = JSON.parse(copy.layoutFontRequirementsJson(JSON.stringify(request))) as ResidentFontRequirement[];
      await measure.prepareFontRequirements(requirements);
      await rejectFailedLoads();
      const measurement = measure.measurementConfigForRequirements(requirements);
      if (!measurement) throw fontUnavailable('The fonts this document lays out with could not be loaded. Install @betteroffice/fonts, or pass them in `fonts`.');
      computeLayout({ document, pageGap: 0, session: copy, renderEnv, measurement });
      await rejectFailedLoads();
      return { copy, display: openPagedDisplay(copy, measurement.fontChains), fontChains: measurement.fontChains ?? {} };
    } catch (error) {
      try { copy.destroy(); } catch { /* the layout failure is the one to report */ }
      throw error;
    }
  }

  function current(fonts: Held['fonts'], fontProvider: Held['fontProvider'], fontCdn: string): Held {
    const version = session.version();
    if (held && held.version === version && held.fonts === fonts && held.fontProvider === fontProvider &&
      held.fontCdn === fontCdn) return held;
    release();
    const source = (engineKind === 'native' ? sessionSourcePackage(session)?.buffer : undefined) ?? session.materializeDocx()?.originalBuffer;
    if (!source) throw new Error('renderPng needs a session opened from DOCX bytes');
    const entry: Held = {
      version, fontCdn, fonts, fontProvider, users: 0, stale: false,
      laidOut: layOut(session.encodeState(), session.encodePeerMetadata(), sessionMediaSources(session), source, fonts, fontProvider),
    };
    entry.laidOut.catch(() => { if (held === entry) held = undefined; });
    held = entry;
    return entry;
  }

  return {
    async render(target: DocxPngTarget, options: DocxPngOptions = {}): Promise<Uint8Array> {
      assertAlive();
      const index = pngPage(target);
      pngScale(options.scale);
      options.signal?.throwIfAborted();
      const fontCdn = options.fontProvider ? fontCdnCacheKey() : await untilAborted(pngFontCdnCacheKey(), options.signal);
      assertAlive();
      const entry = current(options.fonts, options.fontProvider, fontCdn);
      entry.users++;
      if (idle !== undefined) clearTimeout(idle);
      idle = undefined;
      try {
        const { copy, display, fontChains } = await untilAborted(entry.laidOut, options.signal);
        assertAlive();
        const page = display.page(index);
        if (!page) throw new RangeError(`page index ${index} out of range for ${display.pageCount} page(s)`);
        const bytes = await renderEnginePng({
          displayList: display.displayList, fontChains, page, session: copy,
          outlineGlyph: (fontId, glyphId, syntheticBold) =>
            copy.outlineGlyphJson(fontId, glyphId, syntheticBold),
          media: (token) => copy.mediaSource(token),
        }, options);
        assertAlive();
        return bytes;
      } finally {
        entry.users--;
        if (entry.stale && entry.users === 0) free(entry);
        if (held === entry && entry.users === 0 && alive) {
          idle = setTimeout(release, IDLE_RELEASE_MS);
          (idle as { unref?: () => void }).unref?.();
        }
      }
    },
    dispose() { alive = false; release(); },
  };
}

