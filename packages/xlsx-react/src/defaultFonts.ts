import { fontCdnCacheKey, getFontCdnConfiguration, getPageRemoteFontProvider } from '../../../shared/office-session/fontCdnRuntime';
import { isImplicitFontCdnError, reportImplicitCdnFailure } from '../../../shared/fontCdnDiagnostics';
import { importFonts } from '../../../shared/office-session/fontModules';
import { nonCjkScriptUnicodeRange } from '../../../shared/office-session/textScripts';
import { runPieces } from '../../../shared/office-session/xlsxTextRuns';
import { sheetFonts } from '../../xlsx/src/render/png';
import type { PngFontFace } from '../../../shared/office-session/pngFonts';
import type { SessionFailure } from '../../../shared/office-session/types';
import {
  cellFontKey, cellScriptFamilies, cellScriptFontKey, cellScriptFontRequests,
  type CellScriptCache, type ScriptFontDisplayList,
} from '../../../shared/office-session/xlsxScriptFonts';
import { PngExportError, type DisplayList, type WorkbookSession, type XlsxFontFace, type XlsxPngFont } from '@betteroffice/xlsx';
import {
  FontOptionsError, toFontWorkerOptions,
  type BundledFontFace, type BundledFontScript, type FontEnvironment, type FontPack, type FontProvider,
} from '@betteroffice/fonts';
import type { RemoteFontProvider } from '@betteroffice/fonts/remote';
import type { FontFaceLoader } from '../../../shared/fontFaceRequest';

export const xlsxDefaultFontManager = {
  load: importFonts,
  loadRemote: () => import('@betteroffice/fonts/remote'),
  prepare: prepareFonts,
};

function workbookFaceKey(family: string, bold: boolean, italic: boolean): string {
  const name = family.replace(/^[\p{White_Space}\uFEFF]+|[\p{White_Space}\uFEFF]+$/gu, '').normalize('NFC')
    .replace(/[A-Z]/g, (letter) => letter.toLowerCase());
  return `${name}|${bold}|${italic}`;
}

function inPacks(face: BundledFontFace | undefined, packs: readonly FontPack[] | undefined): face is BundledFontFace {
  if (!face) return false;
  if (!packs) return true;
  const script = face.script;
  return packs.includes(script?.startsWith('cjk-') ? 'cjk'
    : script && script !== 'arabic' && script !== 'hebrew' ? 'intl' : 'latin');
}

type FontModule = Awaited<ReturnType<typeof importFonts>>;

function bundledFace(
  fonts: FontModule, packs: readonly FontPack[] | undefined, family: string, bold: boolean, italic: boolean,
) {
  const metric = fonts.resolveMetricCompatFace(family, bold, italic);
  if (inPacks(metric, packs)) return { face: metric, metric: true };
  const direct = fonts.resolveBundledFamilyFace(family, bold, italic);
  return inPacks(direct, packs) ? { face: direct, metric: false } : undefined;
}

interface RemoteTask {
  done: Promise<{ success: boolean; partial: boolean; faces?: FontFace[] }>;
  owners: Set<symbol>;
  controller: AbortController;
}

interface SubstituteFace {
  key: string;
  weight: number;
  style: string;
}

const remoteFaces = new Map<string, RemoteTask>();
const loadedRemoteFaces = new WeakSet<FontFace>();
const editorFaces = new WeakSet<FontFace>();
let remoteFontSet: FontFaceSet | undefined;
/** Last resort faces the editor registered, with their registration key: never a host's or the machine's own font. */
const substituteFaces = new WeakMap<FontFace, SubstituteFace>();
const substituteFamilies = new Set<string>();
const localFontAvailability = new Map<string, boolean>();
const LATIN_FONT_SAMPLE = 'mmmmmmmmmmwwwwwlliI0O&@';
const LOCAL_FONT_SAMPLES = [
  LATIN_FONT_SAMPLE, '日本語', 'العربية', 'עברית', 'Кириллица', 'ภาษาไทย',
  'Ελληνικά', '한글', 'नमस्ते', 'বাংলা', 'தமிழ்', 'ქართული', 'Հայերեն', 'አማርኛ',
];
/** The live painters drawing with each substitute registration, by its key. */
const substituteHolders = new Map<string, Set<symbol>>();
/** Substitutes a remote face replaces once their last holder is disposed, by registration key. */
const heldRemovals = new Map<string, { face: FontFace; fontSet: FontFaceSet }>();
/** Each live painter's repaint, for a face another painter removed. */
const liveRepaints = new Set<() => void>();

function installedLocally(family: string, samples: readonly string[] = [LATIN_FONT_SAMPLE]): boolean {
  let context: CanvasRenderingContext2D | null = null;
  try { context = document.createElement('canvas').getContext('2d'); } catch {}
  if (!context) return false;
  const canvasContext = context;
  const quotedFamily = `"${family.replace(/[\u0000-\u001f\u007f"\\]/g, (character) =>
    character === '"' || character === '\\' ? `\\${character}` : `\\${character.charCodeAt(0).toString(16)} `)}"`;
  return (['monospace', 'serif', 'sans-serif'] as const).some((generic) => {
    canvasContext.font = `72px ${generic}`;
    const fallback = samples.map((sample) => canvasContext.measureText(sample).width);
    canvasContext.font = `72px ${quotedFamily}, ${generic}`;
    return samples.some((sample, index) => canvasContext.measureText(sample).width !== fallback[index]);
  });
}

function installedLocallyForSubstitute(family: string): boolean {
  const key = family.toLowerCase();
  const cached = localFontAvailability.get(key);
  if (cached !== undefined) return cached;
  const installed = installedLocally(family, LOCAL_FONT_SAMPLES);
  if (installed) localFontAvailability.set(key, installed);
  return installed;
}

function facesOf(fontSet: FontFaceSet, family: string): FontFace[] {
  const wanted = family.toLowerCase();
  return typeof (fontSet as Partial<Iterable<FontFace>>)[Symbol.iterator] === 'function'
    ? [...(fontSet as unknown as Iterable<FontFace>)].filter((face) => face.family.replace(/^(['"])(.*)\1$/, '$2').toLowerCase() === wanted)
    : [];
}

function blocksSubstitute(faces: readonly FontFace[], weight: number, style: string): boolean {
  return faces.some((face) => {
    if (substituteFaces.has(face)) return false;
    if (!loadedRemoteFaces.has(face)) return true;
    if (face.style !== style) return false;
    const [start, end = start] = String(face.weight).trim().split(/\s+/)
      .map((value) => value === 'normal' ? 400 : value === 'bold' ? 700 : Number(value));
    return weight >= Math.min(start, end) && weight <= Math.max(start, end);
  });
}

function providedElsewhere(fontSet: FontFaceSet, family: string, isRemote: (face: FontFace) => boolean): boolean {
  const registered = facesOf(fontSet, family);
  const own = registered.filter((face) => !substituteFaces.has(face));
  if (own.length > 0) return own.some((face) => !isRemote(face));
  // a family the editor substituted was not installed when it was substituted.
  return registered.length === 0 && installedLocally(family);
}

function releaseRemote(key: string, task: RemoteTask, owner: symbol): void {
  task.owners.delete(owner);
  if (task.owners.size > 0) return;
  task.controller.abort();
  if (remoteFaces.get(key) === task) remoteFaces.delete(key);
}

async function loadRemoteFace(
  fontFamily: string, bold: boolean, italic: boolean, provider: RemoteFontProvider, owner: symbol,
  held: Map<string, RemoteTask>, isLive: () => boolean, text: string,
  onFace?: (face: FontFace) => void,
): Promise<{ success: boolean; partial: boolean }> {
  const fontSet = document.fonts;
  if (remoteFontSet !== fontSet) {
    for (const task of remoteFaces.values()) task.controller.abort();
    remoteFaces.clear();
    remoteFontSet = fontSet;
  }
  const key = JSON.stringify([provider, fontFamily.trim().toLowerCase(), bold, italic, text]);
  let task = remoteFaces.get(key);
  if (!task) {
    const controller = new AbortController();
    const done = (async () => {
      const remote = await xlsxDefaultFontManager.loadRemote();
      controller.signal.throwIfAborted();
      if (!remote.resolveWordFamilySubstitute(fontFamily)?.remote) return { success: false, partial: false };
      if (providedElsewhere(fontSet, fontFamily.trim(), (face) => remote.isRemoteFontFace?.(face) ?? false)) {
        return { success: false, partial: false };
      }
      const weight = bold ? 700 : 400;
      const style = italic ? 'italic' : 'normal';
      const faces = await remote.loadRemoteFontFaces(fontFamily, fontFamily, { weight, style }, fontSet,
        { provider, signal: controller.signal, text });
      for (const face of faces) {
        loadedRemoteFaces.add(face);
        editorFaces.add(face);
      }
      // a look-alike without this style serves its regular face, which a substitute of this style would hide.
      if (faces.length > 0 && !faces.some((face) => Number(face.weight) === weight && face.style === style)) {
        for (const face of facesOf(fontSet, fontFamily.trim())) {
          const substitute = substituteFaces.get(face);
          if (!substitute || substitute.weight !== weight || substitute.style !== style) continue;
          // an editor with remote fonts off still draws with it, and its painter counts it as loaded.
          if (substituteHolders.get(substitute.key)?.size) {
            heldRemovals.set(substitute.key, { face, fontSet });
            continue;
          }
          fontSet.delete(face);
          registeredFaces.delete(substitute.key);
        }
      }
      return { success: true, partial: false, faces };
    })().catch((error: unknown) => {
      const faces = (error as { faces?: FontFace[] } | null)?.faces;
      if (!Array.isArray(faces)) return { success: false, partial: false };
      for (const face of faces) {
        loadedRemoteFaces.add(face);
        editorFaces.add(face);
      }
      return { success: false, partial: faces.length > 0, faces };
    });
    const created: RemoteTask = { done, owners: new Set(), controller };
    task = created;
    remoteFaces.set(key, created);
    void done.then(() => { if (remoteFaces.get(key) === created) remoteFaces.delete(key); });
  }
  const current = task;
  current.owners.add(owner);
  held.set(key, current);
  try {
    const { success, partial, faces } = await current.done;
    const live = isLive();
    if (live && onFace) faces?.forEach(onFace);
    return { success: success && live, partial: partial && live };
  } finally {
    if (held.get(key) === current) held.delete(key);
    current.owners.delete(owner);
  }
}

const PRELOAD_MAX_BYTES = 1.5 * 1024 * 1024;
const HOST_FONT_MAX_BYTES = 64 * 1024 * 1024;
const HOST_FONT_TIMEOUT_MS = 5000;
const SCRIPT_FACE_RETRY_MS = 60_000;
const scriptFiles = new Map<string, Promise<ArrayBuffer> | number>();
const registeredFaces = new Map<string, Promise<boolean>>();
const pendingFaces = new Map<string, Set<symbol>>();
const sharedFaces = new Map<string, FontFace>();
const faceHolders = new WeakMap<FontFace, Set<symbol>>();
let activeFontSet: FontFaceSet | undefined;

function scriptFileCoolingDown(key: string): boolean {
  const retryAfter = scriptFiles.get(key);
  return typeof retryAfter === 'number' && Date.now() < retryAfter;
}

function loadScriptFile(key: string, load: () => Promise<ArrayBuffer>, isDisposed: () => boolean): Promise<ArrayBuffer> {
  const current = scriptFiles.get(key);
  if (current && typeof current !== 'number') return current;
  const task = Promise.resolve().then(load);
  scriptFiles.set(key, task);
  void task.then(() => { scriptFiles.delete(key); }, (error: unknown) => {
    const cancelled = error instanceof Error && (error.name === 'AbortError'
      || (error.name === 'SessionFailure' && (error as SessionFailure).code === 'disposed'));
    if (isDisposed() || cancelled) scriptFiles.delete(key);
    else scriptFiles.set(key, Date.now() + SCRIPT_FACE_RETRY_MS);
  });
  return task;
}

interface FrameFontRequest {
  fontFamily: string;
  bold: boolean;
  italic: boolean;
  characters: Set<string>;
  script?: BundledFontScript;
}

interface FrameFontRequests {
  cdn: string;
  faces: Map<string, FrameFontRequest>;
}

function adoptFontSet(fontSet: FontFaceSet): void {
  if (activeFontSet === fontSet) return;
  registeredFaces.clear();
  sharedFaces.clear();
  pendingFaces.clear();
  substituteFamilies.clear();
  localFontAvailability.clear();
  substituteHolders.clear();
  heldRemovals.clear();
  activeFontSet = fontSet;
}

/** Shares one registration of a face key among painters; a failed one is forgotten so the next request retries. */
function shareRegistration(key: string, owners: Set<symbol>, registration: Promise<boolean>): Promise<boolean> {
  pendingFaces.set(key, owners);
  registeredFaces.set(key, registration);
  void registration.then((success) => {
    if (success !== true && registeredFaces.get(key) === registration) registeredFaces.delete(key);
    if (pendingFaces.get(key) === owners) pendingFaces.delete(key);
  });
  return registration;
}

function registerFace(
  family: string, load: () => Promise<ArrayBuffer | null>, descriptors: FontFaceDescriptors,
  fontSet: FontFaceSet, owners: Set<symbol>, byteLength?: number, substitute?: SubstituteFace, added?: Set<FontFace>,
  onAdded?: (bytes: ArrayBuffer, face: FontFace) => void, onError?: (error: unknown) => void,
): Promise<boolean> {
  const current = () => activeFontSet === fontSet && owners.size > 0;
  return (async () => {
    try {
      if (!current()) return false;
      const bytes = await load();
      if (!bytes || (byteLength !== undefined && bytes.byteLength !== byteLength)) return false;
      if (!current()) return false;
      const loaded = await new FontFace(family, bytes, descriptors).load();
      if (!current() || (substitute && blocksSubstitute(
        facesOf(fontSet, family.trim()), substitute.weight, substitute.style,
      ))) return false;
      fontSet.add(loaded);
      editorFaces.add(loaded);
      added?.add(loaded);
      onAdded?.(bytes, loaded);
      if (substitute) {
        substituteFaces.set(loaded, substitute);
        substituteFamilies.add(family.trim().toLowerCase());
      }
      return true;
    } catch (error) {
      if (isImplicitFontCdnError(error)) reportImplicitCdnFailure(error);
      onError?.(error);
      return false;
    }
  })();
}

let nextFontRegistration = 0;

async function prepareFonts(
  environment: FontEnvironment, decoder: WorkbookSession['call']['decodeFontFace'], signal: AbortSignal,
) {
  signal.throwIfAborted();
  const { faces, source, loading } = toFontWorkerOptions(environment);
  const fontSet = document.fonts;
  const added = new Set<FontFace>();
  const owners = new Set([Symbol()]);
  const aliases = new Map<string, string>();
  const packFaces = new Map<string, { bytes: Uint8Array; alias: string; face: NonNullable<PngFontFace['face']> }>();
  const appFaces = new Map<string, XlsxFontFace>();
  const prefix = `bo-xlsx-font-${++nextFontRegistration}`;
  const dispose = () => {
    owners.clear();
    for (const face of added) fontSet.delete(face);
    added.clear();
    aliases.clear();
    appFaces.clear();
    packFaces.clear();
  };
  signal.addEventListener('abort', dispose, { once: true });

  const register = async (label: string, bytes: ArrayBuffer, weight: number, style: string, unicodeRange?: string) => {
    signal.throwIfAborted();
    const alias = `${prefix}-${added.size}`;
    const registered = fontSet && typeof FontFace !== 'undefined' && await registerFace(alias, async () => bytes,
      { weight: String(weight), style, ...(unicodeRange ? { unicodeRange } : {}) },
      fontSet, owners, undefined, undefined, added);
    signal.throwIfAborted();
    if (!registered) throw new FontOptionsError('InvalidFontOptions', `Could not decode font "${label}"`);
    return alias;
  };

  let packs: FontModule | undefined;
  try {
    if (fontSet) adoptFontSet(fontSet);
    for (const { family, bold, italic, key, src, data } of faces) {
      let bytes: ArrayBuffer;
      try {
        signal.throwIfAborted();
        if (src === undefined) bytes = data!;
        else {
          const response = await fetch(src, { signal });
          signal.throwIfAborted();
          if (!response.ok) throw new Error(`HTTP ${response.status}`);
          bytes = await response.arrayBuffer();
        }
      } catch (error) {
        signal.throwIfAborted();
        throw new FontOptionsError('InvalidFontOptions', `Could not load font "${family}": ${error instanceof Error ? error.message : String(error)}`);
      }
      aliases.set(key, await register(family, bytes, bold ? 700 : 400, italic ? 'italic' : 'normal'));
      appFaces.set(key, { family, bold, italic, bytes: new Uint8Array(bytes) });
    }

    if (source.kind === 'bundled' && loading === 'preload' && source.packs.length) {
      packs = await xlsxDefaultFontManager.load();
      for (const face of packs.BUNDLED_FONTS) {
        if (!inPacks(face, source.packs)) continue;
        signal.throwIfAborted();
        let bytes: ArrayBuffer;
        try {
          bytes = await packs.loadBundledFontBytes(face, { baseUrl: source.baseUrl }, { decoder, retain: false, strict: true });
        } catch (error) {
          signal.throwIfAborted();
          if (packs.isMissingFontAddon(error)) continue;
          if (isImplicitFontCdnError(error)) {
            reportImplicitCdnFailure(error);
            if (error.diagnostic.pack !== 'latin') continue;
          }
          throw new FontOptionsError('InvalidFontOptions', `Could not load bundled font "${face.family}": ${error instanceof Error ? error.message : String(error)}`);
        }
        const range = face.script && nonCjkScriptUnicodeRange(face.script);
        packFaces.set(face.file, {
          bytes: new Uint8Array(bytes), alias: await register(face.family, bytes, face.weight, face.style, range),
          face: { bold: face.weight >= 600, italic: face.style === 'italic' },
        });
      }
    }
  } catch (error) {
    dispose();
    signal.removeEventListener('abort', dispose);
    throw error;
  }

  return {
    packFaceFor: (fontFamily: string, bold: boolean, italic: boolean, script?: BundledFontScript) => {
      if (!packs || source.kind !== 'bundled') return;
      const face = script ? packs.resolveScriptFallbackFace(script, bold, italic, fontFamily)
        : bundledFace(packs, source.packs, fontFamily, bold, italic)?.face;
      return face && packFaces.get(face.file);
    },
    appFaceFor: (font: XlsxPngFont) => appFaces.get(workbookFaceKey(font.family, font.bold, font.italic)),
    appFamilyFor: (family: string, bold: boolean, italic: boolean) => aliases.get(workbookFaceKey(family, bold, italic)),
  };
}

function withFaces(list: DisplayList, familyFor: (family: string, bold: boolean, italic: boolean) => string | undefined): DisplayList {
  let changed = false;
  const commands = list.commands.map((command) => {
    if (command.op !== 'text') return command;
    const family = command.chart ? command.fontFamily?.split(',')[0]?.trim().replace(/^(['"])(.*)\1$/, '$2') : command.fontFamily;
    const alias = family && familyFor(family, command.bold === true, command.italic === true);
    const cssFontFamily = alias ? `"${alias}", ${command.chart ? command.fontFamily : 'sans-serif'}` : undefined;
    let runsChanged = false;
    const runs = command.runs?.map((run) => {
      const fontFamily = run.fontFamily ?? family;
      const face = fontFamily && familyFor(fontFamily, run.bold ?? command.bold === true, run.italic ?? command.italic === true);
      if (!face && !alias) return run;
      runsChanged = true;
      return { ...run, fontFamily, cssFontFamily: face ? `"${face}", sans-serif` : undefined };
    });
    if (!alias && !runsChanged) return command;
    changed = true;
    return { ...command, cssFontFamily, ...(runsChanged ? { runs } : {}) };
  });
  return changed ? { ...list, commands } : list;
}

export function createDefaultFontPainter(
  decoder: WorkbookSession['call']['decodeFontFace'] | null | undefined,
  repaint: () => void,
  options: {
    defaultFonts?: boolean; remoteFonts?: RemoteFontProvider; onSettled?: () => void; loadFontFace?: FontFaceLoader;
    source?: FontEnvironment['source']; prepared?: Awaited<ReturnType<typeof prepareFonts>>;
  } = {},
) {
  const owner = Symbol();
  const remoteHeld = new Map<string, RemoteTask>();
  const interests = new Set<Set<symbol>>();
  const loaded = new Set<string>();
  const settled = new Set<string>();
  const pending = new Map<string, Promise<boolean>>();
  const remote = new Set<string>();
  const requested = new Map<string, Set<string>>();
  const attempted = new Map<string, Set<string>>();
  const scriptFamilies = new Map<string, string>();
  const hostMisses = new Set<string>();
  const heldSubstitutes = new Set<string>();
  const heldFaces = new Map<FontFace, { fontSet: FontFaceSet; key?: string }>();
  const selected = options.source;
  const prepared = options.prepared;
  const scopedFaces = new Set<FontFace>();
  const scopedController = selected && new AbortController();
  const resolved = new Map<string, { alias: string; faces: PngFontFace[] }>();
  const remoteRules = new Map<string, Promise<boolean>>();
  const scopedPrefix = selected && `bo-xlsx-source-${++nextFontRegistration}`;
  let nextAlias = 0;
  let scopedFontSet: FontFaceSet | undefined;
  let paintedFonts: XlsxPngFont[] = [];
  let paintedScripts: ReturnType<typeof cellScriptFontRequests> = [];
  let preparationError: Error | undefined;
  let preparing = false;
  const packs = selected?.kind === 'bundled' ? selected.packs : undefined;
  const baseUrl = selected?.kind === 'bundled' ? selected.baseUrl : undefined;
  const repaintForOthers = () => repaint();
  liveRepaints.add(repaintForOthers);
  let disposed = false;
  let changed = false;
  let unsettledPaint = false;
  let lastPainted: FrameFontRequests | undefined;
  let provider: Promise<{
    fonts: Awaited<ReturnType<typeof xlsxDefaultFontManager.load>>;
    source: ReturnType<Awaited<ReturnType<typeof xlsxDefaultFontManager.load>>['createFontProvider']>;
  }> | undefined;

  function holdFace(face: FontFace, fontSet: FontFaceSet, key?: string) {
    let holders = faceHolders.get(face);
    if (!holders) faceHolders.set(face, holders = new Set());
    holders.add(owner);
    heldFaces.set(face, { fontSet, key });
  }

  function sourceFace(request: Omit<FrameFontRequest, 'characters'>) {
    const { fontFamily, bold, italic, script } = request;
    const key = script ? cellScriptFontKey({ script, fontFamily, bold, italic }) : workbookFaceKey(fontFamily, bold, italic);
    let face = resolved.get(key);
    if (!face) resolved.set(key, face = { alias: `${scopedPrefix}-${nextAlias++}`, faces: [] });
    return face;
  }

  function familyFor(family: string, bold: boolean, italic: boolean) {
    const source = resolved.get(workbookFaceKey(family, bold, italic));
    return prepared?.appFamilyFor(family, bold, italic)
      ?? (source?.faces.length ? source.alias : undefined)
      ?? prepared?.packFaceFor(family, bold, italic)?.alias;
  }

  async function registerSourceFace(
    request: Omit<FrameFontRequest, 'characters'>, fontSet: FontFaceSet, load: () => Promise<ArrayBuffer | null>,
    weight: number, style: string, unicodeRange?: string, byteLength?: number,
  ) {
    const face = sourceFace(request);
    const owners = new Set([owner]);
    interests.add(owners);
    scopedFontSet = fontSet;
    try {
      return await registerFace(face.alias, load, { weight: String(weight), style, ...(unicodeRange ? { unicodeRange } : {}) },
      fontSet, owners, byteLength, undefined, scopedFaces, (bytes) => {
        const bold = weight >= 600;
        const italic = style === 'italic';
        face.faces.push({ family: request.fontFamily, bold: request.bold, italic: request.italic, bytes: new Uint8Array(bytes), face: { bold, italic } });
        if (request.script) scriptFamilies.set(cellScriptFontKey({ ...request, script: request.script }), face.alias);
      }, (error) => { if (preparing) preparationError ??= error instanceof Error ? error : new Error(String(error)); });
    } finally {
      interests.delete(owners);
    }
  }

  async function loadScopedRemote(request: FrameFontRequest, fontSet: FontFaceSet, provider: RemoteFontProvider, text?: string) {
    const signal = scopedController!.signal;
    const remote = await xlsxDefaultFontManager.loadRemote();
    signal.throwIfAborted();
    const { fontFamily, bold, italic } = request;
    const registered = facesOf(fontSet, fontFamily.trim());
    if (registered.some((face) => !editorFaces.has(face) && !remote.isRemoteFontFace(face))
      || (!registered.length && installedLocally(fontFamily.trim()))) return false;
    const opts = { provider, signal, text };
    const rules = await remote.remoteFontSlices(fontFamily, { weight: bold ? 700 : 400, style: italic ? 'italic' : 'normal' }, opts);
    signal.throwIfAborted();
    const results = await Promise.all(rules.map((rule) => {
      const key = JSON.stringify([sourceFace(request).alias, rule]);
      let registration = remoteRules.get(key);
      if (!registration) {
        registration = registerSourceFace(request, fontSet, async () => {
          signal.throwIfAborted();
          const [bytes] = await remote.fetchRemoteFontSlices([rule], opts);
          return bytes!;
        }, Number(rule.weight), rule.style, rule.unicodeRange ?? undefined);
        remoteRules.set(key, registration);
        void registration.then((success) => { if (!success) remoteRules.delete(key); });
      }
      return registration;
    }));
    return results.some(Boolean);
  }

  /** Registers the host's face under the cell's own family, ahead of bundled and remote faces. */
  async function loadHostFace(request: FrameFontRequest, load: FontFaceLoader, retryShared = true): Promise<boolean> {
    const { fontFamily, bold, italic } = request;
    const key = JSON.stringify(['host', fontFamily.trim().toLowerCase(), bold, italic]);
    if (hostMisses.has(key) || typeof document === 'undefined' || !document.fonts) return false;
    const fontSet = document.fonts;
    adoptFontSet(fontSet);
    const loadBytes = async () => {
      let timer: ReturnType<typeof setTimeout>;
      const deadline = new Promise<null>((resolve) => { timer = setTimeout(() => resolve(null), HOST_FONT_TIMEOUT_MS); });
      const loading = Promise.resolve().then(() => !disposed ? load({ family: fontFamily, bold, italic }) : null);
      const bytes = await Promise.race([loading, deadline]).catch(() => null).finally(() => clearTimeout(timer));
      if (bytes && bytes.byteLength <= HOST_FONT_MAX_BYTES) return bytes;
      if (!disposed) hostMisses.add(key);
      return null;
    };
    if (selected) return registerSourceFace(request, fontSet, loadBytes, bold ? 700 : 400, italic ? 'italic' : 'normal');
    let registration = registeredFaces.get(key);
    const shared = registration !== undefined;
    let owners = pendingFaces.get(key);
    if (!registration) {
      owners = new Set([owner]);
      registration = shareRegistration(key, owners, registerFace(fontFamily, loadBytes,
        { weight: bold ? '700' : '400', style: italic ? 'italic' : 'normal' }, fontSet, owners,
        undefined, undefined, undefined, (_, face) => sharedFaces.set(key, face)));
    }
    if (owners) {
      owners.add(owner);
      interests.add(owners);
    }
    try {
      const success = await registration;
      const face = success && sharedFaces.get(key);
      if (face && !disposed) holdFace(face, fontSet, key);
      if (!success && shared && retryShared && !disposed) return await loadHostFace(request, load, false);
      if (!success && !disposed) hostMisses.add(key);
      return success;
    } finally {
      if (owners) {
        owners.delete(owner);
        interests.delete(owners);
      }
    }
  }

  async function loadFace(
    request: FrameFontRequest, text: string, onRemote: () => void, onPartial: () => void,
    retryShared = true, maxBytes = Infinity,
  ): Promise<boolean> {
    const { fontFamily, bold, italic, script } = request;
    let owners: Set<symbol> | undefined;
    try {
      if (!script && prepared?.appFamilyFor(fontFamily, bold, italic)) return true;
      if (!script && maxBytes === Infinity && options.loadFontFace && await loadHostFace(request, options.loadFontFace)) return true;
      const preloaded = prepared?.packFaceFor(fontFamily, bold, italic, script);
      if (preloaded) {
        if (script) scriptFamilies.set(cellScriptFontKey({ script, fontFamily, bold, italic }), preloaded.alias);
        return true;
      }
      if (disposed || typeof document === 'undefined' || !document.fonts || selected?.kind === 'backstop') return false;
      const fontSet = document.fonts;
      adoptFontSet(fontSet);
      const loadRemote = async () => {
        const remoteFontProvider = selected?.kind === 'google' ? 'google' : options.remoteFonts ?? getPageRemoteFontProvider() ?? 'bunny';
        if (script || remoteFontProvider === 'off' || maxBytes !== Infinity) return false;
        onRemote();
        if (selected) return loadScopedRemote(request, fontSet, remoteFontProvider, text);
        const { success, partial } = await loadRemoteFace(fontFamily, bold, italic, remoteFontProvider, owner, remoteHeld, () => !disposed, text,
          (face) => holdFace(face, fontSet));
        if (partial) onPartial();
        return success;
      };
      if (selected?.kind === 'google') return await loadRemote();
      if (selected?.kind === 'provider') {
        if (maxBytes !== Infinity) return false;
        const load = script ? selected.provider.resolveScriptFallback(script, bold, italic, fontFamily)
          : providerLoader(selected.provider, fontFamily, bold, italic);
        if (!load) return false;
        return await registerSourceFace(request, fontSet, load, bold ? 700 : 400, italic ? 'italic' : 'normal',
          script && nonCjkScriptUnicodeRange(script));
      }
      if (!provider) {
        const loading = xlsxDefaultFontManager.load().then((fonts) => ({
          fonts, source: fonts.createFontProvider(baseUrl === undefined ? undefined : { baseUrl },
            { ...(decoder ? { decoder, retain: false } : {}), strict: true }),
        }));
        provider = loading;
        void loading.catch(() => { if (provider === loading) provider = undefined; });
      }
      const { fonts, source } = await provider;
      if (disposed || document.fonts !== fontSet) return false;
      const primary = script ? undefined : bundledFace(fonts, packs, fontFamily, bold, italic);
      const scriptFace = script ? fonts.resolveScriptFallbackFace(script, bold, italic, fontFamily) : undefined;
      const bundled = inPacks(scriptFace, packs) ? scriptFace : primary?.face;
      const registered = !bundled && !script && (options.remoteFonts ?? getPageRemoteFontProvider() ?? 'bunny') === 'off'
        ? facesOf(document.fonts, fontFamily.trim()) : undefined;
      // the editor's own substitute makes a family measure as installed, so it does not count.
      const substitute = registered !== undefined
        && !blocksSubstitute(registered, bold ? 700 : 400, italic ? 'italic' : 'normal')
        && (substituteFamilies.has(fontFamily.trim().toLowerCase()) || !installedLocallyForSubstitute(fontFamily.trim()));
      const fallback = substitute ? fonts.resolveLastResortFace(fontFamily, bold, italic, 'word') : undefined;
      const face = bundled ?? (inPacks(fallback, packs) ? fallback : undefined);
      if (!face) return await loadRemote();
      if (face.byteLength > maxBytes) return false;
      const configuration = getFontCdnConfiguration();
      const cdn = fontCdnCacheKey(configuration ?? null);
      if (source.faceUnavailableUntil && await source.faceUnavailableUntil(face) !== undefined) return false;
      if (disposed || document.fonts !== fontSet || cdn !== fontCdnCacheKey()) return false;
      const family = script ? `bo-xlsx-editor-${face.family}` : fontFamily;
      const unicodeRange = script ? nonCjkScriptUnicodeRange(script) : undefined;
      const resolve = () => script ? source.resolveScriptFallback(script, bold, italic, fontFamily)
        : !bundled ? source.resolveLastResort(fontFamily, bold, italic, 'word')
          : !selected || primary?.metric ? source.resolve(fontFamily, bold, italic) ?? source.resolveFamily(fontFamily, bold, italic)
            : source.resolveFamily(fontFamily, bold, italic);
      if (selected) {
        const load = resolve();
        return load ? await registerSourceFace(request, fontSet, load, face.weight, face.style, unicodeRange, face.byteLength) : false;
      }
      const scriptFile = configuration?.baseUrl && !configuration.implicit
        && (script || (face.script && nonCjkScriptUnicodeRange(face.script)))
        ? JSON.stringify([configuration.baseUrl, face.file]) : undefined;
      const key = JSON.stringify([family.trim().toLowerCase(), face.weight, face.style, cdn, unicodeRange]);
      let registration = registeredFaces.get(key);
      const shared = registration !== undefined;
      owners = pendingFaces.get(key);
      if (!registration) {
        if (scriptFile && scriptFileCoolingDown(scriptFile)) return false;
        const load = resolve();
        if (!load) return false;
        owners = new Set([owner]);
        const loadBytes = scriptFile ? () => loadScriptFile(scriptFile, load, () => disposed) : load;
        registration = shareRegistration(key, owners, registerFace(family, loadBytes,
          { weight: String(face.weight), style: face.style, ...(unicodeRange ? { unicodeRange } : {}) },
          fontSet, owners, face.byteLength, !bundled ? { key, weight: face.weight, style: face.style } : undefined,
          undefined, (_, face) => sharedFaces.set(key, face)));
      }
      if (owners) {
        owners.add(owner);
        interests.add(owners);
      }
      const success = await registration;
      const installed = success && sharedFaces.get(key);
      if (installed && !disposed) holdFace(installed, fontSet, key);
      if (!success && shared && retryShared && !disposed && (!scriptFile || !scriptFileCoolingDown(scriptFile))) {
        return await loadFace(request, text, onRemote, onPartial, false, maxBytes);
      }
      if (success && script && !disposed) scriptFamilies.set(cellScriptFontKey({ script, fontFamily, bold, italic }), family);
      if (success && !bundled && !disposed) {
        let holders = substituteHolders.get(key);
        if (!holders) substituteHolders.set(key, holders = new Set());
        holders.add(owner);
        heldSubstitutes.add(key);
      }
      return success;
    } catch (error) {
      if (preparing) preparationError ??= error instanceof Error ? error : new Error(String(error));
      return false;
    }
    finally {
      if (owners) {
        owners.delete(owner);
        interests.delete(owners);
      }
    }
  }

  const inactive = () => disposed || options.defaultFonts === false || selected?.kind === 'backstop' || decoder === undefined
    || typeof document === 'undefined' || typeof FontFace === 'undefined' || !document.fonts;

  function faceKeys(displayList: DisplayList, includeScriptFallbacks = true, frameScripts?: CellScriptCache): FrameFontRequests {
    const cdn = fontCdnCacheKey();
    const faces = new Map<string, FrameFontRequest>();
    const keyOf = selected ? workbookFaceKey : cellFontKey;
    for (const command of displayList.commands) {
      if (command.op !== 'text' || (!selected && (!command.fontFamily || command.chart))) continue;
      const { bold = false, italic = false } = command;
      const fontFamily = command.chart ? command.fontFamily?.split(',')[0]?.trim().replace(/^(['"])(.*)\1$/, '$2') : command.fontFamily;
      if (fontFamily) {
        const key = `${cdn}\0${keyOf(fontFamily, bold, italic)}`;
        let face = faces.get(key);
        if (!face) faces.set(key, face = { fontFamily, bold, italic, characters: new Set() });
        for (const character of command.text ?? '') face.characters.add(character);
        if (command.numberFormat) face.characters.add('#');
        if (command.numberFormat?.general !== undefined) for (const character of '0123456789.-E+') face.characters.add(character);
        for (const part of command.numberFormat?.parts ?? []) for (const character of part.character) face.characters.add(character);
      }
      if (!options.loadFontFace && !selected) continue;
      // Rich-text runs paint in their own family and style (`runPieces`), so request those faces too.
      for (const piece of runPieces(command) ?? []) {
        if (!piece.cmd.fontFamily) continue;
        const run = { fontFamily: piece.cmd.fontFamily, bold: piece.cmd.bold === true, italic: piece.cmd.italic === true };
        const runKey = `${cdn}\0${keyOf(run.fontFamily, run.bold, run.italic)}`;
        let runFace = faces.get(runKey);
        if (!runFace) faces.set(runKey, runFace = { ...run, characters: new Set() });
        for (const character of piece.text) runFace.characters.add(character);
      }
    }
    for (const face of faces.values()) {
      if (['\t', '\n', '\f', '\r'].some((character) => face.characters.has(character))) face.characters.add(' ');
    }
    if (includeScriptFallbacks) {
      for (const request of cellScriptFontRequests(displayList, 'editor', frameScripts)) {
        faces.set(`${cdn}\0${cellScriptFontKey(request)}`, { ...request, characters: new Set() });
      }
    }
    return { cdn, faces };
  }

  function missing(record: Map<string, Set<string>>, key: string, characters: Set<string>): string {
    const known = record.get(key);
    let text = '';
    for (const character of characters) if (!known?.has(character)) text += character;
    return text;
  }

  function isSettled(frame: FrameFontRequests): boolean {
    for (const [key, { characters }] of frame.faces) {
      if (!settled.has(key) || (remote.has(key) && missing(attempted, key, characters))) return false;
    }
    return true;
  }

  async function loadRequests(frame: FrameFontRequests): Promise<void> {
    if (inactive() || frame.cdn !== fontCdnCacheKey()) return;
    const batch: Promise<boolean>[] = [];
    for (const [key, request] of frame.faces) {
      if (pending.has(key)) continue;
      const { characters } = request;
      const ready = loaded.has(key);
      if (ready && !remote.has(key)) continue;
      const text = ready ? missing(requested, key, characters) : [...characters].join('');
      if (ready && !text) continue;
      let partial = false;
      const task = loadFace(request, text, () => { remote.add(key); }, () => { partial = true; }).then((success) => {
        pending.delete(key);
        for (const record of success ? [attempted, requested] : [attempted]) {
          let known = record.get(key);
          if (!known) record.set(key, known = new Set());
          for (const character of text) known.add(character);
        }
        settled.add(key);
        if (success) loaded.add(key);
        if (success || partial) changed = true;
        const current = !disposed && lastPainted?.cdn === fontCdnCacheKey() ? lastPainted : undefined;
        const latest = current && remote.has(key) ? current.faces.get(key) : undefined;
        if (current && latest && missing(attempted, key, latest.characters)) void loadRequests(current).catch(() => {});
        if (!disposed && !pending.size && changed) {
          changed = false;
          unsettledPaint = false;
          repaint();
        } else if (!pending.size && unsettledPaint && current && isSettled(current)) {
          unsettledPaint = false;
          options.onSettled?.();
        }
        return success;
      });
      pending.set(key, task);
      batch.push(task);
    }
    await Promise.all(batch);
  }

  function withScriptFonts(displayList: DisplayList, frameScripts?: CellScriptCache): ScriptFontDisplayList {
    if (selected) displayList = withFaces(displayList, familyFor);
    if (inactive() || !scriptFamilies.size) return displayList;
    const scripts: CellScriptCache = frameScripts ?? new Map();
    return { ...displayList, cellScriptFamilies: (cmd) => cellScriptFamilies(cmd, scriptFamilies, scripts) };
  }

  return {
    async load(displayList: DisplayList, validate = false): Promise<void> {
      if (inactive()) return;
      preparing = validate;
      try {
        await loadRequests(faceKeys(displayList));
        if (preparationError) throw preparationError;
      } finally {
        preparing = false;
        preparationError = undefined;
      }
    },
    async exportFaces(fonts: readonly XlsxPngFont[], signal?: AbortSignal): Promise<XlsxFontFace[]> {
      signal?.throwIfAborted();
      const requests = fonts.length ? fonts : paintedFonts;
      const pendingLoads = [...pending.values()];
      if (pendingLoads.length) await Promise.all(pendingLoads);
      signal?.throwIfAborted();
      const faces: PngFontFace[] = [];
      let exact = !fonts.length;
      for (const font of requests) {
        signal?.throwIfAborted();
        const { family, bold, italic } = font;
        const key = workbookFaceKey(family, bold, italic);
        const override = prepared?.appFaceFor(font);
        const pack = prepared?.packFaceFor(family, bold, italic);
        let matches = resolved.get(key)?.faces ?? [];
        if (!override && (!pack || options.loadFontFace) && !matches.length && !inactive()) {
          const request = { fontFamily: family, bold, italic, characters: new Set<string>() };
          if (selected?.kind !== 'google') await loadFace(request, '', () => {}, () => {});
          matches = resolved.get(key)?.faces ?? [];
        }
        if (override) {
          faces.push({ ...override, family });
        } else if (matches.length) faces.push(...matches.map((face) => ({ ...face, family })));
        else if (pack) {
          faces.push({ ...font, bytes: pack.bytes, face: pack.face });
          if (pack.face.bold !== bold || pack.face.italic !== italic) exact = true;
        }
        if (matches.length > 1 || matches.some(({ face }) => face && (face.bold !== bold || face.italic !== italic))) exact = true;
        if (!fonts.length) for (const script of paintedScripts) {
          if (workbookFaceKey(script.fontFamily, script.bold, script.italic) !== key) continue;
          const pack = prepared?.packFaceFor(family, bold, italic, script.script);
          const fallbacks = resolved.get(cellScriptFontKey(script))?.faces;
          if (pack) faces.push({ ...font, bytes: pack.bytes, face: pack.face });
          else if (fallbacks) faces.push(...fallbacks.map((face) => ({ ...face, family })));
        }
      }
      signal?.throwIfAborted();
      const supplied = new Set(faces.map((face) => workbookFaceKey(face.family, !!face.bold, !!face.italic)));
      const families = new Set(faces.map((face) => workbookFaceKey(face.family, false, false)));
      exact ||= requests.some((font) => families.has(workbookFaceKey(font.family, false, false))
        && !supplied.has(workbookFaceKey(font.family, font.bold, font.italic)));
      return faces.map(({ face, ...font }) => exact ? { ...font, face: face ?? { bold: !!font.bold, italic: !!font.italic } } : font);
    },
    withScriptFonts,
    /**
     * Loads the faces of a frame that is not painted yet, one at a time and only while
     * `idle()` holds, skipping faces larger than 1.5 MB. The current frame is not repainted.
     * Does nothing with `loadFontFace`: a bundled face preloaded here would settle the face
     * the host serves when the frame is painted.
     */
    preload(displayList: DisplayList, idle: () => boolean): void {
      if (options.loadFontFace) return;
      void (async () => {
        for (const [key, request] of faceKeys(displayList, false).faces) {
          if (inactive() || !idle()) return;
          if (loaded.has(key) || pending.has(key) || settled.has(key)) continue;
          if (await loadFace(request, '', () => {}, () => {}, true, PRELOAD_MAX_BYTES) === true) {
            loaded.add(key);
            settled.add(key);
          }
        }
      })().catch(() => {});
    },
    /** Takes over a frame painted before this painter existed. */
    adopt(displayList: DisplayList): void {
      const frame = lastPainted = inactive() ? undefined : faceKeys(displayList);
      if (!frame || isSettled(frame)) {
        if (!disposed) options.onSettled?.();
        return;
      }
      unsettledPaint = true;
      void loadRequests(frame).catch(() => {});
    },
    /** Paints the frame and reports whether its faces had settled before it was painted. */
    paint(displayList: DisplayList, paint: (list: DisplayList) => void): boolean {
      const frameScripts: CellScriptCache = new Map();
      if (selected) {
        paintedFonts = sheetFonts(displayList);
        paintedScripts = selected.kind === 'backstop' ? [] : cellScriptFontRequests(displayList, 'editor', frameScripts);
        for (const request of paintedScripts) {
          const face = prepared?.packFaceFor(request.fontFamily, request.bold, request.italic, request.script);
          if (face) scriptFamilies.set(cellScriptFontKey(request), face.alias);
        }
      }
      const frame = lastPainted = inactive() ? undefined : faceKeys(displayList, true, frameScripts);
      if (frame && prepared) for (const [key, request] of frame.faces) {
        const { fontFamily, bold, italic, script } = request;
        if ((!script && prepared.appFamilyFor(fontFamily, bold, italic)) ||
          ((script || !options.loadFontFace) && prepared.packFaceFor(fontFamily, bold, italic, script))) {
          loaded.add(key);
          settled.add(key);
        }
      }
      const ready = !frame || isSettled(frame);
      if (!ready) unsettledPaint = true;
      paint(withScriptFonts(displayList, frameScripts));
      if (frame) void loadRequests(frame).catch(() => {});
      return ready;
    },
    dispose(replacing = false): void {
      disposed = true;
      for (const [key, task] of remoteHeld) releaseRemote(key, task, owner);
      remoteHeld.clear();
      for (const owners of interests) owners.delete(owner);
      interests.clear();
      for (const [face, { fontSet, key }] of heldFaces) {
        const holders = faceHolders.get(face);
        holders?.delete(owner);
        if (!replacing || holders?.size) continue;
        fontSet.delete(face);
        if (key && sharedFaces.get(key) === face) {
          sharedFaces.delete(key);
          registeredFaces.delete(key);
        }
      }
      heldFaces.clear();
      scopedController?.abort();
      for (const face of scopedFaces) scopedFontSet?.delete(face);
      scopedFaces.clear();
      resolved.clear();
      remoteRules.clear();
      liveRepaints.delete(repaintForOthers);
      let removed = false;
      for (const key of heldSubstitutes) {
        const holders = substituteHolders.get(key);
        holders?.delete(owner);
        if (holders?.size) continue;
        substituteHolders.delete(key);
        const held = heldRemovals.get(key);
        if (!held) continue;
        held.fontSet.delete(held.face);
        registeredFaces.delete(key);
        heldRemovals.delete(key);
        removed = true;
      }
      heldSubstitutes.clear();
      if (removed) for (const repaintOther of liveRepaints) repaintOther();
      pending.clear();
      scriptFamilies.clear();
      lastPainted = undefined;
    },
  };
}

function providerLoader(provider: FontProvider, family: string, bold: boolean, italic: boolean) {
  return provider.resolve(family, bold, italic) ?? provider.resolveFamily(family, bold, italic)
    ?? provider.resolveLastResort(family, bold, italic, 'word');
}

/**
 * The faces the editor paints `fonts` with, for a PNG export to paint the same:
 * the bundled metric-compatible or same-family face, fetched as the editor fetches it.
 */
export async function exportFaces(
  fonts: readonly XlsxPngFont[], decoder: WorkbookSession['call']['decodeFontFace'] | null | undefined,
  reported = new Set<Error>(),
): Promise<XlsxFontFace[]> {
  if (fonts.length === 0) return [];
  const bundled = await xlsxDefaultFontManager.load();
  const source = bundled.createFontProvider(undefined, { ...(decoder ? { decoder, retain: false } : {}), strict: true });
  const faces: XlsxFontFace[] = [];
  for (const font of fonts) {
    const face = bundled.resolveMetricCompatFace(font.family, font.bold, font.italic)
      ?? bundled.resolveBundledFamilyFace(font.family, font.bold, font.italic);
    const load = face && (source.resolve(font.family, font.bold, font.italic) ?? source.resolveFamily(font.family, font.bold, font.italic));
    if (!face || !load) continue;
    let bytes: ArrayBuffer;
    try { bytes = await load(); }
    catch (error) {
      if (face.script && face.script !== 'arabic' && face.script !== 'hebrew' && bundled.isMissingFontAddon(error)) continue;
      if (isImplicitFontCdnError(error) && (error.diagnostic.pack === 'cjk' || error.diagnostic.pack === 'intl')) {
        if (!reported.has(error)) {
          reported.add(error);
          reportImplicitCdnFailure(error);
        }
        continue;
      }
      throw new PngExportError('font-unavailable', `The font "${font.family}" could not load, so the sheet was not exported with a substitute.`);
    }
    if (bytes.byteLength !== face.byteLength) continue;
    faces.push({ family: font.family, bold: face.weight >= 600, italic: face.style === 'italic', bytes: new Uint8Array(bytes) });
  }
  return faces;
}
