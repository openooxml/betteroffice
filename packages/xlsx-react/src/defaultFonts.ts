import { fontCdnCacheKey, getFontCdnConfiguration, getPageRemoteFontProvider } from '@betteroffice/shared/office-session/fontCdnRuntime';
import { isImplicitFontCdnError, reportImplicitCdnFailure } from '@betteroffice/shared/fontCdnDiagnostics';
import { importFonts } from '@betteroffice/shared/office-session/fontModules';
import { nonCjkScriptUnicodeRange } from '@betteroffice/shared/office-session/textScripts';
import { runPieces } from '@betteroffice/shared/office-session/xlsxTextRuns';
import type { SessionFailure } from '@betteroffice/shared/office-session/types';
import {
  cellFontKey, cellScriptFamilies, cellScriptFontKey, cellScriptFontRequests,
  type CellScriptCache, type ScriptFontDisplayList,
} from '@betteroffice/shared/office-session/xlsxScriptFonts';
import { PngExportError, type DisplayList, type TextCmd, type WorkbookSession, type XlsxFontFace, type XlsxPngFont } from '@betteroffice/xlsx';
import { asError } from './worker/asError';
import { FontOptionsError, type FontEnvironment, type FontPack, type FontProvider, type FontWorkerOptions } from '@betteroffice/fonts/options';
import type { RemoteFontProvider } from '@betteroffice/fonts/remote';
import type { FontFaceLoader } from '@betteroffice/shared/fontFaceRequest';
import { recordXlsxPaintFont, xlsxPaintFontOf, xlsxPaintScriptFamilies,
  type XlsxSessionPaint } from '@betteroffice/shared/office-session/xlsxSessionPaint';

export const xlsxDefaultFontManager = {
  load: importFonts,
  loadRemote: () => import('@betteroffice/fonts/remote'),
  prepare: prepareFonts,
};

function normalizedFamily(family: string): string {
  return family.replace(/^[\p{White_Space}\uFEFF]+|[\p{White_Space}\uFEFF]+$/gu, '').normalize('NFC')
    .replace(/[A-Z]/g, (letter) => letter.toLowerCase());
}

function workbookFaceKey(family: string, bold: boolean, italic: boolean): string {
  return `${normalizedFamily(family)}|${bold}|${italic}`;
}

const genericFamilies = new Set([
  'serif', 'sans-serif', 'monospace', 'cursive', 'fantasy', 'system-ui', 'ui-sans-serif', 'ui-serif', 'ui-monospace',
  'ui-rounded', 'emoji', 'math', 'fangsong',
]);

function genericFamily(family: string): boolean {
  return genericFamilies.has(normalizedFamily(family));
}

function requestedFamily({ chart, fontFamily }: TextCmd): string | undefined {
  return chart ? fontFamily?.split(',')[0]?.trim().replace(/^(['"])(.*)\1$/, '$2') : fontFamily;
}

type FontModule = Awaited<ReturnType<typeof importFonts>>;
type BundledFontFace = FontModule['BUNDLED_FONTS'][number];

function versionedBundledProvider(
  fonts: FontModule, baseUrl: string, decoder: WorkbookSession['call']['decodeFontFace'] | null | undefined, retain: boolean,
) {
  return fonts.createFontProvider({ fontSource: { bundled: { baseUrl } } },
    { decoder: decoder ?? undefined, retain, strict: true });
}

function isMissingFontPack(error: unknown): error is Error {
  return error instanceof Error && 'code' in error && error.code === 'MissingFontPack';
}

function inPacks(face: BundledFontFace | undefined, packs: readonly FontPack[] | undefined): face is BundledFontFace {
  if (!face) return false;
  if (!packs) return true;
  const script = face.script;
  return packs.includes(script?.startsWith('cjk-') ? 'cjk'
    : script && script !== 'arabic' && script !== 'hebrew' ? 'intl' : 'latin');
}

function bundledFace(
  fonts: FontModule, packs: readonly FontPack[] | undefined, family: string, bold: boolean, italic: boolean,
) {
  const metric = fonts.resolveMetricCompatFace(family, bold, italic);
  if (inPacks(metric, packs)) return { face: metric, metric: true };
  const direct = fonts.resolveBundledFamilyFace(family, bold, italic);
  return inPacks(direct, packs) ? { face: direct, metric: false } : undefined;
}

type PreparedFonts = Awaited<ReturnType<typeof prepareFonts>>;

/** The face an app supplies for a family in another style, where no bundled face has the very style. */
function appStandIn(prepared: PreparedFonts | undefined, bundled: BundledFontFace | undefined, family: string, bold: boolean, italic: boolean) {
  if (bundled && (bundled.weight >= 600) === bold && (bundled.style === 'italic') === italic) return undefined;
  return prepared?.standInFor(family, bold, italic);
}

interface RemoteTask {
  done: Promise<{ success: boolean; partial: boolean }>;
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
/** Bundled faces the editor registered: a host's face has no manifest size to check. */
const bundledFaces = new WeakSet<FontFace>();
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

function coversStyle(face: FontFace, weight: number, style: string): boolean {
  if (face.style !== style) return false;
  const [start, end = start] = String(face.weight).trim().split(/\s+/)
    .map((value) => value === 'normal' ? 400 : value === 'bold' ? 700 : Number(value));
  return weight >= Math.min(start, end) && weight <= Math.max(start, end);
}

function blocksSubstitute(faces: readonly FontFace[], weight: number, style: string): boolean {
  return faces.some((face) => !substituteFaces.has(face) && (!loadedRemoteFaces.has(face) || coversStyle(face, weight, style)));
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
      return { success: true, partial: false };
    })().catch((error: unknown) => {
      const faces = (error as { faces?: FontFace[] } | null)?.faces;
      if (!Array.isArray(faces)) return { success: false, partial: false };
      for (const face of faces) {
        loadedRemoteFaces.add(face);
        editorFaces.add(face);
      }
      return { success: false, partial: faces.length > 0 };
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
    const { success, partial } = await current.done;
    const live = isLive();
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
let sharedPaintKeys: WeakMap<FontFace, string> | undefined;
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
  script?: BundledFontFace['script'];
}

interface FrameFontRequests {
  cdn: string;
  faces: Map<string, FrameFontRequest>;
}

function adoptFontSet(fontSet: FontFaceSet): void {
  if (activeFontSet === fontSet) return;
  registeredFaces.clear();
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
  paintOwner?: XlsxSessionPaint, transferPaintBytes = false, paintKey?: string,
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
      if (paintOwner || (!added && recordXlsxPaintFont.active())) {
        recordXlsxPaintFont(loaded, { family, bytes, descriptors, ...(transferPaintBytes ? { transfer: true } : {}) }, paintOwner);
        if (paintKey !== undefined) (sharedPaintKeys ??= new WeakMap()).set(loaded, paintKey);
      }
      editorFaces.add(loaded);
      added?.add(loaded);
      if (substitute) {
        substituteFaces.set(loaded, substitute);
        substituteFamilies.add(family.trim().toLowerCase());
      } else if (byteLength !== undefined) bundledFaces.add(loaded);
      return true;
    } catch (error) {
      if (isImplicitFontCdnError(error)) reportImplicitCdnFailure(error);
      return false;
    }
  })();
}

let nextFontRegistration = 0;

async function prepareFonts(
  { faces, source, loading }: FontWorkerOptions, decoder: WorkbookSession['call']['decodeFontFace'] | null, signal: AbortSignal,
  sessionPaint?: XlsxSessionPaint, onFaceError?: (error: Error) => void, onPackError?: (error: Error) => void,
) {
  signal.throwIfAborted();
  const fontSet = document.fonts;
  const added = new Set<FontFace>();
  const owners = new Set([Symbol()]);
  const appFaces = new Map<string, { alias: string; face: XlsxFontFace }>();
  const appFamilies = new Set(faces.map(({ family }) => normalizedFamily(family)));
  const prefix = `bo-xlsx-font-${++nextFontRegistration}`;
  const dispose = () => {
    owners.clear();
    for (const face of added) fontSet.delete(face);
    added.clear();
    appFaces.clear();
  };
  signal.addEventListener('abort', dispose, { once: true });

  const register = async (label: string, bytes: ArrayBuffer, weight: number, style: string) => {
    signal.throwIfAborted();
    const alias = `${prefix}-${added.size}`;
    const registered = fontSet && typeof FontFace !== 'undefined' && await registerFace(alias, async () => bytes,
      { weight: String(weight), style },
      fontSet, owners, undefined, undefined, added, sessionPaint);
    signal.throwIfAborted();
    if (!registered) throw new FontOptionsError('InvalidFontOptions', `Could not decode font ${label}`);
    return alias;
  };

  try {
    if (fontSet) adoptFontSet(fontSet);
    for (const { family, bold, italic, key, src, data } of faces) {
      const label = `"${family}"${bold || italic ? ` (${[bold && 'bold', italic && 'italic'].filter(Boolean).join(' ')})` : ''}`;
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
        const failure = new FontOptionsError('InvalidFontOptions', `Could not load font ${label}: ${error instanceof Error ? error.message : String(error)}`);
        if (!onFaceError) throw failure;
        onFaceError(failure);
        continue;
      }
      let alias: string;
      try {
        alias = await register(label, bytes, bold ? 700 : 400, italic ? 'italic' : 'normal');
      } catch (error) {
        signal.throwIfAborted();
        if (!onFaceError) throw error;
        onFaceError(error as Error);
        continue;
      }
      appFaces.set(key, { alias, face: { family, bold, italic, bytes: new Uint8Array(bytes) } });
    }

    if (source.kind === 'bundled' && loading === 'preload' && source.packs.length) {
      const { baseUrl } = source;
      const packs = await xlsxDefaultFontManager.load().catch((error: unknown) => {
        signal.throwIfAborted();
        // without the module nothing can say whether an address of the app's own is valid
        if (!onPackError || baseUrl !== undefined) throw error;
        onPackError(asError(error));
      });
      const provider = baseUrl === undefined || !packs ? undefined : versionedBundledProvider(packs, baseUrl, decoder, true);
      if (packs) for (const face of packs.BUNDLED_FONTS) {
        if (!inPacks(face, source.packs)) continue;
        signal.throwIfAborted();
        try {
          if (provider) {
            const family = face.family === 'Selawik' ? face.metricCompatWith! : face.family;
            await provider.resolveFamily(family, face.weight === 700, face.style === 'italic')!();
          } else {
            await packs.loadBundledFontBytes(face, { baseUrl }, { decoder: decoder ?? undefined, retain: true, strict: true });
          }
        } catch (error) {
          signal.throwIfAborted();
          const missing = baseUrl !== undefined && isMissingFontPack(error) ? error : undefined;
          if (!missing && packs.isMissingFontAddon(error)) continue;
          if (!missing && isImplicitFontCdnError(error)) {
            reportImplicitCdnFailure(error);
            if (error.diagnostic.pack !== 'latin') continue;
          }
          const failure = missing ?? new FontOptionsError('InvalidFontOptions', `Could not load bundled font "${face.family}": ${error instanceof Error ? error.message : String(error)}`);
          if (!onPackError) throw failure;
          onPackError(failure);
          break;
        }
      }
    }
  } catch (error) {
    dispose();
    signal.removeEventListener('abort', dispose);
    throw error;
  }

  return {
    appFaceFor: (font: XlsxPngFont) => appFaces.get(workbookFaceKey(font.family, font.bold, font.italic))?.face,
    appFamilyFor: (family: string, bold: boolean, italic: boolean) => appFaces.get(workbookFaceKey(family, bold, italic))?.alias,
    /** Whether the app supplies this family in any style, also when its face could not load. */
    suppliesFamily: (family: string) => appFamilies.has(normalizedFamily(family)),
    /** The app's own face for a style it does not supply: bold is dropped before italic, and the painter adds what is missing. */
    standInFor(family: string, bold: boolean, italic: boolean) {
      return appFaces.get(workbookFaceKey(family, bold, false)) ?? appFaces.get(workbookFaceKey(family, false, italic))
        ?? appFaces.get(workbookFaceKey(family, false, false));
    },
  };
}

function withFaces(list: DisplayList, familyFor: (family: string, bold: boolean, italic: boolean) => string | undefined): DisplayList {
  let changed = false;
  const commands = list.commands.map((command) => {
    if (command.op !== 'text') return command;
    const family = requestedFamily(command);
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
    sessionPaint?: XlsxSessionPaint;
    onMissing?: (error: Error) => void;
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
  const selected = options.source;
  const prepared = options.prepared;
  const scopedFaces = new Set<FontFace>();
  const scopedController = selected && new AbortController();
  const resolved = new Map<string, { alias: string; loaded: boolean }>();
  /** App faces that draw a style the app does not supply, by the requested face. */
  const standIns = new Map<string, string>();
  const remoteRules = new Map<string, Promise<boolean>>();
  const scopedPrefix = selected && `bo-xlsx-source-${++nextFontRegistration}`;
  let nextAlias = 0;
  let scopedFontSet: FontFaceSet | undefined;
  const packs = selected?.kind === 'bundled' ? selected.packs : undefined;
  const baseUrl = selected?.kind === 'bundled' ? selected.baseUrl : undefined;
  const onMissing = baseUrl === undefined ? undefined : options.onMissing;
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

  async function restoreSharedPaintFace(key: string, family: string, fontSet: FontFaceSet,
    load: () => Promise<ArrayBuffer | null> | undefined): Promise<void> {
    const paint = options.sessionPaint;
    if (!paint || disposed) return;
    const face = facesOf(fontSet, family.trim()).find((face) => sharedPaintKeys?.get(face) === key);
    if (!face || xlsxPaintFontOf(face, paint)) return;
    try {
      const bytes = await load();
      if (!bytes || disposed || !fontSet.has(face)) return;
      const { weight, style, unicodeRange } = face;
      recordXlsxPaintFont(face, { family, bytes, descriptors: { weight, style, unicodeRange } });
    } catch {}
  }

  function sourceFace(request: Omit<FrameFontRequest, 'characters'>) {
    const { fontFamily, bold, italic, script } = request;
    const key = script ? cellScriptFontKey({ script, fontFamily, bold, italic }) : workbookFaceKey(fontFamily, bold, italic);
    let face = resolved.get(key);
    if (!face) resolved.set(key, face = { alias: `${scopedPrefix}-${nextAlias++}`, loaded: false });
    return face;
  }

  function familyFor(family: string, bold: boolean, italic: boolean) {
    const source = resolved.get(workbookFaceKey(family, bold, italic));
    return prepared?.appFamilyFor(family, bold, italic)
      ?? (source?.loaded ? source.alias : undefined)
      ?? standIns.get(workbookFaceKey(family, bold, italic));
  }

  async function registerSourceFace(
    request: Omit<FrameFontRequest, 'characters'>, fontSet: FontFaceSet, load: () => Promise<ArrayBuffer | null>,
    weight: number, style: string, unicodeRange?: string, byteLength?: number, transferBytes = false,
  ) {
    const face = sourceFace(request);
    const owners = new Set([owner]);
    interests.add(owners);
    scopedFontSet = fontSet;
    try {
      const success = await registerFace(face.alias, load, { weight: String(weight), style, ...(unicodeRange ? { unicodeRange } : {}) },
        fontSet, owners, byteLength, undefined, scopedFaces, options.sessionPaint, transferBytes);
      if (success && !disposed) {
        face.loaded = true;
        if (request.script) scriptFamilies.set(cellScriptFontKey({ ...request, script: request.script }), face.alias);
      }
      return success;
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

  function useStandIn({ fontFamily, bold, italic }: FrameFontRequest, bundled?: BundledFontFace): boolean {
    const face = appStandIn(prepared, bundled, fontFamily, bold, italic);
    if (face) standIns.set(workbookFaceKey(fontFamily, bold, italic), face.alias);
    return face !== undefined;
  }

  /** Registers the host's face under the cell's own family, ahead of bundled and remote faces. */
  async function loadHostFace(request: FrameFontRequest, load: FontFaceLoader, retryShared = true): Promise<boolean> {
    const { fontFamily, bold, italic } = request;
    const key = selected ? workbookFaceKey(fontFamily, bold, italic) : JSON.stringify(['host', fontFamily.trim().toLowerCase(), bold, italic]);
    if (hostMisses.has(key) || typeof document === 'undefined' || !document.fonts) return false;
    const fontSet = document.fonts;
    adoptFontSet(fontSet);
    const loadBytes = async () => {
      let timer: ReturnType<typeof setTimeout>;
      const deadline = new Promise<null>((resolve) => { timer = setTimeout(() => resolve(null), HOST_FONT_TIMEOUT_MS); });
      const loading = Promise.resolve().then(() => load({ family: fontFamily, bold, italic }));
      const bytes = await Promise.race([loading, deadline]).catch(() => null).finally(() => clearTimeout(timer));
      if (bytes && bytes.byteLength <= HOST_FONT_MAX_BYTES) return bytes;
      if (!disposed) hostMisses.add(key);
      return null;
    };
    if (selected) {
      const success = await registerSourceFace(request, fontSet, loadBytes, bold ? 700 : 400, italic ? 'italic' : 'normal');
      if (!success && !disposed) hostMisses.add(key);
      return success;
    }
    let registration = registeredFaces.get(key);
    const shared = registration !== undefined;
    let owners = pendingFaces.get(key);
    if (!registration) {
      owners = new Set([owner]);
      registration = shareRegistration(key, owners, registerFace(fontFamily, loadBytes,
        { weight: bold ? '700' : '400', style: italic ? 'italic' : 'normal' }, fontSet, owners,
        undefined, undefined, undefined, undefined, false, key));
    }
    if (owners) {
      owners.add(owner);
      interests.add(owners);
    }
    try {
      const success = await registration;
      if (!success && shared && retryShared && !disposed) return await loadHostFace(request, load, false);
      if (success && shared && options.sessionPaint) await restoreSharedPaintFace(key, fontFamily, fontSet, loadBytes);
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
      const supplied = !script && prepared?.suppliesFamily(fontFamily) === true;
      const loadRemote = async (fontSet: FontFaceSet, remoteFontProvider: RemoteFontProvider) => {
        if (script || remoteFontProvider === 'off' || maxBytes !== Infinity) return false;
        onRemote();
        if (selected) return loadScopedRemote(request, fontSet, remoteFontProvider, text);
        const { success, partial } = await loadRemoteFace(fontFamily, bold, italic, remoteFontProvider, owner, remoteHeld, () => !disposed, text);
        if (partial) onPartial();
        return success;
      };
      if (selected && selected.kind !== 'bundled') {
        if (disposed || !document.fonts || selected.kind === 'backstop') return false;
        const fontSet = document.fonts;
        adoptFontSet(fontSet);
        if (selected.kind === 'google') {
          return supplied ? useStandIn(request) : await loadRemote(fontSet, 'google');
        }
        if (maxBytes !== Infinity) return false;
        const load = script ? selected.provider.resolveScriptFallback(script, bold, italic, fontFamily)
          : providerLoader(selected.provider, fontFamily, bold, italic);
        if (!load) return false;
        return await registerSourceFace(request, fontSet, load, bold ? 700 : 400, italic ? 'italic' : 'normal',
          script && nonCjkScriptUnicodeRange(script));
      }
      if (!provider) {
        const loading = xlsxDefaultFontManager.load().then((fonts) => ({
          fonts, source: baseUrl === undefined
            ? fonts.createFontProvider(undefined, { ...(decoder ? { decoder, retain: false } : {}), strict: true })
            : versionedBundledProvider(fonts, baseUrl, decoder, false),
        }));
        provider = loading;
        void loading.catch(() => { if (provider === loading) provider = undefined; });
      }
      const { fonts, source } = await provider;
      if (disposed || typeof document === 'undefined' || !document.fonts) return false;
      adoptFontSet(document.fonts);
      const remoteFontProvider = supplied ? 'off' : options.remoteFonts ?? getPageRemoteFontProvider() ?? 'bunny';
      const primary = script ? undefined : bundledFace(fonts, packs, fontFamily, bold, italic);
      const scriptFace = script ? fonts.resolveScriptFallbackFace(script, bold, italic, fontFamily) : undefined;
      const bundled = inPacks(scriptFace, packs) ? scriptFace : primary?.face;
      if (supplied && useStandIn(request, bundled)) return true;
      const registered = !bundled && !script && remoteFontProvider === 'off'
        ? facesOf(document.fonts, fontFamily.trim()) : undefined;
      // the editor's own substitute makes a family measure as installed, so it does not count.
      const substitute = registered !== undefined
        && !blocksSubstitute(registered, bold ? 700 : 400, italic ? 'italic' : 'normal')
        && (substituteFamilies.has(fontFamily.trim().toLowerCase()) || !installedLocallyForSubstitute(fontFamily.trim()));
      const fallback = substitute ? fonts.resolveLastResortFace(fontFamily, bold, italic, 'word') : undefined;
      const face = bundled ?? (inPacks(fallback, packs) ? fallback : undefined);
      if (!face) return await loadRemote(document.fonts, remoteFontProvider);
      if (face.byteLength > maxBytes) return false;
      const configuration = getFontCdnConfiguration();
      const cdn = fontCdnCacheKey(configuration ?? null);
      if (source.faceUnavailableUntil && await source.faceUnavailableUntil(face) !== undefined) return false;
      if (disposed || !document.fonts || cdn !== fontCdnCacheKey()) return false;
      const fontSet = document.fonts;
      adoptFontSet(fontSet);
      const family = script ? `bo-xlsx-editor-${face.family}` : fontFamily;
      const unicodeRange = script ? nonCjkScriptUnicodeRange(script) : undefined;
      const resolve = () => script ? source.resolveScriptFallback(script, bold, italic, fontFamily)
        : !bundled ? source.resolveLastResort(fontFamily, bold, italic, 'word')
          : !selected || primary?.metric ? source.resolve(fontFamily, bold, italic) ?? source.resolveFamily(fontFamily, bold, italic)
            : source.resolveFamily(fontFamily, bold, italic);
      if (selected) {
        const load = resolve();
        if (!load) return false;
        const loadBytes = onMissing ? async () => {
          try { return await load(); }
          catch (error) {
            if (!disposed && isMissingFontPack(error)) onMissing(error);
            throw error;
          }
        } : load;
        return await registerSourceFace(request, fontSet, loadBytes, face.weight, face.style, unicodeRange, face.byteLength, true);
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
          fontSet, owners, face.byteLength, substitute ? { key, weight: face.weight, style: face.style } : undefined,
          undefined, undefined, false, key));
      }
      if (owners) {
        owners.add(owner);
        interests.add(owners);
      }
      const success = await registration;
      if (!success && shared && retryShared && !disposed && (!scriptFile || !scriptFileCoolingDown(scriptFile))) {
        return await loadFace(request, text, onRemote, onPartial, false, maxBytes);
      }
      if (success && shared && options.sessionPaint) await restoreSharedPaintFace(key, family, fontSet, () => resolve()?.());
      if (success && script && !disposed) scriptFamilies.set(cellScriptFontKey({ script, fontFamily, bold, italic }), family);
      if (success && substitute && !disposed) {
        let holders = substituteHolders.get(key);
        if (!holders) substituteHolders.set(key, holders = new Set());
        holders.add(owner);
        heldSubstitutes.add(key);
      }
      return success;
    } catch { return false; }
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
      const fontFamily = requestedFamily(command);
      if (fontFamily && (!selected || !genericFamily(fontFamily))) {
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
        const family = requestedFamily(piece.cmd);
        if (!family || (selected && genericFamily(family))) continue;
        const run = { fontFamily: family, bold: piece.cmd.bold === true, italic: piece.cmd.italic === true };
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
        if (selected && genericFamily(request.fontFamily)) continue;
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
    return { ...displayList, cellScriptFamilies: (cmd) => cellScriptFamilies(cmd, scriptFamilies, scripts),
      ...(options.sessionPaint ? { [xlsxPaintScriptFamilies]: scriptFamilies } : {}) };
  }

  return {
    async load(displayList: DisplayList): Promise<void> {
      if (!inactive()) await loadRequests(faceKeys(displayList));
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
      const frame = lastPainted = inactive() ? undefined : faceKeys(displayList, true, frameScripts);
      if (frame && prepared) for (const [key, request] of frame.faces) {
        const { fontFamily, bold, italic, script } = request;
        if (!script && prepared.appFamilyFor(fontFamily, bold, italic)) {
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
    dispose(): void {
      disposed = true;
      for (const [key, task] of remoteHeld) releaseRemote(key, task, owner);
      remoteHeld.clear();
      for (const owners of interests) owners.delete(owner);
      interests.clear();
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

type ExportSubstitute = { font: XlsxPngFont; last: BundledFontFace };

function hasExportSubstitutes(registered: readonly FontFace[], styles: readonly ExportSubstitute[]): boolean {
  return styles.every(({ font, last }) => {
    const live = registered.some((face) => {
      const substitute = substituteFaces.get(face);
      return substitute?.weight === last.weight && substitute.style === last.style && !!substituteHolders.get(substitute.key)?.size;
    });
    return live && !registered.some((face) => !substituteFaces.has(face) && !bundledFaces.has(face) && (!loadedRemoteFaces.has(face)
      || coversStyle(face, font.bold ? 700 : 400, last.style) || coversStyle(face, last.weight, last.style)));
  });
}

/**
 * The faces the editor paints `fonts` with, for a PNG export to paint the same:
 * the bundled metric-compatible or same-family face, fetched as the editor fetches it.
 * An in-thread export also gets a family's last resort faces when a live painter holds an exact substitute for every requested style.
 */
export async function exportFaces(
  fonts: readonly XlsxPngFont[], decoder: WorkbookSession['call']['decodeFontFace'] | null | undefined,
  reported = new Set<Error>(), selected?: FontEnvironment['source'], prepared?: PreparedFonts,
): Promise<XlsxFontFace[]> {
  const standInFace = ({ family, bold, italic }: XlsxPngFont, bundled?: BundledFontFace): XlsxFontFace | undefined => {
    const face = appStandIn(prepared, bundled, family, bold, italic)?.face;
    return face && { ...face, family };
  };
  if (selected?.kind === 'google') return fonts.flatMap((font) => standInFace(font) ?? []);
  if (fonts.length === 0 || (selected && selected.kind !== 'bundled' && selected.kind !== 'provider')) return [];
  const bundled = selected?.kind === 'provider' ? undefined : await xlsxDefaultFontManager.load();
  const baseUrl = selected?.kind === 'bundled' ? selected.baseUrl : undefined;
  const packs = selected?.kind === 'bundled' ? selected.packs : undefined;
  const source = bundled && (baseUrl === undefined
    ? bundled.createFontProvider(undefined, { ...(decoder ? { decoder, retain: false } : {}), strict: true })
    : versionedBundledProvider(bundled, baseUrl, decoder, false));
  const inThread = decoder === null;
  const faces: XlsxFontFace[] = [];
  const unbundled = new Set<XlsxPngFont>();
  for (const font of fonts) {
    const { family, bold, italic } = font;
    if (selected && genericFamily(family)) continue;
    const primary = bundled && bundledFace(bundled, packs, family, bold, italic);
    const face = primary?.face;
    const standIn = selected?.kind === 'bundled' ? standInFace(font, face) : undefined;
    if (standIn) {
      faces.push(standIn);
      continue;
    }
    if (inThread && !selected && !face) unbundled.add(font);
    const load = selected?.kind === 'provider' ? providerLoader(selected.provider, family, bold, italic)
      : primary && source && ((!selected || primary.metric ? source.resolve(family, bold, italic) : undefined)
        ?? source.resolveFamily(family, bold, italic));
    if (!load) continue;
    let bytes: ArrayBuffer;
    try { bytes = await load(); }
    catch (error) {
      if (face?.script && face.script !== 'arabic' && face.script !== 'hebrew' && bundled?.isMissingFontAddon(error)) continue;
      if (isImplicitFontCdnError(error) && (error.diagnostic.pack === 'cjk' || error.diagnostic.pack === 'intl')) {
        if (!reported.has(error)) {
          reported.add(error);
          reportImplicitCdnFailure(error);
        }
        continue;
      }
      throw new PngExportError('font-unavailable', `The font "${font.family}" could not load, so the sheet was not exported with a substitute.`);
    }
    if (face && bytes.byteLength !== face.byteLength) continue;
    faces.push({ family, bold: face ? face.weight >= 600 : bold, italic: face ? face.style === 'italic' : italic, bytes: new Uint8Array(bytes) });
  }
  // supplied faces replace the engine's own, with their script and glyph fallbacks, for every family on the sheet.
  if (unbundled.size === 0 || faces.length === 0 || !bundled || !source) return faces;
  const fontSet = typeof document !== 'undefined' ? document.fonts : undefined;
  if (!fontSet) return faces;
  const familyKey = (family: string) => family.trim().toLowerCase();
  const styleKey = ({ bold, italic }: XlsxFontFace | XlsxPngFont) => `${!!bold}/${!!italic}`;
  const wanted = new Map<string, XlsxPngFont[]>();
  for (const font of unbundled) wanted.set(familyKey(font.family), []);
  for (const font of fonts) wanted.get(familyKey(font.family))?.push(font);
  const candidates = await Promise.all([...wanted].map(async ([family, requests]) => {
    const registered = facesOf(fontSet, family);
    if (!registered.length) return;
    const styles = requests.map((font) => ({ font, last: bundled.resolveLastResortFace(font.family, font.bold, font.italic, 'word') }));
    if (styles.some(({ font, last }) => (last.weight >= 600) !== font.bold || last.style !== (font.italic ? 'italic' : 'normal'))
      || !hasExportSubstitutes(registered, styles)) return;
    const additions = new Map(styles.filter(({ font }) => unbundled.has(font)).map((style) => [styleKey(style.font), style]));
    if (faces.some((face) => familyKey(face.family) === family && additions.has(styleKey(face)))) return;
    const supplied = await Promise.all([...additions.values()].map(async ({ font, last }): Promise<XlsxFontFace | undefined> => {
      try {
        const bytes = await source.resolveLastResort(font.family, font.bold, font.italic, 'word')?.();
        if (bytes?.byteLength !== last.byteLength) return undefined;
        return { family: font.family, bold: font.bold, italic: font.italic, bytes: new Uint8Array(bytes) };
      } catch { return undefined; }
    }));
    return { family, styles, supplied };
  }));
  const currentFontSet = typeof document !== 'undefined' ? document.fonts : undefined;
  if (!currentFontSet) return faces;
  for (const candidate of candidates) {
    if (!candidate) continue;
    const { family, styles, supplied } = candidate;
    if (supplied.every((face): face is XlsxFontFace => face !== undefined)
      && hasExportSubstitutes(facesOf(currentFontSet, family), styles)) faces.push(...supplied);
  }
  return faces;
}
