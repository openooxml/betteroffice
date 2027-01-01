import type { ProgressiveFontSpec } from '../../yrs/residentProgressiveFonts';
import type { CompatibilityFlags } from '../../docx/settingsParser';
import type { FontDecoder } from '../../../../../shared/office-session/fontDecoder';
import { importProgressiveFonts } from '../../../../../shared/office-session/fontModules';
import { baseLatinAlias, baseLatinCandidate, charactersFromBits, symbolFamily, type FontCoverage } from './fontCoverage';
import {
  excludeHostedFontFamilies,
  hostedFontFamilies,
  IMPLICIT_FONT_COVERAGE,
  IMPLICIT_SYMBOL_SHAPING,
  isImplicitFontProvider,
  PARAGRAPH_MARK_FACE,
  resolveDefaultFontProvider,
  baseLatinFontState,
} from './defaultFontProvider';
import {
  TextMeasureFontRegistry,
  type BundledFontProvider,
  type EmbeddedFaceInput,
  type FontScript,
} from './fontRegistry';

export interface RustTextEngine {
  registerFont(bytes: Uint8Array, face?: { family: string; bold: boolean; italic: boolean }): number;
  /**
   * Measurement view of `id` carrying the vertical metrics and advance pitch
   * Word measures `family` with; `id` when the engine knows none. Optional so
   * a host that predates it still measures, with the substitute's own
   * metrics.
   */
  registerSubstituteFont?(id: number, family: string): number;
  clearFonts(): void;
}

export interface ResidentFontRequirement {
  key: string;
  family: string;
  bold: boolean;
  italic: boolean;
  scripts?: FontScript[];
  characters?: string[];
  characterBits?: string;
  /** Families that draw this one, in order of preference, when it has no face of its own. */
  alternates?: string[];
  /** Whether only an embedded or app face of an alternate may be used, not a stand-in for it. */
  exactAlternates?: boolean;
}

/** @internal */
export function fontRequirementCharacters(requirement: ResidentFontRequirement): string[] {
  return [...new Set([...(requirement.characters ?? []), ...charactersFromBits(requirement.characterBits)])];
}

/** The requirement of the regular default family, the one layout draws the tracked paragraph mark in. */
const PARAGRAPH_MARK_KEY = 'calibri|0|0';

/** The first family of a list, unquoted: the one a painter looks up. */
function paintedFamily(families: string): string {
  const [, quoted, plain] = /^\s*(?:["']([^"']*)["']|([^,]*))/.exec(families) ?? [];
  return (quoted ?? plain ?? families).trim() || families;
}

function mergeRequirements(requirements: ResidentFontRequirement[]): ResidentFontRequirement[] {
  const merged = new Map<string, ResidentFontRequirement>();
  for (const requirement of requirements) {
    const characters = fontRequirementCharacters(requirement);
    const known = merged.get(requirement.key);
    merged.set(requirement.key, known ? {
      ...requirement,
      ...known,
      scripts: [...new Set([...(known.scripts ?? []), ...(requirement.scripts ?? [])])],
      characters: [...new Set([...(known.characters ?? []), ...characters])],
    } : { ...requirement, characters });
  }
  return [...merged.values()];
}

export interface ResidentMeasurementConfig {
  fontChains: Record<string, number[]>;
  defaults: { fontSize: number; fontFamily: string };
  compat: {
    compatibilityMode?: number;
    noLeading: boolean;
    doNotExpandShiftReturn: boolean;
  };
  authoritativeShaping: true;
}

export interface RustMeasureSource {
  setEmbeddedFaces(faces: EmbeddedFaceInput[], appFaces?: EmbeddedFaceInput[]): void;
  setCompat(flags: CompatibilityFlags | undefined): void;
  prepareFontRequirements(
    requirements: ResidentFontRequirement[],
  ): Promise<boolean>;
  /** Names the face of the tracked paragraph mark when `own`, the document's own requirements (by default `requirements`), name the default family. */
  measurementConfigForRequirements(
    requirements: ResidentFontRequirement[],
    own?: readonly ResidentFontRequirement[],
  ): ResidentMeasurementConfig | undefined;
  /** @internal Whether later requirements need no face the prepared chains lack (characters the base Latin tier settled count as covered); holds no font bytes, so it outlives `clear()`. */
  coverageCheck(
    requirements: ResidentFontRequirement[],
  ): (next: ResidentFontRequirement[]) => boolean;
  clear(): void;
  /** The script-fallback slots registered from a sliced face's skeleton and core, with their files. */
  progressiveFonts?(): Promise<ProgressiveFontSpec[]>;
}

let enginePromise: Promise<RustTextEngine> | null = null;

export function getRustTextEngine(): Promise<RustTextEngine> {
  enginePromise ??= import('../wasm/index').then(async (module) => {
    await module.preloadLayoutWasm();
    return {
      registerFont: module.registerMeasureFont,
      registerSubstituteFont: module.registerSubstituteMeasureFont,
      clearFonts: module.clearMeasureFonts,
    };
  }).catch((error: unknown) => { enginePromise = null; throw error; });
  return enginePromise;
}

/** Builds a source with an explicit or default font provider. */
export function createRustMeasureSource(options: {
  engine: RustTextEngine;
  bundled?: BundledFontProvider;
  runtime?: { decoder?: FontDecoder };
  /** Register sliced script-fallback faces from their skeleton and core. */
  progressive?: boolean;
  /** With the default provider, give families it doesn't carry the last-resort face. On unless `false`. */
  standIns?: boolean;
  /**
   * @internal With `progressive`, script fallbacks to register even when no text asks for them yet; their sliced faces are
   * marked to load whole in the editor worker, so text typed in those scripts later never waits for an outline.
   * Chains and measurement stay as the requirements make them.
   */
  fill?: readonly FontScript[];
  baseLatinStandIn?: boolean;
}): RustMeasureSource {
  const engine = options.engine;
  const standIns = options.standIns !== false;
  const hosted = hostedFontFamilies(options.bundled);
  let implicit = false;
  let generation = 0;
  let fillIds = new Set<number>();
  let appFamilies = new Set<string>();
  const hostedCoverageUnknown = (family: string) => implicit &&
    hosted?.has(family.trim().toLowerCase()) === true && !appFamilies.has(family.trim().toLowerCase());
  const registry = new TextMeasureFontRegistry(
    {
      registerFont: (bytes, face) => face ? engine.registerFont(bytes, face) : engine.registerFont(bytes),
      ...(engine.registerSubstituteFont && {
        registerSubstituteFont: (id, family) =>
          engine.registerSubstituteFont!(id, family),
      }),
    },
    { baseLatin: () => import('./baseLatinFaces').then(tier => tier.resolveBaseLatinProvider(baseLatinFontState(), options.runtime)), bundled: (hosted ? undefined : options.bundled) ?? (async () => {
      const current = generation;
      const provider = excludeHostedFontFamilies(await resolveDefaultFontProvider(options.runtime, standIns), hosted);
      if (current === generation) implicit = isImplicitFontProvider(provider);
      return provider;
    }), standInTail: options.standIns === true, baseLatinStandIn: options.baseLatinStandIn, progressive: options.progressive
      ? async (slices) => importProgressiveFonts().then(async ({ openSlicedFace, sliceSourceOf }) => {
        const face = await openSlicedFace(slices as Parameters<typeof openSlicedFace>[0]);
        if (!sliceSourceOf(face)) throw new Error('A sliced face opened without file URLs cannot load its outlines in the worker');
        return face;
      })
      : undefined },
  );
  let compat: CompatibilityFlags | undefined;
  /** The families that may put their own face in front of this one's chain: only where it, and the name it is painted under, would end at a general fallback. */
  const alternatesFor = ({ family, bold, italic, alternates, exactAlternates }: ResidentFontRequirement) =>
    alternates?.length && ![family, paintedFamily(family)].some(name => hosted?.has(name.trim().toLowerCase()) || (exactAlternates
      ? registry.getCachedFamilyFace(name, bold, italic) !== undefined
      : !registry.fallsBack(name, bold, italic))) ? alternates : [];

  /** Loads the family and its alternates up to the first usable one; whether any was new. */
  const prepareFamily = async (requirement: ResidentFontRequirement) => {
    const { family, bold, italic, alternates, exactAlternates } = requirement;
    let changed = false;
    const load = async (name: string, alternate?: 'own' | 'supplied') => {
      const cached = registry.getCachedFontIdChain(name, bold, italic, false, alternate);
      if (cached) return cached;
      const ids = await registry.getFontIdChain(name, bold, italic, alternate);
      changed = true;
      return ids;
    };
    try {
      await load(family);
      if (alternates?.length) await load(paintedFamily(family));
      for (const name of alternatesFor(requirement)) {
        const ids = await load(name, exactAlternates ? 'supplied' : 'own');
        if (ids.length) break;
      }
    } catch {}
    return changed;
  };

  /** The faces tried for a requirement before the base Latin ones; `undefined` until those that decide it settle. */
  const cachedFaces = (requirement: ResidentFontRequirement, consume = false) => {
    const { family, bold, italic, scripts, alternates, exactAlternates } = requirement;
    if (alternates?.length && !registry.getCachedFontIdChain(paintedFamily(family), bold, italic, false)) return undefined;
    let familyIds = registry.getCachedFontIdChain(family, bold, italic, consume);
    if (familyIds === undefined) return undefined;
    let coverageUnknown = hostedCoverageUnknown(family);
    for (const name of alternatesFor(requirement)) {
      const ids = registry.getCachedFontIdChain(name, bold, italic, consume, exactAlternates ? 'supplied' : 'own');
      if (ids === undefined) return undefined;
      const [face] = ids;
      if (face === undefined) continue;
      familyIds = [face, ...familyIds.filter(id => id !== face)];
      coverageUnknown = hostedCoverageUnknown(name);
      break;
    }
    const scriptIds = implicit && hosted?.has(family.trim().toLowerCase()) ? [] :
      registry.getCachedScriptFallbackIds(scripts ?? [], consume, family);
    if (scriptIds === undefined) return undefined;
    return { familyIds, scriptIds, earlier: [...familyIds, ...scriptIds], coverageUnknown };
  };

  const cachedChain = (requirement: ResidentFontRequirement, consume = false) => {
    const faces = cachedFaces(requirement, consume);
    if (!faces) return undefined;
    const { family, bold, italic, characters, key } = requirement;
    const backstopIds = faces.coverageUnknown ? [] :
      registry.getCachedBaseLatinIds(family, bold, italic, characters, faces.earlier, key);
    if (backstopIds === undefined) return undefined;
    return { ...faces, backstopIds };
  };

  return {
    async progressiveFonts() {
      const specs: ProgressiveFontSpec[] = [];
      if (registry.progressiveFaces().size === 0) return specs;
      const { sliceSourceOf } = await importProgressiveFonts();
      for (const [slot, face] of registry.progressiveFaces()) {
        const source = await sliceSourceOf(face as Parameters<typeof sliceSourceOf>[0]);
        if (source) specs.push({ slot, source, ...(fillIds.has(slot) ? { fill: true } : {}) });
      }
      return specs;
    },

    setEmbeddedFaces(faces, appFaces): void {
      appFamilies = new Set((appFaces ?? []).map(face => face.family.trim().toLowerCase()));
      registry.setEmbeddedFaces(faces, appFaces);
    },

    setCompat(flags): void {
      compat = flags;
    },

    async prepareFontRequirements(requirements): Promise<boolean> {
      const settled = await Promise.all(mergeRequirements(requirements).map(async requirement => {
        const { family, bold, italic, scripts, characters, key } = requirement;
        const changes = await Promise.all([
          prepareFamily(requirement),
          ...Array.from(new Set(scripts ?? []), async script => {
            try {
              if (hosted?.has(family.trim().toLowerCase())) {
                await registry.getFontIdChain(family, bold, italic);
                if (implicit) return false;
              }
              if (registry.getCachedScriptFallbackIds([script], false, family) !== undefined) return false;
              await registry.getScriptFallbackIds([script], family);
              return true;
            } catch {
              return false;
            }
          }),
        ]);
        const faces = cachedFaces(requirement);
        if (faces && !faces.coverageUnknown) {
          changes.push(await registry.prepareBaseLatin(family, bold, italic, characters ?? [], faces.earlier, key));
        }
        return changes.some(Boolean);
      }));
      if (options.progressive && options.fill?.length) {
        // No chain names these faces, so measurement and the reported change stay as the requirements make them.
        const current = generation;
        const ids = await registry.getSlicedScriptFallbackIds(options.fill).catch(() => []);
        if (current === generation) for (const id of ids) fillIds.add(id);
      }
      return settled.some(Boolean);
    },

    measurementConfigForRequirements(
      requirements,
      own = requirements,
    ): ResidentMeasurementConfig | undefined {
      const marked = own.some((requirement) => requirement.key === PARAGRAPH_MARK_KEY);
      requirements = mergeRequirements(requirements);
      if (requirements.some(requirement => !cachedChain(requirement))) return undefined;
      const fontChains: Record<string, number[]> = {};
      let markFace: number | undefined;
      for (const requirement of requirements) {
        const { familyIds, scriptIds, backstopIds } = cachedChain(requirement, true)!;
        if (implicit && familyIds.length === 0 && backstopIds.length === 0) continue;
        const chain = Array.from(familyIds);
        for (const id of scriptIds) if (!chain.includes(id)) chain.push(id);
        for (const id of backstopIds) {
          if (!chain.includes(id)) chain.push(id);
        }
        if (chain.length > 0) fontChains[requirement.key] = chain;
        const head = chain[0];
        if (marked && requirement.key === PARAGRAPH_MARK_KEY && head !== undefined &&
          head === registry.getCachedFamilyFace(requirement.family, requirement.bold, requirement.italic) &&
          !registry.isProgressive(head) && !scriptIds.includes(head) && !backstopIds.includes(head)) markFace = head;
      }
      if (implicit) {
        const ids = [...new Set(Object.values(fontChains).flat())];
        if (ids.length > 0) fontChains[IMPLICIT_FONT_COVERAGE] = ids;
        if (ids.length > 0 && options.standIns === true) fontChains[IMPLICIT_SYMBOL_SHAPING] = ids;
      }
      if (markFace !== undefined) fontChains[PARAGRAPH_MARK_FACE] = [markFace];
      return {
        fontChains,
        defaults: { fontSize: 11, fontFamily: 'Calibri' },
        compat: {
          compatibilityMode: compat?.compatibilityMode ?? 12,
          noLeading: compat?.noLeading ?? false,
          doNotExpandShiftReturn: compat?.doNotExpandShiftReturn ?? false,
        },
        authoritativeShaping: true,
      };
    },

    coverageCheck(requirements) {
      const chains = new Map<string, FontCoverage[] | null>();
      const settled = new Map<string, Set<string>>();
      for (const requirement of mergeRequirements(requirements)) {
        const chain = cachedChain(requirement);
        if (!chain) continue;
        settled.set(requirement.key, registry.settledBaseLatinCharacters(requirement.key));
        const { earlier, coverageUnknown, backstopIds } = chain;
        const coverage = earlier.map(id => registry.coverageOf(id));
        if (coverageUnknown || earlier.length === 0 || coverage.some(covers => !covers)) {
          chains.set(requirement.key, null);
          continue;
        }
        chains.set(requirement.key, [...coverage, ...backstopIds.map(id => registry.coverageOf(id))]
          .filter((covers): covers is FontCoverage => covers !== undefined));
      }
      return next => mergeRequirements(next).every(requirement => {
        const coverage = chains.get(requirement.key);
        if (coverage === undefined) return false;
        const aliases = symbolFamily(requirement.family);
        const known = settled.get(requirement.key);
        return coverage === null || (requirement.characters ?? []).every(character => known?.has(character) ||
          !baseLatinCandidate(character, false) || (baseLatinAlias(character) && !aliases) ||
          coverage.some(covers => covers(character)));
      });
    },

    clear(): void {
      generation++;
      implicit = false;
      fillIds = new Set();
      registry.clear();
    },
  };
}
