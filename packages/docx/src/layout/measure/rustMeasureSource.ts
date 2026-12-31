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
  /** What `requirement` is measured as: its first usable alternate when it has no face of its own; `undefined` until the faces that decide it settle. */
  const measuredAs = (requirement: ResidentFontRequirement): ResidentFontRequirement | undefined => {
    const { alternates, exactAlternates, ...own } = requirement;
    if (!alternates?.length) return requirement;
    const { bold, italic } = own;
    const settled = (family: string) => registry.getCachedFontIdChain(family, bold, italic, false) !== undefined;
    if (!settled(own.family)) return undefined;
    if (hosted?.has(own.family.trim().toLowerCase()) || registry.getCachedFamilyFace(own.family, bold, italic) !== undefined) return own;
    for (const family of alternates) {
      if (!settled(family)) return undefined;
      if (exactAlternates ? registry.isFamilyFaceSupplied(family, bold, italic)
        : registry.getCachedFamilyFace(family, bold, italic) !== undefined) {
        return { ...own, family, key: `${family.toLowerCase()}|${bold ? 1 : 0}|${italic ? 1 : 0}` };
      }
    }
    return own;
  };
  /** Loads the faces {@link measuredAs} decides by, stopping at the alternate it picks; whether any was new. */
  const prepareAlternates = async (requirement: ResidentFontRequirement): Promise<boolean> => {
    let changed = false;
    for (const family of requirement.alternates?.length ? [requirement.family, ...requirement.alternates] : []) {
      if (measuredAs(requirement) !== undefined) break;
      if (registry.getCachedFontIdChain(family, requirement.bold, requirement.italic, false) !== undefined) continue;
      try {
        await registry.getFontIdChain(family, requirement.bold, requirement.italic);
        changed = true;
      } catch {}
    }
    return changed;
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
      requirements = mergeRequirements(requirements);
      let found = false;
      if (requirements.some(({ alternates }) => alternates?.length)) {
        found = (await Promise.all(requirements.map(prepareAlternates))).some(Boolean);
        requirements = mergeRequirements(requirements.map(requirement => measuredAs(requirement) ?? requirement));
      }
      const settled = await Promise.all(
        requirements.flatMap((requirement) => [
          (async () => {
            try {
              const cached = registry.getCachedFontIdChain(
                requirement.family,
                requirement.bold,
                requirement.italic,
                false,
              );
              if (cached !== undefined) return false;
              await registry.getFontIdChain(
                requirement.family,
                requirement.bold,
                requirement.italic,
              );
              return true;
            } catch {
              return false;
            }
          })(),
          ...Array.from(new Set(requirement.scripts ?? []), async (script) => {
            try {
              if (hosted?.has(requirement.family.trim().toLowerCase())) {
                await registry.getFontIdChain(requirement.family, requirement.bold, requirement.italic);
                if (implicit) return false;
              }
              if (
                registry.getCachedScriptFallbackIds([script], false, requirement.family) !==
                undefined
              )
                return false;
              await registry.getScriptFallbackIds([script], requirement.family);
              return true;
            } catch {
              return false;
            }
          }),
        ]),
      );
      const backstops = await Promise.all(requirements.map(async (requirement) => {
        if (hostedCoverageUnknown(requirement.family)) return false;
        const earlier = [
          ...(registry.getCachedFontIdChain(requirement.family, requirement.bold, requirement.italic, false) ?? []),
          ...(implicit && hosted?.has(requirement.family.trim().toLowerCase()) ? [] :
            registry.getCachedScriptFallbackIds(requirement.scripts ?? [], false, requirement.family) ?? []),
        ];
        return registry.prepareBaseLatin(requirement.family, requirement.bold, requirement.italic,
          requirement.characters ?? [], earlier, requirement.key);
      }));
      if (options.progressive && options.fill?.length) {
        // No chain names these faces, so measurement and the reported change stay as the requirements make them.
        const current = generation;
        const ids = await registry.getSlicedScriptFallbackIds(options.fill).catch(() => []);
        if (current === generation) for (const id of ids) fillIds.add(id);
      }
      return found || settled.some(Boolean) || backstops.some(Boolean);
    },

    measurementConfigForRequirements(
      requirements,
      own = requirements,
    ): ResidentMeasurementConfig | undefined {
      const marked = own.some((requirement) => requirement.key === PARAGRAPH_MARK_KEY);
      const asked = mergeRequirements(requirements);
      const measured = asked.map(requirement => measuredAs(requirement));
      if (!measured.every(requirement => requirement !== undefined)) return undefined;
      requirements = mergeRequirements(measured);
      const settled = requirements.map((requirement) => ({
        requirement,
        familyIds: registry.getCachedFontIdChain(
          requirement.family,
          requirement.bold,
          requirement.italic,
          false,
        ),
        scriptIds: implicit && hosted?.has(requirement.family.trim().toLowerCase()) ? [] : registry.getCachedScriptFallbackIds(
          requirement.scripts ?? [],
          false,
          requirement.family,
        ),
      }));
      if (
        settled.some(
          ({ requirement, familyIds, scriptIds }) =>
            familyIds === undefined || scriptIds === undefined ||
            (!hostedCoverageUnknown(requirement.family) &&
              registry.getCachedBaseLatinIds(requirement.family, requirement.bold, requirement.italic,
                requirement.characters, [...familyIds, ...scriptIds], requirement.key) === undefined),
        )
      )
        return undefined;
      const fontChains: Record<string, number[]> = {};
      let markFace: number | undefined;
      for (const { requirement } of settled) {
        const familyIds = registry.getCachedFontIdChain(
          requirement.family,
          requirement.bold,
          requirement.italic,
        );
        const scriptIds = implicit && hosted?.has(requirement.family.trim().toLowerCase()) ? [] : registry.getCachedScriptFallbackIds(
          requirement.scripts ?? [],
          true,
          requirement.family,
        );
        if (familyIds === undefined || scriptIds === undefined)
          return undefined;
        const backstopIds = hostedCoverageUnknown(requirement.family) ? [] :
          registry.getCachedBaseLatinIds(requirement.family, requirement.bold, requirement.italic,
            requirement.characters, [...familyIds, ...scriptIds], requirement.key);
        if (backstopIds === undefined) return undefined;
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
      if (asked.some(({ alternates }) => alternates?.length)) {
        const chains = { ...fontChains };
        for (const key of Object.keys(fontChains)) delete fontChains[key];
        asked.forEach(({ key, family, bold, italic, alternates }, index) => {
          const chain = chains[measured[index]!.key];
          if (chain) fontChains[key] = chain;
          // A face that failed to load is tried again, as the chains read above are.
          if (alternates?.length) for (const name of [family, ...alternates]) registry.getCachedFontIdChain(name, bold, italic);
        });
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
      const measured = new Map<string, ResidentFontRequirement>();
      for (const requirement of mergeRequirements(requirements)) {
        const used = measuredAs(requirement);
        if (used) measured.set(requirement.key, used);
      }
      for (const requirement of mergeRequirements([...measured.values()])) {
        settled.set(requirement.key, registry.settledBaseLatinCharacters(requirement.key));
        const familyIds = registry.getCachedFontIdChain(requirement.family, requirement.bold, requirement.italic, false);
        const scriptIds = implicit && hosted?.has(requirement.family.trim().toLowerCase()) ? [] :
          registry.getCachedScriptFallbackIds(requirement.scripts ?? [], false, requirement.family);
        if (familyIds === undefined || scriptIds === undefined) continue;
        const earlier = [...familyIds, ...scriptIds];
        const coverage = earlier.map(id => registry.coverageOf(id));
        if (hostedCoverageUnknown(requirement.family) || earlier.length === 0 || coverage.some(covers => !covers)) {
          chains.set(requirement.key, null);
          continue;
        }
        const backstopIds = registry.getCachedBaseLatinIds(requirement.family, requirement.bold, requirement.italic,
          requirement.characters, earlier, requirement.key);
        if (backstopIds === undefined) continue;
        chains.set(requirement.key, [...coverage, ...backstopIds.map(id => registry.coverageOf(id))]
          .filter((covers): covers is FontCoverage => covers !== undefined));
      }
      return next => mergeRequirements(next).every(asked => {
        const used = measured.get(asked.key);
        const requirement = used ? { ...asked, key: used.key, family: used.family } : asked;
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
