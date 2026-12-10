import { createRustMeasureSource, fontRequirementCharacters, type ResidentFontRequirement } from '@betteroffice/docx/layout';
import type { EmbeddedFontFace, FontDefinition as LegacyFontDefinition } from '@betteroffice/docx/utils';
import { decodeFontFace } from '@betteroffice/docx';
import { FontOptionsError, type FontDefinition } from '@betteroffice/fonts/options';
import type { DocxFontEnvironment, YrsResidentFontRegistration } from '@betteroffice/docx/yrs';
import type { DocxEditorProps } from '../../DocxEditor';
import { hostedFontProvider } from '../../../hooks/hostedFonts';

export const preloadedAppFontFaces = new WeakMap<NonNullable<DocxEditorProps['fonts']>, () => Promise<EmbeddedFontFace[]>>();

const WOFF2_SIGNATURE = [0x77, 0x4f, 0x46, 0x32];

export async function sfntAppFace(family: string, data: ArrayBuffer): Promise<ArrayBuffer> {
  const bytes = new Uint8Array(data);
  if (!WOFF2_SIGNATURE.every((byte, index) => bytes[index] === byte)) return data;
  try {
    return (await decodeFontFace(bytes, { codec: 'woff2', maxOutput: 64 * 1024 * 1024 })).font;
  } catch {
    throw new FontOptionsError('InvalidFontOptions', `fonts: "${family}" is not a decodable WOFF2 face`);
  }
}

export async function customWorkerFontFaces(fonts: ReadonlyArray<FontDefinition | LegacyFontDefinition> | undefined, signal: AbortSignal): Promise<EmbeddedFontFace[]> {
  return Promise.all((fonts ?? []).map(async font => {
    let data: ArrayBuffer;
    if ('data' in font && font.data !== undefined) {
      const bytes = ArrayBuffer.isView(font.data) ? font.data : new Uint8Array(font.data);
      data = new Uint8Array(bytes).buffer;
    } else {
      const response = await fetch(String('src' in font ? font.src : undefined), { signal });
      if (!response.ok) throw new Error(`DOCX font ${font.family} failed to load: ${response.status}`);
      data = await response.arrayBuffer();
    }
    signal.throwIfAborted();
    data = await sfntAppFace(font.family, data);
    signal.throwIfAborted();
    const weight = font.weight === 'normal' ? 400 :
      font.weight === 'bold' || font.weight === 'bolder' ? 700 : Number(font.weight);
    const style = 'style' in font && font.style === 'italic' ? 'italic' : 'normal';
    return { family: font.family, data, weight: weight >= 600 ? 'bold' : 'normal', style, subsetted: false };
  }));
}

export function appFontRequirements(faces: EmbeddedFontFace[]): ResidentFontRequirement[] {
  return faces.map(({ family, weight, style }) => ({
    key: `${family.toLowerCase()}|${weight === 'bold' ? 1 : 0}|${style === 'italic' ? 1 : 0}`, family,
    bold: weight === 'bold', italic: style === 'italic',
  }));
}

export function fontEnvironmentForRegistrations(fonts: YrsResidentFontRegistration[], chains: Record<string, number[]>,
  requirements: ResidentFontRequirement[], families: string[],
  registeredStyles?: ReadonlyMap<number, Pick<ResidentFontRequirement, 'family' | 'bold' | 'italic'>>,
  progressive: DocxFontEnvironment['progressive'] = []): DocxFontEnvironment {
  const styles = new Map<number, Pick<ResidentFontRequirement, 'family' | 'bold' | 'italic'>>(registeredStyles);
  for (const [key, slots] of Object.entries(chains)) {
    if (key.startsWith('@betteroffice/fonts/')) continue;
    const [family, bold, italic] = key.split('|');
    const requirement = requirements.find(item => item.key === key) ?? { key, family: family!, bold: bold === '1', italic: italic === '1' };
    for (const slot of slots) if (!styles.has(slot)) styles.set(slot, requirement);
  }
  return { faces: fonts.map((font, index) => {
    if (!(font instanceof Uint8Array)) return { ...font };
    const style = styles.get(index);
    return { family: style?.family ?? 'Liberation Sans', data: font,
      weight: style?.bold ? 'bold' : 'normal', style: style?.italic ? 'italic' : 'normal' };
  }), chains: structuredClone(chains), families: [...new Set([...families, ...Array.from(registeredStyles?.values() ?? [], face => face.family)])],
  ...(progressive.length ? { progressive: structuredClone(progressive) } : {}) };
}

/**
 * `prepared` extended by every requirement of `next` it does not cover, or null when it covers all.
 * A requirement covers one with its key only with the same scripts in the same order: they fix the chain.
 * New characters alone count only when `covers` cannot place them in the fonts already registered;
 * it judges only the requirements that gained characters.
 */
export function uncoveredFontRequirements(prepared: readonly ResidentFontRequirement[],
  next: readonly ResidentFontRequirement[],
  covers?: (requirements: ResidentFontRequirement[]) => boolean): ResidentFontRequirement[] | null {
  const byKey = new Map(prepared.map(requirement => [requirement.key, requirement]));
  const added: ResidentFontRequirement[] = [];
  let chainsChanged = false;
  for (const requirement of next) {
    const known = byKey.get(requirement.key);
    const characters = fontRequirementCharacters(requirement);
    const knownCharacters = known ? fontRequirementCharacters(known) : [];
    const covered = new Set(knownCharacters);
    const sameChain = !!known && (known.scripts ?? []).join() === (requirement.scripts ?? []).join();
    if (sameChain && characters.every(character => covered.has(character))) continue;
    const extended = known ? {
      ...requirement, characters: [...new Set([...knownCharacters, ...characters])].sort(),
    } : requirement;
    byKey.set(requirement.key, extended);
    added.push(extended);
    chainsChanged ||= !sameChain;
  }
  if (added.length === 0) return null;
  return !chainsChanged && covers?.(added) ? null : [...byKey.values()];
}

export async function prepareWorkerFontEnvironment(options: {
  fonts: ReadonlyArray<FontDefinition | LegacyFontDefinition> | undefined;
  embedded: EmbeddedFontFace[];
  requirements: ResidentFontRequirement[];
  /** The document's own requirements, by default `requirements`; they decide whether the tracked paragraph mark names a face. */
  own?: readonly ResidentFontRequirement[];
  families: string[];
  provider: DocxEditorProps['measurementFontProvider'];
  runtime?: Parameters<typeof createRustMeasureSource>[0]['runtime'];
  compat: Parameters<ReturnType<typeof createRustMeasureSource>['setCompat']>[0];
  signal: AbortSignal;
  onCoverage?: (covers: (requirements: ResidentFontRequirement[]) => boolean) => void;
  /** Register sliced script-fallback faces from their skeleton and core; the worker loads their outlines. */
  progressive?: boolean;
  /** Scripts whose sliced fallback face the worker loads whole in the background, as `preloadFontScripts` asks. */
  fill?: Parameters<typeof createRustMeasureSource>[0]['fill'];
}): Promise<DocxFontEnvironment> {
  const fonts: YrsResidentFontRegistration[] = [];
  const styles = new Map<number, Pick<ResidentFontRequirement, 'family' | 'bold' | 'italic'>>();
  const measurement = createRustMeasureSource({ bundled: hostedFontProvider(options.provider, options.fonts), runtime: options.runtime,
    progressive: options.progressive, fill: options.fill, engine: {
    registerFont(bytes, face) {
      options.signal.throwIfAborted();
      const id = fonts.push(bytes) - 1;
      if (face) styles.set(id, face);
      return id;
    },
    registerSubstituteFont(substituteOf, family) { return fonts.push({ substituteOf, family }) - 1; },
    clearFonts() { fonts.length = 0; },
  } });
  try {
    measurement.setCompat(options.compat);
    const preloaded = options.fonts && preloadedAppFontFaces.get(options.fonts);
    const custom = await (preloaded ? preloaded() : customWorkerFontFaces(options.fonts, options.signal));
    options.signal.throwIfAborted();
    measurement.setEmbeddedFaces(options.embedded, custom);
    const requirements = [...options.requirements, ...appFontRequirements(custom)];
    await measurement.prepareFontRequirements(requirements);
    options.signal.throwIfAborted();
    const config = measurement.measurementConfigForRequirements(requirements, options.own ?? options.requirements);
    if (!config) throw new Error('DOCX worker fonts are not ready');
    options.onCoverage?.(measurement.coverageCheck(requirements));
    const progressive = await measurement.progressiveFonts?.() ?? [];
    options.signal.throwIfAborted();
    return fontEnvironmentForRegistrations(fonts, config.fontChains, requirements,
      [...options.families, ...custom.map(face => face.family)], styles, progressive);
  } finally { measurement.setEmbeddedFaces([]); measurement.clear(); }
}
