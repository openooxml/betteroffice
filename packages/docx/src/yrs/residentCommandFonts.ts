import { isEngineTrap } from '@betteroffice/shared/office-session/trap';
import type { RustTextEngine } from '../layout/measure/rustMeasureSource';
import type { YrsResidentFontRegistration } from './index';

export function collectCommandFonts(signal?: AbortSignal) {
  const fonts: YrsResidentFontRegistration[] = [];
  let disposed = false;
  const dispose = () => {
    disposed = true;
    fonts.length = 0;
    signal?.removeEventListener('abort', dispose);
  };
  const append = (font: YrsResidentFontRegistration) => {
    signal?.throwIfAborted();
    if (disposed) throw new Error('DOCX command fonts are disposed');
    return fonts.push(font instanceof Uint8Array ? font.slice() : font) - 1;
  };
  const engine: RustTextEngine = {
    registerFont: (bytes) => append(bytes),
    registerSubstituteFont: (substituteOf, family) => append({ substituteOf, family }),
    clearFonts: dispose,
  };
  signal?.throwIfAborted();
  signal?.addEventListener('abort', dispose, { once: true });
  return { fonts, engine, dispose };
}

/** Gives a style whose own face is not loaded yet the chain of the closest style its family has, and marks it. Returns the keys it added. */
function addStandInStyles(chains: Record<string, number[]>): string[] {
  const families = new Set(Object.keys(chains).flatMap(key => /^(.+)\|[01]\|[01]$/s.exec(key)?.[1] ?? []));
  const loaded = { ...chains };
  const added: string[] = [];
  for (const family of families) for (const bold of [0, 1]) for (const italic of [0, 1]) {
    const upright = [[1 - bold, 0], [bold, 1], [1 - bold, 1]];
    const slanted = [[bold, 0], [1 - bold, 1], [1 - bold, 0]];
    const standIn = (italic ? slanted : upright).map(([b, i]) => loaded[`${family}|${b}|${i}`]).find(Boolean);
    const key = `${family}|${bold}|${italic}`;
    if (loaded[key] || !standIn) continue;
    const mark = `${key}|stand-in`;
    chains[key] = [...standIn];
    chains[mark] = [];
    added.push(key, mark);
  }
  return added;
}

export function registerCommandFonts(
  engine: Pick<RustTextEngine, 'registerFont' | 'registerSubstituteFont'>,
  fonts: readonly YrsResidentFontRegistration[],
) {
  const ids: (number | null)[] = [];
  const resolve = (slot: number): number | null => {
    if (!Number.isSafeInteger(slot) || slot < 0 || slot >= ids.length) {
      throw new Error('Invalid DOCX command font slot');
    }
    return ids[slot];
  };
  for (const font of fonts) {
    let id: number | null;
    if (font instanceof Uint8Array) {
      try { id = engine.registerFont(font); }
      catch (error) {
        if (isEngineTrap(error)) throw error;
        id = null;
      }
    } else {
      const base = resolve(font.substituteOf);
      try { id = base === null ? null : engine.registerSubstituteFont?.(base, font.family) ?? base; }
      catch (error) {
        if (isEngineTrap(error)) throw error;
        id = base;
      }
    }
    if (id !== null && (!Number.isSafeInteger(id) || id < 0)) throw new Error('Invalid DOCX command font ID');
    ids.push(id);
  }
  const remap = (json: string, fontChains?: Record<string, number[]>): string => {
    const visit = (value: unknown): void => {
      if (!value || typeof value !== 'object') return;
      for (const [key, child] of Object.entries(value)) {
        if (key === 'fontChains' && child && typeof child === 'object') {
          const chains: Record<string, number[]> = {};
          for (const [family, chain] of Object.entries(fontChains ?? child)) {
            if (!Array.isArray(chain)) throw new Error('Invalid DOCX command font chain');
            const mapped = chain.map(resolve).filter((id): id is number => id !== null);
            if (mapped.length) chains[family] = [...new Set(mapped)];
          }
          const target = value as Record<string, unknown>;
          const standIns = addStandInStyles(chains);
          if (standIns.length) target.standInFonts = standIns;
          else delete target.standInFonts;
          target[key] = chains;
        } else visit(child);
      }
    };
    const value: unknown = JSON.parse(json || '{}');
    visit(value);
    return JSON.stringify(value);
  };
  return { ids, remap };
}
