import type { PaintFontCoverage } from '@betteroffice/pptx';
import type { PresentationCommandClient } from '@betteroffice/pptx/worker';
import { createSlicedCoverage, type SlicedCoverageEntry } from '../../../../shared/office-session/slicedCoverage';

let sessions = 0;

interface Batch {
  texts: Set<string>;
  flush?: Promise<string>;
}

const keyOf = (family: string) => family.trim().toLowerCase();
const pageFonts = () => typeof document === 'undefined' ? undefined : document.fonts;

/**
 * The page's side of sliced faces: the worker owns them and fetches their chunks; the page keeps a copy of each
 * revision a paint needed, under its own family name. Text from one paint's tiles is asked for together, and
 * thumbnails batch apart, so the slide being edited never waits for a chunk only a thumbnail needs.
 */
export function createPeerlessFontCoverage(
  client: Pick<PresentationCommandClient, 'readCoverageFont' | 'state'>, current: () => boolean,
): PaintFontCoverage & { readonly thumbnails: PaintFontCoverage; dispose(): void } {
  const session = ++sessions;
  const revisions = createSlicedCoverage({
    fontSet: pageFonts,
    revisionFamily: (name, revision) => `${name} s${session} r${revision}`,
    revisionLifetime: 'caller',
  });
  const isSliced = (key: string) => client.state.slicedFamilies?.some((family) => keyOf(family) === key);

  async function request(name: string, entry: SlicedCoverageEntry, batch: Batch): Promise<string> {
    const key = keyOf(name);
    const currentEntry = () => current() && revisions.get(key) === entry && !!isSliced(key);
    await new Promise((resolve) => setTimeout(resolve, 0));
    const text = [...batch.texts].join('\n');
    batch.texts.clear();
    batch.flush = undefined;
    const have = entry.latest()?.revision ?? null;
    const read = await client.readCoverageFont?.(name, text, have).catch(() => null);
    if (!read || !currentEntry()) return name;
    if (!read.bytes) return entry.at(read.revision)?.family ?? name;
    try {
      return await entry.install(read.revision, read.bytes, undefined, name, currentEntry) ?? name;
    } catch { return name; }
  }

  function lane(): PaintFontCoverage {
    const batches = new Map<string, Batch>();
    return {
      prepare(name, text) {
        const key = keyOf(name);
        const fonts = pageFonts();
        if (!isSliced(key) || !client.readCoverageFont || !fonts || typeof FontFace !== 'function') {
          revisions.forget(key, fonts);
          return Promise.resolve(name);
        }
        const entry = revisions.add(key, name);
        if (!entry) return Promise.resolve(name);
        let batch = batches.get(name);
        if (!batch) batches.set(name, batch = { texts: new Set() });
        batch.texts.add(document.documentElement.dir === 'rtl' ? `${text}\u200f` : text);
        return batch.flush ??= request(name, entry, batch);
      },
      latest: (name) => revisions.get(keyOf(name))?.latest()?.family,
      covers: (name, bold, italic) => !client.state.slicedPlainStyles?.includes(`${keyOf(name)}|${bold ? 1 : 0}|${italic ? 1 : 0}`),
    };
  }

  return {
    ...lane(),
    thumbnails: lane(),
    dispose: revisions.clear,
  };
}

