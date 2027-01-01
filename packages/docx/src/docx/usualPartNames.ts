import { partReader, sameBytes } from './modelSave';
import { preloadOpcWasm, rezipContainer, unzipContainer } from './wasm';

/**
 * `source` with its parts under the names a save gives them, `source` itself where they have those.
 * @internal
 */
export async function withUsualPartNames(source: Uint8Array): Promise<Uint8Array> {
  await preloadOpcWasm();
  const own = partReader(new Uint8Array(source).buffer);
  const parts = unzipContainer(source);
  const isAsNamed = ([path, bytes]: [string, Uint8Array]) => {
    if (path !== '[Content_Types].xml' && !path.endsWith('.rels')) return true;
    const held = own.read(path);
    return !!held && sameBytes(held, bytes);
  };
  return Object.entries(parts).every(isAsNamed) ? source : rezipContainer(parts);
}
