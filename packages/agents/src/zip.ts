import { strFromU8, strToU8, unzipSync, zipSync, type Zippable } from 'fflate';

/** One part in a zip archive: its bytes are inflated when the archive is read, its text decoded on first use. */
export interface ZipPart {
  readonly name: string;
  text(): string;
  bytes(): Uint8Array;
}

export interface ZipArchive {
  /** The parts the reader inflated, by resolved name. A part the caller skipped is absent. */
  readonly parts: ReadonlyMap<string, ZipPart>;
  /** Every part name in the archive, folders excluded; a part the reader skipped is still named here. */
  readonly names: readonly string[];
}

/** Sizes an archive records for a part before inflation. */
export interface ZipPartSizes {
  readonly compressed: number;
  readonly uncompressed: number;
}

/**
 * The name a part is filed under: no leading slash and no "." or ".." segments, so a path in an archive
 * cannot name a part outside it. Matches how the reader this replaced filed its parts.
 */
function resolveName(path: string): string {
  const parts = path.split('/');
  const resolved: string[] = [];
  for (const [index, part] of parts.entries()) {
    if (part === '.' || (part === '' && index !== 0 && index !== parts.length - 1)) continue;
    if (part === '..') resolved.pop();
    else resolved.push(part);
  }
  return resolved.join('/');
}

/** Reads a zip archive. Rejects when the bytes are not a valid archive or an included part cannot be inflated. */
export function readZip(source: ArrayBuffer | Uint8Array, include: (name: string, sizes: ZipPartSizes) => boolean = () => true): Promise<ZipArchive> {
  try {
    const names = new Set<string>();
    const inflated = unzipSync(source instanceof Uint8Array ? source : new Uint8Array(source), {
      filter: entry => {
        const name = resolveName(entry.name);
        if (!name || name.endsWith('/')) return false;
        names.add(name);
        return include(name, { compressed: entry.size, uncompressed: entry.originalSize });
      },
    });
    const parts = new Map<string, ZipPart>();
    for (const [raw, data] of Object.entries(inflated)) {
      const name = resolveName(raw);
      let text: string | undefined;
      parts.set(name, { name, text: () => (text ??= strFromU8(data)), bytes: () => data });
    }
    return Promise.resolve({ parts, names: [...names] });
  } catch (error) {
    return Promise.reject(error);
  }
}

/** Writes a zip archive of UTF-8 text parts, deflated, every entry stamped 1980-01-01 00:00 so the same parts always give the same bytes. */
export function writeZip(parts: Record<string, string>): Uint8Array {
  const entries: Zippable = {};
  for (const [name, text] of Object.entries(parts)) entries[name] = strToU8(text);
  return zipSync(entries, { level: 6, mtime: new Date(1980, 0, 1) });
}
