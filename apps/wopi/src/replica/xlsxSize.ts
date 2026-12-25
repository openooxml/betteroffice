import { createInflateRaw } from "node:zlib";

/** Opening more cells takes over a gigabyte of memory and blocks the server for too long. */
export const MAX_XLSX_CELLS = 500_000;
const MAX_XML_BYTES = 512 * 1024 * 1024;

const END_OF_DIRECTORY = 0x06054b50;
const DIRECTORY_ENTRY = 0x02014b50;
const STORED = 0;
const DEFLATED = 8;
/** Longer than a prefixed `<c ` tag cut in two by a chunk boundary. */
const TAIL = 64;

function* xmlParts(zip: Buffer): Generator<{ method: number; data: Buffer }> {
  let end = zip.length - 22;
  while (end >= 0 && zip.readUInt32LE(end) !== END_OF_DIRECTORY) end -= 1;
  if (end < 0) return;
  let at = zip.readUInt32LE(end + 16);
  while (at + 46 <= zip.length && zip.readUInt32LE(at) === DIRECTORY_ENTRY) {
    const nameEnd = at + 46 + zip.readUInt16LE(at + 28);
    const local = zip.readUInt32LE(at + 42);
    // The calculation chain names each formula cell again.
    if (/(?<!\/calcChain)\.xml$/i.test(zip.toString("utf8", at + 46, nameEnd)) && local + 30 <= zip.length) {
      const start = local + 30 + zip.readUInt16LE(local + 26) + zip.readUInt16LE(local + 28);
      yield { method: zip.readUInt16LE(at + 10), data: zip.subarray(start, start + zip.readUInt32LE(at + 20)) };
    }
    at = nameEnd + zip.readUInt16LE(at + 30) + zip.readUInt16LE(at + 32);
  }
}

/** Whether a workbook has more than `max` cells. Damaged files are left for the engine to report. */
export async function hasTooManyCells(bytes: Uint8Array, max = MAX_XLSX_CELLS): Promise<boolean> {
  const zip = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let cells = 0;
  let size = 0;
  let tail = "";
  const add = (chunk: Buffer): boolean => {
    size += chunk.length;
    const text = tail + chunk.toString("latin1");
    const tag = /<(?:[\w.-]+:)?c[\s/>]/g;
    let after = 0;
    while (tag.test(text)) {
      cells += 1;
      after = tag.lastIndex;
    }
    tail = text.slice(Math.max(after, text.length - TAIL));
    return cells > max || size > MAX_XML_BYTES;
  };
  try {
    for (const { method, data } of xmlParts(zip)) {
      tail = "";
      if (method === STORED && add(data)) return true;
      if (method !== DEFLATED) continue;
      const inflate = createInflateRaw({ chunkSize: 1024 * 1024 });
      inflate.end(data);
      try {
        for await (const chunk of inflate) if (add(chunk as Buffer)) return true;
      } catch {}
    }
  } catch {}
  return false;
}
