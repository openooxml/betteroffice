import { engines } from '#agents-engines';
import { openDocx, type DocxAgentDocument } from './document';
import { initializeEngine } from './engine-loader';
import { openPptx, type PptxAgentPresentation } from './pptx';
import { initialize } from './prototype';
import { DocumentToolError, type EngineChoice, type OfficeFormat, type OpenOptions } from './types';
import { openXlsx, type XlsxAgentWorkbook } from './xlsx';

export type OfficeDocument = DocxAgentDocument | XlsxAgentWorkbook | PptxAgentPresentation;

const mainParts = new Map<string, OfficeFormat>([
  ['word/document.xml', 'docx'], ['xl/workbook.xml', 'xlsx'], ['ppt/presentation.xml', 'pptx'],
]);

export function detectFormat(bytes: Uint8Array): OfficeFormat | null {
  try { return sniffZip(bytes); }
  catch { return null; }
}

function zip64DirectoryLocation(view: DataView, locator: number) {
  if (locator < 0 || view.getUint32(locator, true) !== 0x07064b50 ||
      view.getUint32(locator + 4, true) !== 0 || view.getUint32(locator + 16, true) !== 1) return null;
  const end = Number(view.getBigUint64(locator + 8, true));
  if (end + 56 > locator || view.getUint32(end, true) !== 0x06064b50 ||
      view.getBigUint64(end + 4, true) !== BigInt(locator - end - 12) ||
      view.getUint32(end + 16, true) !== 0 || view.getUint32(end + 20, true) !== 0 ||
      view.getBigUint64(end + 24, true) !== view.getBigUint64(end + 32, true)) return null;
  const count = Number(view.getBigUint64(end + 32, true));
  const start = Number(view.getBigUint64(end + 48, true));
  const size = Number(view.getBigUint64(end + 40, true));
  return start + size === end && count <= size / 46 ? { count, start, size, end } : null;
}

function directoryLocation(view: DataView, footer: number) {
  const disk = view.getUint16(footer + 4, true);
  const directoryDisk = view.getUint16(footer + 6, true);
  if ((disk === 0 || disk === 0xffff) && (directoryDisk === 0 || directoryDisk === 0xffff)) {
    const zip64 = zip64DirectoryLocation(view, footer - 20);
    if (zip64) return zip64;
  }
  const count = view.getUint16(footer + 10, true);
  if (disk !== 0 || directoryDisk !== 0 || count !== view.getUint16(footer + 8, true)) return null;
  return { count, start: view.getUint32(footer + 16, true), size: view.getUint32(footer + 12, true), end: footer };
}

function localMember(view: DataView, central: number, extraStart: number, extraEnd: number) {
  const size = view.getUint32(central + 20, true);
  const offset = view.getUint32(central + 42, true);
  if (size !== 0xffffffff && offset !== 0xffffffff) return { size, offset };
  for (let at = extraStart; at + 4 <= extraEnd;) {
    const next = at + 4 + view.getUint16(at + 2, true);
    if (next > extraEnd) return null;
    if (view.getUint16(at, true) === 1) {
      let value = at + 4 + (view.getUint32(central + 24, true) === 0xffffffff ? 8 : 0);
      if (value + (size === 0xffffffff ? 8 : 0) + (offset === 0xffffffff ? 8 : 0) > next) return null;
      const localSize = size === 0xffffffff ? Number(view.getBigUint64(value, true)) : size;
      if (size === 0xffffffff) value += 8;
      return { size: localSize, offset: offset === 0xffffffff ? Number(view.getBigUint64(value, true)) : offset };
    }
    at = next;
  }
  return null;
}

function sniffZip(bytes: Uint8Array): OfficeFormat | null {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const floor = Math.max(0, view.byteLength - 22 - 0xffff);
  let footer = view.byteLength - 22;
  for (; footer >= floor; footer--) {
    if (view.getUint32(footer, true) === 0x06054b50 && footer + 22 + view.getUint16(footer + 20, true) === view.byteLength) break;
  }
  if (footer < floor) return null;
  const directory = directoryLocation(view, footer);
  if (!directory) return null;
  const { count, start, size, end } = directory;
  if (start + size !== end || count > size / 46) return null;
  const decoder = new TextDecoder();
  let offset = start;
  let hasContentTypes = false;
  let format: OfficeFormat | null = null;
  for (let index = 0; index < count; index++) {
    if (offset + 46 > end || view.getUint32(offset, true) !== 0x02014b50) return null;
    const nameStart = offset + 46;
    const nameEnd = nameStart + view.getUint16(offset + 28, true);
    const extraEnd = nameEnd + view.getUint16(offset + 30, true);
    const next = extraEnd + view.getUint16(offset + 32, true);
    if (next > end) return null;
    const name = decoder.decode(bytes.subarray(nameStart, nameEnd));
    const main = mainParts.get(name);
    if (main || name === '[Content_Types].xml') {
      const member = localMember(view, offset, nameEnd, extraEnd);
      if (!member) return null;
      const { offset: local, size } = member;
      const localEnd = local + 30 + nameEnd - nameStart;
      if (localEnd > start || view.getUint32(local, true) !== 0x04034b50 || (view.getUint16(local + 6, true) & 1) !== 0 ||
          view.getUint16(local + 26, true) !== nameEnd - nameStart || decoder.decode(bytes.subarray(local + 30, localEnd)) !== name ||
          localEnd + view.getUint16(local + 28, true) + size > start) return null;
      if (main) {
        if (format && format !== main) return null;
        format = main;
      } else {
        hasContentTypes = true;
      }
    }
    offset = next;
  }
  return hasContentTypes && offset === end ? format : null;
}

export async function openDocument(bytes: Uint8Array, options: OpenOptions = {}): Promise<OfficeDocument> {
  const format = options.format ?? detectFormat(bytes);
  if (!format) throw new DocumentToolError('UNSUPPORTED_FORMAT', 'Expected a DOCX, XLSX, or PPTX package.');
  const { engine, name } = options;
  if (format === 'docx') return openDocx(bytes, { engine, name });
  if (format === 'xlsx') return openXlsx(bytes, { engine, name });
  return openPptx(bytes, { engine, name });
}

export async function engineInfo(format: OfficeFormat, engine: EngineChoice = 'auto'): Promise<{ format: OfficeFormat; engine: 'native' | 'wasm'; version: string }> {
  if (format === 'docx') {
    const resolved = await engines.load(format, engine);
    const version = await initializeEngine(format, engine, async () => {
      const session = await resolved.module.yrs.createYrsSession();
      try { return await resolved.module.version(); }
      finally { session.destroy(); }
    });
    return { format, engine: resolved.native ? 'native' : 'wasm', version };
  }
  const resolved = await engines.load(format, engine);
  const version = await initializeEngine(format, engine, async () => {
    await initialize(format, resolved.module.initWasm, undefined, resolved.native);
    return resolved.module.wasmVersion();
  });
  return { format, engine: resolved.native ? 'native' : 'wasm', version };
}
