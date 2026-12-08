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
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const floor = Math.max(0, view.byteLength - 22 - 0xffff);
  let end = view.byteLength - 22;
  for (; end >= floor; end--) {
    if (view.getUint32(end, true) === 0x06054b50 && end + 22 + view.getUint16(end + 20, true) === view.byteLength) break;
  }
  if (end < floor || view.getUint32(end + 4, true) !== 0) return null;

  const count = view.getUint16(end + 10, true);
  const start = view.getUint32(end + 16, true);
  if (start + view.getUint32(end + 12, true) !== end || count !== view.getUint16(end + 8, true)) return null;
  const decoder = new TextDecoder();
  let offset = start;
  let hasContentTypes = false;
  let format: OfficeFormat | null = null;
  for (let index = 0; index < count; index++) {
    if (offset + 46 > end || view.getUint32(offset, true) !== 0x02014b50) return null;
    const nameStart = offset + 46;
    const nameEnd = nameStart + view.getUint16(offset + 28, true);
    const next = nameEnd + view.getUint16(offset + 30, true) + view.getUint16(offset + 32, true);
    if (next > end) return null;
    const name = decoder.decode(bytes.subarray(nameStart, nameEnd));
    const main = mainParts.get(name);
    if (main || name === '[Content_Types].xml') {
      const local = view.getUint32(offset + 42, true);
      const localEnd = local + 30 + nameEnd - nameStart;
      if (localEnd > start || view.getUint32(local, true) !== 0x04034b50 || (view.getUint16(local + 6, true) & 1) !== 0 ||
          view.getUint16(local + 26, true) !== nameEnd - nameStart || decoder.decode(bytes.subarray(local + 30, localEnd)) !== name ||
          localEnd + view.getUint16(local + 28, true) + view.getUint32(offset + 20, true) > start) return null;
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
  const format = detectFormat(bytes);
  if (!format) throw new DocumentToolError('UNSUPPORTED_FORMAT', 'Expected a DOCX, XLSX, or PPTX package.');
  if (options.format && options.format !== format) {
    throw new DocumentToolError('UNSUPPORTED_FORMAT', `Expected ${options.format.toUpperCase()}, found ${format.toUpperCase()}.`);
  }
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
