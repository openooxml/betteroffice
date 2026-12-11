// @betteroffice/agents declaration open-document.d.ts
// Regenerate: bun scripts/api-surface.ts --write agents
import { type DocxAgentDocument } from './document';
import { type PptxAgentPresentation } from './pptx';
import { type EngineChoice, type OfficeFormat, type OpenOptions } from './types';
import { type XlsxAgentWorkbook } from './xlsx';
export type OfficeDocument = DocxAgentDocument | XlsxAgentWorkbook | PptxAgentPresentation;
export declare function detectFormat(bytes: Uint8Array): OfficeFormat | null;
export declare function openDocument(bytes: Uint8Array, options?: OpenOptions): Promise<OfficeDocument>;
export declare function engineInfo(format: OfficeFormat, engine?: EngineChoice): Promise<{
    format: OfficeFormat;
    engine: 'native' | 'wasm';
    version: string;
}>;
