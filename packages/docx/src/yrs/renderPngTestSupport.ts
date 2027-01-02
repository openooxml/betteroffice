import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm } from '../wasm/opc';
import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from '../docx/rezip/parts';

export const ENGINES = [{ kind: 'wasm' }, { kind: 'native' }] as const;

export async function preloadEngines(): Promise<void> {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}

let restore: (() => void) | undefined;

export function restoreBrowser(): void {
  restore?.();
  restore = undefined;
}

/** Canvas globals that record what a wasm-engine export draws; {@link restoreBrowser} removes them. */
export function stubBrowser() {
  restoreBrowser();
  const calls = { sizes: [] as [number, number][], fills: 0, encoded: 0, scales: [] as number[][], bitmaps: 0 };
  class Canvas {
    constructor(public width: number, public height: number) {}
    getContext() {
      const last = calls.sizes[calls.sizes.length - 1];
      if (last?.[0] !== this.width || last?.[1] !== this.height) calls.sizes.push([this.width, this.height]);
      return new Proxy({} as Record<string, unknown>, {
        get(target, property) {
          if (property === 'fill') return () => { calls.fills++; };
          if (property === 'scale') return (x: number, y: number) => { calls.scales.push([x, y]); };
          if (property === 'measureText') return (text: string) => ({ width: text.length });
          if (property === 'createLinearGradient' || property === 'createRadialGradient' || property === 'createPattern') return () => ({ addColorStop: () => undefined });
          return property in target ? target[property as string] : () => undefined;
        },
        set(target, property, value) { target[property as string] = value; return true; },
      });
    }
    convertToBlob(request: { type: string }) { calls.encoded++; return Promise.resolve(new Blob(['png'], { type: request.type })); }
  }
  class Path { moveTo() {} lineTo() {} quadraticCurveTo() {} bezierCurveTo() {} closePath() {} addPath() {} }
  const scope = globalThis as Record<string, unknown>;
  const saved = { OffscreenCanvas: scope.OffscreenCanvas, Path2D: scope.Path2D, Image: scope.Image, createImageBitmap: scope.createImageBitmap };
  Object.assign(scope, {
    OffscreenCanvas: Canvas, Path2D: Path, Image: undefined,
    createImageBitmap: () => { calls.bitmaps++; return Promise.resolve({ width: 4, height: 4, close: () => undefined }); },
  });
  restore = () => { Object.assign(scope, saved); };
  return calls;
}

export interface TextRun {
  family: string;
  text: string;
  bold?: boolean;
  rtl?: boolean;
  paragraphFamily?: string;
}

const runXml = ({ family, text, bold, rtl, paragraphFamily }: TextRun) => {
  const paragraphFonts = paragraphFamily ? `<w:rPr><w:rFonts w:ascii="${paragraphFamily}" w:hAnsi="${paragraphFamily}"/></w:rPr>` : '';
  const paragraphProperties = rtl || paragraphFonts ? `<w:pPr>${rtl ? '<w:bidi/>' : ''}${paragraphFonts}</w:pPr>` : '';
  return `<w:p>${paragraphProperties}<w:r><w:rPr><w:rFonts w:ascii="${family}" w:hAnsi="${family}" w:cs="${family}"/>${bold ? '<w:b/><w:bCs/>' : ''}${rtl ? '<w:rtl/>' : ''}</w:rPr><w:t>${text}</w:t></w:r></w:p>`;
};

/** A one-section document with a paragraph per run. */
export const runsDocument = (...runs: TextRun[]) => new Uint8Array(rezipPartsToArrayBuffer(new Map([
  ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
  ['_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
  ['word/document.xml', toBytes(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${runs.map(runXml).join('')}<w:sectPr/></w:body></w:document>`)],
]) as PartsMap));

export const scriptDocument = () => runsDocument(
  { family: 'Calibri', text: 'Total 2024' },
  { family: 'Arial', text: 'مرحبا بالعالم', rtl: true },
  { family: 'Calibri', text: 'שלום עולם', rtl: true },
  { family: 'Brand Sans', text: 'Brand text' },
);

/** One word in a document whose Normal is 20 pt and whose localized style is 10 pt. */
export const localizedNormalDocument = () => {
  const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const packageRels = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const rels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const mime = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const style = (id: string, name: string, size: number, attrs = '') =>
    `<w:style w:type="paragraph"${attrs} w:styleId="${id}"><w:name w:val="${name}"/><w:rPr><w:sz w:val="${size}"/></w:rPr></w:style>`;
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${mime}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${mime}.styles+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${packageRels}"><Relationship Id="rId1" Type="${rels}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="${packageRels}"><Relationship Id="rId1" Type="${rels}/styles" Target="styles.xml"/></Relationships>`)],
    ['word/styles.xml', toBytes(`<w:styles xmlns:w="${word}">${style('Base', 'Normal', 40, ' w:default="1"')}${style('Local', 'Normalny', 20)}</w:styles>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${word}"><w:body>${runXml({ family: 'Calibri', text: 'Sized' })}<w:sectPr/></w:body></w:document>`)],
  ]) as PartsMap));
};
