import { beforeAll, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import JSZip from 'jszip';

import { preloadEditWasm } from '../wasm/edit';
import { engineKind } from '../wasm/engineEdit';
import { createYrsSession, wasmModuleMemories } from './index';

const WASM = resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm');
const MIB = 1024 * 1024;
const HEADER_MIB = 6;
const SLACK_MIB = 14;
const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const PACKAGE_RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_RELS_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const editMemory = () => wasmModuleMemories().find(({ label }) => label === 'docx-edit')!;

function makeDocx(): Promise<Uint8Array> {
  const paragraph = '<w:p><w:r><w:t>Header text that is never referenced by any section in this document.</w:t></w:r></w:p>';
  const headerStart = `<w:hdr xmlns:w="${WORD_NS}">`;
  const headerEnd = '</w:hdr>';
  const headerBytes = HEADER_MIB * MIB;
  const repeatCount = Math.floor((headerBytes - headerStart.length - headerEnd.length) / paragraph.length);
  const header = `${headerStart}${paragraph.repeat(repeatCount)}${headerEnd}`.padEnd(headerBytes, ' ');

  const zip = new JSZip();
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
</Types>`);
  zip.file('_rels/.rels', `<Relationships xmlns="${PACKAGE_RELS_NS}">
  <Relationship Id="rId1" Type="${OFFICE_RELS_NS}/officeDocument" Target="word/document.xml"/>
</Relationships>`);
  zip.file('word/document.xml', `<w:document xmlns:w="${WORD_NS}"><w:body>
  <w:p><w:r><w:t>Body text</w:t></w:r></w:p>
  <w:sectPr/>
</w:body></w:document>`);
  zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="${PACKAGE_RELS_NS}">
  <Relationship Id="rId1" Type="${OFFICE_RELS_NS}/header" Target="header1.xml"/>
</Relationships>`);
  zip.file('word/header1.xml', header);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(WASM))), 30_000);

it.skipIf(engineKind === 'native')('limits wasm heap fragmentation when opening a DOCX with a large header', async () => {
  const bytes = await makeDocx();
  const session = await createYrsSession();
  try {
    const before = editMemory();
    session.openDocx(bytes, true);
    const after = editMemory();

    expect(session.paragraphs('body').map(({ text }) => text)).toEqual(['Body text']);
    const bufferGrowth = after.bufferBytes - before.bufferBytes;
    const heapPeakGrowth = after.peakBytes! - before.liveBytes!;
    const excessGrowth = bufferGrowth - heapPeakGrowth;
    expect(
      excessGrowth,
      `Wasm memory must not grow far past the heap's peak at open (fragmentation). ` +
        `Buffer grew by ${(bufferGrowth / MIB).toFixed(2)} MiB and the heap peaked ` +
        `${(heapPeakGrowth / MIB).toFixed(2)} MiB above its starting live size. ` +
        `Excess growth was ${(excessGrowth / MIB).toFixed(2)} MiB with a ${SLACK_MIB} MiB limit.`
    ).toBeLessThanOrEqual(SLACK_MIB * MIB);
  } finally {
    session.destroy();
  }
}, 30_000);
