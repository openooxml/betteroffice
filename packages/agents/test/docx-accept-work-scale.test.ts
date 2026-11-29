import { expect, spyOn, test } from 'bun:test';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import JSZip from 'jszip';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import type { YrsSession, YrsStorySegment } from '@betteroffice/docx/yrs';
import { DocxAgentDocument, openDocx } from '../src/document';
import { createOfficeMcpServer } from '../src/mcp';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const oldText = (index: number) => `[${index}] Red stays blue`;
const newText = (index: number) => `[${index}] Orange stays yellow`;

async function fixture(size: number) {
  const paragraphs = Array.from({ length: size }, (_, index) =>
    `<w:p><w:r><w:t>[${index}] Red</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> stays </w:t></w:r><w:r><w:t>blue</w:t></w:r></w:p>`);
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file('word/document.xml', `<w:document xmlns:w="${W}"><w:body>${paragraphs.join('')}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`);
  return zip.generateAsync({ type: 'uint8array' });
}

type Counts = ReturnType<YrsSession['workCounts']>;
const countKeys = ['wholeStoryReads', 'paragraphReads', 'storyIndexBuilds', 'provenanceCaptures', 'provenanceStoryScans'] as const;

test('headless accept work grows in proportion to proposal edits', async () => {
  type Fork = { forkForAdoption(carryProvenance: boolean): Promise<YrsSession> };
  const prototype = DocxAgentDocument.prototype as unknown as Fork;
  const fork = prototype.forkForAdoption;
  let draftStoryReads = 0;
  const samples: Counts[] = [];
  const drafts = spyOn(prototype, 'forkForAdoption').mockImplementation(async function (this: Fork, carryProvenance) {
    const draft = await fork.call(this, carryProvenance);
    const read = draft.storySegments.bind(draft);
    draft.storySegments = (story) => { draftStoryReads++; return read(story); };
    const destroy = draft.destroy.bind(draft);
    draft.destroy = () => {
      try {
        const counts = draft.workCounts?.();
        if (counts) samples.push(counts);
      } finally { destroy(); }
    };
    return draft;
  });
  const accept = DocxAgentDocument.prototype.accept;
  const live = spyOn(DocxAgentDocument.prototype, 'accept').mockImplementation(async function (this: DocxAgentDocument, id, options) {
    const at = samples.length;
    const before = this.session.workCounts?.();
    const result = await accept.call(this, id, options);
    const after = this.session.workCounts?.();
    const sample = samples[at];
    if (before && after && sample) {
      for (const key of countKeys) sample[key] += after[key] - before[key];
    }
    return result;
  });
  const root = await mkdtemp(join(tmpdir(), 'office-accept-work-scale-'));
  const server = await createOfficeMcpServer({ root, formats: ['docx'], maxEdits: 32 });
  const client = new Client({ name: 'accept-work-scale-test', version: '1' });
  try {
    const [a, b] = InMemoryTransport.createLinkedPair();
    await server.connect(b);
    await client.connect(a);
    const call = async <T,>(name: string, args: Record<string, unknown>) => {
      const result = await client.callTool({ name, arguments: args });
      if (result.isError) throw new Error(`${name}: ${JSON.stringify(result.structuredContent ?? result.content)}`);
      return result.structuredContent as T;
    };
    const totals: Counts[] = [];
    const batches: number[] = [];
    let perCallStoryReads: number | undefined;
    for (const size of [80, 160, 320]) {
      const path = `source-${size}.docx`;
      await writeFile(join(root, path), await fixture(size));
      const { document } = await call<{ document: string }>('office_open', { path });
      for (let start = 0; start < size;) {
        const count = batches.length % 2 === 0 ? 8 : 32;
        batches.push(count);
        const edits = [];
        for (let index = start; index < start + count; index++) {
          const { matches } = await call<{ matches: { match: string }[] }>('office_grep', { document, query: oldText(index), caseSensitive: true });
          edits.push({ match: matches[0]!.match, newText: newText(index) });
        }
        const proposal = await call<{ id: string }>('office_propose', { document, author: 'agent', edits });
        const review = await call<{ staleRefs: string[] }>('office_review', { document, proposal: proposal.id });
        expect(review.staleRefs).toEqual([]);
        const accepted = await call<{ status: string; changes: number }>('office_accept', { document, proposal: proposal.id });
        expect(accepted).toMatchObject({ status: 'accepted', changes: edits.length });
        start += count;
      }
      expect(draftStoryReads).toBe(0);
      const calls = batches.splice(0);
      expect(samples).toHaveLength(calls.length);
      const total = { wholeStoryReads: 0, paragraphReads: 0, storyIndexBuilds: 0, provenanceCaptures: 0, provenanceStoryScans: 0 };
      for (const [index, count] of samples.splice(0).entries()) {
        perCallStoryReads ??= count.wholeStoryReads;
        expect(count.wholeStoryReads).toBe(perCallStoryReads);
        expect(count.storyIndexBuilds).toBeLessThanOrEqual(1);
        expect(count.paragraphReads).toBe(calls[index]!);
        expect(count.provenanceCaptures).toBe(2 * calls[index]!);
        expect(count.provenanceStoryScans).toBe(0);
        for (const key of countKeys) total[key] += count[key];
      }
      expect(perCallStoryReads).toBeLessThanOrEqual(1);
      expect(total.paragraphReads / size).toBe(1);
      expect(total.provenanceCaptures / size).toBe(2);
      expect(total.provenanceStoryScans / size).toBe(0);
      totals.push(total);
      await call('office_close', { document });
    }
    for (const key of countKeys) {
      expect(totals[1]![key]).toBe(2 * totals[0]![key]);
      expect(totals[2]![key]).toBe(4 * totals[0]![key]);
    }
  } finally {
    live.mockRestore();
    drafts.mockRestore();
    await client.close();
    await server.close();
    await rm(root, { recursive: true, force: true });
  }
}, 60_000);

test('paragraph segments match the story after plain and tracked replacements', async () => {
  const doc = await openDocx(await fixture(3));
  try {
    const session = doc.session;
    const [first, second] = session.paragraphSpans('body');
    const check = () => {
      let paragraph: YrsStorySegment[] = [];
      for (const segment of session.storySegments('body')) {
        paragraph.push(segment);
        if (segment.kind === 'pilcrow') {
          expect(session.paragraphSegments('body', segment.paraId)).toEqual(paragraph);
          paragraph = [];
        }
      }
    };
    const replace = (paraId: string, start: number, end: number, text: string, author?: { name: string; date: string }) =>
      session.replaceRange({ story: 'body', start: { paraId, offset: start }, end: { paraId, offset: end } }, text, author);
    check();
    expect(replace(second!.paraId, 4, 7, 'Orange').range).toEqual({
      story: 'body', start: { paraId: second!.paraId, offset: 4 }, end: { paraId: second!.paraId, offset: 10 },
    });
    check();
    expect(replace(first!.paraId, 4, 7, 'Green', { name: 'agent', date: '2025-01-01T00:00:00Z' }).range).toEqual({
      story: 'body', start: { paraId: first!.paraId, offset: 7 }, end: { paraId: first!.paraId, offset: 12 },
    });
    check();
    replace(second!.paraId, 4, 10, '🟠');
    check();
    session.insertPageBreak({ story: 'body', paraId: second!.paraId, offset: 0 });
    check();
    expect(session.paragraphSegments('body', 'missing')).toBeNull();
  } finally { doc.close(); }
});
