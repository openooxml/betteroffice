import { beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { parseDocx } from '../docx';
import { repackDocx } from '../docx/rezip';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../docx/wasm';
import type { LayoutBlock, Run as LayoutRun, ShapeBlock } from '../layout/pagination/types';
import type { BlockContent, ComplexField, Document, ParagraphContent, Run, SimpleField } from '../types/document';
import { preloadEditWasm } from '../wasm/edit';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { documentToYrs } from './documentToYrs';
import { yrsToDocument } from './yrsToDocument';

const WASM = resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm');
const FIXTURE = resolve(import.meta.dir, '../../../../apps/demo/public/betteroffice-demo.docx');
const EXISTING_ROOM_SEED = resolve(import.meta.dir, '../../../../apps/demo/public/seeds/docx.bin');

function sequenceHyperlinkPackage(instruction: string): Uint8Array<ArrayBuffer> {
  const hyperlink = `<w:hyperlink w:anchor="top"><w:r><w:fldChar w:fldCharType="begin" w:fldLock="true"/></w:r>${instruction}<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:fldChar w:fldCharType="end"/></w:r></w:hyperlink>`;
  const body = `<w:p><w:fldSimple w:instr="QUOTE">${hyperlink}</w:fldSimple></w:p><w:p><w:fldSimple w:instr="SEQ Figure"><w:r><w:t>2</w:t></w:r></w:fldSimple></w:p><w:p><w:fldSimple w:instr="SEQ Table"><w:r><w:t>7</w:t></w:r></w:fldSimple></w:p>`;
  return sequencePackage(body);
}

function sequencePackage(body: string): Uint8Array<ArrayBuffer> {
  const parts = new Map([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
    ['_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'],
    ['word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><w:body>${body}<w:sectPr/></w:body></w:document>`],
  ]);
  return new Uint8Array(
    rezipPartsToArrayBuffer(new Map([...parts].map(([name, xml]) => [name, toBytes(xml)])))
  );
}

function quoteFieldXml(result: string, hidden = false): string {
  const properties = hidden ? '<w:rPr><w:vanish/></w:rPr>' : '';
  return `<w:r>${properties}<w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> QUOTE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${result}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
}

function textRunXml(value: string, hidden = false): string {
  const properties = hidden ? '<w:rPr><w:vanish/></w:rPr>' : '';
  return `<w:r>${properties}<w:t xml:space="preserve">${value}</w:t></w:r>`;
}

function fieldDisplayTexts(session: YrsSession): unknown[] {
  return session.storySegments('body').flatMap((segment) =>
    segment.kind === 'embed' && segment.embedKind === 'field' ? [segment.payload.displayText] : []
  );
}

const RULE_PNG = Uint8Array.from([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
  0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1f, 0x15, 0xc4,
  0x89, 0x00, 0x00, 0x00, 0x0a, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9c, 0x63, 0x00, 0x01, 0x00, 0x00,
  0x05, 0x00, 0x01, 0x0d, 0x0a, 0x2d, 0xb4, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e, 0x44, 0xae,
  0x42, 0x60, 0x82,
]);

/** A body paragraph holding only a VML `o:hr` picture, with its image relationship and media. */
function horizontalRulePicturePackage(): Uint8Array<ArrayBuffer> {
  const rule = '<w:r><w:pict><v:shape id="rule" style="width:487.05pt;height:2.85pt" o:hrpct="0" o:hralign="center" o:hr="t"><v:imagedata r:id="rIdRule" o:title="rule"/></v:shape></w:pict></w:r>';
  const parts = new Map<string, Uint8Array>([
    ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
    ['_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
    ['word/_rels/document.xml.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdRule" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/rule.png"/></Relationships>')],
    ['word/document.xml', toBytes(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><w:body><w:p>${rule}</w:p><w:p><w:r><w:t>x</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`)],
    ['word/media/rule.png', RULE_PNG],
  ]);
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

/** Every picture in a parsed or projected model. */
function modelImages(value: unknown): Record<string, unknown>[] {
  if (value instanceof Map) return [...value.values()].flatMap(modelImages);
  if (Array.isArray(value)) return value.flatMap(modelImages);
  if (value === null || typeof value !== 'object' || ArrayBuffer.isView(value) || value instanceof ArrayBuffer) {
    return [];
  }
  const record = value as Record<string, unknown>;
  const nested = Object.values(record).flatMap(modelImages);
  return record.type === 'image' && typeof record.rId === 'string' ? [record, ...nested] : nested;
}

function vmlTextBoxPackage(): Uint8Array<ArrayBuffer> {
  const pict = '<w:pict><v:shape id="Text Box 1" o:spid="_x0000_s1026" style="position:absolute;margin-left:36pt;margin-top:72pt;width:144pt;height:72pt;z-index:1;mso-position-horizontal-relative:page;mso-position-vertical-relative:page;v-text-anchor:top" filled="f" stroked="f"><v:textbox inset="0,0,0,0"><w:txbxContent><w:p><w:r><w:t>VML label</w:t></w:r></w:p></w:txbxContent></v:textbox><w10:wrap type="none"/></v:shape></w:pict>';
  const parts = new Map([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
    ['_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'],
    ['word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w10="urn:schemas-microsoft-com:office:word" mc:Ignorable="wps"><w:body><w:p><w:r>${pict}</w:r></w:p><w:sectPr/></w:body></w:document>`],
  ]);
  return new Uint8Array(
    rezipPartsToArrayBuffer(new Map([...parts].map(([name, xml]) => [name, toBytes(xml)])))
  );
}

function sequenceTextBox(content: string, hidden = false): string {
  return `<w:r>${hidden ? '<w:rPr><w:vanish/></w:rPr>' : ''}<w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="1600000" cy="228600"/><wp:wrapNone/><wp:docPr id="1" name="Box 1"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1600000" cy="228600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p>${content}</w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
}

function shapeSequenceRuns(shape: ShapeBlock): LayoutRun[] {
  return [
    ...(shape.innerText ?? []).flatMap((paragraph) => paragraph.runs),
    ...(shape.children ?? []).flatMap(shapeSequenceRuns),
  ];
}

function sequenceRuns(blocks: readonly LayoutBlock[]): LayoutRun[] {
  return blocks.flatMap((block) => {
    switch (block.kind) {
      case 'paragraph': return block.runs;
      case 'shape': return shapeSequenceRuns(block);
      case 'textBox': return block.content.flatMap((paragraph) => paragraph.runs);
      case 'table': return block.rows.flatMap((row) => row.cells.flatMap((cell) => sequenceRuns(cell.blocks)));
      default: return [];
    }
  });
}

async function seedSequenceSessions(
  bytes: Uint8Array<ArrayBuffer>,
  edit?: (session: YrsSession) => void
) {
  const parsed = await parseDocx(bytes.buffer, { preloadFonts: false });
  const [engine, projected, plain, nativePeer, projectedPeer, hydrated] = await Promise.all([
    createYrsSession({ clientId: 47030 }),
    createYrsSession({ clientId: 47031 }),
    createYrsSession({ clientId: 47032 }),
    createYrsSession({ clientId: 47033 }),
    createYrsSession({ clientId: 47034 }),
    createYrsSession({ clientId: 47035 }),
  ]);
  const sessions = [engine, projected, plain, nativePeer, projectedPeer, hydrated];
  try {
    engine.seedFromDocx(bytes);
    documentToYrs(projected, parsed);
    documentToYrs(plain, withoutSourceOrdinals(parsed) as Document);
    for (const session of [engine, projected, plain]) edit?.(session);
    nativePeer.loadState(engine.encodeState());
    projectedPeer.loadState(projected.encodeState());
    hydrated.openDocx(bytes, false);
    hydrated.loadState(projected.encodeState());
    return { engine, projected, plain, nativePeer, projectedPeer, hydrated, sessions };
  } catch (error) {
    for (const session of sessions) session.destroy();
    throw error;
  }
}

/** The model without the source occurrences a parse for an editing session records. */
function withoutSourceOrdinals(value: unknown): unknown {
  return withoutField(value, 'sourceOrdinal');
}

function withoutField(value: unknown, field: string): unknown {
  if (value instanceof Map) {
    return new Map([...value].map(([key, entry]) => [key, withoutField(entry, field)]));
  }
  if (Array.isArray(value)) return value.map((entry) => withoutField(entry, field));
  if (value !== null && typeof value === 'object') {
    return Object.fromEntries(
      Object.entries(value)
        .filter(([key]) => key !== field)
        .map(([key, entry]) => [key, withoutField(entry, field)])
    );
  }
  return value;
}

function expectEquivalentStories(left: YrsSession, right: YrsSession): void {
  expect(left.storyIds()).toEqual(right.storyIds());
  for (const storyId of left.storyIds()) {
    expect(left.storySegments(storyId)).toEqual(right.storySegments(storyId));
  }
}

function seedClocks(session: YrsSession): Map<bigint, bigint> {
  const vector = session.encodeStateVector();
  let offset = 0;
  const read = (): bigint => {
    let value = 0n;
    let shift = 0n;
    while (offset < vector.length) {
      const byte = vector[offset++];
      value += BigInt(byte & 0x7f) << shift;
      if ((byte & 0x80) === 0) return value;
      shift += 7n;
    }
    throw new Error('Truncated state vector');
  };
  const clocks = new Map<bigint, bigint>();
  for (let remaining = read(); remaining > 0n; remaining--) {
    const client = read();
    const clock = read();
    if (client !== 0x1_0000_05e9n) clocks.set(client, clock);
  }
  expect(offset).toBe(vector.length);
  return clocks;
}

describe('DOCX engine seeding', () => {
  beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(WASM))), 30_000);

  it('seeds optional typography identically and saves inherited typing', async () => {
    const properties = '<w14:ligatures w14:val="standardContextual"/><w14:cntxtAlts w14:val="false"/>';
    const bytes = sequencePackage(`<w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:r><w:rPr>${properties}</w:rPr><w:t>fi ti</w:t></w:r></w:p>`);
    const parsed = await parseDocx(bytes.buffer, { preloadFonts: false });
    const engine = await createYrsSession({ clientId: 47100 });
    const projected = await createYrsSession({ clientId: 47100 });
    try {
      engine.seedFromDocx(bytes, { generation: 'typography' });
      documentToYrs(projected, parsed, { generation: 'typography' });
      expectEquivalentStories(engine, projected);
      expect(engine.encodeState()).toEqual(projected.encodeState());
      for (const session of [engine, projected]) {
        const paragraph = session.paragraphs('body')[0]!;
        session.insertText({ story: 'body', paraId: paragraph.paraId, offset: 1 }, 'i');
        const blocks = session.yrsBlocksForStory('body', {}) as LayoutBlock[];
        const runs = sequenceRuns(blocks).filter(run => run.kind === 'text');
        expect(runs).toEqual(expect.arrayContaining([expect.objectContaining({
          ligatures: 'standardContextual', contextualAlternates: false,
        })]));
        if (session !== engine) continue;
        const saved = unzipContainer((await saveYrsDocx(session)).bytes);
        const xml = new TextDecoder().decode(saved['word/document.xml']);
        expect(xml).toContain('w14:val="standardContextual"');
        expect(xml).toMatch(/<w14:cntxtAlts\b[^>]*\bw14:val="0"/);
      }
    } finally {
      engine.destroy();
      projected.destroy();
    }
  });

  it.each(['AUTOTEXTLIST', 'QUOTE'])('keeps nested %s cached text without field codes', async (instruction) => {
    const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
    const field = (result: string) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> ${instruction} HIDDEN CODE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${result}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const cached = text('Before ') + field(text('Sincerely,')) + text(' After');
    const projected = '<w:hyperlink w:anchor="top">' + text('Link') + '</w:hyperlink><w:fldSimple w:instr="QUOTE">' + text('Simple') + '</w:fldSimple>';
    const bytes = sequencePackage(`<w:p>${field(cached)}</w:p><w:p>${field(cached + projected)}</w:p>`);
    const seeded = await seedSequenceSessions(bytes);
    try {
      for (const session of seeded.sessions) {
        const payloads = session.storySegments('body').flatMap((segment) =>
          segment.kind === 'embed' && segment.embedKind === 'field' ? [segment.payload] : []
        );
        expect(payloads.map((payload) => payload.displayText)).toEqual([
          'Before Sincerely, After', 'Simple', 'Before Sincerely, After',
        ]);
        for (const payload of payloads) expect(payload.hasCachedResult).toBe(true);
        const links = session.storySegments('body').flatMap((segment) =>
          segment.kind === 'text' ? [segment.text] : []
        );
        expect(links.join('')).toBe('Link');
        for (const showHiddenText of [false, true]) {
          const blocks = session.yrsBlocksForStory('body', { showHiddenText }) as LayoutBlock[];
          expect(sequenceRuns(blocks).flatMap((run) => run.kind === 'field' ? [run.fallback] : [])).toEqual([
            'Before Sincerely, After', 'Simple', 'Before Sincerely, After',
          ]);
        }
      }
    } finally {
      for (const session of seeded.sessions) session.destroy();
    }
  });

  it.each(['AUTOTEXTLIST', 'QUOTE'])('keeps hidden nested %s results out of visible cached text', async (instruction) => {
    const field = (result: string) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> ${instruction} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${result}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const hidden = field(textRunXml('Hidden', true));
    const structuralHidden = field(textRunXml('Hidden')).replace('<w:r><w:fldChar', '<w:r><w:rPr><w:vanish/></w:rPr><w:fldChar');
    const bytes = sequencePackage([
      field(textRunXml('Before ') + hidden + textRunXml(' After')),
      field(hidden),
      field(textRunXml('Hidden', true) + textRunXml('Visible')),
      field(textRunXml('Hidden', true)),
      field(textRunXml('Visible') + structuralHidden),
    ].map((result) => `<w:p>${result}</w:p>`).join(''));
    const { sessions } = await seedSequenceSessions(bytes);
    try {
      for (const session of sessions) {
        const payloads = session.storySegments('body').flatMap((segment) =>
          segment.kind === 'embed' && segment.embedKind === 'field' ? [segment.payload] : []
        );
        expect(payloads.map((payload) => payload.displayText)).toEqual([
          'Before  After', '', 'HiddenVisible', 'Hidden', 'VisibleHidden',
        ]);
        expect(payloads.map((payload) => payload.hasCachedResult)).toEqual([true, false, true, true, true]);
        for (const showHiddenText of [false, true]) {
          const blocks = session.yrsBlocksForStory('body', { showHiddenText }) as LayoutBlock[];
          const results = sequenceRuns(blocks).flatMap((run) => run.kind === 'field' ? [run.fallback] : []);
          expect(results).toEqual(showHiddenText
            ? ['Before Hidden After', 'Hidden', 'HiddenVisible', 'Hidden', 'VisibleHidden']
            : ['Before  After', '', 'VisibleHidden']);
        }
      }
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('keeps cached captions after a simple SEQ in a complex result', async () => {
    const sequence = (cached: string) => `<w:fldSimple w:instr="SEQ Figure">${textRunXml(cached)}</w:fldSimple>`;
    const bytes = sequencePackage(`<w:p>${quoteFieldXml(sequence('4'))}</w:p><w:p>${sequence('9')}</w:p>`);
    const { engine, projected, sessions } = await seedSequenceSessions(bytes);
    try {
      expect(fieldDisplayTexts(engine)).toEqual(fieldDisplayTexts(projected));
      for (const session of [engine, projected]) {
        expect(fieldDisplayTexts(session)).toEqual(['4', '', '9']);
        const blocks = session.yrsBlocksForStory('body', {}) as LayoutBlock[];
        const captions = sequenceRuns(blocks).flatMap((run) =>
          run.kind === 'field' && run.instruction === 'SEQ Figure' ? [run.fallback] : []
        );
        expect(captions).toEqual(['4', '9']);
      }
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it.each([
    ['omits a hidden nested result run', quoteFieldXml(quoteFieldXml(textRunXml('Hidden', true))), ''],
    [
      'keeps visible result text in order across three field levels',
      quoteFieldXml(
        textRunXml('A ') +
        quoteFieldXml(textRunXml('B ') + quoteFieldXml(textRunXml('C ')) + textRunXml('D ')) +
        quoteFieldXml(quoteFieldXml(textRunXml('Hidden ', true))) +
        textRunXml('E')
      ),
      'A B C D E',
    ],
  ])('%s', async (_name, field, expected) => {
    const { engine, projected, sessions } = await seedSequenceSessions(sequencePackage(`<w:p>${field}</w:p>`));
    try {
      expect(fieldDisplayTexts(engine)).toEqual(fieldDisplayTexts(projected));
      expect(fieldDisplayTexts(engine)).toEqual([expected]);
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('retains hidden cached text and its mark on a top-level field', async () => {
    const bytes = sequencePackage(`<w:p>${quoteFieldXml(textRunXml('Hidden', true))}</w:p>`);
    const { engine, projected, sessions } = await seedSequenceSessions(bytes);
    try {
      for (const session of [engine, projected]) {
        const fields = session.storySegments('body').filter((segment) =>
          segment.kind === 'embed' && segment.embedKind === 'field'
        );
        expect(fields).toHaveLength(1);
        expect(fields[0]).toMatchObject({ attributes: { hidden: true } });
        expect(fields[0]).toMatchObject({ payload: { displayText: 'Hidden', hasCachedResult: true } });
      }
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('keeps the first run formatting when the first run is hidden and the field has no nested fields', async () => {
    const bytes = sequencePackage([
      '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>',
      '<w:r><w:instrText> QUOTE </w:instrText></w:r>',
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>',
      '<w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden</w:t></w:r>',
      '<w:r><w:rPr><w:b/></w:rPr><w:t>Visible</w:t></w:r>',
      '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>',
    ].join(''));
    const { engine, projected, sessions } = await seedSequenceSessions(bytes);
    try {
      for (const session of [engine, projected]) {
        const fields = session.storySegments('body').filter((segment) =>
          segment.kind === 'embed' && segment.embedKind === 'field'
        );
        expect(fields).toHaveLength(1);
        expect(fields[0]).toMatchObject({ attributes: { hidden: true } });
        expect(fields[0]).not.toHaveProperty('attributes.bold');
        expect(fields[0]).toMatchObject({ payload: { displayText: 'HiddenVisible' } });
      }
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('keeps a visible nested run after a hidden first run', async () => {
    const nested = quoteFieldXml(textRunXml('x', true) + textRunXml('Shown'));
    const bytes = sequencePackage(`<w:p>${quoteFieldXml(nested)}</w:p>`);
    const { engine, projected, sessions } = await seedSequenceSessions(bytes);
    try {
      for (const session of [engine, projected]) expect(fieldDisplayTexts(session)).toEqual(['Shown']);
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('honors nested character style vanish and direct overrides', async () => {
    const style = '<w:rStyle w:val="Concealed"/>';
    const hidden = `<w:r><w:rPr>${style}</w:rPr><w:t>Hidden</w:t></w:r>`;
    const shown = `<w:r><w:rPr>${style}<w:vanish w:val="0"/></w:rPr><w:t>Shown</w:t></w:r>`;
    const body = `<w:p>${quoteFieldXml(quoteFieldXml(hidden + shown))}</w:p>`;
    const parts = new Map(Object.entries(unzipContainer(sequencePackage(body))));
    parts.set('word/styles.xml', toBytes('<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="character" w:styleId="Concealed"><w:rPr><w:vanish/></w:rPr></w:style></w:styles>'));
    parts.set('word/_rels/document.xml.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'));
    const contentTypes = new TextDecoder().decode(parts.get('[Content_Types].xml'));
    parts.set('[Content_Types].xml', toBytes(contentTypes.replace('</Types>', '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>')));
    const { engine, projected, sessions } = await seedSequenceSessions(new Uint8Array(rezipPartsToArrayBuffer(parts)));
    try {
      for (const session of [engine, projected]) expect(fieldDisplayTexts(session)).toEqual(['Shown']);
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('preserves nested complex field instructions and cached run order after saving beside the field', async () => {
    const cached = textRunXml('First ') + '<w:r><w:rPr><w:b/></w:rPr><w:t>Second</w:t></w:r>';
    const nested = quoteFieldXml(cached).replace(' QUOTE ', ' REF Bookmark ');
    const bytes = sequencePackage(`<w:p>${textRunXml('abc')}${quoteFieldXml(nested)}</w:p>`);
    const nestedField = (document: Document) => {
      const paragraph = document.package.document.content[0] as { content: ParagraphContent[] };
      const owner = paragraph.content.find((child) => child.type === 'complexField');
      expect(owner?.instruction).toBe('QUOTE');
      return owner?.structuredResult?.inline?.find((child) => child.type === 'complexField');
    };
    const before = nestedField(await parseDocx(bytes.buffer, { preloadFonts: false }));
    expect(before?.instruction).toBe('REF Bookmark');
    expect(before?.fieldResult).toHaveLength(2);
    const { engine, hydrated, sessions } = await seedSequenceSessions(bytes, (session) => {
      const { paraId } = session.paragraphs('body')[0]!;
      session.insertText({ story: 'body', paraId, offset: 1 }, 'X');
    });
    try {
      for (const session of [engine, hydrated]) {
        const saved = await saveYrsDocx(session);
        const savedBytes = Uint8Array.from(saved.bytes);
        const document = await parseDocx(savedBytes.buffer, { preloadFonts: false });
        const after = nestedField(document);
        expect(after?.instruction).toBe(before?.instruction);
        expect(after?.fieldResult).toEqual(before?.fieldResult);
        expect(after?.structuredResult?.inline).toEqual(before?.structuredResult?.inline);
        const reopened = await createYrsSession({ clientId: 47036 });
        try {
          reopened.seedFromDocx(savedBytes);
          expect(reopened.paragraphs('body')[0]?.text).toContain('aXbc');
          expect(fieldDisplayTexts(reopened)).toEqual(['First Second']);
        } finally {
          reopened.destroy();
        }
      }
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  const defaultCharacterVanish = '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:rPr><w:vanish/></w:rPr></w:style>';

  function fieldCachePackage(field: string, characterStyle?: string): Uint8Array<ArrayBuffer> {
    const bytes = sequencePackage(`<w:p>${field}</w:p>`);
    if (!characterStyle) return bytes;
    const parts = new Map(Object.entries(unzipContainer(bytes)));
    parts.set('word/styles.xml', toBytes(`<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${characterStyle}</w:styles>`));
    parts.set('word/_rels/document.xml.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'));
    const contentTypes = new TextDecoder().decode(parts.get('[Content_Types].xml'));
    parts.set('[Content_Types].xml', toBytes(contentTypes.replace('</Types>', '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>')));
    return new Uint8Array(rezipPartsToArrayBuffer(parts));
  }

  it.each([
    ['instruction', quoteFieldXml(textRunXml('Shown')).replace('<w:r><w:instrText>', '<w:r><w:rPr><w:vanish/></w:rPr><w:instrText>')],
    ['begin', quoteFieldXml(textRunXml('Shown'), true)],
  ])('does not hide a plain nested result run after a hidden %s run', async (_name, nested) => {
    const { engine, projected, sessions } = await seedSequenceSessions(fieldCachePackage(quoteFieldXml(nested)));
    try {
      for (const session of [engine, projected]) expect(fieldDisplayTexts(session)).toEqual(['Shown']);
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('respects the later run style when the hidden begin and first result match', async () => {
    const nested = quoteFieldXml(textRunXml('First', true) + textRunXml('Plain'), true);
    for (const [style, expected] of [['', 'Plain'], [defaultCharacterVanish, '']]) {
      const bytes = fieldCachePackage(quoteFieldXml(nested), style);
      const { engine, projected, sessions } = await seedSequenceSessions(bytes);
      try {
        for (const session of [engine, projected]) expect(fieldDisplayTexts(session)).toEqual([expected]);
      } finally {
        for (const session of sessions) session.destroy();
      }
    }
  });

  it.each([
    ['as Word writes it', ['12'], (code: string, result: string) =>
      `<w:r><w:rPr><w:noProof/><w:webHidden/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>${code}<w:r><w:rPr><w:webHidden/></w:rPr></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:rStyle w:val="Hyperlink"/><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:color w:val="FF0000"/><w:sz w:val="21"/></w:rPr>${result}</w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`],
    ['in one run', ['12'], (code: string, result: string) =>
      `<w:r><w:fldChar w:fldCharType="begin" w:fldLock="true" w:dirty="true"/>${code.replace(/<\/?w:r>/g, '')}<w:fldChar w:fldCharType="separate"/>${result}<w:fldChar w:fldCharType="end"/></w:r>`],
    ['with a hidden result', ['12'], (code: string, result: string) =>
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r>${code}<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:vanish/></w:rPr>${result}</w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`],
    ['with a tab in its result', [], (code: string, result: string) =>
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r>${code}<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r>${result}<w:tab/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`],
    ['with a bookmark in it', [], (code: string, result: string) =>
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r>${code}<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:bookmarkStart w:id="4" w:name="In"/><w:r>${result}</w:r><w:bookmarkEnd w:id="4"/><w:r><w:fldChar w:fldCharType="end"/></w:r>`],
  ])('seeds a linked page reference %s as the same unit', async (_shape, shown, reference) => {
    const code = '<w:r><w:instrText xml:space="preserve"> PAGEREF Top \\h </w:instrText></w:r>';
    const link = `<w:hyperlink w:anchor="Top"><w:r><w:t>Top</w:t></w:r><w:r><w:tab/></w:r>${reference(code, '<w:t>12</w:t>')}<w:r><w:t> ff.</w:t></w:r></w:hyperlink>`;
    const contents = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>';
    const { engine, projected, hydrated, sessions } = await seedSequenceSessions(sequencePackage(
      `<w:p>${link}</w:p><w:p>${contents}${link}</w:p><w:p>${link}</w:p><w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`
    ));
    try {
      const numbers = engine.storySegments('body').flatMap((segment) =>
        segment.kind === 'embed' && segment.payload.fieldType === 'PAGEREF' ? [segment.payload.displayText] : []);
      expect(numbers).toEqual([...shown, ...shown, ...shown]);
      expectEquivalentStories(engine, projected);
      expectEquivalentStories(engine, hydrated);
      expect([...seedClocks(engine).values()]).toEqual([...seedClocks(projected).values()]);
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('omits hyperlink result runs owned by a simple field', async () => {
    const link = `<w:hyperlink w:anchor="top">${textRunXml('Link', true)}</w:hyperlink>`;
    const owner = `<w:fldSimple w:instr="QUOTE">${textRunXml('Before ')}${link}${quoteFieldXml(textRunXml('Nested'))}${textRunXml(' After')}</w:fldSimple>`;
    const { engine, projected, sessions } = await seedSequenceSessions(fieldCachePackage(owner));
    try {
      for (const session of [engine, projected]) expect(fieldDisplayTexts(session)).toEqual(['Before Nested After']);
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('inherits default character vanish for nested results and honors direct overrides', async () => {
    const shown = '<w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:t>Shown</w:t></w:r>';
    const owner = quoteFieldXml(quoteFieldXml(textRunXml('Hidden') + shown));
    const { engine, projected, sessions } = await seedSequenceSessions(fieldCachePackage(owner, defaultCharacterVanish));
    try {
      for (const session of [engine, projected]) expect(fieldDisplayTexts(session)).toEqual(['Shown']);
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('applies explicitly named default character vanish once', async () => {
    const style = '<w:rStyle w:val="DefaultParagraphFont"/>';
    const hidden = `<w:r><w:rPr>${style}</w:rPr><w:t>Hidden</w:t></w:r>`;
    const shown = `<w:r><w:rPr>${style}<w:vanish w:val="0"/></w:rPr><w:t>Shown</w:t></w:r>`;
    const owner = quoteFieldXml(quoteFieldXml(hidden + shown));
    const { engine, projected, sessions } = await seedSequenceSessions(fieldCachePackage(owner, defaultCharacterVanish));
    try {
      for (const session of [engine, projected]) expect(fieldDisplayTexts(session)).toEqual(['Shown']);
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it.each([
    ['from a direct base', 'Derived', '', ''],
    ['from a transitive base', 'Leaf', '', ''],
    ['with a direct run override', 'Derived', '<w:vanish w:val="0"/>', 'Cached'],
    ['with an unrelated character style', 'Unrelated', '', ''],
  ])('applies default character vanish %s', async (_case, styleId, direct, expected) => {
    const styles = defaultCharacterVanish
      + '<w:style w:type="character" w:styleId="Derived"><w:basedOn w:val="DefaultParagraphFont"/></w:style>'
      + '<w:style w:type="character" w:styleId="Leaf"><w:basedOn w:val="Derived"/></w:style>'
      + '<w:style w:type="character" w:styleId="Unrelated"/>';
    const result = `<w:r><w:rPr><w:rStyle w:val="${styleId}"/>${direct}</w:rPr><w:t>Cached</w:t></w:r>`;
    const owner = quoteFieldXml(quoteFieldXml(result));
    const { engine, projected, sessions } = await seedSequenceSessions(fieldCachePackage(owner, styles));
    try {
      for (const session of [engine, projected]) expect(fieldDisplayTexts(session)).toEqual([expected]);
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('keeps default character vanish when the derived style sets it to false', async () => {
    const styles = defaultCharacterVanish
      + '<w:style w:type="character" w:styleId="Derived"><w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:vanish w:val="0"/></w:rPr></w:style>';
    const result = '<w:r><w:rPr><w:rStyle w:val="Derived"/></w:rPr><w:t>Cached</w:t></w:r>';
    const owner = quoteFieldXml(quoteFieldXml(result));
    const { engine, projected, sessions } = await seedSequenceSessions(fieldCachePackage(owner, styles));
    try {
      for (const session of [engine, projected]) expect(fieldDisplayTexts(session)).toEqual(['']);
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('keeps flattened simple field runs in the label of an owner inside a control', async () => {
    const nested = quoteFieldXml(textRunXml('Hidden ', true) + textRunXml('Nested'));
    const simple = `<w:fldSimple w:instr="QUOTE">${textRunXml('Simple ', true)}${nested}</w:fldSimple>`;
    const owner = quoteFieldXml(textRunXml('Before ') + simple + textRunXml(' After'));
    const control = `<w:sdt><w:sdtPr/><w:sdtContent>${owner}</w:sdtContent></w:sdt>`;
    const { engine, projected, sessions } = await seedSequenceSessions(fieldCachePackage(control));
    try {
      for (const session of [engine, projected]) {
        const sdt = session.storySegments('body').find((segment) =>
          segment.kind === 'embed' && segment.embedKind === 'sdt'
        );
        expect(sdt).toMatchObject({ payload: { content: [{
          kind: 'field', payload: { displayText: 'Before Simple Nested After', hasCachedResult: true },
        }] } });
      }
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('keeps nested field text from controls skipped by hyperlink projection', async () => {
    const nested = quoteFieldXml(textRunXml('Hidden', true) + textRunXml('Nested'));
    const link = `<w:hyperlink w:anchor="top">${textRunXml('Link')}<w:sdt><w:sdtPr/><w:sdtContent>${nested}</w:sdtContent></w:sdt></w:hyperlink>`;
    const owner = quoteFieldXml(textRunXml('Before ') + link + textRunXml(' After'));
    const { engine, projected, sessions } = await seedSequenceSessions(fieldCachePackage(owner));
    try {
      for (const session of [engine, projected]) {
        expect(fieldDisplayTexts(session)).toEqual(['Before Nested After']);
        expect(session.storySegments('body').flatMap((segment) =>
          segment.kind === 'text' ? [segment.text] : []
        )).toEqual(['Link']);
      }
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('keeps the owner cache flag for a result made up of nested complex fields', async () => {
    const owner = quoteFieldXml(quoteFieldXml(textRunXml('Nested')));
    const { engine, projected, sessions } = await seedSequenceSessions(fieldCachePackage(owner));
    try {
      for (const session of [engine, projected]) {
        const fields = session.storySegments('body').filter((segment) =>
          segment.kind === 'embed' && segment.embedKind === 'field'
        );
        expect(fields).toHaveLength(1);
        expect(fields[0]).toMatchObject({ payload: { displayText: 'Nested', hasCachedResult: false } });
      }
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('seeds nested SEQ names without adding them to plain fields', async () => {
    const sequence = (cached: string): ComplexField => ({
      type: 'complexField',
      fieldType: 'SEQ',
      instruction: 'SEQ Figure',
      fieldCode: [],
      fieldResult: [{ type: 'run', content: [{ type: 'text', text: cached }] }],
    });
    const quote: ComplexField = {
      ...sequence('2'),
      fieldType: 'QUOTE',
      instruction: 'QUOTE "{ SEQ Figure }"',
      structuredCode: { inline: [sequence('2')] },
    };
    const document: Document = {
      package: {
        document: {
          content: [{ type: 'paragraph', content: [sequence('1'), quote, sequence('3')] }],
        },
      },
    };
    const session = await createYrsSession({ clientId: 47007 });
    try {
      documentToYrs(session, document);
      const payloads = session.storySegments('body').flatMap((segment) =>
        segment.kind === 'embed' && segment.embedKind === 'field' ? [segment.payload] : []
      );
      expect(payloads).toHaveLength(3);
      for (const payload of payloads) expect(payload).not.toHaveProperty('nestedSequences');
      expect(payloads[1]).toMatchObject({ displayText: '2' });
      const blocks = session.yrsBlocksForStory('body', {}) as LayoutBlock[];
      const results = sequenceRuns(blocks)
        .flatMap((run) => run.kind === 'field' && run.rawType === 'SEQ' ? [run.fallback] : []);
      expect(results).toEqual(['1', '3']);
    } finally {
      session.destroy();
    }
  });

  it('binds the hidden code paragraphs of a field that counts its code and result paragraphs', async () => {
    const text = (value: string): Run => ({ type: 'run', content: [{ type: 'text', text: value }] });
    const field = {
      type: 'complexField',
      fieldType: 'QUOTE',
      instruction: 'QUOTE x',
      fieldCode: [],
      fieldResult: [],
      structuredCode: { inline: [], blockCount: 1 },
      structuredResult: { inline: [], blockCount: 1 },
    } as unknown as ComplexField;
    const document: Document = {
      package: {
        document: {
          content: [
            { type: 'paragraph', paraId: '0000000A', content: [field] },
            { type: 'paragraph', paraId: '0000000B', content: [text('Code')] },
            { type: 'paragraph', paraId: '0000000C', content: [text('Result')] },
          ],
        },
      },
    };
    const session = await createYrsSession({ clientId: 47043 });
    try {
      documentToYrs(session, document);
      const payloads = session.storySegments('body').flatMap((segment) =>
        segment.kind === 'embed' && segment.embedKind === 'field' ? [segment.payload] : []
      );
      expect(payloads).toHaveLength(1);
      expect(payloads[0]).toMatchObject({ fieldCodeMarks: ['0000000B'], fieldCodeTarget: '0000000C' });
    } finally {
      session.destroy();
    }
  });

  it.each(['field', 'hyperlink', 'sdt'])('collects nested SEQ names from field trees with Rust token and case semantics (%s)', async (placement) => {
    const run: Run = { type: 'run', content: [{ type: 'text', text: '2' }] };
    const simple = (instruction: string, cached = '2'): SimpleField => ({
      type: 'simpleField',
      fieldType: 'SEQ',
      instruction,
      content: [{ type: 'run', content: [{ type: 'text', text: cached }] }],
    });
    const quote: ComplexField = {
      type: 'complexField',
      fieldType: 'QUOTE',
      instruction: 'QUOTE "cached"',
      fieldCode: [],
      fieldResult: [run],
      fieldTree: {
        code: {
          inline: [
            simple(' sEq "Figure" \\r 1'),
            simple('SEQ FIGURE'),
            simple('SEQ "Table Caption"'),
            simple('SEQ \\r 1'),
            simple('SEQ'),
            simple('ſEQ Ignored'),
            simple('"" Ignored'),
            simple('"SEQ"Other'),
          ],
        },
        children: [{ result: { inline: [simple('SEQ FIGURE')] } }],
      },
      structuredCode: { inline: [simple('SEQ Other')] },
      structuredResult: {
        inline: [{
          type: 'complexField',
          fieldType: 'SEQ',
          instruction: 'SEQ Result',
          fieldCode: [],
          fieldResult: [run],
        }],
      },
    };
    const content: ParagraphContent = placement === 'hyperlink'
      ? { type: 'hyperlink', anchor: 'top', children: [], structuredChildren: [quote] }
      : placement === 'sdt'
        ? { type: 'inlineSdt', properties: { sdtType: 'richText' }, content: [quote] }
        : quote;
    const instructions = ['figure', 'table caption', 'other', 'result', 'ignored']
      .map((name) => `SEQ "${name}"`);
    const document: Document = {
      package: {
        document: {
          content: [
            { type: 'paragraph', content: [content] },
            ...instructions.map((instruction) => ({
              type: 'paragraph' as const,
              content: [simple(instruction, '9')],
            })),
          ],
        },
      },
    };
    const session = await createYrsSession({ clientId: 47008 });
    try {
      documentToYrs(session, document);
      const payloads = session.storySegments('body').flatMap((segment) =>
        segment.kind === 'embed' ? [segment.payload] : []
      );
      expect(JSON.stringify(payloads)).not.toContain('nestedSequences');
      const blocks = session.yrsBlocksForStory('body', {}) as LayoutBlock[];
      const results = sequenceRuns(blocks).flatMap((run) =>
        run.kind === 'field' && run.rawType === 'SEQ' && instructions.includes(run.instruction ?? '')
          ? [run.fallback] : []
      );
      expect(results).toEqual(['9', '9', '9', '9', '1']);
    } finally {
      session.destroy();
    }
  });

  it('keeps seed clocks unchanged by nested SEQ names', async () => {
    const seed = async (kind: string): Promise<Map<bigint, bigint>> => {
      const field = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${kind} Figure </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
      const nested = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> QUOTE "</w:instrText></w:r>${field}<w:r><w:instrText xml:space="preserve">" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
      const bytes = sequencePackage(`<w:p>${nested}</w:p><w:p><w:r><w:t>After</w:t></w:r></w:p>`);
      const parsed = await parseDocx(bytes.buffer, { preloadFonts: false });
      const session = await createYrsSession({ clientId: 47039 });
      try {
        documentToYrs(session, parsed);
        return seedClocks(session);
      } finally {
        session.destroy();
      }
    };
    const sequence = await seed('SEQ');
    const control = await seed('XEQ');
    expect(sequence.size).toBeGreaterThan(0);
    expect(sequence).toEqual(control);
  });

  it('keeps seed clocks unchanged by SEQs in hidden text boxes', async () => {
    const seed = async (kind: string): Promise<Map<bigint, bigint>> => {
      const boxed = `<w:fldSimple w:instr="${kind} Figure"><w:r><w:t>1</w:t></w:r></w:fldSimple>`;
      const bytes = sequencePackage(`<w:p>${sequenceTextBox(boxed, true)}</w:p><w:p><w:r><w:t>After</w:t></w:r></w:p>`);
      const parsed = await parseDocx(bytes.buffer, { preloadFonts: false });
      const session = await createYrsSession({ clientId: 47040 });
      try {
        documentToYrs(session, parsed);
        const drawing = session.storySegments('body').find((segment) =>
          segment.kind === 'embed' && segment.embedKind === 'shape'
        );
        expect(drawing).toBeDefined();
        expect(drawing?.attributes).not.toHaveProperty('hidden');
        return seedClocks(session);
      } finally {
        session.destroy();
      }
    };
    const sequence = await seed('SEQ');
    const control = await seed('XEQ');
    expect(sequence.size).toBeGreaterThan(0);
    expect(sequence).toEqual(control);
  });

  it.each(['hyperlink', 'simpleField'])('keeps projected SEQ owners opaque when seeding and hydrating (%s)', async (kind) => {
    const result = kind === 'hyperlink'
      ? '<w:hyperlink w:anchor="top"><w:r><w:t>1</w:t></w:r></w:hyperlink>'
      : '<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>';
    const bytes = sequencePackage(`<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> SEQ Figure </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${result}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`);
    const parsed = await parseDocx(bytes.buffer, { preloadFonts: false });
    const engine = await createYrsSession({ clientId: 47015 });
    const projected = await createYrsSession({ clientId: 47016 });
    const hydrated = await createYrsSession({ clientId: 47017 });
    try {
      engine.seedFromDocx(bytes);
      documentToYrs(projected, parsed);
      hydrated.openDocx(bytes, false);
      hydrated.loadState(projected.encodeState());
      for (const session of [engine, projected, hydrated]) {
        const owner = session.storySegments('body').find((segment) =>
          segment.kind === 'embed' &&
          segment.embedKind === 'field' &&
          segment.payload.fieldType === 'SEQ'
        );
        expect(owner).toBeDefined();
        expect(owner?.kind === 'embed' && owner.payload).not.toHaveProperty('nestedSequences');
        const blocks = session.yrsBlocksForStory('body', {}) as LayoutBlock[];
        const text = blocks.flatMap((block) => block.kind === 'paragraph' ? block.runs : [])
          .map((run) => run.kind === 'text' ? run.text : run.kind === 'field' ? run.fallback ?? '' : '')
          .join('');
        expect(text).toBe('1');
      }
    } finally {
      engine.destroy();
      projected.destroy();
      hydrated.destroy();
    }
  });

  it.each([
    ['native', 'hyperlink'],
    ['native', 'simpleField'],
    ['typescript', 'hyperlink'],
    ['typescript', 'simpleField'],
  ])('keeps legacy projected SEQ owners opaque (%s, %s)', async (seeder, kind) => {
    const result = kind === 'hyperlink'
      ? '<w:hyperlink w:anchor="top"><w:r><w:t>1</w:t></w:r></w:hyperlink>'
      : '<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>';
    const bytes = sequencePackage(`<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> SEQ Figure </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${result}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`);
    const source = await createYrsSession({ clientId: 47036 });
    const peer = await createYrsSession({ clientId: 47037 });
    const hydrated = await createYrsSession({ clientId: 47038 });
    try {
      if (seeder === 'native') source.seedFromDocx(bytes);
      else documentToYrs(source, await parseDocx(bytes.buffer, { preloadFonts: false }));
      const owners = source.storySegments('body').filter((segment) =>
        segment.kind === 'embed' && segment.payload.resultProjection
      );
      expect(owners).toHaveLength(1);
      peer.loadState(source.encodeState());
      hydrated.openDocx(bytes, false);
      hydrated.loadState(source.encodeState());
      for (const session of [source, peer, hydrated]) {
        const owner = session.storySegments('body').find((segment) =>
          segment.kind === 'embed' && segment.payload.resultProjection
        );
        expect(owner).toBeDefined();
        expect(owner?.kind === 'embed' && owner.payload).not.toHaveProperty('nestedSequences');
        for (const showHiddenText of [false, true]) {
          const blocks = session.yrsBlocksForStory('body', { showHiddenText }) as LayoutBlock[];
          const text = sequenceRuns(blocks)
            .map((run) => run.kind === 'text' ? run.text : run.kind === 'field' ? run.fallback ?? '' : '')
            .join('');
          expect(text).toBe('1');
        }
      }
    } finally {
      source.destroy();
      peer.destroy();
      hydrated.destroy();
    }
  });

  it('keeps the visible caption at 2 when hidden SEQs are seeded and hydrated', async () => {
    const bytes = sequencePackage('<w:p><w:fldSimple w:instr="SEQ Figure"><w:r><w:rPr><w:vanish/></w:rPr><w:t>1</w:t></w:r></w:fldSimple></w:p><w:p><w:fldSimple w:instr="SEQ Figure"><w:r><w:t>2</w:t></w:r></w:fldSimple></w:p>');
    const parsed = await parseDocx(bytes.buffer, { preloadFonts: false });
    const engine = await createYrsSession({ clientId: 47018 });
    const projected = await createYrsSession({ clientId: 47019 });
    const hydrated = await createYrsSession({ clientId: 47020 });
    try {
      engine.seedFromDocx(bytes);
      documentToYrs(projected, parsed);
      hydrated.openDocx(bytes, false);
      hydrated.loadState(projected.encodeState());
      for (const session of [engine, projected, hydrated]) {
        for (const showHiddenText of [false, true]) {
          const blocks = session.yrsBlocksForStory('body', { showHiddenText }) as LayoutBlock[];
          const results = blocks.flatMap((block) => block.kind === 'paragraph' ? block.runs : [])
            .flatMap((run) => run.kind === 'field' && run.rawType === 'SEQ' ? [run.fallback] : []);
          expect(results).toEqual(showHiddenText ? ['1', '2'] : ['2']);
        }
      }
    } finally {
      engine.destroy();
      projected.destroy();
      hydrated.destroy();
    }
  });

  it.each(['run', 'sdt', 'nested hyperlink'])('seeds and hydrates raw hyperlink SEQs nested in a simple field (%s)', async (wrapper) => {
    const instruction = '<w:r><w:instrText> SEQ Figure </w:instrText></w:r>';
    const content = wrapper === 'nested hyperlink'
      ? `<w:hyperlink w:anchor="top">${instruction}</w:hyperlink>`
      : instruction;
    const bytes = sequenceHyperlinkPackage(wrapper === 'run'
      ? content
      : `<w:sdt><w:sdtPr/><w:sdtContent>${content}</w:sdtContent></w:sdt>`);
    const parsed = await parseDocx(bytes.buffer, { preloadFonts: false });
    const projected = await createYrsSession({ clientId: 47009 });
    const hydrated = await createYrsSession({ clientId: 47010 });
    try {
      documentToYrs(projected, parsed);
      const quote = projected.storySegments('body').find((segment) =>
        segment.kind === 'embed' &&
        segment.embedKind === 'field' &&
        segment.payload.fieldType === 'QUOTE'
      );
      expect(quote).toBeDefined();
      expect(quote?.kind === 'embed' && quote.payload).not.toHaveProperty('nestedSequences');
      hydrated.openDocx(bytes, false);
      hydrated.loadState(projected.encodeState());
      for (const session of [projected, hydrated]) {
        const blocks = session.yrsBlocksForStory('body', {}) as LayoutBlock[];
        const results = blocks.flatMap((block) => block.kind === 'paragraph' ? block.runs : [])
          .flatMap((run) => run.kind === 'field' && run.rawType === 'SEQ' ? [run.fallback] : []);
        expect(results).toEqual(['2', '1']);
      }
    } finally {
      projected.destroy();
      hydrated.destroy();
    }
  });

  it('keeps cached body SEQs after a typed SEQ in a hyperlink SDT when seeding and hydrating', async () => {
    const field = (cached: string): string => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> SEQ Figure </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${cached}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const bytes = sequencePackage(`<w:p><w:hyperlink w:anchor="top"><w:sdt><w:sdtPr/><w:sdtContent>${field('1')}</w:sdtContent></w:sdt></w:hyperlink></w:p><w:p>${field('2')}</w:p>`);
    const { engine, projected, plain, nativePeer, projectedPeer, hydrated, sessions } = await seedSequenceSessions(bytes);
    try {
      for (const session of [engine, projected, plain, nativePeer, projectedPeer, hydrated]) {
        const paragraph = session.storySegments('body').find((segment) => segment.kind === 'pilcrow');
        expect(paragraph?.kind === 'pilcrow' && paragraph.properties).not.toHaveProperty('opaqueSequences');
        for (const showHiddenText of [false, true]) {
          const blocks = session.yrsBlocksForStory('body', { showHiddenText }) as LayoutBlock[];
          const results = sequenceRuns(blocks)
            .flatMap((run) => run.kind === 'field' && run.rawType === 'SEQ' ? [run.fallback] : []);
          expect(results).toEqual(['2']);
        }
      }
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('keeps document opacity after deleting a hyperlink SEQ across seed and hydration paths', async () => {
    const hyperlink = '<w:hyperlink w:anchor="top"><w:fldSimple w:instr="SEQ Figure" w:fldLock="true"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:hyperlink>';
    const bytes = sequencePackage(`<w:p><w:r><w:t>x</w:t></w:r></w:p><w:p>${hyperlink}</w:p><w:p><w:fldSimple w:instr="SEQ Figure"><w:r><w:t>9</w:t></w:r></w:fldSimple></w:p>`);
    const { engine, hydrated, sessions } = await seedSequenceSessions(bytes, (session) => {
      const [first, linked] = session.paragraphs('body');
      session.deleteRange({
        story: 'body',
        start: { paraId: first.paraId, offset: 1 },
        end: { paraId: linked.paraId, offset: 1 },
      });
    });
    try {
      for (const session of sessions) {
        expect(session.paragraphs('body')[0].text).toBe('x');
        for (const showHiddenText of [false, true]) {
          const blocks = session.yrsBlocksForStory('body', { showHiddenText }) as LayoutBlock[];
          const results = sequenceRuns(blocks)
            .flatMap((run) => run.kind === 'field' && run.rawType === 'SEQ' ? [run.fallback] : []);
          expect(results).toEqual(['9']);
        }
      }
      for (const session of [engine, hydrated]) {
        const saved = await saveYrsDocx(session);
        for (const part of Object.values(unzipContainer(saved.bytes))) {
          expect(new TextDecoder().decode(part)).not.toContain('opaqueSequences');
        }
      }
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('keeps document opacity after merging a typed hyperlink SDT across seed and hydration paths', async () => {
    const field = (cached: string): string => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> SEQ Figure </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${cached}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const bytes = sequencePackage(`<w:p><w:r><w:t>x</w:t></w:r></w:p><w:p><w:hyperlink w:anchor="top"><w:sdt><w:sdtPr/><w:sdtContent>${field('1')}</w:sdtContent></w:sdt></w:hyperlink></w:p><w:p>${field('2')}</w:p>`);
    const { sessions } = await seedSequenceSessions(bytes, (session) => {
      session.mergeParagraphs('body', session.paragraphs('body')[0].paraId);
    });
    try {
      for (const session of sessions) {
        const paragraphs = session.paragraphs('body');
        expect(paragraphs).toHaveLength(2);
        for (const paragraph of paragraphs) {
          expect(paragraph.properties).not.toHaveProperty('opaqueSequences');
        }
        for (const showHiddenText of [false, true]) {
          const blocks = session.yrsBlocksForStory('body', { showHiddenText }) as LayoutBlock[];
          const results = sequenceRuns(blocks)
            .flatMap((run) => run.kind === 'field' && run.rawType === 'SEQ' ? [run.fallback] : []);
          expect(results).toEqual(['2']);
        }
      }
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('preserves stale captions after hidden text boxes across seed and hydration paths', async () => {
    const boxed = '<w:fldSimple w:instr="SEQ Figure"><w:r><w:t>1</w:t></w:r></w:fldSimple>';
    const bytes = sequencePackage(`<w:p>${sequenceTextBox(boxed, true)}</w:p><w:p><w:fldSimple w:instr="SEQ Figure"><w:r><w:t>9</w:t></w:r></w:fldSimple></w:p>`);
    const { engine, projected, plain, nativePeer, projectedPeer, hydrated, sessions } = await seedSequenceSessions(bytes);
    try {
      for (const session of [engine, nativePeer]) {
        const drawing = session.storySegments('body').find((segment) =>
          segment.kind === 'embed' && segment.embedKind === 'shape'
        );
        expect(drawing?.attributes.hidden).toBe(true);
        for (const showHiddenText of [false, true]) {
          const blocks = session.yrsBlocksForStory('body', { showHiddenText }) as LayoutBlock[];
          const results = sequenceRuns(blocks)
            .flatMap((run) => run.kind === 'field' && run.rawType === 'SEQ' ? [run.fallback] : []);
          expect(results).toEqual(showHiddenText ? ['1', '2'] : ['9']);
          expect(blocks.some((block) => block.kind === 'shape')).toBe(showHiddenText);
        }
      }
      for (const session of [projected, plain, projectedPeer, hydrated]) {
        const drawing = session.storySegments('body').find((segment) =>
          segment.kind === 'embed' && segment.embedKind === 'shape'
        );
        expect(drawing).toBeDefined();
        expect(drawing?.attributes).not.toHaveProperty('hidden');
        for (const showHiddenText of [false, true]) {
          const blocks = session.yrsBlocksForStory('body', { showHiddenText }) as LayoutBlock[];
          const results = sequenceRuns(blocks)
            .flatMap((run) => run.kind === 'field' && run.rawType === 'SEQ' ? [run.fallback] : []);
          expect(results).toEqual(['1', '9']);
          expect(blocks.some((block) => block.kind === 'shape')).toBe(true);
        }
      }
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it.each(['', '0'])('preserves visible cached shape field fragments (%s)', async (hiddenText) => {
    const hiddenResult = hiddenText ? `<w:t>${hiddenText}</w:t>` : '';
    const cached = `<w:fldSimple w:instr="SEQ Figure" w:fldLock="true"><w:r><w:rPr><w:vanish/></w:rPr>${hiddenResult}</w:r><w:r><w:t>1</w:t></w:r></w:fldSimple>`;
    const bytes = sequencePackage(`<w:p>${sequenceTextBox(cached)}</w:p><w:p><w:fldSimple w:instr="SEQ Figure"><w:r><w:t>9</w:t></w:r></w:fldSimple></w:p>`);
    const { sessions } = await seedSequenceSessions(bytes);
    try {
      for (const session of sessions) {
        for (const showHiddenText of [false, true]) {
          const blocks = session.yrsBlocksForStory('body', { showHiddenText }) as LayoutBlock[];
          const results = sequenceRuns(blocks)
            .flatMap((run) => run.kind === 'field' && run.rawType === 'SEQ' ? [run.fallback] : []);
          expect(results).toEqual([
            showHiddenText ? `${hiddenText}1` : '1',
            !showHiddenText && hiddenText ? '9' : '2',
          ]);
        }
      }
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('omits line breaks from hidden shape runs across seed and hydration paths', async () => {
    const content = '<w:r><w:t>Before</w:t></w:r><w:r><w:rPr><w:vanish/></w:rPr><w:br/></w:r><w:r><w:t>After</w:t></w:r>';
    const bytes = sequencePackage(`<w:p>${sequenceTextBox(content)}</w:p>`);
    const { sessions } = await seedSequenceSessions(bytes);
    try {
      for (const session of sessions) {
        for (const showHiddenText of [false, true]) {
          const blocks = session.yrsBlocksForStory('body', { showHiddenText }) as LayoutBlock[];
          const runs = sequenceRuns(blocks);
          expect(runs.filter((run) => run.kind === 'lineBreak')).toHaveLength(showHiddenText ? 1 : 0);
          expect(runs.flatMap((run) => run.kind === 'text' ? [run.text] : []).join('')).toBe('BeforeAfter');
        }
      }
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('keeps a VML horizontal-rule picture flagged across seed and hydration paths', async () => {
    const bytes = horizontalRulePicturePackage();
    const parsed = await parseDocx(bytes.buffer, { preloadFonts: false });
    expect(modelImages(parsed.package.document).map((image) => image.horizontalRule)).toContain(true);
    const { engine, projected, plain, nativePeer, projectedPeer, hydrated, sessions } = await seedSequenceSessions(bytes);
    try {
      const named = { engine, projected, plain, nativePeer, projectedPeer, hydrated };
      for (const [name, session] of Object.entries(named)) {
        const blocks = session.yrsBlocksForStory('body', {}) as LayoutBlock[];
        const rules = sequenceRuns(blocks).flatMap((run) => run.kind === 'image' ? [run.horizontalRule] : []);
        expect({ name, rules }).toEqual({ name, rules: [true] });
      }
    } finally {
      for (const session of sessions) session.destroy();
    }
  });

  it('saves a VML horizontal-rule picture byte-identical with or without its layout flag', async () => {
    const bytes = horizontalRulePicturePackage();
    const parsed = await parseDocx(bytes.buffer, { preloadFonts: false });
    const saves: Record<string, Uint8Array>[] = [];
    for (const document of [parsed, withoutField(parsed, 'horizontalRule') as Document]) {
      const projected = await createYrsSession({ clientId: 47040 });
      const hydrated = await createYrsSession({ clientId: 47041 });
      try {
        documentToYrs(projected, document);
        hydrated.openDocx(bytes, false);
        hydrated.loadState(projected.encodeState());
        const text = hydrated.paragraphs('body')[1];
        hydrated.insertText({ story: 'body', paraId: text.paraId, offset: 1 }, 'y');
        saves.push(unzipContainer((await saveYrsDocx(hydrated)).bytes));
      } finally {
        projected.destroy();
        hydrated.destroy();
      }
    }
    const [flagged, plain] = saves;
    expect(Object.keys(flagged).sort()).toEqual(Object.keys(plain).sort());
    for (const [name, part] of Object.entries(plain)) {
      expect({ name, same: Buffer.from(flagged[name]).equals(Buffer.from(part)) }).toEqual({ name, same: true });
    }
    expect(new TextDecoder().decode(flagged['word/document.xml'])).toContain('xy');
  });

  it('concatenates non-string owner text in fields without nested fields', async () => {
    const field: SimpleField = {
      type: 'simpleField',
      fieldType: 'QUOTE',
      instruction: 'QUOTE',
      content: [{ type: 'run', content: [{ type: 'text', text: 42 as unknown as string }], formatting: { bold: true } }],
    };
    const document: Document = {
      package: { document: { content: [{ type: 'paragraph', content: [field] }] } },
    };
    const session = await createYrsSession({ clientId: 47014 });
    try {
      documentToYrs(session, document);
      const seeded = session.storySegments('body').find((segment) =>
        segment.kind === 'embed' && segment.embedKind === 'field'
      );
      expect(seeded).toMatchObject({
        attributes: { bold: true },
        payload: { displayText: '42', hasCachedResult: true, fieldData: JSON.stringify(field) },
      });
    } finally {
      session.destroy();
    }
  });

  it('tolerates null children in projected complex results', async () => {
    const run: Run = { type: 'run', content: [{ type: 'text', text: 'Owner' }] };
    const field: ComplexField = {
      type: 'complexField',
      fieldType: 'QUOTE',
      instruction: 'QUOTE',
      fieldCode: [],
      fieldResult: [run],
      structuredResult: { inline: [null as unknown as Run, { type: 'hyperlink', anchor: 'top', children: [] }, run] },
    };
    const document: Document = {
      package: { document: { content: [{ type: 'paragraph', content: [field] }] } },
    };
    const session = await createYrsSession({ clientId: 47014 });
    try {
      documentToYrs(session, document);
      const owner = session.storySegments('body').find((segment) =>
        segment.kind === 'embed' && segment.embedKind === 'field'
      );
      expect(owner).toMatchObject({ payload: {
        displayText: 'Owner', resultProjection: { children: [{ index: 1, items: [] }] },
      } });
    } finally {
      session.destroy();
    }
  });

  it('tolerates missing arrays and null children in nested hyperlinks', async () => {
    const quote = {
      type: 'simpleField',
      fieldType: 'QUOTE',
      instruction: 'QUOTE',
      content: [],
      structuredResult: {
        inline: [
          { type: 'hyperlink' },
          { type: 'hyperlink', children: {} },
          { type: 'hyperlink', structuredChildren: [
            null,
            { type: 'inlineSdt' },
            { type: 'simpleField' },
            { type: 'complexField' },
            { type: 'run' },
            { type: 'run', content: [
              null,
              { type: 'fieldChar', charType: 'begin' },
              { type: 'instrText' },
              { type: 'fieldChar', charType: 'end' },
            ] },
          ] },
        ],
      },
    } as unknown as SimpleField;
    const document: Document = {
      package: { document: { content: [{ type: 'paragraph', content: [quote] }] } },
    };
    const session = await createYrsSession({ clientId: 47014 });
    try {
      expect(() => documentToYrs(session, document)).not.toThrow();
    } finally {
      session.destroy();
    }
  });

  it('produces equivalent story structure and state updates', async () => {
    const bytes = Uint8Array.from(readFileSync(FIXTURE));
    const parsed = await parseDocx(bytes.buffer);
    const projected = await createYrsSession({ clientId: 47001 });
    const engine = await createYrsSession({ clientId: 47001 });
    try {
      documentToYrs(projected, parsed, { generation: 'parity' });
      engine.seedFromDocx(bytes, { generation: 'parity' });

      expectEquivalentStories(engine, projected);
      expect(engine.encodeStateVector()).toEqual(projected.encodeStateVector());
      expect(engine.encodeState()).toEqual(projected.encodeState());

      const projectedStatePeer = await createYrsSession({ clientId: 47002 });
      const engineStatePeer = await createYrsSession({ clientId: 47003 });
      try {
        projectedStatePeer.loadState(projected.encodeState());
        engineStatePeer.loadState(engine.encodeState());
        const firstParagraph = projectedStatePeer.paragraphs('body')[0];
        projectedStatePeer.insertText(
          { story: 'body', paraId: firstParagraph.paraId, offset: 1 },
          'legacy'
        );
        engineStatePeer.loadState(
          projectedStatePeer.encodeStateAsUpdate(engineStatePeer.encodeStateVector())
        );
        const secondParagraph = engineStatePeer.paragraphs('body')[1];
        engineStatePeer.insertText(
          { story: 'body', paraId: secondParagraph.paraId, offset: 1 },
          'engine'
        );
        projectedStatePeer.loadState(
          engineStatePeer.encodeStateAsUpdate(projectedStatePeer.encodeStateVector())
        );
        expectEquivalentStories(engineStatePeer, projectedStatePeer);
      } finally {
        projectedStatePeer.destroy();
        engineStatePeer.destroy();
      }
    } finally {
      projected.destroy();
      engine.destroy();
    }
  });

  it('preserves committed room story structure and state vector', async () => {
    const bytes = Uint8Array.from(readFileSync(FIXTURE));
    const existingRoom = await createYrsSession({ clientId: 47004 });
    const engine = await createYrsSession({ clientId: 1 });
    try {
      existingRoom.loadState(Uint8Array.from(readFileSync(EXISTING_ROOM_SEED)));
      engine.seedFromDocx(bytes);

      expectEquivalentStories(engine, existingRoom);
      expect(engine.encodeStateVector()).toEqual(existingRoom.encodeStateVector());
      const before = existingRoom.encodeStateVector();
      existingRoom.openDocx(bytes, false);
      expect(existingRoom.encodeStateVector()).toEqual(before);
    } finally {
      existingRoom.destroy();
      engine.destroy();
    }
  });

  it('seeds a VML text box with identical opaque payloads from Rust and TypeScript', async () => {
    const bytes = vmlTextBoxPackage();
    const parsed = await parseDocx(bytes.buffer, { preloadFonts: false });
    const engine = await createYrsSession({ clientId: 47041 });
    const projected = await createYrsSession({ clientId: 47042 });
    try {
      engine.seedFromDocx(bytes);
      documentToYrs(projected, parsed);
      const payloads = [engine, projected].map((session) => {
        const segment = session.storySegments('body').find(
          (candidate) => candidate.kind === 'embed' && candidate.embedKind === 'opaqueDrawing'
        );
        expect(segment).toBeDefined();
        return segment?.kind === 'embed' ? segment.payload : {};
      });
      expect(typeof payloads[0].textBoxJson).toBe('string');
      expect(payloads[0].textBoxJson).toContain('VML label');
      expect(payloads[0].textBoxJson).toBe(payloads[1].textBoxJson);
      expectEquivalentStories(engine, projected);
    } finally {
      engine.destroy();
      projected.destroy();
    }
  });

  it('returns thin host metadata and materializes the canonical package on demand', async () => {
    const bytes = Uint8Array.from(readFileSync(FIXTURE));
    const parsed = await parseDocx(bytes.buffer);
    const engine = await createYrsSession({ clientId: 47005 });
    const existingRoom = await createYrsSession({ clientId: 47006 });
    try {
      const host = engine.openDocx(bytes, false);

      expect(engine.storyIds()).toEqual([]);
      expect(host.document.package.document.content).toEqual([]);
      expect(
        host.document.package.document.sections?.every((section) => section.content.length === 0)
      ).toBe(true);
      expect(
        [...(host.document.package.headers?.values() ?? [])].every(
          (header) => header.content.length === 0
        )
      ).toBe(true);
      expect(host.document.package.media?.size).toBe(0);
      expect(host.document.package.charts?.size).toBe(0);
      expect(host.referencedFonts.length).toBeGreaterThan(0);

      const materialized = engine.materializeDocx();
      expect(materialized?.package.document.content[0]).toMatchObject({ sourceOrdinal: 0 });
      expect(withoutSourceOrdinals(materialized?.package.document.content)).toEqual(
        parsed.package.document.content
      );
      expect(withoutSourceOrdinals(materialized?.package.document.sections)).toEqual(
        parsed.package.document.sections
      );
      expect(withoutSourceOrdinals(materialized?.package.headers)).toEqual(parsed.package.headers);
      expect(withoutSourceOrdinals(materialized?.package.footers)).toEqual(parsed.package.footers);

      existingRoom.loadState(Uint8Array.from(readFileSync(EXISTING_ROOM_SEED)));
      engine.loadState(existingRoom.encodeState());
      expectEquivalentStories(engine, existingRoom);
    } finally {
      engine.destroy();
      existingRoom.destroy();
    }
  });

  it('seeds imported run property changes into the same reviewable attributes', async () => {
    const bytes = sequencePackage('<w:p><w:r><w:rPr><w:i/><w:rPrChange w:id="17" w:author="Writer"><w:rPr><w:b/></w:rPr></w:rPrChange></w:rPr><w:t>text</w:t></w:r></w:p>');
    const parsed = await parseDocx(bytes.buffer);
    const projected = await createYrsSession({ clientId: 47031 });
    const engine = await createYrsSession({ clientId: 47031 });
    try {
      documentToYrs(projected, parsed, { generation: 'format-parity' });
      engine.seedFromDocx(bytes, { generation: 'format-parity' });
      expectEquivalentStories(engine, projected);
      expect(engine.listRevisions()).toEqual(projected.listRevisions());
      expect(engine.listRevisions()[0]).toMatchObject({ kind: 'rPrChange', author: 'Writer' });
      for (const session of [engine, projected]) session.rejectChange({ revisionId: '17' });
      expectEquivalentStories(engine, projected);
      expect(engine.listRevisions()).toEqual([]);
    } finally {
      engine.destroy();
      projected.destroy();
    }
  });

  it('seeds direction scopes identically and saves typing inside the wrapper', async () => {
    const before = '<w:r><w:t xml:space="preserve">Before </w:t></w:r>';
    const after = '<w:r><w:t xml:space="preserve"> after</w:t></w:r>';
    const bytes = sequencePackage(`<w:p>${before}<w:dir w:val="rtl"><w:r><w:t>two</w:t></w:r></w:dir>${after}</w:p>`);
    const parsed = await parseDocx(bytes.buffer, { preloadFonts: false });
    const engine = await createYrsSession({ clientId: 47101 });
    const projected = await createYrsSession({ clientId: 47101 });
    try {
      engine.seedFromDocx(bytes, { generation: 'direction' });
      documentToYrs(projected, parsed, { generation: 'direction' });
      expectEquivalentStories(engine, projected);
      expect(engine.encodeState()).toEqual(projected.encodeState());
      const paragraph = engine.paragraphs('body')[0]!;
      engine.insertText({ story: 'body', paraId: paragraph.paraId, offset: 8 }, 'X');
      const saved = unzipContainer((await saveYrsDocx(engine)).bytes);
      const xml = new TextDecoder().decode(saved['word/document.xml']);
      expect(xml).toMatch(/<w:dir w:val="rtl">(?:(?!<\/w:dir>)[\s\S])*tXwo/);
    } finally {
      engine.destroy();
      projected.destroy();
    }
  });

  it('seeds kept inline elements identically: empty ones as anchors, one holding runs as an embed', async () => {
    const head = '<w:r><w:t xml:space="preserve">Head </w:t></w:r>';
    const tail = '<w:r><w:t xml:space="preserve"> tail</w:t></w:r>';
    const start = '<w:customXmlInsRangeStart w:id="7" w:author="Grace"/>';
    const end = '<w:customXmlInsRangeEnd w:id="7"/>';
    const bytes = sequencePackage(`<w:p>${start}${head}<w:zzz><w:r><w:t>inner</w:t></w:r></w:zzz><w:yyy/>${end}${tail}</w:p>`);
    const parsed = await parseDocx(bytes.buffer, { preloadFonts: false });
    const engine = await createYrsSession({ clientId: 47111 });
    const projected = await createYrsSession({ clientId: 47111 });
    try {
      engine.seedFromDocx(bytes, { generation: 'raw-inlines' });
      documentToYrs(projected, parsed, { generation: 'raw-inlines' });
      for (const session of [engine, projected]) {
        expect(session.storySegments('body').filter((segment) => segment.kind === 'embed')).toHaveLength(1);
        expect(session.paragraphs('body')[0]!.text).toBe('Head  tail');
      }
      expectEquivalentStories(engine, projected);
      expect(engine.encodeState()).toEqual(projected.encodeState());
    } finally {
      engine.destroy();
      projected.destroy();
    }
  });

});

describe('fields spanning paragraphs', () => {
  beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(WASM))), 30_000);

  const text = (value: string): Run => ({ type: 'run', content: [{ type: 'text', text: value }] });
  const paragraph = (paraId: string, content: unknown[] = []): BlockContent =>
    ({ type: 'paragraph', paraId, content }) as unknown as BlockContent;
  const body = (content: BlockContent[]): Document => ({ package: { document: { content } } }) as unknown as Document;
  const numeric = (result: Record<string, unknown>): ComplexField => ({
    type: 'complexField',
    fieldType: 'UNKNOWN',
    instruction: '0',
    fieldCode: [],
    fieldResult: [text('Cached first')],
    structuredResult: { inline: [text('Cached first')], ...result },
  }) as unknown as ComplexField;
  const conditional = (code: Record<string, unknown>, result: Record<string, unknown>): ComplexField => ({
    type: 'complexField',
    fieldType: 'IF',
    instruction: 'IF 1 = 1',
    fieldCode: [],
    fieldResult: [],
    structuredCode: { inline: [], ...code },
    structuredResult: { inline: [], ...result },
  }) as unknown as ComplexField;
  const fieldPayloads = (session: YrsSession): Record<string, unknown>[] =>
    session.storySegments('body').flatMap((segment) =>
      segment.kind === 'embed' && segment.embedKind === 'field' ? [segment.payload] : []
    );
  const paragraphIds = (session: YrsSession): string[] =>
    session.storySegments('body').flatMap((segment) => (segment.kind === 'pilcrow' ? [segment.paraId] : []));
  const seeded = async <T>(document: Document, read: (session: YrsSession) => T): Promise<T> => {
    const session = await createYrsSession({ clientId: 47101 });
    try {
      documentToYrs(session, document);
      return read(session);
    } finally {
      session.destroy();
    }
  };
  const resultBlocks = (document: Document) => seeded(document, (session) => fieldPayloads(session)[0]?.fieldResultBlocks);
  const codeMarks = (document: Document) => seeded(document, (session) => {
    const payload = fieldPayloads(session)[0];
    return [payload?.fieldCodeMarks, payload?.fieldCodeTarget];
  });

  const contents = (count: number): ComplexField => ({
    type: 'complexField',
    fieldType: 'TOC',
    instruction: 'TOC \\o "1-3"',
    fieldCode: [],
    fieldResult: [text('Entry 1')],
    structuredResult: { inline: [text('Entry 1')], blockCount: count },
  }) as unknown as ComplexField;
  const contentsBody = (): Document => body([
    paragraph('0000000A', [contents(3)]),
    paragraph('0000000B', [text('Entry 2')]),
    paragraph('0000000C', [text('Entry 3')]),
    paragraph('0000000D'),
    paragraph('0000000E', [text('After')]),
  ]);
  const bindings = (session: YrsSession): Record<string, unknown> => {
    const payload = fieldPayloads(session)[0];
    return Object.fromEntries(
      ['fieldSpanBlocks', 'fieldResultBlocks', 'fieldCodeMarks', 'fieldCodeTarget'].map((key) => [key, payload?.[key]])
    );
  };
  const projectedField = (document: Document): ComplexField => {
    const owner = document.package.document.content[0] as { content: ParagraphContent[] };
    return owner.content.find((content) => content.type === 'complexField') as ComplexField;
  };
  const edited = async (document: Document, edit: (session: YrsSession) => void) => {
    const session = await createYrsSession({ clientId: 47102 });
    try {
      documentToYrs(session, document);
      const before = bindings(session);
      edit(session);
      const projected = yrsToDocument(session, document);
      return { before, field: projectedField(projected), reloaded: await seeded(projected, bindings) };
    } finally {
      session.destroy();
    }
  };
  const deleteSelection = (session: YrsSession, paraId: string, nextParaId: string): void => {
    session.deleteRange({
      story: 'body',
      start: { paraId, offset: 0 },
      end: { paraId: nextParaId, offset: 0 },
    });
  };
  const paragraphEnd = (session: YrsSession, paraId: string) => {
    const span = session.locateParagraph('body', paraId);
    return { paraId, offset: span.end - span.start };
  };
  const deleteParagraph = (session: YrsSession, previousParaId: string, paraId: string): void => {
    session.deleteRange({
      story: 'body',
      start: paragraphEnd(session, previousParaId),
      end: paragraphEnd(session, paraId),
    });
  };
  const contentsPackage = (): Uint8Array<ArrayBuffer> => sequencePackage([
    '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>',
    '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r>',
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Entry 1</w:t></w:r></w:p>',
    '<w:p><w:r><w:t>Entry 2</w:t></w:r></w:p>',
    '<w:p><w:r><w:t>Entry 3</w:t></w:r></w:p>',
    '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>',
    '<w:p><w:r><w:t>After</w:t></w:r></w:p>',
  ].join(''));
  const projectAndSave = async (document: Document, edit?: (session: YrsSession) => void) => {
    const session = await createYrsSession({ clientId: 47103 });
    try {
      documentToYrs(session, document);
      edit?.(session);
      const projected = yrsToDocument(session, document);
      const saved = await repackDocx(projected, { updateModifiedDate: false });
      return { projected, saved: unzipContainer(new Uint8Array(saved)) };
    } finally {
      session.destroy();
    }
  };

  it('projects an untouched span with its parsed count and reloads it with the same bindings', async () => {
    const { before, field, reloaded } = await edited(contentsBody(), (session) =>
      session.insertText({ story: 'body', paraId: '0000000E', offset: 0 }, 'Edited ')
    );
    expect(before.fieldSpanBlocks).toEqual(['0000000B', '0000000C', '0000000D']);
    expect(field.structuredResult?.blockCount).toBe(3);
    expect(reloaded).toEqual(before);
  });

  it('projects the leading blocks of a span that still follow the field after a paragraph is added in it', async () => {
    const { field, reloaded } = await edited(contentsBody(), (session) => {
      session.splitParagraph({ story: 'body', paraId: '0000000B', offset: 'Entry 2'.length });
    });
    expect(field.structuredResult?.blockCount).toBe(1);
    expect(reloaded.fieldSpanBlocks).toEqual(['0000000B']);
  });

  it('projects a zero count when a paragraph is added right after the field paragraph', async () => {
    const { field, reloaded } = await edited(contentsBody(), (session) => {
      const owner = session.locateParagraph('body', '0000000A');
      session.splitParagraph({ story: 'body', paraId: '0000000A', offset: owner.end - owner.start });
    });
    expect(field.structuredResult?.blockCount).toBe(0);
    expect(field.structuredResult?.inline).toEqual([text('Entry 1')]);
    expect(reloaded.fieldSpanBlocks).toBeUndefined();
  });

  it('projects a zero count and binds nothing on reload when the first spanned paragraph is deleted', async () => {
    const { field, reloaded } = await edited(contentsBody(), (session) =>
      deleteParagraph(session, '0000000A', '0000000B')
    );
    expect(field.structuredResult?.blockCount).toBe(0);
    expect(field.structuredResult?.blocks).toBeUndefined();
    expect(reloaded).toEqual({
      fieldSpanBlocks: undefined,
      fieldResultBlocks: undefined,
      fieldCodeMarks: undefined,
      fieldCodeTarget: undefined,
    });
  });

  it('projects the blocks before a paragraph deleted from a span', async () => {
    const document = body([
      paragraph('0000000A', [numeric({ blockCount: 3 })]),
      paragraph('0000000B', [text('Cached second')]),
      paragraph('0000000C', [text('Cached third')]),
      paragraph('0000000D'),
      paragraph('0000000E', [text('After')]),
    ]);
    const { before, field, reloaded } = await edited(document, (session) => {
      deleteParagraph(session, '0000000B', '0000000C');
      expect(paragraphIds(session)).toEqual(['0000000A', '0000000B', '0000000D', '0000000E']);
    });
    expect(before.fieldResultBlocks).toEqual(['0000000B', '0000000C', '0000000D']);
    expect(field.structuredResult?.blockCount).toBe(1);
    expect(reloaded.fieldSpanBlocks).toEqual(['0000000B']);
    expect(reloaded.fieldResultBlocks).toBeUndefined();
  });

  it('projects the cached blocks before an authored paragraph a split adds', async () => {
    const document = body([
      paragraph('0000000A', [numeric({ blockCount: 2 })]),
      paragraph('0000000B', [text('Cached second')]),
      paragraph('0000000C'),
      paragraph('0000000D', [text('After')]),
    ]);
    const { field, reloaded } = await edited(document, (session) => {
      const { secondParaId } = session.splitParagraph({ story: 'body', paraId: '0000000B', offset: 'Cached second'.length });
      session.insertText({ story: 'body', paraId: secondParaId, offset: 0 }, 'Authored');
    });
    expect(field.structuredResult?.blockCount).toBe(1);
    expect(field.structuredResult?.blocks).toBeUndefined();
    expect(reloaded.fieldResultBlocks).toBeUndefined();
  });

  it('projects a zero count again after a reload and saves the same bytes', async () => {
    const parsed = await parseDocx(contentsPackage().buffer, { preloadFonts: false });
    expect(projectedField(parsed).structuredResult?.blockCount).toBe(3);
    const first = await projectAndSave(parsed, (session) => {
      const [owner, removed] = paragraphIds(session);
      deleteParagraph(session, owner!, removed!);
    });
    const second = await projectAndSave(first.projected);
    expect(projectedField(first.projected).structuredResult?.blockCount).toBe(0);
    expect(projectedField(second.projected).structuredResult?.blockCount).toBe(0);
    expect(Object.keys(second.saved).sort()).toEqual(Object.keys(first.saved).sort());
    for (const [name, part] of Object.entries(first.saved)) {
      expect({ name, same: Buffer.from(second.saved[name]!).equals(Buffer.from(part)) }).toEqual({ name, same: true });
    }
  });

  it('projects two blocks for a contents field over B, C, D after a selection delete from the start of C to the start of D and saves each mark and paragraph once', async () => {
    const parsed = await parseDocx(contentsPackage().buffer, { preloadFonts: false });
    let ids: string[] = [];
    let after: string[] = [];
    const { projected, saved } = await projectAndSave(parsed, (session) => {
      ids = paragraphIds(session);
      deleteSelection(session, ids[2]!, ids[3]!);
      after = paragraphIds(session);
    });
    expect(after).toEqual([ids[0], ids[1], ids[2], ids[4]]);
    expect(projectedField(projected).structuredResult?.blockCount).toBe(2);
    const xml = new TextDecoder().decode(saved['word/document.xml']);
    expect([...xml.matchAll(/w:fldCharType="(\w+)"/g)].map((match) => match[1])).toEqual(['begin', 'separate', 'end']);
    const texts = [...xml.matchAll(/<w:p\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/w:p>)/g)]
      .map(([paragraph]) => [...paragraph.matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/g)].map((match) => match[1]).join(''))
      .filter((value) => value !== '');
    expect(texts).toEqual([...new Set(texts)]);
  });

  it.each(['field', 'paragraph'])('drops the recorded span blocks with the %s that holds them', async (removed) => {
    const spans = await seeded(contentsBody(), (session) => {
      const before = fieldPayloads(session).map((payload) => payload.fieldSpanBlocks);
      if (removed === 'field') {
        const owner = session.locateParagraph('body', '0000000A');
        session.deleteRange({
          story: 'body',
          start: { paraId: '0000000A', offset: 0 },
          end: { paraId: '0000000A', offset: owner.end - owner.start },
        });
      } else deleteSelection(session, '0000000A', '0000000B');
      const after = fieldPayloads(session).filter((payload) => 'fieldSpanBlocks' in payload);
      return { before, after };
    });
    expect(spans).toEqual({ before: [['0000000B', '0000000C', '0000000D']], after: [] });
  });

  it.each([0,-1, 1.5, 1e30, 2 ** 64])('binds nothing for a count of %p', async (count) => {
    for (const key of ['structuredCode', 'structuredResult'] as const) {
      const field = { ...numeric({ blockCount: 1 }), structuredCode: { inline: [] } } as ComplexField;
      field[key] = { ...field[key], blockCount: count };
      const document = body([
        paragraph('0000000A'),
        paragraph('0000000B', [field]),
        paragraph('0000000C', [text('Cached second')]),
        paragraph('0000000D'),
        paragraph('0000000E', [text('After')]),
      ]);
      expect({ key, bound: [await resultBlocks(document), ...(await codeMarks(document))] })
        .toEqual({ key, bound: [undefined, undefined, undefined] });
    }
  });

  it('binds a field holding copies of its later blocks as one counting them', async () => {
    const cached = paragraph('0000000B', [text('Cached second')]);
    const end = paragraph('0000000C');
    const after = paragraph('0000000D', [text('After')]);
    const results = (field: ComplexField) => resultBlocks(body([paragraph('0000000A', [field]), cached, end, after]));
    expect(await results(numeric({ blockCount: 2 }))).toEqual(['0000000B', '0000000C']);
    expect(await results(numeric({ blocks: [cached, end] }))).toEqual(['0000000B', '0000000C']);
    const code = paragraph('0000000E', [text('Code')]);
    const result = paragraph('0000000F', [text('Result')]);
    const marks = (field: ComplexField) => codeMarks(body([paragraph('0000000A', [field]), code, result]));
    expect(await marks(conditional({ blockCount: 1 }, { blockCount: 1 }))).toEqual([['0000000E'], '0000000F']);
    expect(await marks(conditional({ blocks: [code] }, { blocks: [result] }))).toEqual([['0000000E'], '0000000F']);
  });

  it('keeps the caption after a hidden cached sequence at its cached number', async () => {
    const sequence = (cached: string): SimpleField => ({
      type: 'simpleField',
      fieldType: 'SEQ',
      instruction: 'SEQ Figure',
      content: [text(cached)],
    });
    const document = body([
      paragraph('0000000A', [numeric({ blockCount: 2 })]),
      paragraph('0000000B', [sequence('1')]),
      paragraph('0000000C'),
      paragraph('0000000D', [sequence('2')]),
    ]);
    const captions = await seeded(document, (session) =>
      sequenceRuns(session.yrsBlocksForStory('body', {}) as LayoutBlock[]).flatMap((run) =>
        run.kind === 'field' && run.instruction === 'SEQ Figure' ? [run.fallback] : []
      )
    );
    expect(captions).toEqual(['2']);
  });
});

describe('spanning field gates', () => {
  it('ask the shared predicate whether a field spans paragraphs', () => {
    const source = readFileSync(resolve(import.meta.dir, 'documentToYrs.ts'), 'utf8');
    for (const pattern of [`includes('"blocks"')`, 'resultBlocks.length > 0']) {
      expect({ pattern, found: source.includes(pattern) }).toEqual({ pattern, found: false });
    }
  });
});
