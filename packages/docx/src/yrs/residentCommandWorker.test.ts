import { beforeAll, describe, expect, setSystemTime, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseDocx } from '../docx/parser';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { applyFrameDeltaOwned, decodeFrameDelta, type RetainedFrame } from '../layout/render/frameDelta';
import { displayPrimitiveRect } from '../layout/render/displayListGeometry';
import { loadRustDisplayListQueryEngine } from '../layout/render/rustDisplayList';
import { getCommentText } from '../utils/comments';
import { DEFAULT_COMPATIBILITY_FLAGS } from '../docx/settingsParser';
import { preloadEditWasm } from './wasm/index';
import { EditSession as EngineEditSession } from '../wasm/engineEdit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { createResidentEngineSession, type ResidentEngineSession } from './residentEngineSession';
import * as projectionModule from './yrsToDocument';
import * as facadeModule from './yrsSessionFacade';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { ResidentEngineWorkerClient } from './residentEngineWorkerClient';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';
import { readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, saveYrsDocx } from './index';
import { createdListKey } from './listDefinitionSave';
import { proposalRevisionPreview } from './proposals';
import { resolveReservations, type DocxReservation } from './reservations';
import type {
  DocxCommandAck, DocxCommandSelection, DocxCommandEchoContext, DocxCommandEnvelope, DocxCommandFrame, DocxCommandInitRequest, DocxEchoGlyphSet,
} from './residentCommandProtocol';
import type { GlyphRunPrimitive } from '../layout/render/displayList';
import { indexEchoGlyphSet, placeEchoFaceGlyphs } from './residentEchoGlyphs';
import type { DocxEngineWorkerResponse } from './residentEngineWorkerProtocol';
import type { DocxTextRange } from './edits';
import type { DocxReviewTarget } from './residentReview';
import type { YrsContentControlValue, YrsLoc } from './index';
import type { SectionProperties } from '../types/document';
import type { TextWatermark } from '../types/content/watermark';
import type { LayoutBlock } from '../layout/pagination/types';

const TIMEOUT = 20_000;
const LAYOUT = JSON.stringify({
  bodyStory: 'body',
  regions: { sections: [{ sectionId: 'main', properties: {} }] },
  measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' } },
  renderEnv: {},
});
let startWorker: Awaited<ReturnType<typeof residentWorkerFactory>>;

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(
    process.cwd(), 'packages/docx/src/wasm/generated/edit/docx_edit_bg.wasm'
  ))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(
    process.cwd(), 'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm'
  ))));
  startWorker = await residentWorkerFactory();
}, 30_000);

function syntheticDocument(headersFooters = false, notes: boolean | string = false, controls = false, bodyXml?: string, sectPr?: string, commentsXml?: string, commentsExtendedXml?: string, imageMedia = false, headerXml?: string): Uint8Array {
  const parts = new Map<string, Uint8Array>();
  parts.set('[Content_Types].xml', toBytes(
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
  ));
  parts.set('_rels/.rels', toBytes(
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
  ));
  parts.set('word/document.xml', toBytes(
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>' +
    (bodyXml ?? '<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r>' +
    (notes ? '<w:r><w:footnoteReference w:id="1"/></w:r>' : '') + '</w:p>') +
    (controls ? '<w:p><w:sdt><w:sdtPr><w:id w:val="7"/><w:tag w:val="check"/><w14:checkbox><w14:checked w14:val="0"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:t>☐</w:t></w:r></w:sdtContent></w:sdt></w:p>' +
      '<w:sdt><w:sdtPr><w:id w:val="8"/><w15:repeatingSection xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"/></w:sdtPr><w:sdtContent><w:sdt><w:sdtPr><w:id w:val="9"/><w:tag w:val="item"/><w15:repeatingSectionItem xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Item text</w:t></w:r></w:p></w:sdtContent></w:sdt></w:sdtContent></w:sdt>' : '') +
    (sectPr ?? (headersFooters ? '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:footerReference w:type="default" r:id="rIdFooter"/></w:sectPr>' : '<w:sectPr/>')) +
    '</w:body></w:document>'
  ));
  if (imageMedia) {
    parts.set('word/media/picture.png', new Uint8Array(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64')));
    parts.set('word/_rels/document.xml.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImage" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/picture.png"/></Relationships>'));
    parts.set('[Content_Types].xml', toBytes(new TextDecoder().decode(parts.get('[Content_Types].xml')!).replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>')));
  }
  if (headersFooters) {
    const types = new TextDecoder().decode(parts.get('[Content_Types].xml')!);
    parts.set('[Content_Types].xml', toBytes(types.replace('</Types>',
      '<Override PartName="/word/header.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>'
    )));
    parts.set('word/_rels/document.xml.rels', toBytes(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header.xml"/><Relationship Id="rIdFooter" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer.xml"/></Relationships>'
    ));
    parts.set('word/header.xml', toBytes(headerXml ?? '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>H</w:t></w:r></w:p></w:hdr>'));
    if (imageMedia) parts.set('word/_rels/header.xml.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImage" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/picture.png"/></Relationships>'));
    parts.set('word/footer.xml', toBytes('<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>F</w:t></w:r></w:p></w:ftr>'));
  }
  if (notes) {
    parts.set('[Content_Types].xml', toBytes(new TextDecoder().decode(parts.get('[Content_Types].xml')!).replace('</Types>',
      '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>')));
    const relationships = parts.get('word/_rels/document.xml.rels');
    const xml = relationships ? new TextDecoder().decode(relationships) : '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    parts.set('word/_rels/document.xml.rels', toBytes(xml.replace('</Relationships>', '<Relationship Id="rIdNotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>')));
    parts.set('word/footnotes.xml', toBytes('<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      (typeof notes === 'string' ? notes : '<w:footnote w:id="1"><w:p><w:r><w:t>Note</w:t></w:r></w:p></w:footnote>') + '</w:footnotes>'));
  }
  if (commentsXml) {
    parts.set('[Content_Types].xml', toBytes(new TextDecoder().decode(parts.get('[Content_Types].xml')!).replace('</Types>',
      '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>')));
    const related = '<Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>';
    const rels = parts.get('word/_rels/document.xml.rels');
    parts.set('word/_rels/document.xml.rels', toBytes(rels
      ? new TextDecoder().decode(rels).replace('</Relationships>', `${related}</Relationships>`)
      : `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${related}</Relationships>`));
    parts.set('word/comments.xml', toBytes(`<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">${commentsXml}</w:comments>`));
  }
  if (commentsExtendedXml) {
    parts.set('[Content_Types].xml', toBytes(new TextDecoder().decode(parts.get('[Content_Types].xml')!).replace('</Types>',
      '<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/></Types>')));
    parts.set('word/_rels/document.xml.rels', toBytes(new TextDecoder().decode(parts.get('word/_rels/document.xml.rels')!).replace('</Relationships>',
      '<Relationship Id="rIdCommentsEx" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/></Relationships>')));
    parts.set('word/commentsExtended.xml', toBytes(`<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">${commentsExtendedXml}</w15:commentsEx>`));
  }
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

export async function openWorker(options: { source?: 'bytes' | 'parsed' | 'notes unread' | 'without its file'; collaboration?: boolean; headersFooters?: boolean; layoutWithRegions?: boolean; notes?: boolean | string; controls?: boolean; propertyImages?: boolean; objects?: boolean; imageMedia?: boolean; bodyXml?: string; sectPr?: string; comments?: string; displayWindow?: [number, number]; factory?: typeof startWorker; prepare?: (engine: Awaited<ReturnType<typeof createResidentEngineSession>>) => { story: string; paraId: string; offset: number }; commentsXml?: string; commentsExtendedXml?: string; headerXml?: string;
  /** Also registers a Noto Sans KR subset: Liberation Sans falls back to it, and `Noto Sans KR` names it. */
  korean?: boolean;
  /** With `korean`, also a Dotum view of that subset (Dotum's line metrics), which `돋움` names. */
  dotum?: boolean;
  /** Opens the file as the editor does for one person. */
  alone?: true } = {}) {
  const worker = (options.factory ?? startWorker)(8301);
  const client = options.source || options.collaboration || options.alone ? new DocxSourceWorkerClient(worker) : new ResidentEngineWorkerClient(worker);
  try {
    const bytes = syntheticDocument(options.headersFooters, options.notes, options.controls, options.bodyXml, options.sectPr, options.commentsXml ?? options.comments, options.commentsExtendedXml, options.imageMedia, options.headerXml);
    if (client instanceof DocxSourceWorkerClient) {
      const parsed = options.source && options.source !== 'bytes' &&
        await parseDocx(bytes, { preloadFonts: false, parseNotes: options.source !== 'notes unread' });
      if (parsed && options.source === 'without its file') delete parsed.originalBuffer;
      const source = parsed ? { document: parsed } : { bytes };
      await client.openSource({ ...source, ...(options.collaboration ? { collaboration: { clientId: 8301 } } : {}), ...(options.alone ? { fieldsInChanges: true } : {}) });
    } else await client.open(bytes, { generation: 'd1-command-worker' });
    const engine = worker.sessions[0]!;
    if (options.propertyImages || options.objects) engine.applyRawOps('body', [1, 2].map(index => ({
      op: 'insertEmbed', index, kind: 'image', payload: {
        id: 'shared-image', src: 'data:image/png;base64,', ...(options.objects ? { width: 40, height: 20 } : { widthEmu: 381000, heightEmu: 190500 }),
      },
    })));
    const prepared = options.prepare?.(engine);
    const read = engine.proposalEngine.readParagraphs({ view: 'accepted' });
    if (!read.ok) throw new Error(read.failure.message);
    const point = prepared ?? { story: 'body', paraId: read.paragraphs[0]!.paraId, offset: Math.min(4, engine.geometryReader.paragraphSpans('body')[0]!.length) };
    const fonts = [new Uint8Array(readFileSync(resolve(
      process.cwd(), 'crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'
    ))), ...options.korean ? [new Uint8Array(readFileSync(resolve(
      process.cwd(), 'crates/ooxml-text/tests/fonts/NotoSansKR-Subset.otf'
    )))] : []];
    const fontId = engine.registerFont(fonts[0]!);
    const korean = options.korean ? engine.registerFont(fonts[1]!) : undefined;
    const measurement = {
      defaults: { fontSize: 11, fontFamily: 'Liberation Sans' },
      fontChains: korean === undefined ? { 'liberation sans|0|0': [fontId] } as Record<string, number[]> : {
        'liberation sans|0|0': [fontId, korean], 'liberation sans|1|0': [fontId, korean],
        'noto sans kr|0|0': [korean, fontId], 'noto sans kr|1|0': [korean, fontId],
        // the Dotum view registers after both fonts, in the next slot
        ...options.dotum ? { '돋움|0|0': [2, fontId], '돋움|1|0': [2, fontId] } : {},
      },
    };
    let layoutInput = JSON.stringify({ ...JSON.parse(LAYOUT), measurement });
    if (options.notes === true) layoutInput = JSON.stringify({ ...JSON.parse(layoutInput), notes: { contents: [{ id: 1, noteKind: 'footnote', height: 0 }] } });
    let extras = JSON.stringify({ fontChains: { ...measurement.fontChains, 'calibri|0|0': [fontId] } });
    if (options.headersFooters) {
      layoutInput = JSON.stringify({ ...JSON.parse(layoutInput), regions: { sections: [{
        sectionId: 'main', headerFooterRefs: { headerDefault: 'rIdHeader', footerDefault: 'rIdFooter' },
      }] } });
      engine.layoutDocumentWithRegionsRetained(layoutInput);
      extras = JSON.stringify({ ...JSON.parse(extras), headersFooters: JSON.parse(engine.retainedHeadersFootersJson()!) });
    }
    if (options.layoutWithRegions === false) {
      const block = engine.yrsBlocksForStory('body')[0];
      const measure = JSON.parse(engine.measureParagraphJson(JSON.stringify({ block, maxWidth: 180, ...measurement })));
      layoutInput = JSON.stringify({
        measured: [{ block, measure: { kind: 'paragraph', ...measure } }],
        options: { pageSize: { w: 200, h: 120 }, margins: { top: 10, right: 10, bottom: 10, left: 10 } },
        measurement, renderEnv: {},
      });
    }
    const init: DocxCommandInitRequest = {
      session: 'd1-command-worker', incarnation: 1, epoch: 1, readOnly: false,
      selection: { anchor: point, focus: point },
      fonts: [...fonts, ...options.korean && options.dotum ? [{ substituteOf: 1, family: '돋움' }] : []],
      layoutInput, layoutWithRegions: options.layoutWithRegions ?? true, layoutRevision: 1, extras,
      ...(options.displayWindow ? { displayWindow: options.displayWindow, retainBuiltPages: false } : {}),
    };
    const initial = await client.commandInit(init);
    return { worker, client, engine, init, initial, point };
  } catch (error) {
    client.destroy();
    throw error;
  }
}

export function intent(seq: number, version: number, kind: string, payload: DocxCommandEnvelope['payload']): DocxCommandEnvelope {
  return { session: 'd1-command-worker', incarnation: 1, seq, basis: { epoch: 1, version }, kind, payload };
}

async function editWithFrame(client: ResidentEngineWorkerClient, command: DocxCommandEnvelope): Promise<DocxCommandAck> {
  const ack = await client.edit(command);
  const frame = ack.frame;
  expect(frame, `the ack of ${command.kind} ${command.seq} carries its frame`).toBeDefined();
  if (['select', 'navigate', 'selectPoint', 'extendSelection', 'selectTableCells', 'navigateCell'].includes(command.kind)) {
    expect(frame!.coversThroughSeq).toBe(ack.throughSeq);
    expect(frame!.revision).toBe(decodeFrameDelta(frame!.payload.frame).frameEpoch);
    expect(frame!.payload.caret.frameEpoch).toBe(frame!.revision);
  }
  return ack;
}

function frameText(frame: RetainedFrame): string {
  return frame.displayList.pages.flatMap(({ primitives }) => primitives)
    .map((primitive) => primitive.kind === 'glyphRun' || primitive.kind === 'text' ? primitive.text : '').join('');
}

test('worker frames include highlights for keyboard and point range selections', async () => {
  const { client, point } = await openWorker();
  try {
    const selected = await editWithFrame(client, intent(1, 0, 'select', {
      selection: { anchor: { ...point, offset: 0 }, focus: point },
    }));
    expect(selected.frame!.payload.selectionRects?.length).toBeGreaterThan(0);
    const rect = selected.frame!.payload.selectionRects![0]!;
    const collapsed = await editWithFrame(client, intent(2, 0, 'navigate', { unit: 'character', direction: 'forward', extend: false }));
    expect(collapsed.frame!.payload.selectionRects).toEqual([]);
    const keyboard = await editWithFrame(client, intent(3, 0, 'navigate', { unit: 'character', direction: 'backward', extend: true }));
    expect(keyboard.frame!.payload.selectionRects?.length).toBeGreaterThan(0);
    const pointer = await editWithFrame(client, intent(4, 0, 'extendSelection', {
      page: { pageId: '1', pageIndex: rect.pageIndex }, x: rect.x, y: rect.y + rect.height / 2,
      layoutRevision: keyboard.frame!.payload.layoutRevision, frameEpoch: keyboard.frame!.revision, clickCount: 1,
      modifiers: { shift: true, alt: false, ctrl: false, meta: false },
    }));
    expect(pointer.frame!.payload.selectionRects?.length).toBeGreaterThan(0);
  } finally { client.destroy(); }
}, TIMEOUT);

test('selected_header_cells_are_highlighted_on_every_page_and_keep_the_focus_on_the_opened_one', async () => {
  const cell = (text: string, span = 1) => `<w:tc><w:tcPr><w:gridSpan w:val="${span}"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  const { client, engine } = await openWorker({
    headersFooters: true,
    bodyXml: '<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r></w:p><w:p><w:r><w:br w:type="page"/><w:t>Next</w:t></w:r></w:p>',
    headerXml: `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell('A') + cell('B')}</w:tr><w:tr>${cell('C', 2)}</w:tr></w:tbl><w:p/></w:hdr>`,
  });
  try {
    const story = engine.geometryReader.storyIds().find((id) => id.startsWith('hf:') && engine.paragraphs(id)[0]?.text === 'B')!;
    const point = { story, paraId: engine.paragraphs(story)[0]!.paraId, offset: 0 };
    await editWithFrame(client, intent(1, 0, 'select', { selection: { anchor: point, focus: point } }));
    const selected = await editWithFrame(client, intent(2, 0, 'selectTableCells', { target: 'table' }));
    expect([...new Set(selected.frame!.payload.selectionRects?.map(({ pageIndex }) => pageIndex))]).toEqual([0, 1]);
    expect(selected.frame!.payload.selectionFocus).toMatchObject({ pageIndex: 0 });
    const expectVersion = selected.frame!.payload.documentVersion!;
    const footer = await editWithFrame(client, intent(3, 0, 'openPart', { kind: 'footer', section: 'final', page: 0, expectVersion }));
    expect(footer.frame!.payload.selectionRects).toEqual([]);
    const second = await editWithFrame(client, intent(4, 0, 'openPart', { kind: 'header', section: 'final', page: 1, expectVersion }));
    expect(second.frame!.payload.selectionRects).toEqual([]);
    expect(second.frame!.payload.selectionFocus).toMatchObject({ pageIndex: 1 });
  } finally { client.destroy(); }
}, TIMEOUT);

function deepValues(value: unknown, key: string, found: unknown[] = []): unknown[] {
  if (!value || typeof value !== 'object' || ArrayBuffer.isView(value) || value instanceof ArrayBuffer) return found;
  for (const [name, entry] of Object.entries(value)) {
    if (name === key) found.push(entry);
    deepValues(entry, key, found);
  }
  return found;
}

test('each pointer drag step gets one reply from the worker carrying its selection and highlight without frame geometry', async () => {
  const { client, worker, point } = await openWorker();
  try {
    const selected = await editWithFrame(client, intent(1, 0, 'select', { selection: { anchor: { ...point, offset: 0 }, focus: point } }));
    const rect = selected.frame!.payload.selectionRects![0]!;
    const received: DocxEngineWorkerResponse[] = [];
    const deliver = worker.onmessage!;
    worker.onmessage = (event) => {
      received.push(event.data);
      deliver.call(worker, event);
    };
    let frameEpoch = selected.frame!.revision;
    const layoutRevision = selected.frame!.payload.layoutRevision;
    const pointAt = (fraction: number) => ({
      page: { pageId: '1', pageIndex: rect.pageIndex }, x: rect.x + Math.min(rect.width - 0.5, Math.max(0.5, rect.width * fraction)),
      y: rect.y + rect.height / 2, layoutRevision, frameEpoch, clickCount: 1,
      modifiers: { shift: false, alt: false, ctrl: false, meta: false },
    });
    const settle = () => new Promise<void>(resolve => setTimeout(resolve, 100));
    const latestFrame = () => {
      for (const reply of received) {
        if (!reply.ok) continue;
        for (const frame of [reply.commandFrame?.frame, reply.commandAck?.frame]) if (frame) frameEpoch = Math.max(frameEpoch, frame.revision);
      }
    };
    await client.edit(intent(2, 0, 'selectPoint', pointAt(0)));
    await settle();
    latestFrame();
    for (const [index, fraction] of [0.5, 1, 0.75].entries()) {
      const before = received.length;
      const ack = await client.edit(intent(3 + index, 0, 'extendSelection', pointAt(fraction)));
      expect(ack.outcomes[0]?.status).toBe('noop');
      await settle();
      const replies = received.slice(before).filter(reply => !(reply.ok && reply.progress !== undefined));
      latestFrame();
      expect(replies.map(reply => reply.ok ? Object.keys(reply).filter(key => key.startsWith('command')).join('+') : 'failure'),
        `worker replies to drag step ${index + 1}`).toHaveLength(1);
      const selections = deepValues(replies, 'selection') as ({ anchor?: { offset: number }; focus?: { offset: number } } | null)[];
      expect(selections.some(selection => !!selection?.anchor && !!selection.focus && selection.anchor.offset !== selection.focus.offset)).toBe(true);
      expect(deepValues(replies, 'selectionRects').some(rects => Array.isArray(rects) && rects.length > 0)).toBe(true);
      expect(deepValues(replies, 'geometry').filter(value => value !== undefined)).toEqual([]);
    }
  } finally { client.destroy(); }
}, TIMEOUT);

function pointerIntent(frame: DocxCommandFrame, rect: { pageIndex: number; y: number; height: number }, x: number, clickCount = 1) {
  return {
    page: { pageId: '1', pageIndex: rect.pageIndex }, x, y: rect.y + rect.height / 2,
    layoutRevision: frame.payload.layoutRevision, frameEpoch: frame.revision, clickCount,
    modifiers: { shift: false, alt: false, ctrl: false, meta: false },
  };
}

test('a drag selection step transfers no page bitmap', async () => {
  const texts = ['Alpha beta gamma', 'Second paragraph', 'Third paragraph', 'Fourth paragraph'];
  const { client, worker, engine } = await openWorker({ bodyXml: texts.map((text, index) =>
    `<w:p w14:paraId="0000000${index + 1}"><w:r><w:t>${text}</w:t></w:r></w:p>`).join('') });
  try {
    const spans = engine.geometryReader.paragraphSpans('body');
    const whole = await editWithFrame(client, intent(1, 0, 'select', { selection: {
      anchor: { story: 'body', paraId: spans[0]!.paraId, offset: 0 },
      focus: { story: 'body', paraId: spans.at(-1)!.paraId, offset: spans.at(-1)!.length },
    } }));
    const lines = new Map<number, NonNullable<DocxCommandFrame['payload']['selectionRects']>[number]>();
    for (const rect of whole.frame!.payload.selectionRects!) {
      const key = Math.round(rect.y);
      if (!lines.has(key) || lines.get(key)!.width < rect.width) lines.set(key, rect);
    }
    const rows = [...lines.values()].sort((a, b) => a.y - b.y);
    expect(rows).toHaveLength(texts.length);
    const staged: string[] = [];
    const deliver = worker.onmessage!;
    worker.onmessage = (event) => {
      const reply = event.data as DocxEngineWorkerResponse;
      if (reply.ok) {
        for (const frame of [reply.commandAck?.frame, reply.commandFrame?.frame]) {
          if (!frame || frame.coversThroughSeq < 2) continue;
          for (const page of frame.payload.stagedPresentation?.pages ?? []) {
            staged.push(`step ${frame.coversThroughSeq}: page ${page.page.pageId}`);
            for (const background of page.backgrounds ?? []) staged.push(`step ${frame.coversThroughSeq}: background ${background.id}`);
          }
        }
      }
      deliver.call(worker, event);
    };
    let frame = whole.frame!;
    const steps: ['selectPoint' | 'extendSelection', number, number][] = [
      ['selectPoint', 0, 0], ['extendSelection', 0, 0.6], ['extendSelection', 1, 0.5],
      ['extendSelection', 2, 0.5], ['extendSelection', 3, 0.8], ['extendSelection', 3, 0.3],
    ];
    for (const [index, [kind, row, fraction]] of steps.entries()) {
      const rect = rows[row]!;
      const x = rect.x + Math.min(rect.width - 0.5, Math.max(0.5, rect.width * fraction));
      frame = (await editWithFrame(client, intent(2 + index, 0, kind, pointerIntent(frame, rect, x)))).frame!;
    }
    await new Promise<void>(resolve => setTimeout(resolve, 100));
    expect(staged).toEqual([]);
  } finally { client.destroy(); }
}, TIMEOUT);

/** Records in `fed` the index of every page whose content the query engine is given to parse, by a stored list or with a question. */
async function recordFedPages() {
  const queryEngine = await loadRustDisplayListQueryEngine();
  const { openDisplayList, updateDisplayList } = queryEngine;
  const fed: number[] = [];
  const feed = (pages: [number, { primitives?: unknown[] }][]) => {
    for (const [index, page] of pages) if (page.primitives?.length) fed.push(index);
  };
  queryEngine.openDisplayList = (json: string) => {
    feed((JSON.parse(json) as { pages: { primitives?: unknown[] }[] }).pages.map((page, index) => [index, page]));
    return openDisplayList!.call(queryEngine, json);
  };
  queryEngine.updateDisplayList = (handle: number, json: string) => {
    feed((JSON.parse(json) as { replace?: [number, { primitives?: unknown[] }][] }).replace ?? []);
    updateDisplayList!.call(queryEngine, handle, json);
  };
  // Without a stored list, a question takes the whole list along.
  const { hitTestRegionsJson, verticalMoveJson, rangeRectsJson, rangeRectsOnPagesJson, rangeRectsRegionJson } = queryEngine;
  const whole = { hitTestRegionsJson, verticalMoveJson, rangeRectsJson, rangeRectsOnPagesJson, rangeRectsRegionJson };
  for (const [name, ask] of Object.entries(whole)) {
    Object.assign(queryEngine, { [name]: (json: string, ...args: unknown[]) => {
      feed((JSON.parse(json) as { pages: { primitives?: unknown[] }[] }).pages.map((page, index) => [index, page]));
      return (ask as (...all: unknown[]) => string).call(queryEngine, json, ...args);
    } });
  }
  return { fed, restore: () => Object.assign(queryEngine, { openDisplayList, updateDisplayList, ...whole }) };
}

test('arrow keys and typing send no page back into the engine that drew it', async () => {
  const texts = ['Alpha beta gamma', 'Second paragraph', 'Third paragraph', 'Fourth paragraph'];
  const { client, engine } = await openWorker({ bodyXml: texts.map((text, index) =>
    `<w:p w14:paraId="0000000${index + 1}"><w:r><w:t>${text}</w:t></w:r></w:p>`).join('') });
  const { fed, restore } = await recordFedPages();
  try {
    const spans = engine.geometryReader.paragraphSpans('body');
    const start = { story: 'body', paraId: spans[0]!.paraId, offset: 2 };
    await editWithFrame(client, intent(1, 0, 'select', { selection: { anchor: start, focus: start } }));
    let seq = 1;
    let version = 0;
    /** Moves down, right, up and left, then the same with the selection held; ends in the paragraph it began in. */
    const round = async () => {
      let selection: DocxCommandAck['selection'];
      for (const extend of [false, true]) {
        for (const [unit, direction, paragraph] of [
          ['line', 'down', 1], ['character', 'forward', 1], ['line', 'up', 0], ['character', 'backward', 0],
        ] as const) {
          const ack = await editWithFrame(client, intent(seq += 1, version, 'navigate', unit === 'line'
            ? { unit, direction, extend, goalX: 110 } : { unit, direction, extend }));
          expect(ack.outcomes[0]?.status, `${unit} ${direction}`).not.toBe('refused');
          selection = ack.selection;
          expect(selection!.focus.paraId, `${unit} ${direction}`).toBe(spans[paragraph]!.paraId);
        }
      }
      return selection!;
    };
    await round();
    const selection = await round();
    expect(fed, 'pages sent by the arrow keys').toEqual([]);
    const at = selection.focus;
    const typed = await client.edit(intent(seq += 1, version, 'insertText', { text: 'X', selection: { anchor: at, focus: at } }));
    expect(typed.outcomes[0]?.status).toBe('applied');
    version = typed.version;
    await round();
    expect(fed, 'pages sent after the edit').toEqual([]);
  } finally {
    restore();
    client.destroy();
  }
}, TIMEOUT);

test('a drag selection sends no page back into the engine that drew it, before and after an edit', async () => {
  const texts = ['Alpha beta gamma', 'Second paragraph', 'Third paragraph', 'Fourth paragraph'];
  const { client, engine } = await openWorker({ bodyXml: texts.map((text, index) =>
    `<w:p w14:paraId="0000000${index + 1}"><w:r><w:t>${text}</w:t></w:r></w:p>`).join('') });
  const { fed, restore } = await recordFedPages();
  try {
    const spans = engine.geometryReader.paragraphSpans('body');
    const whole = await editWithFrame(client, intent(1, 0, 'select', { selection: {
      anchor: { story: 'body', paraId: spans[0]!.paraId, offset: 0 },
      focus: { story: 'body', paraId: spans.at(-1)!.paraId, offset: spans.at(-1)!.length },
    } }));
    const lines = new Map<number, NonNullable<DocxCommandFrame['payload']['selectionRects']>[number]>();
    for (const rect of whole.frame!.payload.selectionRects!) {
      const key = Math.round(rect.y);
      if (!lines.has(key) || lines.get(key)!.width < rect.width) lines.set(key, rect);
    }
    const rows = [...lines.values()].sort((a, b) => a.y - b.y);
    expect(rows).toHaveLength(texts.length);
    let frame = whole.frame!;
    let version = 0;
    const step = async (seq: number, kind: 'selectPoint' | 'extendSelection', row: number, fraction: number) => {
      const rect = rows[row]!;
      const x = rect.x + Math.min(rect.width - 0.5, Math.max(0.5, rect.width * fraction));
      const ack = await editWithFrame(client, intent(seq, version, kind, pointerIntent(frame, rect, x)));
      frame = ack.frame!;
      return ack;
    };
    const steps: ['selectPoint' | 'extendSelection', number, number][] = [
      ['selectPoint', 0, 0.2], ['extendSelection', 0, 0.6], ['extendSelection', 1, 0.5],
      ['extendSelection', 2, 0.5], ['extendSelection', 3, 0.8], ['extendSelection', 3, 0.3],
    ];
    for (const [index, [kind, row, fraction]] of steps.entries()) await step(2 + index, kind, row, fraction);
    const pressed = await step(8, 'selectPoint', 0, 0.3);
    const typed = await client.edit(intent(9, version, 'insertText', { text: 'X', selection: pressed.selection! }));
    expect(typed.outcomes[0]?.status).toBe('applied');
    version = typed.version;
    if (typed.frame) frame = typed.frame;
    await step(10, 'extendSelection', 1, 0.5);
    await step(11, 'extendSelection', 2, 0.5);
    expect(fed, 'pages sent by the drag').toEqual([]);
  } finally {
    restore();
    client.destroy();
  }
}, TIMEOUT);

test('the first keystroke after a click, and after a click that follows a drag ending collapsed, has a staged echo page on main', async () => {
  const texts = ['Alpha beta gamma', 'Second paragraph', 'Third paragraph', 'Fourth paragraph'];
  const { client, worker, engine, initial } = await openWorker({ bodyXml: texts.map((text, index) =>
    `<w:p w14:paraId="0000000${index + 1}"><w:r><w:t>${text}</w:t></w:r></w:p>`).join('') });
  try {
    const held = new Map<string, { frameEpoch: number; backgrounds: Set<string> }>();
    const glyphSets = new Set<string>();
    const ackInstalls = new Map<number, boolean>();
    const receive = (frame: DocxCommandFrame | undefined) => {
      if (!frame) return;
      for (const set of frame.payload.echoGlyphSets ?? []) glyphSets.add(set.key);
      for (const { page, frameEpoch, backgrounds } of frame.payload.stagedPresentation?.pages ?? []) {
        held.set(page.pageId, { frameEpoch, backgrounds: new Set((backgrounds ?? []).map(({ id }) => id)) });
      }
    };
    receive(initial.frame);
    const deliver = worker.onmessage!;
    worker.onmessage = (event) => {
      const reply = event.data as DocxEngineWorkerResponse;
      if (reply.ok) {
        const context = reply.commandAck?.echoContext;
        if (reply.commandAck && context) {
          ackInstalls.set(reply.commandAck.throughSeq, held.get(context.page.pageId)?.frameEpoch === context.frameEpoch);
        }
        receive(reply.commandAck?.frame);
        receive(reply.commandFrame?.frame);
      }
      deliver.call(worker, event);
    };
    const spans = engine.geometryReader.paragraphSpans('body');
    const whole = await editWithFrame(client, intent(1, 0, 'select', { selection: {
      anchor: { story: 'body', paraId: spans[0]!.paraId, offset: 0 },
      focus: { story: 'body', paraId: spans.at(-1)!.paraId, offset: spans.at(-1)!.length },
    } }));
    const lines = new Map<number, NonNullable<DocxCommandFrame['payload']['selectionRects']>[number]>();
    for (const rect of whole.frame!.payload.selectionRects!) {
      const key = Math.round(rect.y);
      if (!lines.has(key) || lines.get(key)!.width < rect.width) lines.set(key, rect);
    }
    const rows = [...lines.values()].sort((a, b) => a.y - b.y);
    expect(rows).toHaveLength(texts.length);
    let frame = whole.frame!;
    const step = async (seq: number, kind: 'selectPoint' | 'extendSelection', row: number, fraction: number) => {
      const rect = rows[row]!;
      const x = rect.x + Math.min(rect.width - 0.5, Math.max(0.5, rect.width * fraction));
      const ack = await editWithFrame(client, intent(seq, 0, kind, pointerIntent(frame, rect, x)));
      frame = ack.frame!;
      return ack;
    };
    const echoReadiness = (seq: number) => {
      const context = frame.payload.echoContext;
      return {
        seq,
        ackContextInstalls: ackInstalls.get(seq) ?? 'no ack context',
        frameContext: context ? { shaping: context.shaping, glyphSetReceived: glyphSets.has(context.glyphs?.glyphSet ?? '') } : null,
        restorableBackgrounds: (context?.damage ?? []).map(({ page, backgroundId }) => held.get(page.pageId)?.backgrounds.has(backgroundId) ?? false),
      };
    };
    await step(2, 'selectPoint', 0, 0.6);
    await step(3, 'selectPoint', 0, 0.3);
    const click = echoReadiness(3);
    await step(4, 'selectPoint', 1, 0.2);
    await step(5, 'extendSelection', 3, 0.5);
    const ended = await step(6, 'extendSelection', 1, 0.2);
    expect([ended.selection?.anchor.paraId, ended.selection?.anchor.offset])
      .toEqual([ended.selection?.focus.paraId, ended.selection?.focus.offset]);
    await step(7, 'selectPoint', 2, 0.4);
    const afterDrag = echoReadiness(7);
    for (const readiness of [click, afterDrag]) {
      expect(readiness.ackContextInstalls, `ack context of step ${readiness.seq}`).not.toBe(false);
      expect(readiness.frameContext, `frame context of step ${readiness.seq}`).toEqual({ shaping: 'simple-ltr', glyphSetReceived: true });
      expect(readiness.restorableBackgrounds, `staged echo backgrounds of step ${readiness.seq}`).toEqual([true]);
    }
  } finally { client.destroy(); }
}, TIMEOUT);

test('a drag after a double or triple click keeps the word or paragraph start as its anchor', async () => {
  const { client, engine } = await openWorker({ bodyXml:
    '<w:p w14:paraId="00000001"><w:r><w:t>Alpha beta gamma</w:t></w:r></w:p>' +
    '<w:p w14:paraId="00000002"><w:r><w:t>Second paragraph</w:t></w:r></w:p>',
  });
  try {
    const { paraId, length } = engine.geometryReader.paragraphSpans('body')[0]!;
    const at = (offset: number) => ({ story: 'body', paraId, offset });
    const whole = await editWithFrame(client, intent(1, 0, 'select', { selection: { anchor: at(0), focus: at(length) } }));
    const rect = whole.frame!.payload.selectionRects![0]!;
    const x = (fraction: number) => rect.x + Math.min(rect.width - 0.5, Math.max(0.5, rect.width * fraction));
    let frame = whole.frame!;
    const step = async (seq: number, kind: 'selectPoint' | 'extendSelection', fraction: number, clickCount: number) => {
      const ack = await editWithFrame(client, intent(seq, 0, kind, pointerIntent(frame, rect, x(fraction), clickCount)));
      frame = ack.frame!;
      return ack.selection;
    };
    expect(await step(2, 'selectPoint', 0.43, 2)).toMatchObject({ anchor: at(6), focus: at(10) });
    expect(await step(3, 'extendSelection', 1, 1)).toMatchObject({ anchor: at(6), focus: at(length) });
    expect(await step(4, 'selectPoint', 0.43, 3)).toMatchObject({ anchor: at(0), focus: at(length) });
    const fromParagraph = await step(5, 'extendSelection', 0.43, 1);
    expect(fromParagraph?.anchor).toMatchObject(at(0));
    expect(fromParagraph!.focus.offset).toBeGreaterThan(0);
    expect(fromParagraph!.focus.offset).toBeLessThan(length);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a drag across tracked changes selects the raw range a keyboard selection does and suggesting typing replaces it', async () => {
  const tracked = 'w:author="Writer" w:date="2026-01-01T00:00:00Z"';
  const { client, engine } = await openWorker({ bodyXml:
    `<w:p w14:paraId="00000001"><w:del w:id="1" ${tracked}><w:r><w:delText>Gone </w:delText></w:r></w:del>` +
    `<w:r><w:t>Alpha beta</w:t></w:r><w:ins w:id="2" ${tracked}><w:r><w:t> added</w:t></w:r></w:ins></w:p>`,
  });
  try {
    const { paraId } = engine.geometryReader.paragraphSpans('body')[0]!;
    const at = (offset: number) => ({ story: 'body', paraId, offset });
    const keyboard = await editWithFrame(client, intent(1, 0, 'select', { selection: { anchor: at(7), focus: at(15) } }));
    const rects = keyboard.frame!.payload.selectionRects!;
    expect(rects.length).toBeGreaterThan(0);
    const first = rects[0]!;
    const last = rects.at(-1)!;
    const pressed = await editWithFrame(client, intent(2, 0, 'selectPoint', pointerIntent(keyboard.frame!, first, first.x + 0.5)));
    expect(pressed.selection).toMatchObject({ anchor: at(7), focus: at(7) });
    const dragged = await editWithFrame(client, intent(3, 0, 'extendSelection',
      pointerIntent(pressed.frame!, last, last.x + last.width - 0.5)));
    expect(dragged.selection).toMatchObject({ anchor: at(7), focus: at(15) });
    expect(dragged.frame!.payload.selectionRects).toEqual(rects);
    const revisions = engine.geometryReader.listRevisions().length;
    const typed = await client.edit(intent(4, 0, 'insertText', {
      text: 'X', selection: dragged.selection!, suggesting: { name: 'Ada', date: '2026-01-01' },
    }));
    expect(typed.outcomes[0]?.status).toBe('applied');
    expect(engine.geometryReader.listRevisions().length).toBeGreaterThan(revisions);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker frames highlight one rect per cell of a selected table', async () => {
  const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="2880" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('');
  const { client, engine } = await openWorker({ bodyXml:
    '<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r></w:p>' +
    `<w:tbl><w:tblPr><w:tblW w:w="5760" w:type="dxa"/><w:tblBorders>${borders}</w:tblBorders></w:tblPr>` +
    `<w:tblGrid><w:gridCol w:w="2880"/><w:gridCol w:w="2880"/></w:tblGrid>` +
    `<w:tr>${cell('A')}${cell('B')}</w:tr><w:tr>${cell('C')}${cell('D')}</w:tr></w:tbl>`,
  });
  try {
    const story = engine.geometryReader.storyIds().find((candidate) => engine.paragraphs(candidate)[0]?.text === 'A');
    if (!story) throw new Error('Cell story missing');
    const paraId = engine.paragraphs(story)[0]!.paraId;
    const at = { story, paraId, offset: 0 };
    await client.edit(intent(1, 0, 'select', { selection: { anchor: at, focus: at } }));
    const tabled = await editWithFrame(client, intent(2, 0, 'selectTableCells', { target: 'table' }));
    expect(tabled.outcomes[0]?.status).toBe('noop');
    const rects = tabled.frame!.payload.selectionRects!;
    expect(rects.length).toBe(4);
    for (const rect of rects) {
      expect(rect.pageIndex).toBe(0);
      expect(rect.x).toBeGreaterThanOrEqual(0);
      expect(rect.y).toBeGreaterThanOrEqual(0);
      expect(rect.width).toBeGreaterThan(0);
      expect(rect.height).toBeGreaterThan(0);
    }
    expect(new Set(rects.map((rect) => `${rect.x},${rect.y}`)).size).toBe(4);
    const first = rects[0]!;
    const clicked = await editWithFrame(client, intent(3, 0, 'selectPoint', {
      page: { pageId: '1', pageIndex: first.pageIndex }, x: first.x + first.width / 2, y: first.y + first.height / 2,
      layoutRevision: tabled.frame!.payload.layoutRevision, frameEpoch: tabled.frame!.revision,
      clickCount: 1, modifiers: { shift: false, alt: false, ctrl: false, meta: false },
    }));
    expect(clicked.frame!.payload.selectionRects).toEqual([]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker selection reads project tracked deletions before slicing raw offsets', async () => {
  const { client, point } = await openWorker({ bodyXml:
    '<w:p w14:paraId="00000001"><w:del w:id="1" w:author="Writer" w:date="2026-01-01T00:00:00Z">' +
    '<w:r><w:delText>XX</w:delText></w:r></w:del><w:r><w:t>abc</w:t></w:r></w:p>',
  });
  try {
    const result = await client.documentRead({ kind: 'rawSelectionInfo', selection: {
      anchor: { ...point, offset: 2 }, focus: { ...point, offset: 3 },
    } });
    expect(result.value).toMatchObject({ selectedText: 'a', before: '', after: 'bc', paragraphText: 'abc' });
  } finally { client.destroy(); }
}, TIMEOUT);

test('render environment commands change hidden text and theme colors without editing the document', async () => {
  const { client, engine, initial } = await openWorker({ bodyXml:
    '<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r>' +
    '<w:r><w:rPr><w:vanish/><w:color w:themeColor="accent1"/></w:rPr><w:t>Hidden</w:t></w:r></w:p>',
  });
  try {
    const nativeVersion = engine.proposalEngine.version();
    const layouts = spyOn(engine, 'layoutDocumentWithRegionsAfterEdit');
    const command = intent(1, 0, 'setRenderEnvironment', {
      themeColors: { accent1: 'FF0000' }, showHiddenText: true,
    } as never);
    const ack = await client.edit(command);
    expect(ack.outcomes[0]?.status).toBe('noop');
    expect(ack.version).toBe(0);
    expect(engine.proposalEngine.version()).toBe(nativeVersion);
    expect(ack.selection ?? initial.selection).toEqual(initial.selection);
    expect(layouts).toHaveBeenCalledTimes(1);
    const initialFrame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame!.payload.frame));
    expect(frameText(initialFrame)).toBe('Seed');
    const frame = applyFrameDeltaOwned(initialFrame, decodeFrameDelta(ack.frame!.payload.frame));
    expect(frameText(frame)).toBe('SeedHidden');
    const coloredText = frame.pages[0]!.page.primitives.flatMap((primitive) =>
      (primitive.kind === 'text' || primitive.kind === 'glyphRun') && primitive.color.toUpperCase() === '#FF0000' ? [primitive.text] : []
    ).join('');
    expect(coloredText).toBe('Hidden');
    await client.edit(command);
    expect(layouts).toHaveBeenCalledTimes(1);
    layouts.mockRestore();
  } finally { client.destroy(); }
}, TIMEOUT);

test('render environment reservations lay out at their document version and never reach the document', async () => {
  const { client, engine, initial, point } = await openWorker({ bodyXml:
    '<w:p w14:paraId="00000001"><w:r><w:t>Alpha beta</w:t></w:r></w:p>' +
    '<w:p w14:paraId="00000002"><w:r><w:t>Gamma</w:t></w:r></w:p>',
  });
  try {
    const at = (offset: number) => ({ paraId: point.paraId, offset });
    const inline = (version: string, width: number) => ({
      id: 'box', kind: 'inline', width, height: 30,
      anchor: { kind: 'range', version, range: { story: 'body', start: at(6), end: at(6), view: 'accepted' } },
    });
    const environment = (reservations: unknown) => ({ themeColors: {}, showHiddenText: false, reservations } as never);
    const nativeVersion = engine.proposalEngine.version();
    const before = new Uint8Array((await client.save({ comments: [] })).bytes);
    let frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame!.payload.frame));
    const boxes = () => frame.displayList.pages.flatMap((page) => page.reservations ?? []);
    expect(boxes()).toEqual([]);

    const set = await client.edit(intent(1, 0, 'setRenderEnvironment', environment({
      version: nativeVersion, sets: [{ owner: 'plugin', items: [inline(nativeVersion, 40)] }],
    })));
    expect(set.outcomes[0]?.status).toBe('noop');
    frame = applyFrameDeltaOwned(frame, decodeFrameDelta(set.frame!.payload.frame));
    expect(boxes()).toEqual([expect.objectContaining({ owner: 'plugin', id: 'box', width: 40, height: 30 })]);
    expect(frameText(frame)).toBe('Alpha betaGamma');
    expect(engine.proposalEngine.version()).toBe(nativeVersion);
    expect(new Uint8Array((await client.save({ comments: [] })).bytes)).toEqual(before);

    const stale = await client.edit(intent(2, 0, 'setRenderEnvironment', environment({
      version: '5', sets: [{ owner: 'plugin', items: [inline('5', 80)] }],
    })));
    expect(stale.outcomes[0]?.status).toBe('noop');
    if (stale.frame) frame = applyFrameDeltaOwned(frame, decodeFrameDelta(stale.frame.payload.frame));
    expect(boxes()).toEqual([expect.objectContaining({ id: 'box', width: 40 })]);

    const invalid = await client.edit(intent(3, 0, 'setRenderEnvironment', environment({
      version: nativeVersion, sets: [{ owner: 'plugin', items: [inline(nativeVersion, -1)] }],
    })));
    expect(invalid.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    if (invalid.frame) frame = applyFrameDeltaOwned(frame, decodeFrameDelta(invalid.frame.payload.frame));

    const locked = await client.edit(intent(4, 0, 'setReadOnly', { readOnly: true }));
    expect(locked.outcomes[0]?.status).toBe('noop');
    if (locked.frame) frame = applyFrameDeltaOwned(frame, decodeFrameDelta(locked.frame.payload.frame));
    const readOnly = await client.edit(intent(5, 0, 'setRenderEnvironment', environment({
      version: nativeVersion, sets: [{ owner: 'plugin', items: [{
        id: 'gap', kind: 'block', side: 'after', height: 50,
        anchor: { kind: 'paragraph', paragraph: {
          kind: 'session', sessionId: engine.paragraphIdentities().sessionId, story: 'body', paraId: point.paraId,
        } },
      }] }],
    })));
    expect(readOnly.outcomes[0]?.status).toBe('noop');
    frame = applyFrameDeltaOwned(frame, decodeFrameDelta(readOnly.frame!.payload.frame));
    expect(boxes()).toEqual([expect.objectContaining({ id: 'gap', height: 50 })]);

    const cleared = await client.edit(intent(6, 0, 'setRenderEnvironment', environment({ version: nativeVersion, sets: [] })));
    frame = applyFrameDeltaOwned(frame, decodeFrameDelta(cleared.frame!.payload.frame));
    expect(boxes()).toEqual([]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('stale render environment reservations retain listed owners and clear removed owners after an edit', async () => {
  const { client, engine, initial, point } = await openWorker();
  const layouts = spyOn(engine, 'layoutDocumentWithRegionsAfterEdit');
  try {
    const version = initial.frame!.payload.documentVersion!;
    const inline = (id: string, width: number, hideAnchor = false) => ({
      id, kind: 'inline', width, height: 20, hideAnchor,
      anchor: { kind: 'range', version, range: {
        story: 'body', view: 'accepted',
        start: { paraId: point.paraId, offset: 0 }, end: { paraId: point.paraId, offset: 2 },
      } },
    });
    const environment = (sets: unknown[]) => ({
      themeColors: {}, showHiddenText: false, reservations: { version, sets },
    } as never);
    const applied = () => JSON.parse(layouts.mock.calls.at(-1)![0]).renderEnv.reservations;
    let frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame!.payload.frame));
    const set = await client.edit(intent(1, 0, 'setRenderEnvironment', environment([
      { owner: 'A', items: [inline('a', 35, true)] },
      { owner: 'B', items: [inline('b', 20)] },
    ])));
    expect(set.outcomes[0]?.status).toBe('noop');
    expect(Object.values(applied())).toHaveLength(2);
    frame = applyFrameDeltaOwned(frame, decodeFrameDelta(set.frame!.payload.frame));
    expect(frameText(frame)).toBe('ed');
    const retained = applied()[JSON.stringify(['A', 'a'])];

    const edited = await client.edit(intent(2, 0, 'insertText', { text: '!' }));
    expect(edited.outcomes[0]?.status).toBe('applied');
    expect(edited.version).toBe(1);
    frame = applyFrameDeltaOwned(frame, decodeFrameDelta(edited.frame!.payload.frame));

    const stale = await client.edit(intent(3, 1, 'setRenderEnvironment', environment([
      { owner: 'A', items: [inline('a', 80)] },
    ])));
    expect(stale.outcomes[0]?.status).toBe('noop');
    frame = applyFrameDeltaOwned(frame, decodeFrameDelta(stale.frame!.payload.frame));
    expect(applied()).toEqual({ [JSON.stringify(['A', 'a'])]: retained });
    expect(frame.displayList.pages.flatMap((page) => page.reservations ?? []))
      .toEqual([expect.objectContaining({ owner: 'A', id: 'a', width: 35 })]);
    expect(frameText(frame)).toBe('ed!');

    const cleared = await client.edit(intent(4, 1, 'setRenderEnvironment', environment([])));
    expect(cleared.outcomes[0]?.status).toBe('noop');
    frame = applyFrameDeltaOwned(frame, decodeFrameDelta(cleared.frame!.payload.frame));
    expect(applied()).toEqual({});
    expect(frame.displayList.pages.flatMap((page) => page.reservations ?? [])).toEqual([]);
    expect(frameText(frame)).toBe('Seed!');
  } finally {
    layouts.mockRestore();
    client.destroy();
  }
}, TIMEOUT);

test('frames name the reservation set their layout includes, or none current for a stale set', async () => {
  const { client, initial, point } = await openWorker();
  try {
    const environment = (version: string, key: string) => ({ themeColors: {}, showHiddenText: false, reservations: { version, key, sets: [{ owner: 'A', items: [{
      id: 'a', kind: 'inline', width: 30, height: 20, anchor: { kind: 'range', version, range: {
        story: 'body', view: 'accepted', start: { paraId: point.paraId, offset: 0 }, end: { paraId: point.paraId, offset: 0 } } },
    }] }] } } as never);
    expect(initial.frame!.payload.reservations).toBeUndefined();
    const opened = initial.frame!.payload.documentVersion!;
    const set = await client.edit(intent(1, 0, 'setRenderEnvironment', environment(opened, 'k1')));
    expect(set.frame!.payload.reservations).toEqual({ version: opened, key: 'k1' });
    const edited = await client.edit(intent(2, 0, 'insertText', { text: '!' }));
    expect(edited.frame!.payload.reservations).toEqual({ version: opened, key: 'k1' });
    const stale = await client.edit(intent(3, 1, 'setRenderEnvironment', environment(opened, 'k2')));
    expect(stale.frame!.payload.reservations).toEqual({ version: opened, key: null });
    const changed = edited.frame!.payload.documentVersion!;
    const current = await client.edit(intent(4, 1, 'setRenderEnvironment', environment(changed, 'k3')));
    expect(current.frame!.payload.reservations).toEqual({ version: changed, key: 'k3' });
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('a render environment command without reservations keeps the set its frames name', async () => {
  const { client, initial, point } = await openWorker();
  try {
    const version = initial.frame!.payload.documentVersion!;
    const set = await client.edit(intent(1, 0, 'setRenderEnvironment', { themeColors: {}, showHiddenText: false, reservations: {
      version, key: 'k1', sets: [{ owner: 'A', items: [{ id: 'a', kind: 'inline', width: 30, height: 20, anchor: { kind: 'range', version,
        range: { story: 'body', view: 'accepted', start: { paraId: point.paraId, offset: 0 }, end: { paraId: point.paraId, offset: 0 } } } }] }],
    } } as never));
    expect(set.frame!.payload.reservations).toEqual({ version, key: 'k1' });
    const themed = await client.edit(intent(2, 0, 'setRenderEnvironment', { themeColors: { accent1: 'FF0000' }, showHiddenText: true } as never));
    expect(themed.outcomes[0]?.status).toBe('noop');
    expect(themed.frame!.payload.reservations).toEqual({ version, key: 'k1' });
    const frame = [set, themed].reduce((retained, ack) => applyFrameDeltaOwned(retained, decodeFrameDelta(ack.frame!.payload.frame)),
      applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame!.payload.frame)));
    expect(frame.displayList.pages.flatMap((page) => page.reservations ?? [])).toEqual([expect.objectContaining({ owner: 'A', id: 'a', width: 30 })]);
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test.each([true, false])('render environment reservations survive a review preview relayout (regions=%s)', async (layoutWithRegions) => {
  const { client, initial, point } = await openWorker({ layoutWithRegions });
  try {
    let frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame!.payload.frame));
    const boxes = () => frame.displayList.pages.flatMap((page) => page.reservations ?? []);
    const version = initial.frame!.payload.documentVersion!;
    const set = await client.edit(intent(1, 0, 'setRenderEnvironment', {
      themeColors: {}, showHiddenText: false, reservations: { version, sets: [{ owner: 'plugin', items: [{
        id: 'box', kind: 'inline', width: 40, height: 20,
        anchor: { kind: 'range', version, range: {
          story: 'body', view: 'accepted',
          start: { paraId: point.paraId, offset: 0 }, end: { paraId: point.paraId, offset: 0 },
        } },
      }] }] },
    } as never));
    expect(set.outcomes[0]?.status).toBe('noop');
    frame = applyFrameDeltaOwned(frame, decodeFrameDelta(set.frame!.payload.frame));
    expect(boxes()).toEqual([expect.objectContaining({ owner: 'plugin', id: 'box', width: 40 })]);

    const ids = await client.documentRead({ kind: 'paragraphIdentities' });
    const proposed = await client.edit(intent(2, 0, 'propose', { expectVersion: ids.version, proposals: [{
      id: 'one', op: 'replaceText', paragraph: ids.value.paragraphs[0]!.session!, search: 'Seed', replaceWith: 'Bud',
      suggest: { author: 'Ada', date: '2026-01-01' },
    }] }));
    expect(proposed.outcomes[0]?.status).toBe('applied');
    frame = applyFrameDeltaOwned(null, decodeFrameDelta((await client.requestFullFrame()).frame!.payload.frame));
    expect(boxes()).toEqual([expect.objectContaining({ owner: 'plugin', id: 'box', width: 40 })]);

    const review = await client.documentRead({ kind: 'reviewSnapshot' });
    const previewed = await client.edit(intent(3, 1, 'setProposalStates', {
      expectVersion: review.version, expectPreviewVersion: review.value!.proposals.previewVersion,
      changes: [{ id: 'one', state: 'accepted' }],
    }));
    expect(previewed.outcomes[0]?.status).toBe('applied');
    frame = applyFrameDeltaOwned(null, decodeFrameDelta((await client.requestFullFrame()).frame!.payload.frame));
    expect(frameText(frame)).toBe('Bud');
    expect(boxes()).toEqual([expect.objectContaining({ owner: 'plugin', id: 'box', width: 40 })]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('the worker and a main-thread session lay out one reservation set identically', async () => {
  const bodyXml = '<w:p w14:paraId="00000001"><w:r><w:t>Alpha beta gamma</w:t></w:r></w:p>' +
    '<w:p w14:paraId="00000002"><w:r><w:t>Next</w:t></w:r></w:p>';
  const { client, engine, init, initial, point } = await openWorker({ bodyXml });
  const host = await createYrsSession({ clientId: 8302 });
  try {
    host.seedFromDocx(syntheticDocument(false, false, false, bodyXml));
    const items = (sessionId: string): DocxReservation[] => {
      const paragraph = { kind: 'session' as const, sessionId, story: 'body', paraId: point.paraId };
      return [
        { id: 'chip', kind: 'inline', width: 40, height: 24, anchor: { kind: 'search', paragraph, text: 'beta' } },
        { id: 'gap', kind: 'block', side: 'after', height: 50, anchor: { kind: 'paragraph', paragraph } },
        { id: 'cut', kind: 'hide', anchor: { kind: 'search', paragraph, text: 'gamma' } },
      ];
    };
    const set = await client.edit(intent(1, 0, 'setRenderEnvironment', {
      themeColors: {}, showHiddenText: false,
      reservations: { version: initial.frame!.payload.documentVersion!, sets: [{ owner: 'plugin', items: items(engine.paragraphIdentities().sessionId) }] },
    } as never));
    const worker = applyFrameDeltaOwned(
      applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame!.payload.frame)),
      decodeFrameDelta(set.frame!.payload.frame)
    );

    const font = host.registerFont(new Uint8Array(readFileSync(resolve(
      process.cwd(), 'crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'
    ))));
    const reservations = resolveReservations(host, {
      version: host.version(),
      sets: [{ owner: 'plugin', items: items(host.paragraphIdentities().sessionId) }],
    });
    const request = JSON.parse(init.layoutInput);
    request.measurement.fontChains = { 'liberation sans|0|0': [font] };
    request.renderEnv = { ...request.renderEnv, reservations };
    host.layoutDocumentWithRegionsRetainedJson(JSON.stringify(request));
    const main = applyFrameDeltaOwned(null, decodeFrameDelta(host.buildDisplayListFrame(JSON.stringify({
      fontChains: { 'liberation sans|0|0': [font], 'calibri|0|0': [font] },
    }), 0)));

    const shape = (frame: RetainedFrame) => frame.displayList.pages.map((page) => ({
      reservations: page.reservations,
      text: page.primitives.flatMap((primitive) => primitive.kind === 'glyphRun' || primitive.kind === 'text'
        ? [[primitive.text, Math.round(primitive.kind === 'text' ? primitive.x : primitive.glyphs[0]?.x ?? 0)]] : []),
    }));
    expect(shape(worker)[0]!.reservations?.map(({ id }) => id).sort()).toEqual(['chip', 'gap']);
    expect(frameText(worker)).toBe('Alpha beta Next');
    expect(shape(main)).toEqual(shape(worker));
  } finally {
    host.destroy();
    client.destroy();
  }
}, TIMEOUT);

for (const twips of [40, -20]) {
  test(`main-thread and worker carets hits and selections follow glyphs with ${twips} twips spacing`, async () => {
    const { createDisplayListQueries } = await import('../layout/render/displayListQueries');
    const { loadRustDisplayListQueryEngine } = await import('../layout/render/rustDisplayList');
    const bodyXml = '<w:p w14:paraId="00000001"><w:r><w:rPr>' +
      '<w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans"/><w:sz w:val="24"/>' +
      `<w:spacing w:val="${twips}"/></w:rPr><w:t>WimA</w:t></w:r>` +
      '<w:r><w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans"/>' +
      '<w:sz w:val="24"/></w:rPr><w:t>BC</w:t></w:r></w:p>';
    const { client, engine, init, initial, point } = await openWorker({ bodyXml });
    const host = await createYrsSession({ clientId: 8302 });
    try {
      const queryEngine = await loadRustDisplayListQueryEngine();
      host.seedFromDocx(syntheticDocument(false, false, false, bodyXml));
      const font = host.registerFont(new Uint8Array(readFileSync(resolve(
        process.cwd(), 'crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'
      ))));
      const request = JSON.parse(init.layoutInput);
      request.measurement.fontChains = { 'liberation sans|0|0': [font] };
      host.layoutDocumentWithRegionsRetainedJson(JSON.stringify(request));
      const main = applyFrameDeltaOwned(null, decodeFrameDelta(host.buildDisplayListFrame(JSON.stringify({
        fontChains: { 'liberation sans|0|0': [font] },
      }), 0)));
      const worker = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
      let commandFrame = initial.frame;
      let seq = 0;
      for (const [mode, frame, source] of [
        ['main-thread', main, queryEngine], ['main-thread retained', main, host],
        ['worker/resident', worker, queryEngine],
      ] as const) {
        const queries = createDisplayListQueries(frame.displayList, source);
        try {
          const runs = frame.displayList.pages[0]!.primitives.filter(run => run.kind === 'glyphRun');
          expect(runs.map(run => run.text).join('')).toBe('WimABC');
          const origins = new Map(runs.flatMap(run => run.glyphs.map(glyph =>
            [run.docStart! + glyph.cluster, glyph.x] as const)));
          expect(origins.size).toBe(6);
          const start = Math.min(...origins.keys());
          const baseline = runs[0]!.glyphs[0]!.y;
          const spaced = runs.find(run => run.docStart === start)!;
          const unspaced = runs.find(run => run.docStart === start + 4)!;
          expect(Math.abs(spaced.echo!.letterSpacing! - twips / 15)).toBeLessThan(0.001);
          expect(unspaced.echo?.letterSpacing ?? 0).toBe(0);
          for (let offset = 0; offset <= 4; offset += 1) {
            const position = start + offset;
            const x = origins.get(position)!;
            const caret = queries.caretRect(position);
            expect(caret).not.toBeNull();
            expect(Math.abs(caret!.x - x)).toBeLessThan(0.01);
            if (mode === 'worker/resident') {
              const at = { ...point, offset };
              const selected = await editWithFrame(client, intent(++seq, 0, 'select', {
                selection: { anchor: at, focus: at },
              }));
              commandFrame = selected.frame!;
              expect(commandFrame.payload.caret.caretRect).not.toBeNull();
              expect(Math.abs(commandFrame.payload.caret.caretRect!.x - x)).toBeLessThan(0.01);
            }
            if (offset < 4) {
              const next = origins.get(position + 1)!;
              const midpoint = (x + next) / 2;
              for (const [hitX, expected] of [
                [x, offset], [midpoint - 0.05, offset], [midpoint + 0.05, offset + 1],
              ] as const) {
                expect(queries.hitTestRegions(0, hitX, baseline)?.pos).toBe(start + expected);
                if (mode === 'worker/resident') {
                  const clicked = await editWithFrame(client, intent(++seq, 0, 'selectPoint', {
                    page: { pageId: frame.pages[0]!.pageId.toString(), pageIndex: 0 }, x: hitX, y: baseline,
                    layoutRevision: commandFrame.payload.layoutRevision, frameEpoch: commandFrame.revision,
                    clickCount: 1, modifiers: { shift: false, alt: false, ctrl: false, meta: false },
                  }));
                  commandFrame = clicked.frame!;
                  expect(engine.selection()!.head.offset).toBe(expected);
                  expect(Math.abs(commandFrame.payload.caret.caretRect!.x - origins.get(start + expected)!))
                    .toBeLessThan(0.01);
                }
              }
            }
          }
          const last = runs.flatMap(run => run.glyphs.map(glyph =>
            ({ position: run.docStart! + glyph.cluster, glyph })))
            .find(entry => entry.position === start + 3)!.glyph;
          expect(last.advance).toBeDefined();
          expect(Math.abs(last.x + last.advance! - origins.get(start + 4)!)).toBeLessThan(0.01);
          const rects = queries.rangeRects(start, start + 4);
          expect(rects).toHaveLength(1);
          expect(Math.abs(rects[0]!.x - origins.get(start)!)).toBeLessThan(0.01);
          expect(Math.abs(rects[0]!.x + rects[0]!.width - origins.get(start + 4)!)).toBeLessThan(0.01);
          if (mode === 'worker/resident') {
            expect(engine.storyRangeRects('body', '', [[start, start + 4]])).toEqual([rects]);
            const selected = await editWithFrame(client, intent(++seq, 0, 'select', {
              selection: { anchor: { ...point, offset: 0 }, focus: { ...point, offset: 4 } },
            }));
            const frameRects = selected.frame!.payload.selectionRects!;
            expect(frameRects).toHaveLength(1);
            expect(Math.abs(frameRects[0]!.x - origins.get(start)!)).toBeLessThan(0.01);
            expect(Math.abs(frameRects[0]!.x + frameRects[0]!.width - origins.get(start + 4)!)).toBeLessThan(0.01);
          }
        } finally { queries.dispose(); }
      }
    } finally {
      host.destroy();
      client.destroy();
    }
  }, TIMEOUT);
}

function expectFrameRegions(frame: RetainedFrame, headerText: string, footerText: string): void {
  expect(frameText(frame)).toBe('Seed');
  expect(frame.displayList.pages.length).toBeGreaterThan(0);
  for (const page of frame.displayList.pages) {
    expect(page.primitives.length).toBeGreaterThan(0);
    expect(page.header?.kind).toBe('header');
    expect(page.footer?.kind).toBe('footer');
    expect(page.header?.primitives.length).toBeGreaterThan(0);
    expect(page.footer?.primitives.length).toBeGreaterThan(0);
    for (const [region, text] of [[page.header!, headerText], [page.footer!, footerText]] as const) {
      expect(region.primitives.map((primitive) => primitive.kind === 'glyphRun' || primitive.kind === 'text'
        ? primitive.text : '').join('')).toBe(text);
    }
  }
}

test('d2c_worker_fixture_clones_staged_page_and_background_bitmaps', async () => {
  const { client, initial } = await openWorker();
  try {
    const inserted = await client.edit(intent(1, 0, 'insertText', { text: '!' }));
    const full = await client.requestFullFrame();
    for (const frame of [initial.frame, inserted.frame!, full.frame!]) {
      const staged = frame.payload.stagedPresentation;
      const echo = frame.payload.echoContext;
      expect(staged?.frameEpoch).toBe(frame.revision);
      expect(staged?.pages.length).toBeGreaterThan(0);
      expect(echo).toBeDefined();
      const page = staged!.pages.find(({ page }) => page.pageId === echo!.page.pageId)!;
      expect(page.frameEpoch).toBe(frame.revision);
      expect(page.bitmap.width).toBeGreaterThan(0);
      expect(page.bitmap.height).toBeGreaterThan(0);
      expect(page.backgrounds?.map(({ id, rect }) => ({ id, rect }))).toEqual(
        echo!.damage.map(({ backgroundId, rect }) => ({ id: backgroundId, rect })));
      for (const bitmap of [page.bitmap, ...page.backgrounds!.map(({ bitmap }) => bitmap)]) {
        expect(typeof bitmap.close).toBe('function');
        expect(bitmap.width).toBeGreaterThan(0);
        expect(bitmap.height).toBeGreaterThan(0);
        bitmap.close();
        expect([bitmap.width, bitmap.height]).toEqual([0, 0]);
        bitmap.close();
        expect([bitmap.width, bitmap.height]).toEqual([0, 0]);
      }
    }
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('d1a_real_worker_init_insert_delete_acknowledge_current_layout_and_state', async () => {
  const { client, engine, initial, point } = await openWorker();
  const layouts = spyOn(engine, 'layoutDocumentWithRegionsAfterEdit');
  try {
    expect(initial.selection).toMatchObject({ anchor: point, focus: point });
    expect(initial.editState).toMatchObject({ readOnly: false, canUndo: false });
    let frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
    expect(frameText(frame)).toBe('Seed');
    const inserted = await client.edit(intent(1, 0, 'insertText', { text: '!' }));
    expect(inserted).toMatchObject({
      throughSeq: 1, version: 1, outcomes: [{ seq: 1, status: 'applied' }],
      selection: { anchor: { ...point, offset: 5 }, focus: { ...point, offset: 5 } },
      editState: { canUndo: true, canRedo: false }, frame: { coversThroughSeq: 1 },
    });
    expect(inserted.frame).toBeDefined();
    frame = applyFrameDeltaOwned(frame, decodeFrameDelta(inserted.frame!.payload.frame));
    expect(frameText(frame)).toBe('Seed!');
    expect(layouts).toHaveBeenCalledTimes(1);
    const deleted = await client.edit(intent(2, 1, 'deleteBackward', {}));
    expect(deleted).toMatchObject({
      throughSeq: 2, version: 2, outcomes: [{ seq: 2, status: 'applied' }],
      selection: { anchor: point, focus: point }, frame: { coversThroughSeq: 2 },
    });
    frame = applyFrameDeltaOwned(frame, decodeFrameDelta(deleted.frame!.payload.frame));
    expect(frameText(frame)).toBe('Seed');
    expect(layouts).toHaveBeenCalledTimes(2);
    const toggled = await client.edit(intent(3, 2, 'toggleMark', { mark: { type: 'bold' } }));
    expect(toggled).toMatchObject({ version: 2, outcomes: [{ status: 'noop' }], editState: {
      storedMarks: { delta: { bold: true } },
    } });
    const refused = await client.edit(intent(4, 0, 'insertText', { text: 'stale' }));
    expect(refused).toMatchObject({ version: 2, outcomes: [{ status: 'refused', reason: 'stale-anchor' }] });
    expect(layouts).toHaveBeenCalledTimes(2);
  } finally {
    layouts.mockRestore();
    client.destroy();
  }
}, TIMEOUT);

test('keys_typed_after_ctrl_b_with_nothing_selected_go_in_bold_as_one_resident_edit', async () => {
  const { client, engine, point } = await openWorker();
  const marked = spyOn(engine, 'typeWithCaretMarks');
  const formatted = spyOn(engine, 'formatRange');
  try {
    const toggled = await client.edit(intent(1, 0, 'toggleMark', { mark: { type: 'bold' } }));
    expect(toggled).toMatchObject({ version: 0, outcomes: [{ status: 'noop' }] });
    expect(await client.edit(intent(2, 0, 'insertText', { text: 'x' }))).toMatchObject({
      version: 1, outcomes: [{ status: 'applied' }],
    });
    expect(await client.edit(intent(3, 1, 'insertText', { text: 'y' }))).toMatchObject({
      version: 2, outcomes: [{ status: 'applied' }],
    });
    // Each key is one resident edit that goes in bold; none formats the typed text again.
    expect(marked.mock.results.map(result => result.value === null)).toEqual([false, false]);
    expect(formatted).not.toHaveBeenCalled();
    const range = (start: number, end: number) => ({
      story: 'body', start: { paraId: point.paraId, offset: start }, end: { paraId: point.paraId, offset: end },
    });
    expect(engine.selectionContext(range(point.offset, point.offset + 2)).bold).toBe(true);
    expect(engine.selectionContext(range(0, point.offset)).bold).not.toBe(true);
  } finally {
    formatted.mockRestore();
    marked.mockRestore();
    client.destroy();
  }
}, TIMEOUT);

test('worker scheduler turns go through the turn channel the worker was given', async () => {
  const { client, worker, engine } = await openWorker();
  try {
    const before = worker.turnPosts;
    const version = engine.proposalEngine.version();
    const reads = await Promise.all([0, 1, 2].map(() =>
      client.documentReadAt({ kind: 'rangeHighlights', ranges: [], expectVersion: version }, version)));
    expect(reads.map(read => read.status)).toEqual(['ok', 'ok', 'ok']);
    expect(worker.turnPosts).toBeGreaterThan(before);
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('d1a_worker_keeps_sticky_provenance_until_document_epoch_replacement', async () => {
  const { client, worker, engine, init, initial, point } = await openWorker();
  try {
    const sticky = structuredClone(initial.selection!);
    const checkpoint = await client.checkpoint();
    await expect(client.commandInit(init)).rejects.toThrow('already initialized');
    const atStart = { ...point, offset: 0 };
    expect((await client.edit(intent(1, 0, 'insertText', {
      text: '-', selection: { anchor: atStart, focus: atStart },
    }))).outcomes[0]?.status).toBe('applied');
    await client.requestFullFrame();
    await client.checkpoint();
    const anchored = await client.edit(intent(2, 0, 'insertText', { text: '!', selection: sticky }));
    expect(anchored.outcomes[0]?.status).toBe('applied');
    expect(anchored.selection?.focus.offset).toBe(6);
    expect(worker.sessions).toHaveLength(1);
    const replacement = await client.bootstrap({
      clientId: 8302, state: checkpoint.state, selection: null,
      fonts: init.fonts, fontsRevision: 0, renderInputs: [], measureInputs: [],
      layoutInput: LAYOUT, layoutWithRegions: true, layoutRevision: 2,
    }, '{}');
    expect(worker.sessions).toHaveLength(2);
    expect(worker.sessions[1]).not.toBe(engine);
    expect(replacement.commandInitial).toMatchObject({ epoch: 2, version: 0, throughSeq: 0 });
    const current = worker.sessions[1]!;
    const before = current.encodeStateVector();
    expect(current.resolveStickyPosition({ story: point.story, encoded: sticky.focus.sticky! })).not.toBeNull();
    const oldEpoch = await client.edit(intent(3, 0, 'insertText', { text: 'old', selection: sticky }));
    expect(oldEpoch.outcomes[0]).toMatchObject({ status: 'refused', reason: 'stale-epoch' });
    const oldSticky = await client.edit({
      ...intent(1, 0, 'insertText', { text: 'old', selection: sticky }), basis: { epoch: 2, version: 0 },
    });
    expect(oldSticky.outcomes[0]).toMatchObject({ status: 'refused', reason: 'stale-anchor' });
    expect(current.encodeStateVector()).toEqual(before);
    expect(oldSticky.version).toBe(0);
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test.each([true, false])('d1a_header_footer_command_frames_use_current_story_content (regions=%s)', async (layoutWithRegions) => {
  const { client, engine, initial, init } = await openWorker({ headersFooters: true, layoutWithRegions });
  try {
    expect(init.extras).toContain('H');
    let frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
    expectFrameRegions(frame, 'H', 'F');
    for (const [index, text] of ['H', 'F'].entries()) {
      const story = engine.geometryReader.storyIds().find((story) =>
        story !== 'body' && engine.paragraphs(story)[0]?.text === text
      );
      if (!story) throw new Error(`Missing ${text} story`);
      const at = { story, paraId: engine.paragraphs(story)[0]!.paraId, offset: 1 };
      const edited = await client.edit(intent(index + 1, index, 'insertText', {
        text: '!', selection: { anchor: at, focus: at },
      }));
      expect(edited.outcomes[0]?.status).toBe('applied');
      expect(edited.frame?.coversThroughSeq).toBe(index + 1);
      frame = applyFrameDeltaOwned(frame, decodeFrameDelta(edited.frame!.payload.frame));
      expectFrameRegions(frame, 'H!', index === 0 ? 'F' : 'F!');
      expect(engine.paragraphs(story)[0]?.text).toBe(`${text}!`);
    }
    const full = await client.requestFullFrame();
    frame = applyFrameDeltaOwned(null, decodeFrameDelta(full.frame!.payload.frame));
    expectFrameRegions(frame, 'H!', 'F!');
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('d1a_non_region_command_frames_refresh_measured_content', async () => {
  const { client, engine, initial } = await openWorker({ layoutWithRegions: false });
  const layouts = spyOn(engine, 'layoutDocumentJson');
  try {
    let frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
    expect(frameText(frame)).toBe('Seed');
    const inserted = await client.edit(intent(1, 0, 'insertText', { text: '!' }));
    expect(inserted.outcomes[0]?.status).toBe('applied');
    expect(inserted.frame?.coversThroughSeq).toBe(1);
    frame = applyFrameDeltaOwned(frame, decodeFrameDelta(inserted.frame!.payload.frame));
    expect(frameText(frame)).toBe('Seed!');
    expect(layouts.mock.results[0]?.value).toBe('');
    expect(engine.paragraphs('body')[0]?.text).toBe('Seed!');
    const deleted = await client.edit(intent(2, 1, 'deleteBackward', {}));
    expect(deleted.outcomes[0]?.status).toBe('applied');
    frame = applyFrameDeltaOwned(frame, decodeFrameDelta(deleted.frame!.payload.frame));
    expect(frameText(frame)).toBe('Seed');
    const full = await client.requestFullFrame();
    expect(frameText(applyFrameDeltaOwned(null, decodeFrameDelta(full.frame!.payload.frame)))).toBe('Seed');
  } finally {
    layouts.mockRestore();
    client.destroy();
  }
}, TIMEOUT);

test('d1a_worker_read_sticky_anchors_edit_and_rebase_after_remote_update', async () => {
  const { client, engine, point } = await openWorker();
  const remote = await createResidentEngineSession(undefined, 8302);
  try {
    const readSelection = async (offset: number) => {
      const at = { ...point, offset };
      const read = await client.documentRead({
        kind: 'stickyAnchors', locs: [at, at], version: engine.proposalEngine.version(),
      });
      const [anchor, focus] = read.value;
      expect(anchor).not.toBeNull();
      expect(focus).not.toBeNull();
      return {
        anchor: { ...at, sticky: anchor!.encoded },
        focus: { ...at, sticky: focus!.encoded },
      };
    };
    const inserted = await client.edit(intent(1, 0, 'insertText', {
      text: '!', selection: await readSelection(1),
    }));
    expect(inserted.outcomes[0]?.status).toBe('applied');
    expect(engine.paragraphs('body')[0]?.text).toBe('S!eed');
    const sticky = await readSelection(3);
    remote.loadState(engine.encodeState());
    const vector = engine.encodeStateVector();
    remote.insertText({ ...point, offset: 0 }, '--');
    engine.applyUpdate(remote.encodeStateAsUpdate(vector));
    const rebased = await client.edit(intent(2, 0, 'insertText', { text: '?', selection: sticky }));
    expect(rebased.outcomes[0]?.status).toBe('applied');
    expect(rebased.selection?.focus.offset).toBe(6);
    expect(engine.paragraphs('body')[0]?.text).toBe('--S!e?ed');
    const full = await client.requestFullFrame();
    expect(frameText(applyFrameDeltaOwned(null, decodeFrameDelta(full.frame!.payload.frame)))).toBe('--S!e?ed');
  } finally {
    remote.destroy();
    client.destroy();
  }
}, TIMEOUT);

test('history_commands_order_typing_undo_redo_and_readonly_without_duplicates', async () => {
  const { client, engine } = await openWorker();
  try {
    const typing = client.edit(intent(1, 0, 'insertText', { text: '!' }));
    const undo = client.edit({ ...intent(2, 0, 'undo', {}), afterSeq: 1 });
    expect((await typing).outcomes[0]?.status).toBe('applied');
    const undone = await undo;
    expect(undone.outcomes[0]?.status).toBe('applied');
    expect(engine.paragraphs('body')[0]?.text).toBe('Seed');
    expect(undone.editState).toMatchObject({ canUndo: false, canRedo: true });
    const duplicate = await client.edit(intent(2, 0, 'undo', {}));
    expect(duplicate.outcomes).toEqual(undone.outcomes);
    expect(frameText(applyFrameDeltaOwned(null, decodeFrameDelta((await client.requestFullFrame()).frame!.payload.frame)))).toBe('Seed');
    const redone = await client.edit(intent(3, 2, 'redo', {}));
    expect(redone.outcomes[0]?.status).toBe('applied');
    expect(engine.paragraphs('body')[0]?.text).toBe('Seed!');
    expect(redone.editState).toMatchObject({ canUndo: true, canRedo: false });
    expect(frameText(applyFrameDeltaOwned(null, decodeFrameDelta((await client.requestFullFrame()).frame!.payload.frame)))).toBe('Seed!');
    await client.edit(intent(4, 3, 'setReadOnly', { readOnly: true }));
    const blocked = await client.edit(intent(5, 3, 'undo', {}));
    expect(blocked.outcomes[0]).toMatchObject({ status: 'refused', reason: 'read-only' });
    expect(engine.paragraphs('body')[0]?.text).toBe('Seed!');
  } finally { client.destroy(); }
}, TIMEOUT);

test('replace_matches_and_range_highlights_share_native_version_and_layout_identity', async () => {
  const { client, engine, point, initial } = await openWorker();
  try {
    const range = { story: 'body', start: { paraId: point.paraId, offset: 0 }, end: { paraId: point.paraId, offset: 4 } };
    const version = engine.proposalEngine.version();
    const highlights = await client.documentReadAt({ kind: 'rangeHighlights', ranges: [range], expectVersion: version }, version);
    expect(highlights.status).toBe('ok');
    if (highlights.status !== 'ok') throw new Error('Highlight read was superseded');
    const geometry = highlights.value!;
    expect(geometry).toMatchObject({ version, layoutRevision: 1, frameEpoch: initial.frame!.revision });
    expect(geometry.rects[0].length).toBeGreaterThan(0);
    expect(geometry.rects[0][0].pageId).toBeDefined();
    const find = await client.documentRead({ kind: 'findText', request: { text: 'Seed', within: { kind: 'story', story: 'body' }, view: 'accepted' } });
    if (!find.value.ok) throw new Error(find.value.failure.message);
    const replaced = await client.edit(intent(1, 0, 'replaceMatches', { targets: find.value.matches.map(match => match.range), text: 'Bud', expectVersion: find.version }));
    expect(replaced.outcomes[0]?.status).toBe('applied');
    expect(engine.paragraphs('body')[0]?.text).toBe('Bud');
    expect(await client.documentReadAt({ kind: 'rangeHighlights', ranges: [range], expectVersion: version }, version)).toEqual({ status: 'superseded' });
    const current = engine.proposalEngine.version();
    expect((await client.documentReadAt({ kind: 'rangeHighlights', ranges: [], expectVersion: current, expectFrameEpoch: initial.frame.revision }, current))).toMatchObject({ status: 'ok', value: null });
  } finally { client.destroy(); }
}, TIMEOUT);

test('the document read returns the live model and edit version before saving', async () => {
  const { client, initial, point, worker } = await openWorker({ headersFooters: true });
  try {
    const before = await client.documentRead({ kind: 'document' });
    const applied = await client.edit(intent(1, initial.version, 'applyEdits', { request: {
      expectVersion: before.version,
      steps: [{ op: 'insertText', target: { kind: 'paragraph', story: 'body', paraId: point.paraId }, at: 'end', text: ' edited' }],
    } }));
    const edit = applied.editState?.batch?.result;
    if (!edit?.ok || !edit.applied) throw new Error('The worker did not apply the edit');

    const settings = { defaultTabStop: 420, compatibilityFlags: DEFAULT_COMPATIBILITY_FLAGS };
    const host = { package: { ...before.value.package, settings } };
    const after = await client.documentRead({ kind: 'document', host });
    expect(after.version).toBe(edit.version);
    expect(after.version).not.toBe(before.version);
    expect(getCommentText(before.value.package.document.content)).toBe('Seed');
    expect(getCommentText(after.value.package.document.content)).toBe('Seed edited');
    expect(getCommentText(after.value.package.headers?.get('rIdHeader')?.content)).toBe('H');
    expect(after.value.package.settings).toEqual(settings);
    expect(after.value.originalBuffer).toEqual(before.value.originalBuffer);
    expect(worker.requests).not.toContain('save');
  } finally { client.destroy(); }
}, TIMEOUT);

test('reading an edited document preserves the bytes of its next worker save', async () => {
  const saveEdited = async (read: boolean) => {
    const headerXml = '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:p w14:paraId="0000E001"><w:r><w:t>Header</w:t></w:r></w:p></w:hdr>';
    const { client, initial, point } = await openWorker({ headersFooters: true, headerXml });
    try {
      const { version } = await client.documentRead({ kind: 'readParagraphs', request: { view: 'accepted' } });
      const applied = await client.edit(intent(1, initial.version, 'applyEdits', { request: {
        expectVersion: version,
        steps: [
          { op: 'insertText', target: { kind: 'paragraph', story: 'body', paraId: point.paraId }, at: 'end', text: ' body edit' },
          { op: 'insertText', target: { kind: 'paragraph', story: 'hf:rIdHeader', paraId: '0000E001' }, at: 'end', text: ' header edit' },
        ],
      } }));
      expect(applied.editState?.batch?.result).toMatchObject({ ok: true, applied: true });
      if (read) {
        const { value } = await client.documentRead({ kind: 'document' });
        expect(getCommentText(value.package.document.content)).toBe('Seed body edit');
        expect(getCommentText(value.package.headers?.get('rIdHeader')?.content)).toBe('Header header edit');
      }
      const { bytes } = await client.save({ comments: [] });
      const saved = new Uint8Array(bytes);
      const parts = unzipContainer(saved);
      const decoder = new TextDecoder();
      expect(decoder.decode(parts['word/document.xml'])).toContain(' body edit');
      expect(decoder.decode(parts['word/header.xml'])).toContain(' header edit');
      return saved;
    } finally { client.destroy(); }
  };

  setSystemTime(new Date('2026-10-02T12:00:00Z'));
  try {
    const withoutRead = await saveEdited(false);
    expect(await saveEdited(true)).toEqual(withoutRead);
  } finally { setSystemTime(); }
}, TIMEOUT);

const readSaveBody = '<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>' +
  '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>' +
  '<w:p w14:paraId="0000C001"><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
const readSaveStories = {
  'table cell': { story: 'body:t0:r0c0', root: 'body', part: 'word/document.xml', text: 'Cell' },
  header: { story: 'hf:rIdHeader', root: 'hf:rIdHeader', part: 'word/header.xml', text: 'H' },
  footnote: { story: 'fn:1', root: 'fn:1', part: 'word/footnotes.xml', text: 'Note' },
} as const;

for (const source of ['bytes', 'parsed'] as const) {
  const saveNestedEdit = async (target: keyof typeof readSaveStories, read: boolean, followUp?: 'remote update' | 'undo') => {
    const { client, engine, initial } = await openWorker({
      source, headersFooters: true, notes: true, bodyXml: readSaveBody, collaboration: followUp === 'remote update',
    });
    try {
      await client.save({ comments: [] });
      const insert = async (name: keyof typeof readSaveStories, suffix: string, seq: number, basis: number) => {
        const { story, text } = readSaveStories[name];
        const { version, value } = await client.documentRead({ kind: 'readParagraphs', request: { story, view: 'accepted' } });
        if (!value.ok) throw new Error(value.failure.message);
        expect(value.paragraphs[0]?.text).toBe(text);
        const applied = await client.edit(intent(seq, basis, 'applyEdits', { request: {
          expectVersion: version,
          history: 'separate',
          steps: [{ op: 'insertText', target: { kind: 'paragraph', story, paraId: value.paragraphs[0]!.paraId }, at: 'end', text: suffix }],
        } }));
        expect(applied.editState?.batch?.result).toMatchObject({ ok: true, applied: true });
        return applied.version;
      };

      const { part, root, text } = readSaveStories[target];
      const header = readSaveStories.header;
      const version = await insert(target, ' LocalEdit', 1, initial.version);
      const beforeRead = followUp === 'undo' ? await insert('header', ' UndoEdit', 2, version) : version;
      if (read) {
        const { value: { package: pkg } } = await client.documentRead({ kind: 'document' });
        const content = target === 'header' ? pkg.headers?.get('rIdHeader')?.content
          : target === 'footnote' ? pkg.footnotes?.find(note => note.id === 1)?.content
          : pkg.document.content;
        expect(getCommentText(content)).toContain(`${text} LocalEdit`);
        if (followUp === 'undo') {
          expect(getCommentText(pkg.headers?.get('rIdHeader')?.content)).toBe('H UndoEdit');
        }
      }

      if (followUp === 'remote update') {
        const remote = await createYrsSession({ clientId: 8322 });
        try {
          remote.loadState(engine.encodeState());
          remote.insertText({ story: header.story, paraId: remote.paragraphs(header.story)[0]!.paraId, offset: 0 }, 'PeerEdit ');
          const update = remote.encodeStateAsUpdate(engine.encodeStateVector()).slice().buffer;
          const merged = await client.edit(intent(2, beforeRead, 'applyRemoteUpdate', { update }));
          expect(merged.outcomes[0]?.status).toBe('applied');
        } finally { remote.destroy(); }
      } else if (followUp === 'undo') {
        const undone = await client.edit(intent(3, beforeRead, 'undo', {}));
        expect(undone.outcomes[0]?.status).toBe('applied');
      }

      const project = source === 'bytes' ? spyOn(projectionModule, 'yrsToDocument') : undefined;
      try {
        const saved = new Uint8Array((await client.save({ comments: [] })).bytes);
        const parts = unzipContainer(saved);
        const decoder = new TextDecoder();
        expect(decoder.decode(parts[part])).toContain(' LocalEdit');
        if (followUp === 'remote update') {
          expect(decoder.decode(parts[header.part])).toContain('PeerEdit ');
        } else if (followUp === 'undo') {
          const xml = decoder.decode(parts[header.part]);
          expect(xml).toContain('>H</w:t>');
          expect(xml).not.toContain('UndoEdit');
        }
        if (project) {
          expect(project.mock.calls[0]?.[2]?.storyIds).toEqual(new Set(followUp ? [root, header.root] : [root]));
        }
        return saved;
      } finally { project?.mockRestore(); }
    } finally { client.destroy(); }
  };

  for (const target of ['table cell', 'header', 'footnote'] as const) {
    test(source === 'bytes'
      ? `bytes open preserves the ${target} edit and save projection after a document read`
      : `parsed open reads and saves the edited ${target} after an earlier save`, async () => {
      setSystemTime(new Date('2026-10-02T12:00:00Z'));
      try {
        const withoutRead = await saveNestedEdit(target, false);
        expect(await saveNestedEdit(target, true)).toEqual(withoutRead);
      } finally { setSystemTime(); }
    }, TIMEOUT);
  }

  test(`${source} open saves the table cell edit and a remote header update after a document read`, async () => {
    await saveNestedEdit('table cell', true, 'remote update');
  }, TIMEOUT);

  test(`${source} open saves the table cell edit after reading and undoing a separate header edit`, async () => {
    await saveNestedEdit('table cell', true, 'undo');
  }, TIMEOUT);
}

test('worker batch validation and ordered edits return receipts, refuse stale requests, and undo once', async () => {
  const { client, initial, point } = await openWorker();
  try {
    const token = (await client.documentRead({ kind: 'readParagraphs', request: { view: 'accepted' } })).version;
    const request = { expectVersion: token, steps: [{ op: 'insertText' as const, target: { kind: 'paragraph' as const, story: 'body', paraId: point.paraId }, at: 'end' as const, text: ' plugin' }] };
    expect((await client.documentRead({ kind: 'validateEdits', request })).value).toMatchObject({ ok: true, wouldApply: true });
    const edit = intent(1, initial.version, 'applyEdits', { request });
    const applied = await client.edit(edit);
    expect(applied.outcomes[0]).toMatchObject({ status: 'applied' });
    expect(applied.editState?.batch?.result).toMatchObject({ ok: true, applied: true, receipts: [{ changed: true }] });
    expect((await client.edit(edit)).editState?.batch?.result).toEqual(applied.editState?.batch?.result);
    expect((await client.edit(intent(2, applied.version, 'applyEdits', { request }))).outcomes[0]).toMatchObject({ status: 'refused', reason: 'stale-version' });
    const undo = await client.edit(intent(3, applied.version, 'undo', {}));
    expect(undo.outcomes[0]?.status).toBe('applied');
    expect((await client.documentRead({ kind: 'readParagraphs', request: { view: 'accepted' } })).value).toMatchObject({ paragraphs: [{ text: 'Seed' }] });
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker creates opens edits and removes parts through ordered commands', async () => {
  const { client, initial } = await openWorker();
  try {
    const created = await client.edit(intent(1, 0, 'ensurePart', { kind: 'header', section: 'final', page: 0, expectVersion: initial.frame.payload.documentVersion! }));
    expect(created).toMatchObject({ version: 1, outcomes: [{ status: 'applied' }], editState: { activePart: { kind: 'header' } } });
    expect(created.selection!.focus.story).toMatch(/^hf:/);
    const typed = await client.edit({ ...intent(2, 1, 'insertText', { text: 'Header' }), afterSeq: 1 });
    expect(typed.outcomes[0]?.status).toBe('applied');
    expect(typed.frame!.payload.parts!.some(part => part.kind === 'header' && part.story === created.selection!.focus.story)).toBe(true);
    const { parseDocx } = await import('../docx/parser');
    const saved = await client.save({ comments: [] });
    const reopened = await parseDocx(saved.bytes);
    expect(JSON.stringify([...reopened.package.headers!.values()][0]!.content)).toContain('"text":"Header"');
    const removed = await client.edit(intent(3, 2, 'removePart', { kind: 'header', section: 'final', page: 0, expectVersion: saved.version }));
    expect(removed).toMatchObject({ version: 3, outcomes: [{ status: 'applied' }], selection: { focus: { story: 'body' } } });
    expect((await client.edit(intent(4, 3, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    const opened = await client.edit(intent(5, 4, 'openPart', { kind: 'header', section: 'final', page: 0, expectVersion: (await client.documentRead({ kind: 'partSnapshot' })).version }));
    expect(opened.outcomes[0]?.status).toBe('noop');
    expect(opened.selection!.focus.story).toBe(created.selection!.focus.story);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker part creation is undoable while its story is active', async () => {
  const { client, initial } = await openWorker();
  try {
    await client.edit(intent(1, 0, 'ensurePart', { kind: 'footer', section: 'final', page: 0, expectVersion: initial.frame.payload.documentVersion! }));
    const undone = await client.edit(intent(2, 1, 'undo', {}));
    expect(undone.outcomes[0]?.status).toBe('applied');
    expect(undone.selection!.focus.story).toBe('body');
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker note parts edit and remove their references in the same history step', async () => {
  const { client, initial, engine } = await openWorker({ notes: true });
  try {
    const opened = await client.edit(intent(1, 0, 'openPart', { kind: 'footnote', noteId: 1, section: 'final', page: 0, expectVersion: initial.frame.payload.documentVersion! }));
    expect(opened).toMatchObject({ outcomes: [{ status: 'noop' }], selection: { focus: { story: 'fn:1' } } });
    const typed = await client.edit({ ...intent(2, 0, 'insertText', { text: 'Edited ' }), afterSeq: 1 });
    expect(typed.outcomes[0]?.status).toBe('applied');
    expect(typed.frame!.payload.parts!.some(part => part.story === 'fn:1' && part.height > 0)).toBe(true);
    const removed = await client.edit(intent(3, 1, 'removePart', { kind: 'footnote', noteId: 1, section: 'final', page: 0, expectVersion: typed.frame!.payload.documentVersion! }));
    expect(removed.outcomes[0]?.status).toBe('applied');
    expect(engine.storySegments('body').some(part => part.kind === 'embed' && part.embedKind === 'noteRef')).toBe(false);
    expect((await client.edit(intent(4, 2, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect(engine.geometryReader.hasStory('fn:1')).toBe(true);
    expect(engine.storySegments('body').some(part => part.kind === 'embed' && part.embedKind === 'noteRef')).toBe(true);
  } finally { client.destroy(); }
}, TIMEOUT);

async function openNotePresses(bodyXml?: string) {
  const { client, initial } = await openWorker({ notes: true, ...(bodyXml ? { bodyXml } : {}) });
  let frame = initial.frame, seq = 0, version = 0, open: unknown = null;
  const send = async (kind: string, payload: Record<string, unknown>) => {
    const ack = await client.edit({ ...intent(++seq, version, kind, payload), ...(seq > 1 ? { afterSeq: seq - 1 } : {}) });
    expect(ack.outcomes[0]?.status).not.toBe('refused');
    version = ack.version;
    if (ack.frame) frame = ack.frame;
    if (ack.editState) open = ack.editState.activePart ?? null;
    return open;
  };
  const press = (pageIndex: number, pageId: string, x: number, y: number, shift: boolean) => send('selectPoint', {
    page: { pageId, pageIndex }, x, y, layoutRevision: frame.payload.layoutRevision, frameEpoch: frame.revision,
    clickCount: 1, modifiers: { shift, alt: false, ctrl: false, meta: false },
  });
  return {
    client, opened: { kind: 'footnote', noteId: 1, section: 'final', page: 0, story: 'fn:1' },
    note(shift = false) {
      const part = frame.payload.parts!.find(({ story }) => story === 'fn:1')!;
      return press(part.pageIndex, part.pageId, part.x + 5, part.y + part.height - 5, shift);
    },
    body: (pageIndex: number, shift = false) => press(pageIndex, String(pageIndex + 1), 110, 105, shift),
    header: () => send('ensurePart', { kind: 'header', section: 'final', page: 0, expectVersion: frame.payload.documentVersion! }),
  };
}

test('a_press_in_a_note_opens_it_in_the_same_command', async () => {
  const { client, note, opened } = await openNotePresses();
  try { expect(await note()).toEqual(opened); } finally { client.destroy(); }
}, TIMEOUT);

test('a_shift_press_on_another_page_leaves_the_open_note_alone_and_a_plain_one_closes_it', async () => {
  const { client, note, body, opened } = await openNotePresses('<w:p><w:r><w:t>Seed</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>' +
    '<w:p><w:r><w:br w:type="page"/><w:t>Next</w:t></w:r></w:p>');
  try {
    expect(await note()).toEqual(opened);
    expect(await body(1, true)).toEqual(opened);
    expect(await note()).toEqual(opened);
    expect(await body(1)).toBeNull();
  } finally { client.destroy(); }
}, TIMEOUT);

test('a_press_in_a_note_takes_over_from_an_open_header_and_a_shift_press_does_not', async () => {
  const { client, note, header, opened } = await openNotePresses();
  try {
    expect(await header()).toMatchObject({ kind: 'header', page: 0 });
    expect(await note(true)).toMatchObject({ kind: 'header', page: 0 });
    expect(await note()).toEqual(opened);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker handles order control values and repeating item lifecycle with save and undo', async () => {
  const { client, initial } = await openWorker({ controls: true });
  try {
    const read = await client.documentReadAt({ kind: 'contentControlHandles' }, initial.frame.payload.documentVersion!);
    if (read.status !== 'ok') throw new Error('Control snapshot superseded');
    const checkbox = read.value.controls.find(control => control.control.tag === 'check')!;
    const item = read.value.controls.find(control => control.control.tag === 'item')!;
    expect(checkbox.handle).not.toBe(item.handle);
    expect(read.value.frameEpoch).toBe(initial.frame.payload.caret.frameEpoch);
    expect(checkbox.rects.length).toBeGreaterThan(0);
    expect(item.rects.length).toBeGreaterThan(0);
    expect(checkbox.widget).toEqual({ kind: 'checkbox', checked: false });
    const checked = await client.edit(intent(1, 0, 'setContentControlValue', {
      handle: checkbox.handle, value: { kind: 'checkbox', checked: true }, expectVersion: read.version,
    }));
    expect(checked.outcomes[0]?.status).toBe('applied');
    const added = await client.edit(intent(2, 1, 'addRepeatingItem', { handle: item.handle, expectVersion: checked.frame!.payload.documentVersion! }));
    expect(added.outcomes[0]?.status).toBe('applied');
    const after = await client.documentRead({ kind: 'contentControlHandles' });
    const items = after.value.controls.filter(control => control.control.tag === 'item');
    expect(items).toHaveLength(2);
    expect(new Set(items.map(control => control.handle)).size).toBe(2);
    expect(items.every(control => control.rects.length > 0)).toBe(true);
    expect(items.some(control => control.handle === item.handle)).toBe(true);
    const newItem = items.find(control => control.handle !== item.handle)!;
    const removed = await client.edit(intent(3, 2, 'removeRepeatingItem', { handle: newItem.handle, expectVersion: after.version }));
    expect(removed.outcomes[0]?.status).toBe('applied');
    expect((await client.edit(intent(4, 3, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect((await client.documentRead({ kind: 'contentControlHandles' })).value.controls.filter(control => control.control.tag === 'item')).toHaveLength(2);
    const { parseDocx } = await import('../docx/parser');
    const saved = await parseDocx((await client.save({ comments: [] })).bytes);
    expect(JSON.stringify(saved.package.document)).toContain('Item text');
    const last = (await client.documentRead({ kind: 'contentControlHandles' })).version;
    const stale = await client.edit(intent(5, 4, 'setContentControlValue', { handle: checkbox.handle, value: { kind: 'checkbox', checked: false }, expectVersion: read.version }));
    expect(stale.outcomes[0]).toMatchObject({ status: 'refused', reason: 'stale-version' });
    expect((await client.documentRead({ kind: 'contentControlHandles' })).version).toBe(last);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker widgets of one shared-id paragraph each paint and save checkbox dropdown and date values in turn', async () => {
  const w15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
  const checkbox = '<w:sdt><w:sdtPr><w:id w:val="7"/><w:alias w:val="Flag"/><w14:checkbox><w14:checked w14:val="0"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:t>☐</w:t></w:r></w:sdtContent></w:sdt>';
  const dropdown = '<w:sdt><w:sdtPr><w:id w:val="7"/><w:alias w:val="Choose option"/><w:dropDownList><w:listItem w:displayText="First" w:value="one"/><w:listItem w:displayText="Second" w:value="two"/></w:dropDownList></w:sdtPr><w:sdtContent><w:r><w:t>First</w:t></w:r></w:sdtContent></w:sdt>';
  const date = '<w:sdt><w:sdtPr><w:id w:val="7"/><w:alias w:val="Choose date"/><w:date w:fullDate="2026-10-12T00:00:00Z"><w:dateFormat w:val="yyyy-MM-dd"/></w:date></w:sdtPr><w:sdtContent><w:r><w:t>2026-10-12</w:t></w:r></w:sdtContent></w:sdt>';
  const repeat = `<w:sdt><w:sdtPr><w:id w:val="8"/><w15:repeatingSection ${w15}/></w:sdtPr><w:sdtContent><w:sdt><w:sdtPr><w:id w:val="9"/><w:alias w:val="Line"/><w15:repeatingSectionItem ${w15}/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Item text</w:t></w:r></w:p></w:sdtContent></w:sdt></w:sdtContent></w:sdt>`;
  const { client } = await openWorker({ bodyXml: `<w:p w14:paraId="00000001">${checkbox}<w:r><w:t>gap</w:t></w:r>${checkbox}${dropdown}${date}</w:p>${repeat}` });
  try {
    const widgets = async () => {
      const read = await client.documentRead({ kind: 'contentControlHandles' });
      return { version: read.version, controls: read.value.controls.filter(control => control.widget) };
    };
    const summary = (controls: Awaited<ReturnType<typeof widgets>>['controls']) => controls.map(control => ({ alias: control.control.alias, kind: control.widget!.kind,
      painted: control.rects.length > 0, editable: control.control.effectiveLock.known && !control.control.effectiveLock.content && !control.control.dataBound }));
    const kinds = ['checkbox', 'checkbox', 'dropdown', 'date', 'repeatingItem'] as const;
    const expected: ReturnType<typeof summary> = ['Flag', 'Flag', 'Choose option', 'Choose date', 'Line'].map((alias, index) => ({ alias,
      kind: kinds[index]!, painted: true, editable: true }));
    let current = await widgets();
    expect(summary(current.controls)).toEqual(expected);
    const set = async (seq: number, alias: string, nth: number, value: YrsContentControlValue) => {
      const target = current.controls.filter(control => control.control.alias === alias)[nth]!;
      const applied = await client.edit(intent(seq, seq - 1, 'setContentControlValue', { handle: target.handle, value, expectVersion: current.version }));
      expect(applied.outcomes[0]).toMatchObject({ status: 'applied' });
      current = await widgets();
      expect(summary(current.controls)).toEqual(expected);
    };
    await set(1, 'Flag', 1, { kind: 'checkbox', checked: true });
    expect(current.controls.find(control => control.control.alias === 'Choose option')!.widget).toMatchObject({ kind: 'dropdown', value: 'one',
      items: [{ value: 'one', displayText: 'First' }, { value: 'two', displayText: 'Second' }] });
    await set(2, 'Choose option', 0, { kind: 'dropdown', value: 'two' });
    expect(current.controls.find(control => control.control.alias === 'Choose option')!.widget).toMatchObject({ value: 'two' });
    await set(3, 'Choose date', 0, { kind: 'date', date: '2026-11-03' });
    const { unzipContainer } = await import('../docx/wasm');
    const xml = new TextDecoder().decode(unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes))['word/document.xml']);
    expect([...xml.matchAll(/w14:checked w14:val="(\d)"/g)].map(match => match[1])).toEqual(['0', '1']);
    expect(xml).toContain('Second');
    expect(xml).toContain('2026-11-03');
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker control handles survive unrelated edits and refuse stale missing and last-item writes', async () => {
  const { client, initial, point } = await openWorker({ controls: true });
  try {
    const before = await client.documentReadAt({ kind: 'contentControlHandles' }, initial.frame.payload.documentVersion!);
    if (before.status !== 'ok') throw new Error('Control snapshot unavailable');
    const item = before.value.controls.find(control => control.control.tag === 'item')!;
    const checkbox = before.value.controls.find(control => control.control.tag === 'check')!;
    const last = await client.edit(intent(1, 0, 'removeRepeatingItem', { handle: item.handle, expectVersion: before.version }));
    expect(last).toMatchObject({ version: 0, outcomes: [{ status: 'refused', reason: 'last-repeating-item' }] });
    const typed = await client.edit(intent(2, 0, 'insertText', { text: '+', selection: { anchor: { ...point, offset: 0 }, focus: { ...point, offset: 0 } } }));
    expect(typed.outcomes[0]?.status).toBe('applied');
    const after = await client.documentRead({ kind: 'contentControlHandles' });
    expect(after.value.controls.find(control => control.control.tag === 'check')!.handle).toBe(checkbox.handle);
    expect(after.value.controls.find(control => control.control.tag === 'item')!.handle).toBe(item.handle);
    expect((await client.edit(intent(3, 1, 'setContentControlValue', { handle: checkbox.handle, value: { kind: 'checkbox', checked: true }, expectVersion: before.version }))).outcomes[0])
      .toMatchObject({ status: 'refused', reason: 'stale-version' });
    expect((await client.edit(intent(4, 1, 'setContentControlValue', { handle: 'missing', value: { kind: 'checkbox', checked: true }, expectVersion: after.version }))).outcomes[0])
      .toMatchObject({ status: 'refused', reason: 'stale-control' });
    await client.edit(intent(5, 1, 'setReadOnly', { readOnly: true }));
    expect((await client.edit(intent(6, 1, 'setContentControlValue', { handle: checkbox.handle, value: { kind: 'checkbox', checked: true }, expectVersion: after.version }))).outcomes[0])
      .toMatchObject({ status: 'refused', reason: 'read-only' });
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker part and property commands preserve each others metadata', async () => {
  const { client, initial } = await openWorker();
  try {
    const header = await client.edit(intent(1, 0, 'ensurePart', {
      kind: 'header', section: 'final', page: 0, expectVersion: initial.frame.payload.documentVersion!,
    }));
    expect(header.outcomes[0]?.status).toBe('applied');
    const changed = await client.edit(intent(2, 1, 'setSectionProperties', {
      section: 'final', patch: { marginLeft: 2880, pageWidth: 10000 }, expectVersion: header.frame!.payload.documentVersion!,
    }));
    expect(changed.outcomes[0]?.status).toBe('applied');
    const footer = await client.edit(intent(3, 2, 'ensurePart', {
      kind: 'footer', section: 'final', page: 0, expectVersion: changed.frame!.payload.documentVersion!,
    }));
    expect(footer.outcomes[0]?.status).toBe('applied');
    const properties = await client.documentRead({ kind: 'properties', target: { kind: 'section', section: 'final' } });
    expect(properties.value).toMatchObject({ properties: { marginLeft: 2880, pageWidth: 10000 } });
    const parts = await client.documentRead({ kind: 'partSnapshot' });
    expect(parts.value.metadata.headers).toHaveLength(1);
    expect(parts.value.metadata.footers).toHaveLength(1);
    const { parseDocx } = await import('../docx/parser');
    const saved = await parseDocx((await client.save({ comments: [] })).bytes);
    expect(saved.package.document.finalSectionProperties).toMatchObject({ marginLeft: 2880, pageWidth: 10000 });
    expect(saved.package.headers!.size).toBe(1);
    expect(saved.package.footers!.size).toBe(1);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker property queries and section mutations preserve versions undo layout and save', async () => {
  const { client, initial, worker } = await openWorker();
  try {
    const version = initial.frame.payload.documentVersion!;
    const read = await client.documentReadAt({ kind: 'properties', target: { kind: 'section', section: 'final' } }, version);
    expect(read.status).toBe('ok');
    if (read.status !== 'ok') throw new Error('Property read superseded');
    expect(read.value).toMatchObject({ kind: 'section', section: 'final' });
    const changed = await client.edit(intent(1, 0, 'setSectionProperties', {
      section: 'final', patch: { marginLeft: 2880, pageWidth: 10000 }, expectVersion: version,
    }));
    expect(changed).toMatchObject({ version: 1, outcomes: [{ status: 'applied' }] });
    expect((await client.documentReadAt({ kind: 'properties', target: { kind: 'section', section: 'final' } }, version)).status).toBe('superseded');
    const retained = applyFrameDeltaOwned(applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame)), decodeFrameDelta(changed.frame!.payload.frame));
    expect(retained.displayList.pages[0]!.width).toBeCloseTo(10000 / 15);
    const current = changed.frame!.payload.documentVersion!;
    const refused = await new Promise<DocxEngineWorkerResponse>(resolve => {
      const handler = worker.onmessage;
      worker.onmessage = event => {
        if (event.data.id !== 1000000) { handler?.(event); return; }
        worker.onmessage = handler;
        resolve(event.data);
      };
      worker.postMessage({ id: 1000000, type: 'proposal', operation: { kind: 'removeComment', id: 'unissued' } });
    });
    expect(refused).toMatchObject({ ok: false, error: 'Legacy mutations are unavailable in a worker command session' });
    expect((await client.documentRead({ kind: 'properties', target: { kind: 'section', section: 'final' } })).value)
      .toMatchObject({ properties: { marginLeft: 2880, pageWidth: 10000 } });
    const noop = await client.edit(intent(2, 1, 'setSectionProperties', {
      section: 'final', patch: { marginLeft: 2880 }, expectVersion: current,
    }));
    expect(noop).toMatchObject({ version: 1, outcomes: [{ status: 'noop' }] });
    const saved = (await client.save({ comments: [] })).bytes;
    const { parseDocx } = await import('../docx/parser');
    const reopened = await parseDocx(saved);
    expect(reopened.package.document.finalSectionProperties).toMatchObject({ marginLeft: 2880, pageWidth: 10000 });
    expect((await client.edit(intent(3, 1, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect((await client.documentRead({ kind: 'properties', target: { kind: 'section', section: 'final' } })).value)
      .not.toHaveProperty('properties.marginLeft', 2880);
    expect((await client.edit(intent(4, 2, 'redo', {}))).outcomes[0]?.status).toBe('applied');
  } finally { client.destroy(); }
}, TIMEOUT);

test('different even pages are saved in the settings, also after undo, redo and earlier saves', async () => {
  const { client } = await openWorker();
  try {
    const settings = async () => {
      const parts = unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes));
      const text = (path: string) => new TextDecoder().decode(parts[path]);
      expect(text('word/document.xml')).not.toContain('evenAndOddHeaders');
      return text('word/settings.xml');
    };
    const version = (await client.documentRead({ kind: 'properties', target: { kind: 'section', section: 'final' } })).version;
    expect(await settings()).not.toContain('evenAndOddHeaders');
    expect((await client.edit(intent(1, 0, 'setSectionProperties', {
      section: 'final', patch: { evenAndOddHeaders: true }, expectVersion: version,
    }))).outcomes[0]?.status).toBe('applied');
    expect(await settings()).toContain('<w:evenAndOddHeaders/>');
    expect((await client.edit(intent(2, 1, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect(await settings()).not.toContain('evenAndOddHeaders');
    expect((await client.edit(intent(3, 2, 'redo', {}))).outcomes[0]?.status).toBe('applied');
    expect(await settings()).toContain('<w:evenAndOddHeaders/>');
    const { parseDocx } = await import('../docx/parser');
    const reopened = await parseDocx((await client.save({ comments: [] })).bytes);
    expect(reopened.package.settings?.evenAndOddHeaders).toBe(true);
    expect(reopened.package.document.finalSectionProperties?.evenAndOddHeaders).toBeUndefined();
  } finally { client.destroy(); }
}, TIMEOUT);

const NOTE_BODY = '<w:p w14:paraId="00000001"><w:r><w:t>First text</w:t></w:r></w:p><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p w14:paraId="00000002"><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p w14:paraId="00000003"><w:r><w:t>Last text</w:t></w:r></w:p>';
const LEADING_TABLE = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';

async function savedNotes(client: Awaited<ReturnType<typeof openWorker>>['client']) {
  const bytes = (await client.save({ comments: [] })).bytes;
  const parts = unzipContainer(new Uint8Array(bytes));
  const text = (path: string) => new TextDecoder().decode(parts[path]);
  const { parseDocx } = await import('../docx/parser');
  const reopened = (await parseDocx(bytes)).package;
  return { bytes, text, references: [...text('word/document.xml').matchAll(/<w:footnoteReference w:id="(\d+)"/g)].map(([, id]) => Number(id)),
    notes: (reopened.footnotes ?? []).map(note => note.id).sort() };
}

test.each([undefined, 'bytes', 'parsed'] as const)('a footnote is inserted at the caret, typed in, undone, redone and saved (%p)', async source => {
  const { client, engine, initial, point } = await openWorker({ bodyXml: NOTE_BODY, ...(source ? { source } : {}) });
  try {
    const at = { ...point, offset: 5 };
    const added = await client.edit(intent(1, 0, 'insertFootnote', { selection: { anchor: at, focus: at } }));
    expect(added.outcomes[0]).toMatchObject({ status: 'applied' });
    expect(added.editState?.activePart).toMatchObject({ kind: 'footnote', noteId: 1, story: 'fn:1' });
    expect(engine.selection()?.head).toMatchObject({ story: 'fn:1', offset: 1 });
    expect(engine.storySegments('body').flatMap(segment => segment.kind === 'embed' && segment.embedKind === 'noteRef' ? [segment.payload] : [])).toEqual([{ footnoteRefId: 1 }]);
    const frame = applyFrameDeltaOwned(applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame)), decodeFrameDelta(added.frame!.payload.frame));
    expect(frame.displayList.pages[0]!.noteAreas?.flatMap(area => area.noteIds ?? [])).toEqual([1]);
    expect((await client.edit(intent(2, 1, 'insertText', { text: 'See page 4.' }))).outcomes[0]?.status).toBe('applied');
    const saved = await savedNotes(client);
    expect(saved.references).toEqual([1]);
    expect(saved.text('word/document.xml')).toContain('<w:t>First</w:t></w:r><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>');
    expect(saved.text('word/footnotes.xml')).toMatch(/<w:footnote w:id="1"><w:p[^>]*><w:pPr><w:pStyle w:val="FootnoteText"\/><\/w:pPr>.*<w:rStyle w:val="FootnoteReference"\/><\/w:rPr><w:footnoteRef\/><\/w:r><w:r><w:t xml:space="preserve"> See page 4\.<\/w:t>/);
    expect(saved.text('word/styles.xml')).toContain('w:styleId="FootnoteText"');

    expect((await client.edit(intent(3, 2, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect((await client.edit(intent(4, 3, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect(engine.selection()?.head).toMatchObject({ story: 'body', paraId: point.paraId, offset: 5 });
    expect(await savedNotes(client)).toMatchObject({ references: [], notes: [] });
    for (const seq of [5, 6]) expect((await client.edit(intent(seq, seq - 1, 'redo', {}))).outcomes[0]?.status).toBe('applied');
    expect(await savedNotes(client)).toMatchObject({ references: [1], notes: [1] });
  } finally { client.destroy(); }
}, TIMEOUT);

test('a footnote goes after the selection, into cells and before existing notes, and leaves with its reference', async () => {
  const { client, engine } = await openWorker({ notes: true, bodyXml: NOTE_BODY.replace('Last text</w:t></w:r>', 'Last text</w:t></w:r><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>') });
  try {
    let seq = 0;
    let version = 0;
    const edit = async (kind: string, payload: DocxCommandEnvelope['payload'] = {}) => {
      const result = await client.edit(intent(++seq, version, kind, payload));
      version = result.version!;
      return result.outcomes[0]!;
    };
    const cell = engine.geometryReader.storyIds().find(story => story.startsWith('body:'))!;
    const spot = (story: string, offset: number) => ({ story, paraId: engine.geometryReader.paragraphSpans(story)[0]!.paraId, offset });
    const first = { anchor: spot('body', 0), focus: spot('body', 5) };
    expect(await edit('insertFootnote', { selection: first })).toMatchObject({ status: 'applied' });
    expect(engine.paragraphs('body')[0]!.text).toStartWith('First');
    expect(await edit('insertFootnote', { selection: { anchor: spot(cell, 4), focus: spot(cell, 4) } })).toMatchObject({ status: 'applied' });
    let saved = await savedNotes(client);
    expect(saved).toMatchObject({ references: [2, 3, 1], notes: [1, 2, 3] });
    expect(saved.text('word/footnotes.xml')).toContain('<w:t>Note</w:t>');
    expect(saved.text('word/document.xml')).toContain('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p w14:paraId="00000002">');

    const after = spot('body', 6);
    expect(await edit('deleteBackward', { selection: { anchor: after, focus: after } })).toMatchObject({ status: 'applied' });
    expect(await savedNotes(client)).toMatchObject({ references: [3, 1], notes: [1, 3] });
    expect(await edit('undo')).toMatchObject({ status: 'applied' });
    expect(await savedNotes(client)).toMatchObject({ references: [2, 3, 1], notes: [1, 2, 3] });

    const inNote = spot('fn:1', 2);
    expect(await edit('deleteFootnote', { selection: { anchor: inNote, focus: inNote } })).toMatchObject({ status: 'applied' });
    expect(engine.selection()?.head).toMatchObject({ story: 'body', paraId: '00000003', offset: 10 });
    saved = await savedNotes(client);
    expect(saved).toMatchObject({ references: [2, 3], notes: [2, 3] });
    expect(await edit('undo')).toMatchObject({ status: 'applied' });
    expect(await savedNotes(client)).toMatchObject({ references: [2, 3, 1], notes: [1, 2, 3] });
  } finally { client.destroy(); }
}, TIMEOUT);

test('a footnote is refused where the notes of the file were not read, which stay', async () => {
  const { client, point } = await openWorker({ source: 'notes unread', notes: true, bodyXml: NOTE_BODY });
  try {
    const refused = await client.edit(intent(1, 0, 'insertFootnote', { selection: { anchor: point, focus: point } }));
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'unsupported-command' });
    expect((await savedNotes(client)).text('word/footnotes.xml')).toContain('Note');
  } finally { client.destroy(); }
}, TIMEOUT);

test('a document without its file keeps a note nobody refers to, and a new one leaves with its reference', async () => {
  const { client, point } = await openWorker({ source: 'without its file', notes: true, bodyXml: NOTE_BODY });
  try {
    expect((await savedNotes(client)).notes).toEqual([1]);
    const added = await client.edit(intent(1, 0, 'insertFootnote', { selection: { anchor: point, focus: point } }));
    expect(added.outcomes[0]).toMatchObject({ status: 'applied' });
    expect(await savedNotes(client)).toMatchObject({ references: [2], notes: [1, 2] });
    expect((await client.edit(intent(2, added.version!, 'deleteFootnote', {}))).outcomes[0]).toMatchObject({ status: 'applied' });
    expect(await savedNotes(client)).toMatchObject({ references: [], notes: [1] });
  } finally { client.destroy(); }
}, TIMEOUT);

test('a footnote with a mark of its own is not deleted without it', async () => {
  const bodyXml = '<w:p w14:paraId="00000001"><w:r><w:t>Text</w:t></w:r><w:r><w:footnoteReference w:customMarkFollows="1" w:id="1"/><w:t>*</w:t></w:r></w:p>';
  const { client, engine } = await openWorker({ notes: true, bodyXml });
  try {
    const at = { story: 'fn:1', paraId: engine.geometryReader.paragraphSpans('fn:1')[0]!.paraId, offset: 0 };
    const refused = await client.edit(intent(1, 0, 'deleteFootnote', { selection: { anchor: at, focus: at } }));
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'unsupported-object' });
    const saved = await savedNotes(client);
    expect(saved.notes).toEqual([1]);
    expect(saved.text('word/document.xml')).toContain('<w:t>*</w:t>');
  } finally { client.destroy(); }
}, TIMEOUT);

test.each([undefined, 'without its file'] as const)('a new footnote does not take the id of a separator (%p)', async source => {
  const separator = '<w:footnote w:type="continuationSeparator" w:id="1"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>';
  const { client, point } = await openWorker({ notes: separator, bodyXml: NOTE_BODY, ...(source ? { source } : {}) });
  try {
    const added = await client.edit(intent(1, 0, 'insertFootnote', { selection: { anchor: point, focus: point } }));
    expect(added.editState?.activePart).toMatchObject({ kind: 'footnote', noteId: 2 });
    const saved = await savedNotes(client);
    expect(saved).toMatchObject({ references: [2], notes: [2] });
    expect([...saved.text('word/footnotes.xml').matchAll(/<w:footnote [^>]*w:id="(\d+)"/g)].map(([, id]) => id)).toEqual(['1', '2']);
  } finally { client.destroy(); }
}, TIMEOUT);

test('footnotes in a control with locked content are neither added nor removed', async () => {
  for (const lock of ['contentLocked', 'sdtContentLocked', 'unlocked']) {
    const bodyXml = `<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="${lock}"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Held</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p></w:sdtContent></w:sdt><w:p><w:r><w:t>After</w:t></w:r></w:p>`;
    const { client, engine } = await openWorker({ notes: true, bodyXml });
    try {
      const control = engine.geometryReader.storyIds().find(story => story.startsWith('body:sdt'))!;
      let seq = 0;
      const attempt = async (kind: string, story: string) => {
        const at = { story, paraId: engine.geometryReader.paragraphSpans(story)[0]!.paraId, offset: 0 };
        const outcome = (await client.edit(intent(++seq, 0, kind, { selection: { anchor: at, focus: at } }))).outcomes[0]!;
        return 'reason' in outcome ? outcome.reason : outcome.status;
      };
      const expected = lock === 'unlocked' ? 'applied' : 'locked-target';
      expect(await attempt('deleteFootnote', 'fn:1')).toBe(expected);
      if (lock !== 'unlocked') expect(await attempt('insertFootnote', control)).toBe('locked-target');
    } finally { client.destroy(); }
  }
}, TIMEOUT);

test('a footnote in a locked control is refused behind deleted text and behind a table as well', async () => {
  const text = '<w:p w14:paraId="00000001"><w:r><w:t>End</w:t></w:r></w:p>';
  const deleted = '<w:p w14:paraId="00000001"><w:del w:id="5" w:author="A"><w:r><w:delText>Old</w:delText></w:r></w:del><w:r><w:footnoteReference w:id="1"/></w:r></w:p>';
  for (const [content, kinds] of [[LEADING_TABLE + text, ['insertFootnote']], [deleted, ['insertFootnote', 'deleteFootnote']]] as const) {
    const bodyXml = `<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="sdtContentLocked"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt><w:p w14:paraId="00000002"/>`;
    const { client, engine } = await openWorker({ notes: true, bodyXml });
    try {
      const story = engine.geometryReader.storyIds().find(story => /^body:sdt[^:]*$/.test(story))!;
      const { paraId, length } = engine.geometryReader.paragraphSpans(story)[0]!;
      const at = { story, paraId, offset: length };
      for (const [index, kind] of kinds.entries()) {
        expect((await client.edit(intent(index + 1, 0, kind, { selection: { anchor: at, focus: at } }))).outcomes[0]).toMatchObject({ status: 'refused', reason: 'locked-target' });
      }
    } finally { client.destroy(); }
  }
}, TIMEOUT);

test('a footnote where a document begins with a table or a page break goes behind it', async () => {
  for (const [leading, behind] of [
    [`${LEADING_TABLE}<w:p w14:paraId="00000001"><w:r><w:t>After</w:t></w:r></w:p>`, /<\/w:tbl><w:p[^>]*><w:r>(?:<w:rPr>.*?<\/w:rPr>)?<w:footnoteReference w:id="1"\/><\/w:r><w:r><w:t>After/],
    ['<w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p w14:paraId="00000001"><w:r><w:t>After</w:t></w:r></w:p>', /<w:br w:type="page"\/>.*<w:footnoteReference w:id="1"\/>.*After/],
  ] as const) {
    const { client } = await openWorker({ bodyXml: leading });
    try {
      const at = { story: 'body', paraId: '00000001', offset: 0 };
      const added = await client.edit(intent(1, 0, 'insertFootnote', { selection: { anchor: at, focus: at } }));
      expect(added.outcomes[0]).toMatchObject({ status: 'applied' });
      expect((await client.edit(intent(2, added.version!, 'insertText', { text: 'Written' }))).outcomes[0]).toMatchObject({ status: 'applied' });
      const saved = await savedNotes(client);
      expect(saved).toMatchObject({ references: [1], notes: [1] });
      expect(saved.text('word/document.xml')).toMatch(behind);
      expect(saved.text('word/footnotes.xml')).toContain('Written');
    } finally { client.destroy(); }
  }
}, TIMEOUT);

test('footnotes are refused in notes, headers and suggestions, and removing needs one', async () => {
  const { client, engine, point } = await openWorker({ notes: true, headersFooters: true });
  try {
    let seq = 0;
    const refusal = async (kind: string, story: string, payload = {}) => {
      const at = { story, paraId: engine.geometryReader.paragraphSpans(story)[0]!.paraId, offset: 0 };
      const outcome = (await client.edit(intent(++seq, 0, kind, { selection: { anchor: at, focus: at }, ...payload }))).outcomes[0]!;
      return 'reason' in outcome ? outcome.reason : outcome.status;
    };
    expect(await refusal('insertFootnote', 'fn:1')).toBe('unsupported-story');
    expect(await refusal('insertFootnote', 'hf:rIdHeader')).toBe('unsupported-story');
    expect(await refusal('insertFootnote', point.story, { suggesting: { name: 'A', date: '2026-01-01T00:00:00Z' } })).toBe('unsupported-suggesting');
    expect(await refusal('deleteFootnote', 'hf:rIdHeader')).toBe('invalid-selection');
    expect(await refusal('deleteFootnote', 'body')).toBe('invalid-selection');
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker hyperlink properties expand contiguous runs at both caret boundaries', async () => {
  const { client, point } = await openWorker({ bodyXml: '<w:p w14:paraId="00000001"><w:hyperlink w:anchor="target"><w:r><w:t>First</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>Second</w:t></w:r></w:hyperlink><w:r><w:t> plain</w:t></w:r></w:p>' });
  try {
    for (const offset of [0, 3, 5, 11]) {
      const at = { ...point, offset };
      const result = await client.documentRead({ kind: 'properties', target: { kind: 'hyperlink', selection: { anchor: at, focus: at } } });
      expect(result.value).toMatchObject({ kind: 'hyperlink', hyperlink: { href: '#target' }, range: {
        story: 'body', start: { paraId: point.paraId, offset: 0 }, end: { paraId: point.paraId, offset: 11 },
      } });
    }
    const at = { ...point, offset: 14 };
    expect((await client.documentRead({ kind: 'properties', target: { kind: 'hyperlink', selection: { anchor: at, focus: at } } })).value)
      .toMatchObject({ hyperlink: null, range: { story: 'body', start: { paraId: point.paraId, offset: 14 }, end: { paraId: point.paraId, offset: 14 } } });
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker setHyperlink inserts and replaces display text', async () => {
  const { client, engine, initial, point } = await openWorker();
  try {
    const at = { ...point, offset: 0 };
    const selection = { anchor: at, focus: at };
    const version = initial.frame.payload.documentVersion!;
    const refused = await client.edit(intent(1, 0, 'setHyperlink', { selection, hyperlink: { href: 'https://example.com/link' }, expectVersion: version }));
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-range' });
    const inserted = await client.edit(intent(2, 0, 'setHyperlink', { selection, hyperlink: { href: 'https://example.com/link', tooltip: 'Tip' }, displayText: 'Linked', expectVersion: version }));
    expect(inserted.outcomes[0]?.status).toBe('applied');
    expect(engine.storySegments('body')[0]).toMatchObject({ text: 'Linked', attributes: { hyperlink: { href: 'https://example.com/link' } } });
    for (const offset of [0, 3, 6]) {
      const caret = { ...at, offset };
      const read = await client.documentRead({ kind: 'properties', target: { kind: 'hyperlink', selection: { anchor: caret, focus: caret } } });
      expect(read.value).toMatchObject({ kind: 'hyperlink', range: { story: 'body', start: { paraId: at.paraId, offset: 0 }, end: { paraId: at.paraId, offset: 6 } }, hyperlink: { href: 'https://example.com/link' } });
    }
    const changed = await client.edit(intent(3, 1, 'setHyperlink', { selection: { anchor: at, focus: { ...at, offset: 6 } }, hyperlink: { href: '#target' }, displayText: 'Changed', expectVersion: inserted.frame!.payload.documentVersion! }));
    expect(changed.outcomes[0]?.status).toBe('applied');
    expect(engine.storySegments('body')[0]).toMatchObject({ text: 'Changed', attributes: { hyperlink: { href: '#target' } } });
    const saved = await client.save({ comments: [] });
    const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(saved.bytes))['word/document.xml']!);
    expect(xml).toContain('w:anchor="target"');
    expect(xml).toContain('Changed');
    expect(xml).not.toContain('Linked');
    const removed = await client.edit(intent(4, 2, 'setHyperlink', { selection: { anchor: at, focus: { ...at, offset: 7 } }, hyperlink: null, expectVersion: saved.version }));
    expect(removed.outcomes[0]?.status).toBe('applied');
    expect(engine.storySegments('body')[0]?.attributes.hyperlink).toBeUndefined();
  } finally { client.destroy(); }
}, TIMEOUT);

test.each([
  ['source symbol', '<w:t>A</w:t><w:sym w:font="Wingdings" w:char="0001"/><w:t>B</w:t>', 'A\u0001B', 'A\u0001B'],
  ['new label', '<w:t>Old</w:t>', 'x\fy', 'xy'],
] as const)('setHyperlink retains the right text for a %s', async (_, runs, displayText, text) => {
  const bodyXml = '<w:p w14:paraId="00000001"><w:hyperlink w:anchor="old"><w:r>' + runs + '</w:r></w:hyperlink></w:p>';
  const { client, engine, initial, point } = await openWorker({ bodyXml });
  try {
    const at = { ...point, offset: 0 };
    const inserted = await client.edit(intent(1, 0, 'setHyperlink', {
      selection: { anchor: at, focus: { ...at, offset: 3 } }, hyperlink: { href: '#new' },
      displayText, expectVersion: initial.frame.payload.documentVersion!,
    }));
    expect(inserted.outcomes[0]?.status).toBe('applied');
    expect(engine.storySegments('body')[0]).toMatchObject({ text, attributes: { hyperlink: { href: '#new' } } });
    const selection = { anchor: at, focus: { ...at, offset: text.length } };
    const changed = await client.edit(intent(2, 1, 'setHyperlink', {
      selection, hyperlink: { href: '#target' }, displayText: '\u0001', expectVersion: inserted.frame!.payload.documentVersion!,
    }));
    expect(changed.outcomes[0]?.status).toBe('applied');
    expect(engine.storySegments('body')[0]).toMatchObject({ text, attributes: { hyperlink: { href: '#target' } } });
    const removed = await client.edit(intent(3, 2, 'setHyperlink', {
      selection, hyperlink: null, expectVersion: changed.frame!.payload.documentVersion!,
    }));
    expect(removed.outcomes[0]?.status).toBe('applied');
    expect(engine.storySegments('body')[0]?.attributes.hyperlink).toBeUndefined();
  } finally { client.destroy(); }
}, TIMEOUT);

test('known_limit setHyperlink ignores a new label of only U+0001', async () => {
  const bodyXml = '<w:p w14:paraId="00000001"><w:hyperlink w:anchor="old"><w:r>' +
    '<w:t>A</w:t><w:sym w:font="Wingdings" w:char="0001"/><w:t>B</w:t></w:r></w:hyperlink></w:p>';
  const { client, engine, initial, point } = await openWorker({ bodyXml });
  try {
    const selection = { anchor: { ...point, offset: 0 }, focus: { ...point, offset: 3 } };
    const changed = await client.edit(intent(1, 0, 'setHyperlink', {
      selection, hyperlink: { href: '#new' }, displayText: '\u0001', expectVersion: initial.frame.payload.documentVersion!,
    }));
    expect(changed.outcomes[0]?.status).toBe('applied');
    const segments = engine.storySegments('body').filter(segment => segment.kind === 'text');
    expect(segments.map(segment => segment.text).join('')).toBe('A\u0001B');
    for (const segment of segments) expect(segment.attributes.hyperlink).toMatchObject({ href: '#new' });
  } finally { client.destroy(); }
}, TIMEOUT);

test('known_limit setHyperlink links two paragraphs when the label is a form feed', async () => {
  const bodyXml = sectionParagraph(1, 'One') + sectionParagraph(2, 'Two');
  const { client, engine, initial, point } = await openWorker({ bodyXml });
  try {
    const anchor = { ...point, offset: 0 };
    const focus = { ...point, paraId: engine.paragraphs('body')[1]!.paraId, offset: 3 };
    const hyperlink = { href: '#target' };
    const changed = await client.edit(intent(1, 0, 'setHyperlink', {
      selection: { anchor, focus }, hyperlink, displayText: '\f', expectVersion: initial.frame.payload.documentVersion!,
    }));
    expect(changed.outcomes[0]?.status).toBe('applied');
    expect(engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['One', 'Two']);
    expect(engine.storySegments('body').filter(segment => segment.kind === 'text')).toMatchObject([
      { text: 'One', attributes: { hyperlink } },
      { text: 'Two', attributes: { hyperlink } },
    ]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker orders hyperlink note and watermark properties and refuses stale requests', async () => {
  const { client, engine, initial, point } = await openWorker();
  try {
    const version = initial.frame.payload.documentVersion!;
    const linked = await client.edit(intent(1, 0, 'setHyperlink', {
      selection: { anchor: { ...point, offset: 0 }, focus: point }, hyperlink: { href: 'https://example.com/link' }, expectVersion: version,
    }));
    expect(linked.outcomes[0]?.status).toBe('applied');
    expect(engine.storySegments('body')[0]).toHaveProperty('attributes.hyperlink.href', 'https://example.com/link');
    const stale = await client.edit(intent(2, 1, 'setNoteProperties', {
      section: 'final', footnotePr: { numStart: 2 }, endnotePr: { numStart: 3 }, expectVersion: version,
    }));
    expect(stale.outcomes[0]).toMatchObject({ status: 'refused', reason: 'stale-version' });
    const notes = await client.edit(intent(3, 1, 'setNoteProperties', {
      section: 'final', footnotePr: { numStart: 2 }, endnotePr: { numStart: 3 }, expectVersion: linked.frame!.payload.documentVersion!,
    }));
    expect(notes.outcomes[0]?.status).toBe('applied');
    const marked = await client.edit(intent(4, 2, 'setWatermark', {
      watermark: { kind: 'text', text: 'Draft', font: 'Liberation Sans', color: '#cccccc', semitransparent: true, layout: 'diagonal' },
      expectVersion: notes.frame!.payload.documentVersion!,
    }));
    expect(marked.outcomes[0]?.status).toBe('applied');
    expect((await client.documentRead({ kind: 'properties', target: { kind: 'watermark' } })).value)
      .toMatchObject({ watermark: { kind: 'text', text: 'Draft' } });
    const { parseDocx } = await import('../docx/parser');
    const saved = await client.save({ comments: [] });
    const reopened = await parseDocx(saved.bytes);
    expect([...reopened.package.headers!.values()][0]).toHaveProperty('watermark.text', 'Draft');
    const removed = await client.edit(intent(5, 3, 'setWatermark', { watermark: null, expectVersion: saved.version }));
    expect(removed.outcomes[0]?.status).toBe('applied');
    expect((await client.documentRead({ kind: 'properties', target: { kind: 'watermark' } })).value).toMatchObject({ watermark: null });
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker accepts a read word text watermark written back with new text', async () => {
  const { client, initial } = await openWorker({
    headersFooters: true,
    headerXml: '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml"><w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Watermarks"/></w:docPartObj></w:sdtPr><w:sdtContent><w:p><w:r><w:pict>' +
      '<v:shapetype id="_x0000_t136" coordsize="21600,21600"><v:textpath on="t" fitshape="t"/></v:shapetype>' +
      '<v:shape id="PowerPlusWaterMarkObject1" type="#_x0000_t136" style="position:absolute;width:515.75pt;height:147.35pt;rotation:315" fillcolor="silver" stroked="f"><v:fill opacity=".5"/>' +
      '<v:textpath style="font-family:&quot;Liberation Serif&quot;;font-size:1pt" string="SAMPLE"/></v:shape>' +
      '</w:pict></w:r></w:p></w:sdtContent></w:sdt></w:hdr>',
  });
  try {
    const read = (await client.documentRead({ kind: 'properties', target: { kind: 'watermark' } })).value as unknown as { watermark: TextWatermark };
    expect(read.watermark).toMatchObject({ kind: 'text', text: 'SAMPLE', font: 'Liberation Serif' });
    const written = await client.edit(intent(1, 0, 'setWatermark', {
      watermark: { ...read.watermark, text: 'DRAFT' }, expectVersion: initial.frame.payload.documentVersion!,
    }));
    expect(written.outcomes[0]?.status).toBe('applied');
    expect((await client.documentRead({ kind: 'properties', target: { kind: 'watermark' } })).value)
      .toMatchObject({ watermark: { kind: 'text', text: 'DRAFT' } });
    const marks = (bytes: Uint8Array) => Object.entries(unzipContainer(bytes)).filter(([path]) => /^word\/header\d*\.xml$/.test(path))
      .flatMap(([, part]) => [...new TextDecoder().decode(part).matchAll(/<v:textpath[^>]* string="([^"]*)"/g)].map(([, text]) => text));
    const saved = await client.save({ comments: [] });
    expect(marks(new Uint8Array(saved.bytes))).toEqual(['DRAFT']);
    const removed = await client.edit(intent(2, 1, 'setWatermark', { watermark: null, expectVersion: saved.version }));
    expect(removed.outcomes[0]?.status).toBe('applied');
    expect(marks(new Uint8Array((await client.save({ comments: [] })).bytes))).toEqual([]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a header keeps one watermark, the last one named, through edits and saves', async () => {
  const mark = '<w:pict><v:shape id="PowerPlusWaterMarkObject1" type="#_x0000_t136" style="position:absolute;width:515pt;height:147pt;rotation:315" fillcolor="silver" stroked="f">' +
    '<v:textpath style="font-family:&quot;Liberation Serif&quot;;font-size:1pt" string="SAMPLE"/></v:shape></w:pict>';
  const text = '<w:r><w:t>Header text</w:t></w:r>';
  const steps = { change: 'DRAFT', again: 'COPY', remove: null } as const;
  const RUNS: Array<[Array<keyof typeof steps | 'type' | 'delete' | 'save'>, string[]]> = [
    [['change', 'type'], ['DRAFT']], [['type', 'change'], ['DRAFT']], [['remove', 'type'], []], [['change', 'save', 'type'], ['DRAFT']],
    [['change', 'save', 'again'], ['COPY']], [['change', 'save', 'remove', 'save', 'type'], []], [['remove', 'save', 'type'], []],
    [['remove', 'save', 'change', 'type'], ['DRAFT']], [['type', 'save', 'type'], ['SAMPLE']], [['delete'], []], [['delete', 'save', 'type'], []],
  ];
  for (const header of [`<w:p><w:r>${mark}</w:r>${text}</w:p>`, `<w:p><w:r>${mark}</w:r></w:p><w:p>${text}</w:p>`]) for (const [run, expected] of RUNS) {
    const { client, engine, initial } = await openWorker({ headersFooters: true,
      headerXml: `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml">${header}</w:hdr>` });
    try {
      const story = engine.geometryReader.storyIds().find((id) => id.startsWith('hf:') && engine.paragraphs(id).some((entry) => entry.text.includes('Header text')))!;
      let seq = 0, applied = 0, version = initial.frame.payload.documentVersion!;
      const edit = async (kind: string, payload: DocxCommandEnvelope['payload']) => {
        const ack = await client.edit(intent(++seq, applied, kind, payload));
        expect(ack.outcomes[0]?.status, `${run} ${kind}`).toBe('applied');
        applied += 1;
        version = ack.frame?.payload.documentVersion ?? version;
      };
      const save = async () => {
        const saved = await client.save({ comments: [] });
        version = saved.version;
        return Object.entries(unzipContainer(new Uint8Array(saved.bytes))).filter(([path]) => /^word\/header\d*\.xml$/.test(path)).map(([, part]) => new TextDecoder().decode(part)).join('');
      };
      for (const step of run) {
        if (step === 'save') await save();
        else if (step === 'type') {
          const at = { story, paraId: engine.paragraphs(story).at(-1)!.paraId, offset: engine.paragraphs(story).at(-1)!.text.length };
          await edit('insertText', { text: 'Q', selection: { anchor: at, focus: at } } as DocxCommandEnvelope['payload']);
        } else if (step === 'delete') {
          const at = { story, paraId: engine.paragraphs(story)[0]!.paraId, offset: 0 };
          await edit('deleteForward', { selection: { anchor: at, focus: { ...at, offset: 1 } } } as DocxCommandEnvelope['payload']);
        } else await edit('setWatermark', { watermark: steps[step] === null ? null : { kind: 'text', text: steps[step], font: 'Calibri', color: '#C0C0C0', semitransparent: true, layout: 'diagonal' },
          expectVersion: version } as DocxCommandEnvelope['payload']);
      }
      const xml = await save();
      expect([...xml.matchAll(/<v:textpath[^>]* string="([^"]*)"/g)].map(([, shown]) => shown), run.join(', ')).toEqual(expected);
      const text = xml.replace(/<[^>]*>/g, '').trim();
      expect([text.replaceAll('Q', ''), text.split('Q').length - 1], run.join(', ')).toEqual(['Header text', run.filter((step) => step === 'type').length]);
    } finally { client.destroy(); }
  }
}, TIMEOUT * 4);

test('a picture watermark stays while its header is typed in and saved, and goes when it is removed', async () => {
  const picture = '<w:pict><v:shape id="WordPictureWatermark1" style="position:absolute;width:200pt;height:100pt"><v:imagedata r:id="rIdImage" gain="19661f" blacklevel="22938f"/></v:shape></w:pict>';
  for (const [run, count] of [[['type', 'save', 'type'], 1], [['remove', 'type'], 0], [['remove', 'save', 'undo', 'type'], 1]] as const) {
    const { client, engine, initial } = await openWorker({ headersFooters: true, imageMedia: true,
      headerXml: `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:p><w:r>${picture}</w:r><w:r><w:t>Header text</w:t></w:r></w:p></w:hdr>` });
    try {
      const story = engine.geometryReader.storyIds().find((id) => id.startsWith('hf:') && engine.paragraphs(id).some((entry) => entry.text.includes('Header text')))!;
      let seq = 0, applied = 0, version = initial.frame.payload.documentVersion!;
      const edit = async (kind: string, payload: object) => {
        const ack = await client.edit(intent(++seq, applied, kind, payload as DocxCommandEnvelope['payload']));
        expect(ack.outcomes[0]?.status, `${run} ${kind}`).toBe('applied');
        applied += 1;
        version = ack.frame?.payload.documentVersion ?? version;
      };
      const save = async () => {
        const saved = await client.save({ comments: [] });
        version = saved.version;
        return Object.entries(unzipContainer(new Uint8Array(saved.bytes))).filter(([path]) => /^word\/header\d*\.xml$/.test(path)).map(([, part]) => new TextDecoder().decode(part)).join('');
      };
      for (const step of run) {
        const at = { story, paraId: engine.paragraphs(story)[0]!.paraId, offset: 0 };
        if (step === 'save') await save();
        else if (step === 'undo') await edit('undo', {});
        else if (step === 'remove') await edit('setWatermark', { watermark: null, expectVersion: version });
        else await edit('insertText', { text: 'Q', selection: { anchor: at, focus: at } });
      }
      const xml = await save();
      expect(xml.match(/<v:imagedata /g) ?? [], run.join(', ')).toHaveLength(count);
      expect(xml).toContain('QHeader text');
    } finally { client.destroy(); }
  }
}, TIMEOUT * 2);

test('worker property image handles distinguish shared ids and refuse deleted targets', async () => {
  const { client, engine, initial, point } = await openWorker({ propertyImages: true });
  try {
    const version = initial.frame.payload.documentVersion!;
    const first = (await client.documentReadAt({ kind: 'properties', target: { kind: 'object', at: { ...point, offset: 1 } } }, version));
    const second = (await client.documentReadAt({ kind: 'properties', target: { kind: 'object', at: { ...point, offset: 2 } } }, version));
    if (first.status !== 'ok' || second.status !== 'ok' || first.value?.kind !== 'object' || second.value?.kind !== 'object') throw new Error('Image properties unavailable');
    expect(first.value.handle).not.toBe(second.value.handle);
    const envelope = intent(1, 0, 'setObjectProperties', {
      handle: second.value.handle, patch: { alt: 'Second', widthEmu: 762000 }, expectVersion: version,
    });
    const changed = await client.edit(envelope);
    expect(changed.outcomes[0]?.status).toBe('applied');
    expect((await client.edit(envelope)).version).toBe(1);
    expect(engine.storySegments('body').filter(part => part.kind === 'embed').map(part => part.payload.alt)).toEqual([undefined, 'Second']);
    const deleted = await client.edit(intent(2, 1, 'deleteForward', { selection: { anchor: { ...point, offset: 1 }, focus: { ...point, offset: 1 } } }));
    expect((await client.edit(intent(3, 2, 'setObjectProperties', {
      handle: first.value.handle, patch: { alt: 'Deleted' }, expectVersion: deleted.frame!.payload.documentVersion!,
    }))).outcomes[0]).toMatchObject({ status: 'refused', reason: 'stale-object' });
    expect((await client.edit(intent(4, 2, 'setSectionProperties', {
      section: 'final', patch: { marginLeft: -1 }, expectVersion: deleted.frame!.payload.documentVersion!,
    }))).outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-properties' });
    await client.edit(intent(5, 2, 'setReadOnly', { readOnly: true }));
    expect((await client.edit(intent(6, 2, 'setSectionProperties', {
      section: 'final', patch: { marginLeft: 1440 }, expectVersion: deleted.frame!.payload.documentVersion!,
    }))).outcomes[0]).toMatchObject({ status: 'refused', reason: 'read-only' });
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker image property reads normalize adjacent image ranges in either direction', async () => {
  const { client, initial, point } = await openWorker({ propertyImages: true });
  try {
    const version = initial.frame.payload.documentVersion!;
    const first = await client.documentReadAt({ kind: 'properties', target: { kind: 'object', at: { ...point, offset: 1 } } }, version);
    if (first.status !== 'ok' || first.value?.kind !== 'object') throw new Error('Image unavailable');
    for (const [anchor, focus] of [[1, 2], [2, 1]]) {
      const selected = await client.documentReadAt<'properties'>({ kind: 'properties', target: { kind: 'objectSelection', selection: {
        anchor: { ...point, offset: anchor! }, focus: { ...point, offset: focus! },
      } } } as never, version);
      expect(selected).toMatchObject({ status: 'ok', value: { kind: 'object', handle: first.value.handle } });
    }
    const multiple = await client.documentReadAt<'properties'>({ kind: 'properties', target: { kind: 'objectSelection', selection: {
      anchor: { ...point, offset: 1 }, focus: { ...point, offset: 3 },
    } } } as never, version);
    expect(multiple).toMatchObject({ status: 'ok', value: null });
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker point reads use the native pointer mapping without selecting', async () => {
  const { client, initial, engine } = await openWorker();
  try {
    const frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
    const page = frame.displayList.pages[0]!;
    const glyph = page.primitives.find(primitive => primitive.kind === 'glyphRun' || primitive.kind === 'text');
    if (!glyph) throw new Error('Glyph unavailable');
    const box = displayPrimitiveRect(glyph);
    const point = { page: { pageId: String(frame.pages[0]!.pageId), pageIndex: 0 }, x: box.x + box.w / 2, y: box.y + box.h / 2,
      frameEpoch: frame.frameEpoch, layoutRevision: initial.frame.payload.layoutRevision, clickCount: 1,
      modifiers: { shift: false, alt: false, ctrl: false, meta: false } };
    const version = initial.frame.payload.documentVersion!;
    const before = JSON.stringify(engine.selection());
    const query = await client.documentReadAt<'pointPosition'>({ kind: 'pointPosition', expectVersion: version,
      hit: { position: -1, pageIndex: 0, region: 'body' }, nativePoint: point } as never, version);
    expect(JSON.stringify(engine.selection())).toBe(before);
    expect(engine.proposalEngine.version()).toBe(version);
    const ack = await client.edit(intent(1, 0, 'selectPoint', point));
    const selected = ack.selection!.focus;
    const text = engine.selectionText({ story: selected.story, start: selected, end: selected });
    expect(query).toMatchObject({ status: 'ok', value: { target: { story: selected.story, start: { paraId: selected.paraId, offset: text.before.length } } } });
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker object properties preserve dialog units borders and native size', async () => {
  const { client, engine, initial, point } = await openWorker({ propertyImages: true });
  try {
    const read = await client.documentReadAt({ kind: 'properties', target: { kind: 'object', at: { ...point, offset: 1 } } }, initial.frame.payload.documentVersion!);
    if (read.status !== 'ok' || read.value?.kind !== 'object') throw new Error('Image unavailable');
    const payload = { handle: read.value.handle, patch: { width: 80, height: 40, borderWidth: 2, borderColor: '#123456', borderStyle: 'solid' },
      expectVersion: initial.frame.payload.documentVersion! };
    const applied = await client.edit(intent(1, 0, 'setObjectProperties', payload));
    expect(applied.outcomes[0]?.status).toBe('applied');
    expect(engine.storySegments('body').filter(segment => segment.kind === 'embed')[0]).toMatchObject({ payload: {
      width: 80, height: 40, widthEmu: 762000, heightEmu: 381000, borderWidth: 2,
    } });
    const noop = await client.edit(intent(2, 1, 'setObjectProperties', { ...payload, expectVersion: applied.frame!.payload.documentVersion! }));
    expect(noop).toMatchObject({ version: 1, outcomes: [{ status: 'noop' }] });
  } finally { client.destroy(); }
}, TIMEOUT);
test('worker margin and property commands preserve current metadata through undo and save', async () => {
  const { client, initial } = await openWorker();
  try {
    const margins = await client.edit(intent(1, 0, 'setSectionMargins', {
      section: 'final', margins: { marginLeft: 2880, marginRight: 720 }, expectVersion: initial.frame.payload.documentVersion!,
    }));
    expect(margins.outcomes[0]?.status).toBe('applied');
    const properties = await client.edit(intent(2, 1, 'setSectionProperties', {
      section: 'final', patch: { pageWidth: 10000, marginLeft: 3600 }, expectVersion: margins.frame!.payload.documentVersion!,
    }));
    expect(properties.outcomes[0]?.status).toBe('applied');
    expect((await client.documentRead({ kind: 'sectionProperties' })).value.sections.at(-1)!.properties)
      .toMatchObject({ pageWidth: 10000, marginLeft: 3600, marginRight: 720 });
    const header = await client.edit(intent(3, 2, 'ensurePart', {
      kind: 'header', section: 'final', page: 0, expectVersion: properties.frame!.payload.documentVersion!,
    }));
    expect(header.outcomes[0]?.status).toBe('applied');
    const changed = await client.edit(intent(4, 3, 'setSectionMargins', {
      section: 'final', margins: { marginLeft: 4320 }, expectVersion: header.frame!.payload.documentVersion!,
    }));
    expect(changed.outcomes[0]?.status).toBe('applied');
    expect((await client.documentRead({ kind: 'properties', target: { kind: 'section', section: 'final' } })).value)
      .toMatchObject({ properties: { pageWidth: 10000, marginLeft: 4320 } });
    const final = await client.edit(intent(5, 4, 'setSectionProperties', {
      section: 'final', patch: { marginLeft: 5040 }, expectVersion: changed.frame!.payload.documentVersion!,
    }));
    expect(final.outcomes[0]?.status).toBe('applied');
    const undone = await client.edit(intent(6, 5, 'undo', {}));
    expect(undone.outcomes[0]?.status).toBe('applied');
    expect((await client.documentRead({ kind: 'sectionProperties' })).value.sections.at(-1)!.properties)
      .toMatchObject({ pageWidth: 10000, marginLeft: 4320, marginRight: 720 });
    const { parseDocx } = await import('../docx/parser');
    const saved = await parseDocx((await client.save({ comments: [] })).bytes);
    expect(saved.package.document.finalSectionProperties).toMatchObject({ pageWidth: 10000, marginLeft: 4320, marginRight: 720 });
    expect(saved.package.headers!.size).toBe(1);
  } finally { client.destroy(); }
}, TIMEOUT);

for (const kind of ['header', 'footer'] as const) {
  const steps: Record<string, (section: string) => readonly [string, object]> = {
    margins: section => ['setSectionMargins', { section, margins: { marginLeft: 2880 } }],
    width: section => ['setSectionProperties', { section, patch: { pageWidth: 10000 } }],
    add: section => ['ensurePart', { kind, section, page: 0 }],
    remove: section => ['removePart', { kind, section, page: 0 }],
  };
  for (const [order, count] of [
    ['add margins', 1], ['width add margins', 1], ['add width remove margins', 0], ['add margins remove', 0],
  ] as const) {
    test(`a ${kind} of an earlier section and its margins hold together: ${order}`, async () => {
      const { client, engine, initial } = await openWorker({
        bodyXml: '<w:p w14:paraId="00000001"><w:pPr><w:sectPr><w:pgMar w:left="1800"/></w:sectPr></w:pPr><w:r><w:t>Seed</w:t></w:r></w:p><w:p w14:paraId="00000002"><w:r><w:t>Tail</w:t></w:r></w:p>',
      });
      try {
        const section = engine.paragraphs('body')[0]!.paraId;
        let expectVersion = initial.frame.payload.documentVersion!;
        let version = 0;
        const edit = async ([command, payload]: readonly [string, object]) => {
          const receipt = await client.edit(intent(version + 1, version, command, { ...payload, expectVersion } as never));
          expect(receipt).toMatchObject({ version: version + 1, outcomes: [{ status: 'applied' }] });
          version += 1;
          expectVersion = receipt.frame!.payload.documentVersion!;
        };
        const references = async () => {
          const { sections } = (await client.documentRead({ kind: 'partSnapshot' })).value.metadata.body;
          return sections!.map(({ properties }) => properties[`${kind}References`]?.length ?? 0);
        };
        for (const step of order.split(' ')) await edit(steps[step]!(section));
        expect(await references()).toEqual([count, 0]);
        expect((await client.documentRead({ kind: 'sectionProperties' })).value.sections[0]!.properties.marginLeft).toBe(2880);
        const files = unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes));
        if (count === 0) expect(new TextDecoder().decode(files['word/document.xml']!)).not.toContain(`w:${kind}Reference`);
      } finally { client.destroy(); }
    }, TIMEOUT);
  }
}

for (const kind of ['header', 'footer'] as const) for (const change of ['margins', 'margins and page width', 'margins and name']) {
  test(`a first ${kind} is saved after the section's ${change} changed`, async () => {
    const { client, engine, initial } = await openWorker({
      bodyXml: '<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>One</w:t></w:r></w:p><w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>Two</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>',
    });
    try {
      const [section, untouched] = engine.paragraphs('body').map(({ paraId }) => paraId);
      let version = 0;
      let seq = 0;
      let expectVersion = initial.frame.payload.documentVersion!;
      const edit = async (command: string, payload: object) => {
        const receipt = await client.edit(intent(++seq, version, command as never, payload as never));
        version = receipt.version;
        expectVersion = engine.proposalEngine.version();
        return receipt.outcomes[0]!;
      };
      const name = change.endsWith('name') ? 'intro' : section!;
      if (name === 'intro') {
        const start = { paraId: section!, offset: 0 };
        engine.setParagraphAttrs({ story: 'body', start, end: start }, { other: { sectPr: { sectionId: name } } });
        expectVersion = engine.proposalEngine.version();
      }
      if (change.endsWith('width')) expect((await edit('setSectionProperties', { section, patch: { pageWidth: 10000 }, expectVersion })).status).toBe('applied');
      expect((await edit('setSectionMargins', { section, margins: { marginLeft: 2880 }, expectVersion })).status).toBe('applied');
      expect((await edit('ensurePart', { kind, section: name, page: 0, expectVersion })).status).toBe('applied');
      const at = { story: 'body', paraId: section!, offset: 3 };
      expect((await edit('insertText', { text: ' more', selection: { anchor: at, focus: at } })).status).toBe('applied');
      expect((await edit('ensurePart', { kind, section: untouched, page: 1, expectVersion })).status).toBe('applied');
      const xml = new TextDecoder().decode(unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes))['word/document.xml']!);
      expect(xml).toContain('One more');
      const marks = xml.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g)!;
      expect(marks[0]).toContain('w:left="2880"');
      expect(marks.map(mark => mark.split(`<w:${kind}Reference`).length - 1)).toEqual([1, 1]);
    } finally { client.destroy(); }
  }, TIMEOUT);
}

test('the last section takes a first header although an earlier one with changed margins is named final', async () => {
  const { client, engine } = await openWorker({
    bodyXml: '<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>',
  });
  try {
    const section = engine.paragraphs('body')[0]!.paraId;
    const at = { paraId: section, offset: 0 };
    engine.setParagraphAttrs({ story: 'body', start: at, end: at }, { other: { sectPr: { sectionId: 'final' } } });
    engine.setSectionMargins(section, { marginLeft: 2880 });
    const added = await client.edit(intent(1, 0, 'ensurePart', { kind: 'header', section: 'final', page: 1, expectVersion: engine.proposalEngine.version() }));
    expect(added.outcomes[0]?.status).toBe('applied');
    const files = unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes));
    expect(new TextDecoder().decode(files['word/document.xml']!).match(/<w:headerReference/g)).toHaveLength(1);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a first header is accepted once a margin change is undone', async () => {
  const { client, engine, initial } = await openWorker({
    bodyXml: '<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>',
  });
  try {
    const target = { kind: 'header' as const, section: engine.paragraphs('body')[0]!.paraId, page: 0 };
    const dragged = await client.edit(intent(1, 0, 'setSectionMargins', { section: target.section, margins: { marginLeft: 2880 }, expectVersion: initial.frame.payload.documentVersion! }));
    const undone = await client.edit(intent(2, dragged.version, 'undo', {}));
    expect(undone.outcomes[0]?.status).toBe('applied');
    const added = await client.edit(intent(3, undone.version, 'ensurePart', { ...target, expectVersion: undone.frame!.payload.documentVersion! }));
    expect(added.outcomes[0]?.status).toBe('applied');
  } finally { client.destroy(); }
}, TIMEOUT);

test('margins and page width of a section that takes over its header leave it without one of its own', async () => {
  const { client, engine, initial } = await openWorker({
    headersFooters: true, sectPr: '<w:sectPr/>',
    bodyXml: '<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr></w:pPr><w:r><w:t>One</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:sectPr><w:pgMar w:left="1800"/></w:sectPr></w:pPr><w:r><w:t>Two</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>',
  });
  try {
    const section = engine.paragraphs('body')[1]!.paraId;
    const dragged = await client.edit(intent(1, 0, 'setSectionMargins', { section, margins: { marginLeft: 2880 }, expectVersion: initial.frame.payload.documentVersion! }));
    const sized = await client.edit(intent(2, 1, 'setSectionProperties', { section, patch: { pageWidth: 10000 }, expectVersion: dragged.frame!.payload.documentVersion! }));
    expect(sized.outcomes[0]?.status).toBe('applied');
    const files = unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes));
    const marks = new TextDecoder().decode(files['word/document.xml']!).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g)!;
    expect(marks[0]).toContain('headerReference');
    expect(marks[1]).not.toContain('headerReference');
  } finally { client.destroy(); }
}, TIMEOUT);

for (const between of [false, true]) test(`a header that a section takes over opens again after its margins changed${between ? ' and page setup elsewhere' : ''}`, async () => {
  const { client, engine, initial } = await openWorker({
    headersFooters: true, sectPr: '<w:sectPr/>',
    bodyXml: '<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr></w:pPr><w:r><w:t>One</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:sectPr><w:pgMar w:left="1800"/></w:sectPr></w:pPr><w:r><w:t>Two</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>',
  });
  try {
    const section = engine.paragraphs('body')[1]!.paraId;
    const dragged = await client.edit(intent(1, 0, 'setSectionMargins', { section, margins: { marginLeft: 2880 }, expectVersion: initial.frame.payload.documentVersion! }));
    const before = between ? await client.edit(intent(2, dragged.version, 'setSectionProperties',
      { section: 'final', patch: { pageWidth: 10000 }, expectVersion: dragged.frame!.payload.documentVersion! })) : dragged;
    const opened = await client.edit(intent(3, before.version, 'ensurePart', { kind: 'header', section, page: 1, expectVersion: before.frame!.payload.documentVersion! }));
    expect(opened.outcomes[0]?.status).not.toBe('refused');
    expect(opened.selection!.focus.story).toBe(engine.partStory('rIdHeader'));
    expect(engine.partDocument().package.headers!.size).toBe(1);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a new header of an earlier section stays when a section break follows further down', async () => {
  const { client, engine, initial } = await openWorker({
    bodyXml: '<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r></w:p><w:p><w:r><w:t>Three</w:t></w:r></w:p>',
  });
  try {
    const [first, second] = engine.paragraphs('body');
    const at = { story: 'body', paraId: second!.paraId, offset: 3 };
    const added = await client.edit(intent(1, 0, 'ensurePart', { kind: 'header', section: first!.paraId, page: 0, expectVersion: initial.frame.payload.documentVersion! }));
    const broken = await client.edit(intent(2, added.version, 'insertSectionBreak', { type: 'nextPage', selection: { anchor: at, focus: at } } as never));
    expect(broken.outcomes[0]?.status).toBe('applied');
    expect(engine.sectionProperties().sections.map(({ properties }) => properties.headerReferences?.length ?? 0)).toEqual([1, 0, 0]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a new header replaces a reference to a missing one when margins change', async () => {
  const { client, engine, initial } = await openWorker({
    bodyXml: '<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdMissing"/></w:sectPr></w:pPr><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>',
  });
  try {
    const section = engine.paragraphs('body')[0]!.paraId;
    let expectVersion = initial.frame.payload.documentVersion!;
    const edits = [['ensurePart', { kind: 'header', section, page: 0 }], ['setSectionMargins', { section, margins: { marginLeft: 2880 } }]] as const;
    for (const [index, [command, payload]] of edits.entries()) {
      const receipt = await client.edit(intent(index + 1, index, command, { ...payload, expectVersion } as never));
      expect(receipt.outcomes[0]?.status).toBe('applied');
      expectVersion = receipt.frame!.payload.documentVersion!;
    }
    const references = engine.sectionProperties().sections[0]!.properties.headerReferences!;
    expect(references.map(({ rId }) => engine.geometryReader.hasStory(engine.partStory(rId)))).toEqual([true]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('margins keep the header references written on the paragraph that closes the section', async () => {
  const { client, engine } = await openWorker({
    headersFooters: true, sectPr: '<w:sectPr/>',
    bodyXml: '<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr></w:pPr><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>',
  });
  try {
    const { paraId } = engine.paragraphs('body')[0]!;
    const at = { paraId, offset: 0 };
    engine.setParagraphAttrs({ story: 'body', start: at, end: at }, { other: { sectPr: { headerReferences: [], pageWidth: 10000 } } });
    engine.setSectionMargins(paraId, { marginLeft: 2880 });
    expect(engine.sectionProperties().sections[0]!.properties).toMatchObject({ headerReferences: [], marginLeft: 2880 });
  } finally { client.destroy(); }
}, TIMEOUT);

test('a colleague sees the new header of a section whose margins changed', async () => {
  const bodyXml = '<w:p><w:pPr><w:sectPr><w:pgMar w:left="1800"/></w:sectPr></w:pPr><w:r><w:t>Seed</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>';
  const { client, engine, initial } = await openWorker({ bodyXml });
  const colleague = await createResidentEngineSession(undefined, 8302);
  try {
    colleague.openSourceDocx(syntheticDocument(false, false, false, bodyXml), { state: engine.encodeState() });
    const section = engine.paragraphs('body')[0]!.paraId;
    const added = await client.edit(intent(1, 0, 'ensurePart', { kind: 'header', section, page: 0, expectVersion: initial.frame.payload.documentVersion! }));
    const dragged = await client.edit(intent(2, added.version, 'setSectionMargins', { section, margins: { marginLeft: 2880 }, expectVersion: added.frame!.payload.documentVersion! }));
    expect([added, dragged].map(({ outcomes }) => outcomes[0]?.status)).toEqual(['applied', 'applied']);
    colleague.applyUpdate(engine.encodeStateAsUpdate(colleague.encodeStateVector()));
    const headers = (session: typeof engine) => session.sectionProperties().sections.map(({ properties }) => properties.headerReferences?.map(({ rId }) => rId) ?? []);
    expect(headers(engine)[0]).toHaveLength(1);
    expect(headers(colleague)).toEqual(headers(engine));
  } finally { colleague.destroy(); client.destroy(); }
}, TIMEOUT);

test('a first page header of an earlier section is saved after a page setup change elsewhere', async () => {
  const { client, engine, initial } = await openWorker({
    headersFooters: true, sectPr: '<w:sectPr/>',
    bodyXml: '<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr></w:pPr><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>',
  });
  try {
    const section = engine.paragraphs('body')[0]!.paraId;
    let expectVersion = initial.frame.payload.documentVersion!;
    for (const [index, [command, payload]] of ([
      ['setSectionProperties', { section, patch: { titlePg: true } }],
      ['ensurePart', { kind: 'header', variant: 'first', section, page: 0 }],
      ['setSectionProperties', { section: 'final', patch: { pageWidth: 10000 } }],
    ] as const).entries()) {
      const receipt = await client.edit(intent(index + 1, index, command, { ...payload, expectVersion } as never));
      expect(receipt.outcomes[0]?.status).toBe('applied');
      expectVersion = receipt.frame!.payload.documentVersion!;
    }
    const files = unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes));
    const [mark] = new TextDecoder().decode(files['word/document.xml']!).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g)!;
    expect(mark!.match(/w:type="(?:default|first)"/g)?.sort()).toEqual(['w:type="default"', 'w:type="first"']);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a header assigned to a section replaces the one added there before', async () => {
  const { client, engine, initial } = await openWorker({
    headersFooters: true,
    bodyXml: '<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>',
  });
  try {
    const section = engine.paragraphs('body')[0]!.paraId;
    const added = await client.edit(intent(1, 0, 'ensurePart', { kind: 'header', section, page: 0, expectVersion: initial.frame.payload.documentVersion! }));
    expect(added.outcomes[0]?.status).toBe('applied');
    const at = { paraId: section, offset: 0 };
    const headerReferences = [{ type: 'default', rId: 'rIdHeader' }];
    engine.setParagraphAttrs({ story: 'body', start: at, end: at }, { other: { sectPr: { headerReferences, pageWidth: 10000 } } });
    expect(engine.sectionProperties().sections[0]!.properties.headerReferences).toEqual(headerReferences as never);
    const dragged = await client.edit(intent(2, added.version, 'setSectionMargins', { section, margins: { marginLeft: 2880 }, expectVersion: engine.proposalEngine.version() }));
    expect(dragged.outcomes[0]?.status).toBe('applied');
    const opened = await client.edit(intent(3, dragged.version, 'ensurePart', { kind: 'header', section, page: 0, expectVersion: dragged.frame!.payload.documentVersion! }));
    expect(opened.selection!.focus.story).toBe(engine.partStory('rIdHeader'));
  } finally { client.destroy(); }
}, TIMEOUT);

for (const split of [false, true]) test(`a section without its own header any more opens the one before it after its margins changed${split ? ' and a section break further down' : ''}`, async () => {
  const { client, engine, initial } = await openWorker({
    headersFooters: true, sectPr: '<w:sectPr/>',
    bodyXml: '<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>One</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr></w:pPr><w:r><w:t>Two</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>',
  });
  try {
    const [first, second, tail] = engine.paragraphs('body').map(({ paraId }) => paraId);
    const at = { story: 'body', paraId: tail, offset: 2 };
    let receipt: Awaited<ReturnType<typeof client.edit>> | undefined;
    const steps = [
      ['ensurePart', { kind: 'header', section: first, page: 0 }], ['setSectionMargins', { section: second, margins: { marginLeft: 2880 } }],
      ['removePart', { kind: 'header', section: second, page: 1 }],
      ...(split ? [['insertSectionBreak', { type: 'nextPage', selection: { anchor: at, focus: at } }]] as const : []),
      ['ensurePart', { kind: 'header', section: second, page: 1 }],
    ] as const;
    const stories: string[] = [];
    for (const [index, [command, payload]] of steps.entries()) {
      const expectVersion = receipt?.frame?.payload.documentVersion ?? initial.frame.payload.documentVersion!;
      receipt = await client.edit(intent(index + 1, receipt?.version ?? 0, command, { ...payload, ...(command === 'insertSectionBreak' ? {} : { expectVersion }) } as never));
      expect(receipt.outcomes[0]?.status).not.toBe('refused');
      stories.push(receipt.selection?.focus.story ?? '');
    }
    expect(stories[0]).toStartWith('hf:');
    expect(stories.at(-1)).toBe(stories[0]!);
    expect(engine.partDocument().package.headers!.size).toBe(1);
  } finally { client.destroy(); }
}, TIMEOUT);

test('removing a header from a section whose references were cleared leaves the next section its header', async () => {
  const { client, engine } = await openWorker({
    headersFooters: true, sectPr: '<w:sectPr/>',
    bodyXml: '<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr></w:pPr><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>',
  });
  try {
    const section = engine.paragraphs('body')[0]!.paraId;
    const at = { paraId: section, offset: 0 };
    engine.setParagraphAttrs({ story: 'body', start: at, end: at }, { other: { sectPr: { headerReferences: [] } } });
    engine.setSectionMargins(section, { marginLeft: 2880 });
    const removed = await client.edit(intent(1, 0, 'removePart', { kind: 'header', section, page: 0, expectVersion: engine.proposalEngine.version() }));
    expect(removed.outcomes[0]).toMatchObject({ status: 'refused', reason: 'unknown-part' });
    expect(engine.geometryReader.hasStory(engine.partStory('rIdHeader'))).toBe(true);
  } finally { client.destroy(); }
}, TIMEOUT);

const PAGE_SETUP_SECTIONS = ((sectPr: string) => ({ sectPr, bodyXml: `${['One', 'Two'].map(text => `<w:p><w:pPr>${sectPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`).join('')}<w:p><w:r><w:t>Tail</w:t></w:r></w:p>` }))(
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>');

for (const source of [undefined, 'bytes', 'parsed'] as const) for (const kind of ['header', 'footer'] as const) for (const target of [0, 1, 'final'] as const) {
  test(`a first ${kind} of ${target === 'final' ? 'the last section' : `section ${target + 1} of 3`} is saved with its text: ${source ?? 'opened'}`, async () => {
    const { client, engine, initial } = await openWorker({ source, ...PAGE_SETUP_SECTIONS });
    try {
      const section = target === 'final' ? 'final' : engine.paragraphs('body')[target]!.paraId;
      const added = await client.edit(intent(1, 0, 'ensurePart', { kind, section, page: target === 'final' ? 2 : target, expectVersion: initial.frame.payload.documentVersion! }));
      expect(added.outcomes[0]?.status).toBe('applied');
      expect((await client.edit(intent(2, added.version, 'insertText', { text: 'Kept' }))).outcomes[0]?.status).toBe('applied');
      const saved = (await client.save({ comments: [] })).bytes;
      const files = unzipContainer(new Uint8Array(saved));
      const text = (name: string) => new TextDecoder().decode(files[name]!);
      const marks = text('word/document.xml').match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g)!;
      expect(marks.map(mark => mark.split(`<w:${kind}Reference`).length - 1)).toEqual([0, 1, 2].map(index => Number(index === (target === 'final' ? 2 : target))));
      const [part, ...others] = Object.keys(files).filter(name => name.startsWith(`word/${kind}`));
      expect(others).toEqual([]);
      expect(text(part!)).toContain('Kept');
      expect(text('[Content_Types].xml')).toContain(`PartName="/${part}"`);
      expect(text('word/_rels/document.xml.rels')).toContain(part!.slice('word/'.length));
      const reopened = await parseDocx(saved);
      expect(reopened.package[`${kind}s`]!.size).toBe(1);
    } finally { client.destroy(); }
  }, TIMEOUT);
}

const savedParts = async (client: ResidentEngineWorkerClient) => {
  const files = unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes));
  const text = (name: string) => new TextDecoder().decode(files[name]!);
  return { files: Object.keys(files).filter(name => /^word\/(header|footer)/.test(name)), text,
    marks: text('word/document.xml').match(/<w:sectPr\b(?:[^>]*\/>|[\s\S]*?<\/w:sectPr>)/g)! };
};

for (const kind of ['header', 'footer'] as const) for (const target of [0, 'final'] as const) {
  test(`a first page ${kind} without a page turns the first page on, undoes, redoes and goes: ${target}`, async () => {
    const { client, engine } = await openWorker(PAGE_SETUP_SECTIONS);
    try {
      const section = target === 'final' ? 'final' : engine.paragraphs('body')[target]!.paraId;
      const at = target === 'final' ? 2 : target;
      let version = 0, seq = 0;
      const edit = async (command: string, payload: object = {}) => {
        const receipt = await client.edit(intent(++seq, version, command, payload as never));
        expect(receipt.outcomes[0]?.status).toBe('applied');
        version = receipt.version;
        return receipt;
      };
      const part = () => ({ kind, section, variant: 'first', expectVersion: engine.proposalEngine.version() });
      const added = await edit('ensurePart', part());
      expect(added.editState?.activePart).toMatchObject({ kind, section, page: at, variant: 'first' });
      await edit('insertText', { text: 'Kept' });
      const check = async (count: number) => {
        const { marks, files, text } = await savedParts(client);
        expect(marks.map(mark => mark.includes('<w:titlePg/>'))).toEqual([0, 1, 2].map(index => count > 0 && index === at));
        expect(marks.map(mark => mark.split(`<w:${kind}Reference w:type="first"`).length - 1)).toEqual([0, 1, 2].map(index => index === at ? count : 0));
        expect(files).toHaveLength(count);
        if (count) expect(text(files[0]!)).toContain('Kept');
      };
      await check(1);
      await edit('undo'); await edit('undo');
      await check(0);
      await edit('redo'); await edit('redo');
      await check(1);
      await edit('removePart', part());
      const { marks, files, text } = await savedParts(client);
      expect(files).toEqual([]);
      expect(marks.join('')).not.toContain(`w:${kind}Reference`);
      expect(text('[Content_Types].xml')).not.toContain(`/word/${kind}`);
      expect(text('word/_rels/document.xml.rels')).not.toContain(kind);
    } finally { client.destroy(); }
  }, TIMEOUT);
}

for (const kind of ['header', 'footer'] as const) for (const own of [false, true, undefined]) {
  test(`a ${kind} from the file ${own ? 'with one reference' : own === false ? 'that later sections take over' : 'of one section'} is removed without a trace and undo brings it back`, async () => {
    const id = kind === 'header' ? 'rIdHeader' : 'rIdFooter';
    const { client, engine } = await openWorker({ headersFooters: true, ...own === undefined ? {} : { sectPr: '<w:sectPr/>',
      bodyXml: `${own ? '<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>Zero</w:t></w:r></w:p>' : ''}<w:p><w:pPr><w:sectPr><w:${kind}Reference w:type="default" r:id="${id}"/></w:sectPr></w:pPr><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>` } });
    try {
      const section = own ? engine.paragraphs('body')[1]!.paraId : 'final';
      const removed = await client.edit(intent(1, 0, 'removePart', { kind, section, expectVersion: engine.proposalEngine.version() }));
      expect(removed.outcomes[0]?.status).toBe('applied');
      const gone = await savedParts(client);
      expect(gone.marks.join('')).not.toContain(`w:${kind}Reference`);
      expect(gone.files.filter(name => name.includes(kind))).toEqual([]);
      expect(gone.text('word/_rels/document.xml.rels')).not.toContain(id);
      expect(gone.text('[Content_Types].xml')).not.toContain(`/word/${kind}`);
      expect((await client.edit(intent(2, removed.version, 'undo', {}))).outcomes[0]?.status).toBe('applied');
      const back = await savedParts(client);
      expect(back.marks.join('').split(`w:${kind}Reference`)).toHaveLength(2);
      expect(back.files.filter(name => name.includes(kind))).toHaveLength(1);
    } finally { client.destroy(); }
  }, TIMEOUT);
}

test('a first page header that is there already leaves its section as it is', async () => {
  const sectPr = '<w:sectPr><w:headerReference w:type="first" r:id="rIdHeader"/><w:formProt/><w:sectPrChange w:id="9" w:author="A" w:date="2025-03-04T05:06:07Z"><w:sectPr/></w:sectPrChange></w:sectPr>';
  const { client, engine } = await openWorker({ headersFooters: true, sectPr });
  try {
    for (const [index, at] of [{}, { page: 0 }].entries()) {
      const target = { kind: 'header', section: 'final', variant: 'first', ...at, expectVersion: engine.proposalEngine.version() } as const;
      expect((await client.edit(intent(index + 1, 0, 'ensurePart', target))).outcomes[0]?.status).toBe('noop');
    }
    expect((await savedParts(client)).text('word/document.xml')).toContain(sectPr);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a text that ends in a section break takes headers by their page, and its sections keep their page setup', async () => {
  const { client, engine } = await openWorker({ headersFooters: true, sectPr: '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr>',
    bodyXml: ['One', 'Two'].map(text => `<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`).join('') });
  try {
    const [one, two] = engine.paragraphs('body').map(({ paraId }) => paraId);
    let version = 0, seq = 0;
    const run = async (command: string, section: string, payload = {}) => {
      const receipt = await client.edit(intent(++seq, version, command, { kind: 'header', section, ...payload, expectVersion: engine.proposalEngine.version() } as never));
      version = receipt.version;
      return receipt.outcomes[0];
    };
    for (const command of ['openPart', 'ensurePart', 'removePart']) for (const section of [one!, two!, 'final']) {
      expect(await run(command, section)).toMatchObject({ status: 'refused', reason: 'unsupported-part' });
    }
    expect((await run('ensurePart', one!, { variant: 'first', page: 0 }))?.status).toBe('applied');
    const { marks } = await savedParts(client);
    expect(marks).toHaveLength(3);
    expect(marks.join('')).not.toContain('<w:titlePg');
    expect(marks[2]).toContain('r:id="rIdHeader"');
  } finally { client.destroy(); }
}, TIMEOUT);

for (const [name, back] of [['', false], [' and is taken back', true]] as const) test(`a first page header at the end of the text stays there once a section was put in front${name}`, async () => {
  const { client, engine } = await openWorker({ bodyXml: '<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>Section one</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>', sectPr: '<w:sectPr/>' });
  try {
    engine.insertSectionBreak({ story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 4 }, 'nextPage');
    if (back) expect(engine.undo()).toBe(true);
    const target = { kind: 'header', section: 'final', variant: 'first', expectVersion: engine.proposalEngine.version() } as const;
    expect((await client.edit(intent(1, 0, 'ensurePart', target))).outcomes[0]?.status).toBe('applied');
    const { marks } = await savedParts(client), at = (tag: string) => marks.map(mark => mark.includes(tag));
    expect([marks.length, at('<w:headerReference w:type="first"').lastIndexOf(true), at('<w:titlePg').lastIndexOf(true)]).toEqual([back ? 2 : 3, back ? 1 : 2, back ? 1 : 2]);
    expect([at('<w:headerReference').filter(Boolean).length, at('<w:titlePg').filter(Boolean).length]).toEqual([1, 1]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('an even page header is refused until the file sets even pages apart', async () => {
  const { client, engine } = await openWorker(PAGE_SETUP_SECTIONS);
  try {
    const refused = await client.edit(intent(1, 0, 'ensurePart', { kind: 'header', section: 'final', variant: 'even', expectVersion: engine.proposalEngine.version() }));
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'inactive-variant' });
  } finally { client.destroy(); }
}, TIMEOUT);

for (const source of ['bytes', 'parsed'] as const) for (const kind of ['header', 'footer'] as const) for (const patch of [{ titlePg: true }, { pageWidth: 10000 }]) {
  test(`a new ${kind} removed while a colleague changes page setup leaves no reference in either file: ${source}, ${Object.keys(patch)}`, async () => {
    const { client, engine, initial } = await openWorker({ source, ...PAGE_SETUP_SECTIONS });
    const colleague = await createResidentEngineSession(undefined, 8302);
    try {
      const bytes = syntheticDocument(false, false, false, PAGE_SETUP_SECTIONS.bodyXml, PAGE_SETUP_SECTIONS.sectPr);
      const [first, second] = engine.paragraphs('body').map(({ paraId }) => paraId);
      const added = await client.edit(intent(1, 0, 'ensurePart', { kind, section: second!, page: 1, expectVersion: initial.frame.payload.documentVersion! }));
      const story = added.selection!.focus.story;
      const hostJson = colleague.openSourceDocx(bytes.slice(), { state: engine.encodeState() });
      const changed = await client.edit(intent(2, added.version, 'setSectionProperties', { section: first!, patch, expectVersion: added.frame!.payload.documentVersion! }));
      expect(changed.outcomes[0]?.status).toBe('applied');
      const document = colleague.partDocument(), key = kind === 'header' ? 'headers' : 'footers', references = `${kind}References` as const;
      const [id] = [...document.package[key]!.keys()];
      const relationships = new Map(document.package.relationships);
      relationships.delete(id!);
      expect(colleague.setPartDocument({ ...document, package: { ...document.package, [key]: new Map(), relationships, document: { ...document.package.document,
        sections: document.package.document.sections!.map(section => ({ ...section, properties: { ...section.properties, [references]: [] } })) } } }, [story])).toBe(true);
      const fromColleague = colleague.encodeStateAsUpdate(engine.encodeStateVector());
      colleague.applyUpdate(engine.encodeStateAsUpdate(colleague.encodeStateVector()));
      engine.applyUpdate(fromColleague);
      for (const save of [async () => (await client.save({ comments: [] })).bytes, () => colleague.save(bytes.slice(), hostJson, undefined, [], { full: false })]) {
        const files = unzipContainer(new Uint8Array(await save()));
        expect(new TextDecoder().decode(files['word/document.xml']!)).not.toContain(`w:${kind}Reference`);
        expect(Object.keys(files).filter(name => name.startsWith(`word/${kind}`))).toEqual([]);
      }
    } finally { colleague.destroy(); client.destroy(); }
  }, TIMEOUT);
}

test('a header reference that comes from a colleague without its header is not saved', async () => {
  const { client, engine } = await openWorker(PAGE_SETUP_SECTIONS);
  const colleague = await createResidentEngineSession(undefined, 8302);
  try {
    colleague.openSourceDocx(syntheticDocument(false, false, false, PAGE_SETUP_SECTIONS.bodyXml, PAGE_SETUP_SECTIONS.sectPr), { state: engine.encodeState() });
    const { paraId, properties } = colleague.paragraphs('body')[0]!, at = { paraId, offset: 0 };
    colleague.setParagraphAttrs({ story: 'body', start: at, end: at }, { other: { sectPr: {
      ...(properties.sectPr ?? properties._sectionProperties) as SectionProperties, headerReferences: [{ type: 'default', rId: 'rIdLost' }] } } });
    engine.applyUpdate(colleague.encodeStateAsUpdate(engine.encodeStateVector()));
    engine.markProjectionStories(['body']);
    expect(engine.paragraphs('body')[0]!.properties.sectPr).toMatchObject({ headerReferences: [{ rId: 'rIdLost' }] });
    const files = unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes));
    expect(new TextDecoder().decode(files['word/document.xml']!)).not.toContain('w:headerReference');
  } finally { colleague.destroy(); client.destroy(); }
}, TIMEOUT);

test('a header reference that comes from a colleague without its header is not saved when a comment has the body written again', async () => {
  const { sectPr } = PAGE_SETUP_SECTIONS, comments = commentXml(1);
  const bodyXml = `<w:p><w:pPr>${sectPr}</w:pPr>${commented(1, textRun('One'))}</w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>`;
  const { client, engine } = await openWorker({ bodyXml, sectPr, comments, headersFooters: true });
  const colleague = await createResidentEngineSession(undefined, 8302);
  try {
    colleague.loadState(engine.encodeState());
    const { paraId, properties } = colleague.paragraphs('body')[0]!, at = { paraId, offset: 0 };
    colleague.setParagraphAttrs({ story: 'body', start: at, end: at }, { other: { sectPr: {
      ...(properties.sectPr ?? properties._sectionProperties) as SectionProperties, pageWidth: 10000, headerReferences: [{ type: 'default', rId: 'rIdLost' }] } } });
    await client.applyRemoteUpdate(colleague.encodeStateAsUpdate(engine.encodeStateVector()));
    engine.markProjectionStories(['hf:rIdHeader']);
    const xml = savedDocumentXml((await client.save({ comments: await sourceComments(bodyXml, comments) })).bytes);
    expect(xml).toContain('w:w="10000"');
    expect(xml).not.toContain('w:headerReference');
  } finally { colleague.destroy(); client.destroy(); }
}, TIMEOUT);

test('a header reference inside a content control is not saved without its header when only a header is written', async () => {
  const { sectPr } = PAGE_SETUP_SECTIONS, lost = sectPr.replace('<w:sectPr>', '<w:sectPr><w:headerReference w:type="default" r:id="rIdLost"/>');
  const bodyXml = `<w:p><w:pPr>${sectPr}</w:pPr>${textRun('One')}</w:p><w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent><w:p><w:pPr>${lost}</w:pPr>${textRun('Inside')}</w:p></w:sdtContent></w:sdt><w:p>${textRun('Tail')}</w:p>`;
  const { client, engine } = await openWorker({ bodyXml, sectPr, headersFooters: true });
  const colleague = await createResidentEngineSession(undefined, 8302);
  try {
    colleague.loadState(engine.encodeState());
    const { paraId, properties } = colleague.paragraphs('body')[0]!, at = { paraId, offset: 0 };
    colleague.setParagraphAttrs({ story: 'body', start: at, end: at }, { other: { sectPr: {
      ...(properties.sectPr ?? properties._sectionProperties) as SectionProperties, headerReferences: [{ type: 'default', rId: 'rIdLost' }] } } });
    await client.applyRemoteUpdate(colleague.encodeStateAsUpdate(engine.encodeStateVector()));
    engine.markProjectionStories(['hf:rIdHeader']);
    const xml = savedDocumentXml((await client.save({ comments: [] })).bytes);
    expect(xml).toContain('Inside');
    expect(xml).not.toContain('rIdLost');
  } finally { colleague.destroy(); client.destroy(); }
}, TIMEOUT);

for (const source of ['bytes', 'parsed'] as const) test(`a header reference that came without its header inside a content control stays in the file: ${source}`, async () => {
  const { sectPr } = PAGE_SETUP_SECTIONS, broken = '<w:headerReference w:type="default" r:id="rIdBroken"/>';
  const bodyXml = `<w:p>${textRun('One')}</w:p><w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent><w:p><w:pPr>${sectPr.replace('<w:sectPr>', `<w:sectPr>${broken}`)}</w:pPr>${textRun('Inside')}</w:p></w:sdtContent></w:sdt><w:p>${textRun('Tail')}</w:p>`;
  const { client, engine } = await openWorker({ source, bodyXml, sectPr });
  try {
    const selection = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 3 };
    const edited = await client.edit(intent(1, 0, 'insertText', { text: 's', selection: { anchor: selection, focus: selection } } as never));
    expect(edited.outcomes[0]?.status).toBe('applied');
    const xml = savedDocumentXml((await client.save({ comments: [] })).bytes);
    expect(xml).toContain('Ones');
    expect(xml).toContain('rIdBroken');
  } finally { client.destroy(); }
}, TIMEOUT);

for (const [name, own] of Object.entries({
  'a numeric character in the id': '<w:headerReference w:type="default" r:id="rIdHeade&#114;"/>',
  'a slash and bracket in another attribute': '<w:headerReference xmlns:e="urn:e" e:label="a/>b" w:type="default" r:id="rIdHeader"></w:headerReference>',
})) test(`a valid header reference stays in the file as it was written: ${name}`, async () => {
  const sectPr = PAGE_SETUP_SECTIONS.sectPr.replace('<w:sectPr>', `<w:sectPr>${own}`);
  const { client } = await openWorker({ bodyXml: `<w:p>${textRun('One')}</w:p>`, sectPr, headersFooters: true });
  try {
    expect(savedDocumentXml((await client.save({ comments: [] })).bytes)).toContain(own);
  } finally { client.destroy(); }
}, TIMEOUT);

for (const source of ['bytes', 'parsed'] as const) test(`a save looks for lost header references without reading the body paragraphs: ${source}`, async () => {
  // With paragraph IDs in the file, the first save assigns none and the edits below stay current.
  let ids = 0;
  const bodyXml = PAGE_SETUP_SECTIONS.bodyXml.replace(/<w:p>/g, () => `<w:p w14:paraId="0000000${++ids}">`);
  const { client, engine } = await openWorker({ source, ...PAGE_SETUP_SECTIONS, bodyXml });
  try {
    const reads = spyOn(engine, 'paragraphs'), counts: number[] = [];
    const save = async () => {
      reads.mockClear();
      await client.save({ comments: [] });
      counts.push(reads.mock.calls.filter(([story]) => story === 'body').length);
    };
    await save();
    const [{ paraId } = { paraId: '' }] = engine.paragraphs('body').slice(-1);
    const selection = { story: 'body', paraId, offset: 4 };
    for (const [index, command] of (['insertText', 'paragraphBreak'] as const).entries()) {
      const payload = { ...(command === 'insertText' ? { text: 's' } : {}), selection: { anchor: selection, focus: selection } };
      expect((await client.edit(intent(index + 1, index, command, payload as never))).outcomes[0]).toMatchObject({ status: 'applied' });
      await save();
    }
    expect(counts).toEqual([0, 0, 0]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a document of one section is saved after a program changes its page setup', async () => {
  const { client, engine } = await openWorker();
  try {
    const applied = await client.edit(intent(1, 0, 'applyEdits', { request: { expectVersion: engine.proposalEngine.version(),
      steps: [{ op: 'setSectionProperties', section: 'final', properties: { pageWidth: 15000 } }] } } as never));
    expect(applied.outcomes[0]?.status).toBe('applied');
    const files = unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes));
    expect(new TextDecoder().decode(files['word/document.xml']!)).toContain('w:w="15000"');
  } finally { client.destroy(); }
}, TIMEOUT);

for (const patch of [{ titlePg: true }, { pageWidth: 10000 }]) test(`a new header removed after page setup leaves no reference in the file: ${Object.keys(patch)}`, async () => {
  const { client, engine, initial } = await openWorker(PAGE_SETUP_SECTIONS);
  try {
    const [first, second] = engine.paragraphs('body').map(({ paraId }) => paraId);
    let expectVersion = initial.frame.payload.documentVersion!;
    for (const [index, [command, payload]] of ([['ensurePart', { kind: 'header', section: second, page: 1 }], ['setSectionProperties', { section: first, patch }],
      ['removePart', { kind: 'header', section: second, page: 1 }]] as const).entries()) {
      const receipt = await client.edit(intent(index + 1, index, command, { ...payload, expectVersion } as never));
      expect(receipt.outcomes[0]?.status).toBe('applied');
      expectVersion = receipt.frame!.payload.documentVersion!;
    }
    expect(new TextDecoder().decode(unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes))['word/document.xml']!)).not.toContain('w:headerReference');
  } finally { client.destroy(); }
}, TIMEOUT);

for (const kind of ['header', 'footer'] as const) for (const clientId of [8300, 8302]) {
  test(`page setup by colleague ${clientId} at the same time as a first ${kind} is in both files, and so is the ${kind} the page shows`, async () => {
    const { client, engine, initial } = await openWorker(PAGE_SETUP_SECTIONS);
    const colleague = await createResidentEngineSession(undefined, clientId);
    try {
      const bytes = syntheticDocument(false, false, false, PAGE_SETUP_SECTIONS.bodyXml, PAGE_SETUP_SECTIONS.sectPr);
      const hostJson = colleague.openSourceDocx(bytes.slice(), { state: engine.encodeState() });
      const added = await client.edit(intent(1, 0, 'ensurePart', { kind, section: engine.paragraphs('body')[0]!.paraId, page: 0, expectVersion: initial.frame.payload.documentVersion! }));
      expect(added.outcomes[0]?.status).toBe('applied');
      const document = colleague.propertyDocument(), body = document.package.document;
      colleague.setPropertyDocument({ ...document, package: { ...document.package, document: { ...body,
        sections: body.sections!.map((section, index) => index ? section : { ...section, properties: { ...section.properties, pageWidth: 10000 } }) } } });
      const mine = engine.encodeStateAsUpdate(colleague.encodeStateVector());
      engine.applyUpdate(colleague.encodeStateAsUpdate(engine.encodeStateVector()));
      colleague.applyUpdate(mine);
      const shown = engine.sectionProperties().sections.map(({ properties }) => properties[`${kind}References`]?.length ?? 0);
      if (clientId < 8301) expect(shown).toEqual([1, 0, 0]);
      for (const save of [async () => (await client.save({ comments: [] })).bytes, () => colleague.save(bytes.slice(), hostJson, undefined, [], { full: false })]) {
        const marks = new TextDecoder().decode(unzipContainer(new Uint8Array(await save()))['word/document.xml']!).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g)!;
        expect(marks.map(mark => /w:w="(\d+)"/.exec(mark)?.[1])).toEqual(['10000', '12240', '12240']);
        expect(marks.map(mark => mark.split(`<w:${kind}Reference`).length - 1)).toEqual(shown);
      }
    } finally { colleague.destroy(); client.destroy(); }
  }, TIMEOUT);
}

for (const source of [undefined, 'bytes', 'parsed'] as const) test(`a header of an earlier section goes from the file with the page, also after a save, and comes back with undo: ${source ?? 'opened'}`, async () => {
  const { client, engine } = await openWorker({ source, ...PAGE_SETUP_SECTIONS });
  try {
    const target = { kind: 'header', section: engine.paragraphs('body')[1]!.paraId, page: 1 };
    let version = 0, seq = 0;
    const edit = async (command: string, payload: object = {}) => {
      const receipt = await client.edit(intent(++seq, version, command, payload as never));
      expect(receipt.outcomes[0]?.status).toBe('applied');
      version = receipt.version;
    };
    const named = async () => {
      const { files, marks } = await savedParts(client);
      return [files.length, ...marks.map(mark => mark.split('<w:headerReference').length - 1)];
    };
    await edit('ensurePart', { ...target, expectVersion: engine.proposalEngine.version() });
    await edit('insertText', { text: 'Kept' });
    expect(await named()).toEqual([1, 0, 1, 0]);
    await edit('removePart', { ...target, expectVersion: engine.proposalEngine.version() });
    expect(await named()).toEqual([0, 0, 0, 0]);
    await edit('undo');
    expect(await named()).toEqual([1, 0, 1, 0]);
  } finally { client.destroy(); }
}, TIMEOUT);

/** Commands to a page, each at the version the last one left. */
const commandsTo = (client: ResidentEngineWorkerClient, engine: ResidentEngineSession) => {
  let version = 0, seq = 0;
  return async (command: string, payload: object = {}) => {
    const receipt = await client.edit(intent(++seq, version, command, { ...payload, ...command.endsWith('Part') ? { expectVersion: engine.proposalEngine.version() } : {} } as never));
    expect([command, receipt.outcomes[0]?.status]).toEqual([command, 'applied']);
    version = receipt.version;
  };
};
const closedBy = (mark: string, ...texts: string[]) => texts.map(text => `<w:p><w:pPr>${mark}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`).join('');
const line = (...texts: string[]) => texts.map(text => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`).join('');

test('a header that two sections of the file name goes from both as on the page, comes back with undo, and a new one stands in its section alone', async () => {
  const reference = '<w:headerReference w:type="default" r:id="rIdHeader"/>';
  for (const from of [0, 1]) {
    const { client, engine } = await openWorker({ headersFooters: true, sectPr: '<w:sectPr/>', bodyXml: closedBy(`<w:sectPr>${reference}</w:sectPr>`, 'One', 'Two') + line('Tail') });
    try {
      const edit = commandsTo(client, engine), target = { kind: 'header', section: engine.paragraphs('body')[from]!.paraId, page: from };
      const named = async () => { const { marks, files } = await savedParts(client); return [marks.map(mark => mark.includes(reference)), files.includes('word/header.xml')]; };
      await edit('removePart', target);
      expect(engine.propertyDocument().package.document.sections!.flatMap(({ properties }) => properties.headerReferences ?? [])).toEqual([]);
      expect(await named()).toEqual([[false, false, false], false]);
      await edit('undo');
      expect(await named()).toEqual([[true, true, false], true]);
      await edit('redo');
      await edit('ensurePart', target);
      await edit('insertText', { text: 'Mine' });
      const { marks, files, text } = await savedParts(client);
      expect(marks.map(mark => mark.split('<w:headerReference').length - 1)).toEqual([0, 1, 2].map(index => Number(index === from)));
      expect(files.filter(name => name.startsWith('word/header')).map(name => text(name).replace(/<[^>]*>/g, '').trim())).toEqual(['Mine']);
    } finally { client.destroy(); }
  }
}, TIMEOUT);

test('a header is gone from a file whose sections a section break of the editor made', async () => {
  const before = await openWorker({ headersFooters: true, sectPr: '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr>', bodyXml: line('Start', 'Tail') });
  let bytes: Uint8Array;
  try {
    const at = { story: 'body', paraId: before.engine.paragraphs('body')[0]!.paraId, offset: 5 };
    await commandsTo(before.client, before.engine)('insertSectionBreak', { type: 'nextPage', selection: { anchor: at, focus: at } });
    bytes = new Uint8Array((await before.client.save({ comments: [] })).bytes);
  } finally { before.client.destroy(); }
  const engine = await createResidentEngineSession(undefined, 9400);
  try {
    const hostJson = engine.openSourceDocx(bytes.slice(), {});
    expect(engine.propertyDocument().package.document.sections!.map(({ properties }) => properties.headerReferences?.length)).toEqual([1, 1]);
    const document = engine.partDocument(), { document: body, headers } = document.package, strip = <T extends SectionProperties>(properties: T): T => ({ ...properties, headerReferences: [] });
    const [id] = [...headers!.keys()];
    expect(engine.setPartDocument({ ...document, package: { ...document.package, headers: new Map(), relationships: new Map([...document.package.relationships!].filter(([key]) => key !== id)),
      document: { ...body, sections: body.sections!.map(section => ({ ...section, properties: strip(section.properties) })), finalSectionProperties: strip(body.finalSectionProperties ?? {}) } } }, [engine.partStory(id!)])).toBe(true);
    const files = unzipContainer(new Uint8Array(await engine.save(bytes.slice(), hostJson, undefined, [], { full: false })));
    expect(new TextDecoder().decode(files['word/document.xml'])).not.toContain('headerReference');
    expect(Object.keys(files).filter(name => name.startsWith('word/header'))).toEqual([]);
  } finally { engine.destroy(); }
}, TIMEOUT);

test('a header made on the last page goes into no other section after a section break was deleted', async () => {
  const mark = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>';
  const { client, engine } = await openWorker({ sectPr: mark, bodyXml: line('Start') + closedBy(mark, 'One') + line('Middle') + closedBy(mark, 'Two') + line('Tail') });
  try {
    const edit = commandsTo(client, engine), [start, , middle] = engine.paragraphs('body').map(({ paraId }) => paraId);
    await edit('deleteBackward', { selection: { anchor: { story: 'body', paraId: start!, offset: 5 }, focus: { story: 'body', paraId: middle!, offset: 0 } } });
    await edit('ensurePart', { kind: 'header', section: engine.propertyDocument().package.document.sections![1]!.id, page: 1 });
    expect((await savedParts(client)).marks[0]).toBe(mark);
  } finally { client.destroy(); }
}, TIMEOUT);

test('page setup by a program, which lists no headers, takes none out of the file', async () => {
  const { client, engine } = await openWorker({ headersFooters: true });
  try {
    expect(engine.proposalEngine.applyEdits({ expectVersion: engine.proposalEngine.version(),
      steps: [{ op: 'setSectionProperties', section: 'final', properties: { pageWidth: 15000 } }] })).toMatchObject({ ok: true });
    const { marks, files } = await savedParts(client);
    expect(marks[0]).toContain('w:w="15000"');
    expect(marks[0]).toContain('r:id="rIdHeader"');
    expect(marks[0]).toContain('r:id="rIdFooter"');
    expect(files.sort()).toEqual(['word/footer.xml', 'word/header.xml']);
  } finally { client.destroy(); }
}, TIMEOUT);

for (const clientId of [8300, 8302]) {
  test(`a new header survives page setup by colleague ${clientId} at the same time, and undo removes it`, async () => {
    const bodyXml = '<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r></w:p>';
    const { client, engine } = await openWorker({ bodyXml });
    const colleague = await createResidentEngineSession(undefined, clientId);
    try {
      const broken = await client.edit(intent(1, 0, 'insertSectionBreak', { type: 'nextPage' }));
      colleague.openSourceDocx(syntheticDocument(false, false, false, bodyXml), { state: engine.encodeState() });
      const meet = () => {
        const [mine, theirs] = [engine.encodeStateAsUpdate(colleague.encodeStateVector()), colleague.encodeStateAsUpdate(engine.encodeStateVector())];
        engine.applyUpdate(theirs);
        colleague.applyUpdate(mine);
      };
      const setWidth = (pageWidth: number) => {
        const document = colleague.propertyDocument();
        const body = document.package.document;
        colleague.setPropertyDocument({ ...document, package: { ...document.package, document: { ...body,
          finalSectionProperties: { ...body.finalSectionProperties, pageWidth } } } });
      };
      const headers = (session: typeof engine) => session.sectionProperties().sections.map(({ properties }) => properties.headerReferences?.length ?? 0);
      const added = await client.edit(intent(2, broken.version, 'ensurePart', { kind: 'header', section: engine.paragraphs('body')[0]!.paraId, page: 0,
        expectVersion: broken.frame!.payload.documentVersion! }));
      expect(added.outcomes[0]?.status).toBe('applied');
      setWidth(10000);
      meet();
      expect(headers(engine)).toEqual([1, 0, 0]);
      expect(headers(colleague)).toEqual([1, 0, 0]);
      setWidth(11000);
      meet();
      expect(headers(engine)).toEqual([1, 0, 0]);
      expect(engine.undo()).toBe(true);
      meet();
      expect(headers(engine)).toEqual([0, 0, 0]);
      expect(headers(colleague)).toEqual([0, 0, 0]);
    } finally { colleague.destroy(); client.destroy(); }
  }, TIMEOUT);
}

test('worker section snapshots margins and tab stops use native versions and history', async () => {
  const { client, initial, engine, point } = await openWorker();
  try {
    const version = initial.frame.payload.documentVersion!;
    const read = await client.documentReadAt({ kind: 'sectionProperties' }, version);
    expect(read.status).toBe('ok');
    if (read.status !== 'ok') throw new Error('Section snapshot superseded');
    expect(read.value.sections.at(-1)).toMatchObject({ section: 'final' });
    const margins = await client.edit(intent(1, 0, 'setSectionMargins', {
      section: 'final', margins: { marginLeft: 2880, marginRight: 720 }, expectVersion: version,
    }));
    expect(margins.outcomes[0]?.status).toBe('applied');
    const retained = applyFrameDeltaOwned(applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame)), decodeFrameDelta(margins.frame!.payload.frame));
    expect(retained.displayList.pages[0]!.contentBounds!.x).toBeCloseTo(2880 / 15);
    expect((await client.documentReadAt({ kind: 'sectionProperties' }, version)).status).toBe('superseded');
    expect((await client.documentRead({ kind: 'sectionProperties' })).value.sections.at(-1))
      .toHaveProperty('properties.marginLeft', 2880);
    const tabs = await client.edit(intent(2, 1, 'setTabStops', {
      tabs: [{ position: 720, alignment: 'left' }, { position: 1440, alignment: 'right', leader: 'dot' }],
      expectVersion: margins.frame!.payload.documentVersion!,
    }));
    expect(tabs.outcomes[0]?.status).toBe('applied');
    const removed = await client.edit(intent(3, 2, 'removeTabStop', {
      positionTwips: 720, expectVersion: tabs.frame!.payload.documentVersion!,
    }));
    expect(removed.outcomes[0]?.status).toBe('applied');
    expect((await client.documentRead({ kind: 'sectionProperties' })).value.paragraphs[0]!.tabs)
      .toEqual([{ position: 1440, alignment: 'right', leader: 'dot' }]);
    expect((await client.edit(intent(4, 3, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect(engine.paragraphs('body')[0]!.properties.tabs).toHaveLength(2);
    const { parseDocx } = await import('../docx/parser');
    const saved = await parseDocx((await client.save({ comments: [] })).bytes);
    expect(saved.package.document.finalSectionProperties).toMatchObject({ marginLeft: 2880, marginRight: 720 });
    expect(saved.package.document.content[0]).toHaveProperty('formatting.tabs', [
      { position: 720, alignment: 'left' }, { position: 1440, alignment: 'right', leader: 'dot' },
    ]);
    expect(point.story).toBe('body');
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker ruler commands refuse stale invalid and unknown targets without changing versions', async () => {
  const { client, initial } = await openWorker();
  try {
    const expectVersion = initial.frame.payload.documentVersion!;
    expect((await client.edit(intent(1, 0, 'setSectionMargins', { section: 'missing', margins: { marginLeft: 720 }, expectVersion }))).outcomes[0])
      .toMatchObject({ status: 'refused', reason: 'unknown-section' });
    expect((await client.edit(intent(2, 0, 'setSectionMargins', { section: 'final', margins: { marginLeft: -1 }, expectVersion }))).outcomes[0])
      .toMatchObject({ status: 'refused', reason: 'invalid-margins' });
    const changed = await client.edit(intent(3, 0, 'setSectionMargins', { section: 'final', margins: { marginLeft: 1440 }, expectVersion }));
    expect(changed.outcomes[0]?.status).toBe('applied');
    expect((await client.edit(intent(4, 1, 'setTabStops', { tabs: [], expectVersion }))).outcomes[0])
      .toMatchObject({ status: 'refused', reason: 'stale-version' });
    const noop = await client.edit(intent(5, 1, 'setSectionMargins', {
      section: 'final', margins: { marginLeft: 1440 }, expectVersion: changed.frame!.payload.documentVersion!,
    }));
    expect(noop).toMatchObject({ version: 1, outcomes: [{ status: 'noop' }] });
    await client.edit(intent(6, 1, 'setReadOnly', { readOnly: true }));
    expect((await client.edit(intent(7, 1, 'setTabStops', { tabs: [], expectVersion: changed.frame!.payload.documentVersion! }))).outcomes[0])
      .toMatchObject({ status: 'refused', reason: 'read-only' });
  } finally { client.destroy(); }
}, TIMEOUT);

test('review_commands_own_comment_crud_and_versioned_snapshots', async () => {
  const { client, engine, point } = await openWorker();
  try {
    const range = { story: 'body', start: { paraId: point.paraId, offset: 0 }, end: { paraId: point.paraId, offset: 4 } };
    const version = engine.proposalEngine.version();
    const added = await client.edit(intent(1, 0, 'addComment', { ranges: [range], author: 'Ada', date: '2026-01-01', body: 'Before', expectVersion: version }));
    expect(added.outcomes[0]?.status).toBe('applied');
    const duplicate = await client.edit(intent(1, 0, 'addComment', { ranges: [range], author: 'Ada', date: '2026-01-01', body: 'Before', expectVersion: version }));
    expect(duplicate.outcomes).toEqual(added.outcomes);
    const read = await client.documentRead({ kind: 'reviewSnapshot' });
    const review = read.value!;
    expect(review.comments).toHaveLength(1);
    const id = review.comments[0].id;
    expect(review.comments[0].body).toBe('Before');
    expect(review.commentGeometry[id].length).toBeGreaterThan(0);
    await expect(client.proposal({ kind: 'removeComment', id })).rejects.toThrow('Legacy mutations');
    const updated = await client.edit(intent(2, 1, 'updateComment', { id, patch: { body: 'After', done: true }, expectVersion: read.version }));
    expect(updated.outcomes[0]?.status).toBe('applied');
    expect(await client.documentReadAt({ kind: 'reviewSnapshot' }, read.version)).toEqual({ status: 'superseded' });
    const current = await client.documentRead({ kind: 'reviewSnapshot' });
    expect(current.value!.comments[0]).toMatchObject({ body: 'After', done: true });
    const removed = await client.edit(intent(3, 2, 'removeComment', { id, expectVersion: current.version }));
    expect(removed.outcomes[0]?.status).toBe('applied');
    expect((await client.documentRead({ kind: 'reviewSnapshot' })).value).toMatchObject({ comments: [] });
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker native comment save retains the body and the same range ID across repeated saves', async () => {
  const { client, engine, point } = await openWorker({ bodyXml: '<w:p w14:paraId="00000001"><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>Seed</w:t></w:r></w:p>' });
  try {
    const range = { story: 'body', start: { paraId: point.paraId, offset: 0 }, end: { paraId: point.paraId, offset: 4 } };
    const added = await client.edit(intent(1, 0, 'addComment', { ranges: [range], author: 'A', date: '2026-01-01',
      body: 'Saved note', expectVersion: engine.proposalEngine.version() }));
    expect(added.outcomes[0]?.status).toBe('applied');
    const { parseDocx } = await import('../docx/parser');
    const { unzipContainer } = await import('../docx/wasm');
    let previous: number | undefined;
    for (let save = 0; save < 2; save++) {
      const bytes = (await client.save({ comments: [] })).bytes;
      const reopened = await parseDocx(bytes);
      const comments = reopened.package.document.comments!;
      expect(comments).toHaveLength(1);
      const id = comments[0]!.id;
      expect(JSON.stringify(comments[0]!.content)).toContain('Saved note');
      if (previous !== undefined) expect(id).toBe(previous);
      previous = id;
      const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(bytes))['word/document.xml']);
      expect(xml).toContain(`<w:commentRangeStart w:id="${id}"`);
      expect(xml).toContain(`<w:commentRangeEnd w:id="${id}"`);
      expect(xml).toContain('<w:highlight w:val="yellow"');
    }
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker save retains untouched source highlights across repeated saves', async () => {
  const { client } = await openWorker({ bodyXml: '<w:p w14:paraId="00000001"><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>Seed</w:t></w:r></w:p>' });
  try {
    const { unzipContainer } = await import('../docx/wasm');
    for (let save = 0; save < 2; save++) {
      const bytes = (await client.save({ comments: [] })).bytes;
      const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(bytes))['word/document.xml']);
      expect(xml).toContain('<w:highlight w:val="yellow"');
    }
  } finally { client.destroy(); }
}, TIMEOUT);

const SOURCE_COMMENT = {
  body: '<w:p w14:paraId="00000001"><w:commentRangeStart w:id="0"/><w:r><w:t>Seed</w:t></w:r><w:commentRangeEnd w:id="0"/>' +
    '<w:r><w:commentReference w:id="0"/></w:r></w:p><w:p w14:paraId="00000002"><w:r><w:t>Other</w:t></w:r></w:p>',
  comments: '<w:comment w:id="0" w:author="A" w:date="2026-01-01T00:00:00Z"><w:p><w:r><w:t>Parent</w:t></w:r></w:p></w:comment>',
};

async function savedWorkerDocumentXml(client: ResidentEngineWorkerClient): Promise<string> {
  const { unzipContainer } = await import('../docx/wasm');
  return new TextDecoder().decode(unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes))['word/document.xml']);
}

test('worker reply saves write the same comment range markers on every save', async () => {
  const { client, engine } = await openWorker({ bodyXml: SOURCE_COMMENT.body, commentsXml: SOURCE_COMMENT.comments });
  try {
    const [parent] = engine.listComments();
    if (!parent) throw new Error('Source comment unavailable');
    const other = engine.paragraphs('body')[1]!.paraId;
    const range = { story: 'body', start: { paraId: other, offset: 0 }, end: { paraId: other, offset: 5 } };
    const added = await client.edit(intent(1, 0, 'addComment', { ranges: [range], author: 'B', date: '2026-01-02', body: 'Reply', expectVersion: engine.proposalEngine.version() }));
    expect(added.outcomes[0]?.status).toBe('applied');
    const reply = engine.listComments().find(comment => comment.id !== parent.id)!.id;
    const linked = await client.edit(intent(2, 1, 'updateComment', { id: reply, patch: { parentId: parent.id }, expectVersion: engine.proposalEngine.version() }));
    expect(linked.outcomes[0]?.status).toBe('applied');
    expect(engine.listComments().find(comment => comment.id === reply)?.parentId).toBe(parent.id);
    const markers = async () => (await savedWorkerDocumentXml(client)).match(/<w:comment(?:RangeStart|RangeEnd|Reference)\b[^>]*\bw:id="\d+"/g);
    const first = await markers();
    expect(first?.length).toBeGreaterThan(0);
    expect(await markers()).toEqual(first);
    expect(await markers()).toEqual(first);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker comment saves keep command page and column breaks in commented paragraphs', async () => {
  const { client, engine, point } = await openWorker({
    bodyXml: '<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r></w:p><w:p w14:paraId="00000002"><w:r><w:t>Other</w:t></w:r></w:p>',
    prepare(engine) {
      engine.applyRawOps('body', [{ op: 'insertEmbed', index: 5, kind: 'columnBreak', payload: {} }]);
      return { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 0 };
    },
  });
  try {
    const breaks = async () => {
      const xml = await savedWorkerDocumentXml(client);
      return [/<w:br w:type="page"\/>/g, /<w:br w:type="column"\/>/g, /<w:commentRangeStart\b/g].map(pattern => xml.match(pattern)?.length ?? 0);
    };
    const inserted = await client.edit(intent(1, 0, 'insertPageBreak', { selection: { anchor: point, focus: point } }));
    expect(inserted.outcomes[0]?.status).toBe('applied');
    const [first, second] = engine.paragraphs('body').map(paragraph => paragraph.paraId);
    const ranges = [{ paraId: first!, end: 5 }, { paraId: second!, end: 6 }]
      .map(({ paraId, end }) => ({ story: 'body', start: { paraId, offset: 1 }, end: { paraId, offset: end } }));
    for (const [index, range] of ranges.entries()) {
      const added = await client.edit(intent(index + 2, index + 1, 'addComment', { ranges: [range], author: 'A', date: '2026-01-01',
        body: `Note ${index}`, expectVersion: engine.proposalEngine.version() }));
      expect(added.outcomes[0]?.status).toBe('applied');
    }
    expect(await breaks()).toEqual([1, 1, 2]);
    const id = engine.listComments()[0]!.id;
    const updated = await client.edit(intent(4, 3, 'updateComment', { id, patch: { body: 'Edited' }, expectVersion: engine.proposalEngine.version() }));
    expect(updated.outcomes[0]?.status).toBe('applied');
    expect(await breaks()).toEqual([1, 1, 2]);
  } finally { client.destroy(); }
}, TIMEOUT);

const RESOLVED_THREAD = {
  comments: '<w:comment w:id="0" w:author="A" w:date="2026-01-01T00:00:00Z"><w:p w14:paraId="0C000001"><w:r><w:t>Parent</w:t></w:r></w:p></w:comment>' +
    '<w:comment w:id="1" w:author="B" w:date="2026-01-02T00:00:00Z"><w:p w14:paraId="0C000002"><w:r><w:t>Reply</w:t></w:r></w:p></w:comment>',
  extended: '<w15:commentEx w15:paraId="0C000001" w15:done="1"/><w15:commentEx w15:paraId="0C000002" w15:paraIdParent="0C000001" w15:done="1"/>',
  bodies: [
    '<w:p w14:paraId="00000001"><w:commentRangeStart w:id="0"/><w:r><w:t>Seed</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>',
    '<w:p w14:paraId="00000001"><w:commentRangeStart w:id="0"/><w:commentRangeStart w:id="1"/><w:r><w:t>Seed</w:t></w:r><w:commentRangeEnd w:id="0"/>' +
      '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:commentReference w:id="1"/></w:r></w:p>',
  ],
};

test('worker saves an untouched resolved source thread with its reply', async () => {
  const { parseDocx } = await import('../docx/parser');
  for (const bodyXml of RESOLVED_THREAD.bodies) {
    const { client } = await openWorker({ bodyXml, commentsXml: RESOLVED_THREAD.comments, commentsExtendedXml: RESOLVED_THREAD.extended });
    try {
      const reopened = await parseDocx((await client.save({ comments: [] })).bytes);
      const comments = reopened.package.document.comments ?? [];
      const parent = comments.find(comment => JSON.stringify(comment.content).includes('Parent'));
      const reply = comments.find(comment => JSON.stringify(comment.content).includes('Reply'));
      expect(parent).toMatchObject({ id: 0, done: true });
      expect(reply).toMatchObject({ parentId: parent!.id });
    } finally { client.destroy(); }
  }
}, TIMEOUT);

test('worker comment acknowledgements carry the assigned id after an identity-assigning save', async () => {
  const { client, engine, point } = await openWorker();
  try {
    expect((await client.edit(intent(1, 0, 'paragraphBreak', {}))).outcomes[0]?.status).toBe('applied');
    await client.save({ comments: [] });
    const read = engine.proposalEngine.readParagraphs({ view: 'accepted' });
    const seed = read.ok ? read.paragraphs.find(paragraph => paragraph.text === 'Seed')!.paraId : point.paraId;
    const range = { story: 'body', start: { paraId: seed, offset: 0 }, end: { paraId: seed, offset: 4 } };
    const added = await client.edit(intent(2, 1, 'addComment', { ranges: [range], author: 'A', date: '2026-01-01', body: 'Note', expectVersion: engine.proposalEngine.version() }));
    expect(added.outcomes[0]?.status).toBe('applied');
    const comment = added.editState?.comment;
    const id = comment?.id;
    expect(comment?.seq).toBe(2);
    expect(typeof id).toBe('number');
    expect(comment!.comments.map(entry => [entry.id, entry.author])).toEqual([[id!, 'A']]);
    const { parseDocx } = await import('../docx/parser');
    const saved = await parseDocx((await client.save({ comments: [] })).bytes);
    expect(saved.package.document.comments?.map(entry => entry.id)).toContain(id);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker command saves without comments keep the incremental story projection', async () => {
  const { client } = await openWorker({ headersFooters: true });
  try {
    expect((await client.edit(intent(1, 0, 'insertText', { text: 'X' }))).outcomes[0]?.status).toBe('applied');
    const wrap = facadeModule.wrapOpenedEditSession;
    const read: string[] = [];
    const opened = spyOn(facadeModule, 'wrapOpenedEditSession').mockImplementation((...args) => {
      const result = wrap(...args);
      const paragraphIds = result.session.storyParagraphIds;
      result.session.storyParagraphIds = story => { read.push(story); return paragraphIds(story); };
      return result;
    });
    const project = spyOn(projectionModule, 'yrsToDocument');
    try {
      await client.save({ comments: [] });
      const selected = project.mock.calls[0]?.[2]?.storyIds;
      expect(selected).toEqual(new Set(['body']));
      expect(read).toContain('body');
      expect(read.filter(story => !selected?.has(story))).toEqual([]);
    } finally {
      project.mockRestore();
      opened.mockRestore();
    }
  } finally { client.destroy(); }
}, TIMEOUT);

test('review_commands_order_proposals_preview_withdrawal_and_revision_resolution', async () => {
  const { client, engine, point } = await openWorker();
  try {
    const ids = await client.documentRead({ kind: 'paragraphIdentities' });
    const paragraph = ids.value.paragraphs[0]!.session!;
    const proposed = await client.edit(intent(1, 0, 'propose', { expectVersion: ids.version, proposals: [{ id: 'one', op: 'replaceText', paragraph, search: 'Seed', replaceWith: 'Bud', suggest: { author: 'Ada', date: '2026-01-01' } }] }));
    expect(proposed.outcomes[0]?.status).toBe('applied');
    const read = await client.documentRead({ kind: 'reviewSnapshot' });
    const review = read.value!;
    expect(review.proposals.proposals).toHaveLength(1);
    expect(review.proposalHighlights.one.length).toBeGreaterThan(0);
    const decided = await client.edit(intent(2, 1, 'setProposalStates', { expectVersion: read.version, expectPreviewVersion: review.proposals.previewVersion, changes: [{ id: 'one', state: 'accepted' }] }));
    expect(decided.outcomes[0]?.status).toBe('applied');
    expect(engine.proposalEngine.version()).toBe(read.version);
    expect((await client.documentReadAt({ kind: 'reviewSnapshot', expectPreviewVersion: review.previewVersion }, read.version))).toMatchObject({ status: 'ok', value: null });
    expect((await client.documentRead({ kind: 'reviewSnapshot' })).value?.previewVersion).toBe(review.previewVersion + 1);
    const frame = applyFrameDeltaOwned(null, decodeFrameDelta((await client.requestFullFrame()).frame!.payload.frame));
    expect(frameText(frame)).toBe('Bud');
    const withdrawn = await client.edit(intent(3, 2, 'withdrawProposals', { expectVersion: read.version, ids: ['one'] }));
    expect(withdrawn.outcomes[0]?.status).toBe('applied');
    expect(engine.paragraphs('body')[0]?.text).toBe('Bud');
    const inserted = await client.edit(intent(4, 3, 'insertText', { text: '!', selection: { anchor: { ...point, offset: 0 }, focus: { ...point, offset: 0 } }, suggesting: { name: 'Ada', date: '2026-01-01' } }));
    expect(inserted.outcomes[0]?.status).toBe('applied');
    const revision = engine.geometryReader.listRevisions()[0]!.revisionId;
    expect((await client.documentRead({ kind: 'reviewSnapshot' })).value!.revisionGeometry[revision].length).toBeGreaterThan(0);
    const rejected = await client.edit(intent(5, 4, 'rejectRevision', { revisionId: revision, expectVersion: engine.proposalEngine.version() }));
    expect(rejected.outcomes[0]?.status).toBe('applied');
    expect(engine.paragraphs('body')[0]?.text).toBe('Bud');
  } finally { client.destroy(); }
}, TIMEOUT);

test('what is suggested for a whole line stands at its last letter, in the text and on the first page of a repeated header', async () => {
  const who = (id: number) => `w:id="${id}" w:author="Ada" w:date="2026-01-01T00:00:00Z"`;
  const line = (words: string, look = '') => `<w:p><w:pPr>${look}</w:pPr><w:r><w:t>${words}</w:t></w:r></w:p>`;
  const lines = (first: number, words: string) => [
    `<w:ind w:left="720"/><w:pPrChange ${who(first)}><w:pPr/></w:pPrChange>`, `<w:rPr><w:ins ${who(first + 1)}/></w:rPr>`, `<w:rPr><w:del ${who(first + 2)}/></w:rPr>`,
  ].map(look => line(words, look)).join('') + line(words);
  const { client } = await openWorker({
    headersFooters: true, headerXml: `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${lines(10, 'Head')}</w:hdr>`,
    bodyXml: `${lines(1, 'Text')}${line('many words in a line of two rows '.repeat(5), `<w:ind w:left="0"/><w:pPrChange ${who(4)}><w:pPr/></w:pPrChange>`)}${line('Next', '<w:pageBreakBefore/>')}`,
  });
  try {
    const { revisions, revisionGeometry } = (await client.documentRead({ kind: 'reviewSnapshot' })).value!;
    const places = Object.fromEntries(revisions.map(({ revisionId }) => [revisionId, revisionGeometry[revisionId]!]));
    expect(Object.keys(places).sort()).toEqual(['1', '10', '11', '12', '2', '3', '4']);
    for (const [id, [place, ...more]] of Object.entries(places)) {
      expect({ id, more, page: place?.pageIndex, letter: !!place && place.height > 0 && place.width > 0 && place.width < 12 }).toEqual({ id, more: [], page: 0, letter: true });
    }
    const [first, second, third, long] = ['1', '2', '3', '4'].map(id => places[id]![0]!);
    const row = second!.y - first!.y;
    expect(third!.y - second!.y).toBeCloseTo(row, 0);
    expect(long!.y).toBeGreaterThan(third!.y + 2.5 * row);
  } finally { client.destroy(); }
}, TIMEOUT);

function standalonePreviewLayoutBuilder() {
  const source = readFileSync(`${import.meta.dir}/residentEngineWorker.ts`, 'utf8');
  const declaration = source.match(/^function buildPreviewLayoutInput\([\s\S]*?^\}/m)![0];
  const body = new Bun.Transpiler({ loader: 'ts' }).transformSync(declaration);
  expect(body).toMatch(/function buildPreviewLayoutInput\(\s*\w+\s*,\s*\w+\s*,\s*\w+\s*\)/);
  return new Function(`"use strict";\n${body}\nreturn buildPreviewLayoutInput;`)() as
    (source: string, layoutWithRegions: boolean, preview: ReturnType<typeof proposalRevisionPreview>) => string;
}

test('worker reuses layout input until the proposal preview changes', async () => {
  const build = standalonePreviewLayoutBuilder();
  const bodyXml = '<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r></w:p>' +
    '<w:p w14:paraId="00000002"><w:r><w:t>End</w:t></w:r></w:p>';
  const { client, engine, init } = await openWorker({ bodyXml });
  const layouts = spyOn(engine, 'layoutDocumentWithRegionsAfterEdit');
  const stringify = spyOn(JSON, 'stringify');
  const rewrites = (input: string) => stringify.mock.results.filter(result => result.type === 'return' && result.value === input).length;
  try {
    const first = await client.edit(intent(1, 0, 'insertText', { text: '!' }));
    expect(first.outcomes[0]?.status).toBe('applied');
    const second = await client.edit(intent(2, first.version, 'insertText', { text: '?' }));
    expect(second.outcomes[0]?.status).toBe('applied');
    const ids = await client.documentRead({ kind: 'paragraphIdentities' });
    const proposed = await client.edit(intent(3, second.version, 'propose', { expectVersion: ids.version, proposals: [{
      id: 'one', op: 'replaceText', paragraph: ids.value.paragraphs[0]!.session!, search: 'Seed', replaceWith: 'Bud',
      suggest: { author: 'Ada', date: '2026-01-01' },
    }] }));
    expect(proposed.outcomes[0]?.status).toBe('applied');
    const input = layouts.mock.calls[0]![0];
    expect(layouts.mock.calls).toEqual([[input], [input], [input]]);
    expect(rewrites(input)).toBe(1);
    expect(input).toBe(build(init.layoutInput, true, undefined));

    const review = await client.documentRead({ kind: 'reviewSnapshot' });
    const decided = await client.edit(intent(4, proposed.version, 'setProposalStates', {
      expectVersion: review.version, expectPreviewVersion: review.value!.proposals.previewVersion,
      changes: [{ id: 'one', state: 'accepted' }],
    }));
    expect(decided.outcomes[0]?.status).toBe('applied');
    expect(layouts.mock.calls).toHaveLength(4);
    const previewedInput = layouts.mock.calls[3]![0];
    expect(previewedInput).not.toBe(input);
    expect(rewrites(previewedInput)).toBe(1);

    const snapshot = (await client.documentRead({ kind: 'reviewSnapshot' })).value!.proposals;
    const preview = proposalRevisionPreview(snapshot);
    expect(preview).toBeDefined();
    const source = JSON.parse(init.layoutInput);
    const request = { ...source, renderEnv: { ...source.renderEnv, revisionPreview: preview } };
    expect(JSON.parse(previewedInput)).toEqual(request);

    const end = { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[1]!.paraId, offset: 3 };
    const typed = await client.edit(intent(5, decided.version, 'insertText', { text: '!', selection: { anchor: end, focus: end } }));
    expect(typed.outcomes[0]?.status).toBe('applied');
    expect(layouts.mock.calls.slice(4)).toEqual([[previewedInput]]);
    expect(rewrites(previewedInput)).toBe(1);
    expect(previewedInput).toBe(build(init.layoutInput, true, preview));

    const cold = await createResidentEngineSession();
    try {
      const font = init.fonts[0];
      if (!(font instanceof Uint8Array)) throw new Error('Expected layout font bytes');
      const measurement = { ...request.measurement, fontChains: { 'liberation sans|0|0': [cold.registerFont(font)] } };
      cold.loadState(engine.encodeState());
      const expected = cold.layoutDocumentWithRegionsRetainedJson(JSON.stringify({ ...request, measurement }));
      expect(JSON.parse(engine.retainedLayoutJson())).toEqual(JSON.parse(expected));
    } finally { cold.destroy(); }

    const environment = { themeColors: { accent1: 'FF0000' }, showHiddenText: true };
    const updated = await client.edit(intent(6, typed.version, 'setRenderEnvironment', environment));
    expect(updated.outcomes[0]?.status).toBe('noop');
    expect(layouts.mock.calls).toHaveLength(6);
    const updatedRequest = { ...source, renderEnv: { ...source.renderEnv, ...environment } };
    expect(layouts.mock.calls[5]![0]).toBe(build(JSON.stringify(updatedRequest), true, preview));
    expect(JSON.parse(layouts.mock.calls[5]![0])).toEqual({
      ...updatedRequest, renderEnv: { ...updatedRequest.renderEnv, revisionPreview: preview },
    });

    const current = await client.documentRead({ kind: 'reviewSnapshot' });
    const cleared = await client.edit(intent(7, updated.version, 'setProposalStates', {
      expectVersion: current.version, expectPreviewVersion: current.value!.proposals.previewVersion,
      changes: [{ id: 'one', state: 'proposed' }],
    }));
    expect(cleared.outcomes[0]?.status).toBe('applied');
    expect(layouts.mock.calls).toHaveLength(7);
    expect(layouts.mock.calls[6]![0]).toBe(build(JSON.stringify(updatedRequest), true, undefined));
    expect(JSON.parse(layouts.mock.calls[6]![0])).toEqual(updatedRequest);
  } finally {
    stringify.mockRestore();
    layouts.mockRestore();
    client.destroy();
  }
}, TIMEOUT);

test('identity assigning save presents its native version before version checked reads', async () => {
  const { client, engine, point } = await openWorker();
  const frames: DocxCommandFrame[] = [];
  const unsubscribe = client.onFrame((frame) => { frames.push(frame); });
  try {
    const broken = await client.edit(intent(1, 0, 'paragraphBreak', {}));
    expect(broken.outcomes[0]?.status).toBe('applied');
    const saved = await client.save({ comments: [] });
    expect(saved.version).not.toBe(broken.frame!.payload.documentVersion);
    expect(saved.version).toBe(engine.proposalEngine.version());
    expect(frames.map((frame) => frame.payload.documentVersion)).toEqual([saved.version]);
    const frameEpoch = frames[0]!.revision;
    expect(await client.documentReadAt({ kind: 'reviewSnapshot' }, saved.version)).toMatchObject({
      status: 'ok', version: saved.version, value: { version: saved.version, frameEpoch },
    });
    const range = { story: 'body', start: { paraId: point.paraId, offset: 0 }, end: { paraId: point.paraId, offset: 4 } };
    expect(await client.documentReadAt({ kind: 'rangeHighlights', ranges: [range], expectVersion: saved.version }, saved.version))
      .toMatchObject({ status: 'ok', value: { version: saved.version, frameEpoch } });
    const commented = await client.edit(intent(2, 1, 'addComment', {
      ranges: [range], author: 'Ada', date: '2026-01-01', body: 'Saved', expectVersion: saved.version,
    }));
    expect(commented.outcomes[0]?.status).toBe('applied');
  } finally {
    unsubscribe();
    client.destroy();
  }
}, TIMEOUT);

test('save that assigns no identities keeps its version frame and layout', async () => {
  const { client, engine } = await openWorker();
  const frames: DocxCommandFrame[] = [];
  const unsubscribe = client.onFrame((frame) => { frames.push(frame); });
  const layouts = spyOn(engine, 'layoutDocumentWithRegionsRetained');
  try {
    expect((await client.edit(intent(1, 0, 'paragraphBreak', {}))).outcomes[0]?.status).toBe('applied');
    const first = await client.save({ comments: [] });
    const published = frames.length;
    const laidOut = layouts.mock.calls.length;
    const parts = await client.documentReadAt({ kind: 'partSnapshot' }, first.version);
    const second = await client.save({ comments: [] });
    expect(second.version).toBe(first.version);
    expect(frames).toHaveLength(published);
    expect(layouts).toHaveBeenCalledTimes(laidOut);
    expect(await client.documentReadAt({ kind: 'partSnapshot' }, second.version)).toEqual(parts);
  } finally {
    layouts.mockRestore();
    unsubscribe();
    client.destroy();
  }
}, TIMEOUT);

test('toolbar_metadata_and_insertion_commands_are_versioned_worker_services', async () => {
  const { client, engine, point } = await openWorker();
  try {
    const metadata = await client.documentRead({ kind: 'toolbarMetadata' });
    expect(metadata.value).toMatchObject({ styles: [], fontFamilies: expect.any(Array) });
    const selected = { anchor: { ...point, offset: 0 }, focus: { ...point, offset: 4 } };
    const format = await client.edit(intent(1, 0, 'formatSelection', { selection: selected, delta: { bold: true, fontSize: 14 } }));
    expect(format.outcomes[0]?.status).toBe('applied');
    expect(format.editState?.toolbar).toMatchObject({ bold: true, fontSize: 28 });
    const list = await client.edit(intent(2, 1, 'toggleList', { kind: 'numbered' }));
    expect(list.outcomes[0]?.status).toBe('applied');
    expect(list.editState?.toolbar?.paragraphProperties.numPr).toMatchObject({ numId: 2, ilvl: 0 });
    expect(createdListKey(engine.paragraphs('body')[0]!.properties)).toBeDefined();
    const listedText = frameText(applyFrameDeltaOwned(null, decodeFrameDelta((await client.requestFullFrame()).frame!.payload.frame)));
    const table = await client.edit(intent(3, 2, 'insertTable', { selection: { anchor: point, focus: point }, rows: 2, columns: 2 }));
    expect(table.outcomes[0]?.status).toBe('applied');
    expect(table.editState?.tableContext).toMatchObject({ rowCount: 2, columnCount: 2 });
    expect(table.selection?.focus.story).toMatch(/:t\d+:r0c0~\d+$/);
    expect(engine.geometryReader.storyIds().length).toBe(5);
    expect(await client.documentReadAt({ kind: 'toolbarMetadata' }, metadata.version)).toEqual({ status: 'superseded' });
    const undone = await client.edit(intent(4, 3, 'undo', {}));
    expect(undone.outcomes[0]?.status).toBe('applied');
    expect(undone).toMatchObject({ version: 4, selection: { focus: { story: 'body' } }, editState: { canRedo: true } });
    expect((await client.edit(intent(4, 3, 'undo', {}))).outcomes).toEqual(undone.outcomes);
    expect(engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['Seed']);
    expect(engine.geometryReader.storyIds()).toEqual(['body']);
    expect(frameText(applyFrameDeltaOwned(null, decodeFrameDelta((await client.requestFullFrame()).frame!.payload.frame)))).toBe(listedText);
    const staleCell = await client.edit(intent(5, 4, 'insertText', { text: '?', selection: table.selection! }));
    expect(staleCell).toMatchObject({ version: 4, outcomes: [{ status: 'refused', reason: 'stale-anchor' }] });
    const redone = await client.edit(intent(6, 4, 'redo', {}));
    expect(redone.outcomes[0]?.status).toBe('applied');
    expect(engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['Seed', '']);
    expect(engine.geometryReader.storyIds().length).toBe(5);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker frames publish selection and distinct stable image handles', async () => {
  const { client, initial, point } = await openWorker({ objects: true });
  try {
    const geometry = initial.frame.payload.geometry!;
    expect(geometry).toMatchObject({ version: initial.frame.payload.documentVersion, frameEpoch: initial.frame.revision });
    const images = geometry.objects.filter(object => object.kind === 'image');
    expect(images).toHaveLength(2);
    expect(new Set(images.map(object => object.handle)).size).toBe(2);
    expect(images.every(object => object.rects.length > 0)).toBe(true);
    const selected = await editWithFrame(client, intent(1, 0, 'select', { selection: {
      anchor: { ...point, offset: 0 }, focus: { ...point, offset: 1 },
    } }));
    expect(selected.frame!.payload.geometryKept).toBe(true);
    expect(selected.frame!.payload.selectionRects?.length).toBeGreaterThan(0);
    const typed = await client.edit(intent(2, 0, 'insertText', {
      text: '+', selection: { anchor: { ...point, offset: 0 }, focus: { ...point, offset: 0 } },
    }));
    expect(typed.frame!.payload.geometry!.objects.filter(object => object.kind === 'image').map(object => object.handle))
      .toEqual(images.map(object => object.handle));
  } finally { client.destroy(); }
}, TIMEOUT);

function pictureFlags(ack: { frame?: DocxCommandAck['frame'] }): Array<[string, boolean | undefined]> {
  return ack.frame!.payload.geometry!.objects.filter(object => object.kind === 'image').map(object => [object.handle, object.selected]);
}

const positionPicture = { src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', width: 24, height: 12 };

type PositionReader = ResidentEngineSession & { positionSegments: ResidentEngineSession['paragraphSegments'] };

const PLACED: Array<[string, Record<string, unknown>, object]> = [
  ['wrapType', { wrapType: 'behind' }, { floating: true, behindText: true }],
  ['wrap', { wrap: 'behind' }, { floating: true, behindText: true }],
  ['displayMode', { displayMode: 'float' }, { floating: true, behindText: false }],
  ['position', { position: { behindDoc: true } }, { floating: true, behindText: true }],
  ['transform', { transform: 'rotate(15deg)' }, { floating: false, rotation: 15 }],
  ['noChangeAspect', { noChangeAspect: true }, { floating: false, noChangeAspect: true }],
];
test.each(PLACED)('a position read keeps %s, the one field that places a picture', async (_, field, placed) => {
  const { imagePlacement } = await import('./residentObjectGeometry');
  const { client, engine } = await openWorker({ prepare: engine => {
    engine.applyRawOps('body', [{ op: 'insertEmbed', index: 1, kind: 'image', payload: { ...positionPicture, ...field } }]);
    return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 1 };
  } });
  try {
    const payload = (read: ResidentEngineSession['paragraphSegments']) => read('body', [0])[0]!
      .flatMap(segment => segment.kind === 'embed' && segment.embedKind === 'image' ? [segment.payload] : [])[0]!;
    const position = payload((engine as PositionReader).positionSegments);
    expect(position).toEqual(field);
    expect(imagePlacement(position)).toEqual(placed as ReturnType<typeof imagePlacement>);
    expect(imagePlacement(position)).toEqual(imagePlacement(payload(engine.paragraphSegments)));
  } finally { client.destroy(); }
}, TIMEOUT);

test.each([1, 10])('typing beside %i copies of a picture reads positions without its data URL', async count => {
  const { client, engine } = await openWorker({ prepare: engine => {
    engine.applyRawOps('body', Array.from({ length: count }, (_, index) => ({
      op: 'insertEmbed' as const, index: index + 1, kind: 'image', payload: positionPicture,
    })));
    return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 1 };
  } });
  const full = spyOn(EngineEditSession.prototype, 'story_segment_units');
  const geometry = spyOn(EngineEditSession.prototype, 'resident_geometry_json');
  try {
    const typed = await editWithFrame(client, intent(1, 0, 'insertText', { text: 'x' }));
    expect(typed.outcomes[0]?.status).toBe('applied');
    expect(pictureFlags(typed)).toHaveLength(count);
    const reads = [...full.mock.results, ...geometry.mock.results].map(result => String(result.value));
    for (const json of reads) expect(json).not.toContain(positionPicture.src);
    expect(reads.some(json => json.split('"embedKind":"image"').length === count + 1)).toBe(true);
    expect(JSON.stringify(engine.paragraphSegments('body', [0])).split(positionPicture.src)).toHaveLength(count + 1);
  } finally { full.mockRestore(); geometry.mockRestore(); client.destroy(); }
}, TIMEOUT);

test.each([
  ['answers with rectangles', (read: () => string) => read()],
  ['refuses', (): string => { throw new Error('unsupported geometry projection'); }],
])('an older engine that %s to a position read is asked for the full paragraphs', async (_, older) => {
  const { positionSegments } = await import('./residentPositionSegments');
  const { client, engine } = await openWorker({ prepare: engine => {
    engine.applyRawOps('body', [{ op: 'insertEmbed', index: 1, kind: 'image', payload: positionPicture }]);
    return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 1 };
  } });
  const read = EngineEditSession.prototype.resident_geometry_json;
  const asked: number[][] = [];
  const geometry = spyOn(EngineEditSession.prototype, 'resident_geometry_json')
    .mockImplementation(function (this: EngineEditSession, story: string, request: string) {
      const { positionUnits, ...known } = JSON.parse(request) as { positionUnits?: number[] };
      const answer = () => read.call(this, story, JSON.stringify(known));
      if (!positionUnits) return answer();
      asked.push(positionUnits);
      return older(answer);
    });
  try {
    expect(positionSegments(engine, 'body', [0])).toEqual(engine.paragraphSegments('body', [0]));
    const typed = await editWithFrame(client, intent(1, 0, 'insertText', { text: 'x' }));
    expect(typed.outcomes[0]?.status).toBe('applied');
    expect(pictureFlags(typed)).toHaveLength(1);
    expect(asked.length).toBeGreaterThan(1);
  } finally { geometry.mockRestore(); client.destroy(); }
}, TIMEOUT);

test('a position read that ends the engine asks it for nothing more', async () => {
  const { positionSegments } = await import('./residentPositionSegments');
  const trap = new WebAssembly.RuntimeError('unreachable');
  const engine = {
    positionSegments: () => { throw trap; },
    paragraphSegments: () => { throw new Error('asked again'); },
  };
  expect(() => positionSegments(engine, 'body', [0])).toThrow(trap);
});

test('picture positions match full segments in the body, a cell, a header and a text box', async () => {
  const { readResidentFrameGeometry } = await import('./residentObjectGeometry');
  const shapeJson = JSON.stringify({ shapeType: 'textBox', size: { width: 914400, height: 457200 },
    textBody: { content: [{ type: 'paragraph', content: [{ type: 'run', content: [{ type: 'drawing',
      image: { src: positionPicture.src, size: { width: 228600, height: 114300 } },
    }] }] }] } });
  const { client, engine, initial, point } = await openWorker({ headersFooters: true,
    bodyXml: '<w:p><w:r><w:t>Seed</w:t></w:r></w:p>' + OUTER_TABLE, prepare: engine => {
      engine.applyRawOps('body', [
        { op: 'insertEmbed', index: 1, kind: 'image', payload: { ...positionPicture, noChangeAspect: true, transform: 'rotate(15deg)' } },
        { op: 'insertEmbed', index: 2, kind: 'image', payload: { ...positionPicture, displayMode: 'float', wrapType: 'behind',
          position: { behindDoc: true, horizontal: { relativeTo: 'margin', posOffset: 0 }, vertical: { relativeTo: 'margin', posOffset: 0 } } } },
        { op: 'insertEmbed', index: 3, kind: 'image', payload: { ...positionPicture, cropLeft: 12000 } },
        { op: 'insertEmbed', index: 4, kind: 'image', payload: { ...positionPicture, hlinkHref: 'https://example.com/picture' } },
        { op: 'insertEmbed', index: 5, kind: 'shape', payload: { shapeJson } },
      ]);
      for (const story of ['body:t0:r0c0', 'hf:rIdHeader']) {
        engine.applyRawOps(story, [{ op: 'insertEmbed', index: 1, kind: 'image', payload: positionPicture }]);
      }
      return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 1 };
    } });
  const geometry = spyOn(EngineEditSession.prototype, 'resident_geometry_json');
  try {
    const frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
    const selection = { anchor: point, focus: { ...point, offset: 2 } };
    const projected = await readResidentFrameGeometry(engine, frame, selection, 1);
    const reads = geometry.mock.results.map(result => String(result.value));
    expect(reads.some(json => json.includes('"embedKind":"shape"'))).toBe(true);
    for (const json of reads) expect(json).not.toContain(positionPicture.src);
    expect(frame.displayList.pages.flatMap(page => page.primitives.filter(primitive => primitive.kind === 'image'))).toHaveLength(6);
    const images = projected.objects.filter(object => object.kind === 'image');
    expect(images.filter(object => object.story === 'body')).toHaveLength(4);
    expect(images.some(object => object.story === 'body:t0:r0c0' && object.nested)).toBe(true);
    expect(images.some(object => object.story === 'hf:rIdHeader')).toBe(true);
    Object.assign(engine, { positionSegments: engine.paragraphSegments });
    expect(projected).toEqual(await readResidentFrameGeometry(engine, frame, selection, 1));
  } finally { geometry.mockRestore(); client.destroy(); }
}, TIMEOUT);

test('picture selection, copy, replacement, history and peer updates retain full sources', async () => {
  const { client, engine, initial } = await openWorker({ prepare: engine => {
    engine.applyRawOps('body', [{ op: 'insertEmbed', index: 1, kind: 'image', payload: positionPicture }]);
    return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 0 };
  } });
  const remote = await createYrsSession({ clientId: 8322 });
  try {
    const handle = pictureFlags(initial)[0]![0];
    const selected = await editWithFrame(client, intent(1, 0, 'select', { object: {
      handle, expectVersion: initial.frame.payload.documentVersion!,
    } }));
    expect(pictureFlags(selected)).toEqual([[handle, true]]);
    const selection = selected.selection!;
    const properties = await client.documentRead({ kind: 'properties', target: { kind: 'objectSelection', selection } });
    expect(properties.value).toMatchObject({ kind: 'object', properties: positionPicture });
    const copied = await client.documentRead({ kind: 'clipboardSlice', selection });
    expect(copied.value.fragment?.paragraphs[0]?.inlines).toMatchObject([{ image: positionPicture }]);
    const sources = () => engine.paragraphSegments('body', [0])[0]!.flatMap(segment =>
      segment.kind === 'embed' && segment.embedKind === 'image' ? [segment.payload.src] : []);
    const replacement = { ...positionPicture, src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==' };
    const replaced = await client.edit(intent(2, selected.version, 'insertImage', { image: replacement }));
    expect(sources()).toEqual([replacement.src]);
    const undone = await client.edit(intent(3, replaced.version, 'undo', {}));
    expect(sources()).toEqual([positionPicture.src]);
    await client.edit(intent(4, undone.version, 'redo', {}));
    expect(sources()).toEqual([replacement.src]);
    remote.loadState(engine.encodeState());
    remote.applyRawOps('body', [{ op: 'setEmbedAttr', index: 1, key: 'src', value: positionPicture.src }]);
    await client.applyRemoteUpdate(remote.encodeStateAsUpdate(engine.encodeStateVector()));
    expect(sources()).toEqual([positionPicture.src]);
  } finally { remote.destroy(); client.destroy(); }
}, TIMEOUT);

test('a click on a picture reads fresh frame geometry that flags it under its stable handle', async () => {
  const { client, initial, point } = await openWorker({ objects: true });
  try {
    const [first, second] = pictureFlags(initial).map(([handle]) => handle);
    const caret = await editWithFrame(client, intent(1, 0, 'select', { selection: {
      anchor: { ...point, offset: 0 }, focus: { ...point, offset: 0 },
    } }));
    expect(caret.frame!.payload.geometryKept).toBe(true);
    const clicked = await editWithFrame(client, intent(2, 0, 'select', { object: {
      handle: second!, expectVersion: initial.frame.payload.documentVersion!,
    } }));
    expect(clicked.frame!.payload.geometryKept).toBeUndefined();
    expect(pictureFlags(clicked)).toEqual([[first!, undefined], [second!, true]]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('keyboard steps onto and past a picture read fresh frame geometry with its flag under its stable handle', async () => {
  const { client, initial, point } = await openWorker({ objects: true });
  try {
    const [first, second] = pictureFlags(initial).map(([handle]) => handle);
    const caret = await editWithFrame(client, intent(1, 0, 'select', { selection: {
      anchor: { ...point, offset: 1 }, focus: { ...point, offset: 1 },
    } }));
    expect(caret.frame!.payload.geometryKept).toBe(true);
    const onto = await editWithFrame(client, intent(2, 0, 'navigate', { unit: 'character', direction: 'forward', extend: true }));
    expect(onto.selection).toMatchObject({ anchor: { offset: 1 }, focus: { offset: 2 } });
    expect(onto.frame!.payload.geometryKept).toBeUndefined();
    expect(pictureFlags(onto)).toEqual([[first!, true], [second!, undefined]]);
    const past = await editWithFrame(client, intent(3, 0, 'navigate', { unit: 'character', direction: 'forward', extend: true }));
    expect(past.selection).toMatchObject({ anchor: { offset: 1 }, focus: { offset: 3 } });
    expect(past.frame!.payload.geometryKept).toBeUndefined();
    expect(pictureFlags(past)).toEqual([[first!, undefined], [second!, undefined]]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a range containing a picture flags no picture, so it keeps frame geometry unless it leaves a selected picture', async () => {
  const { readResidentFrameGeometry } = await import('./residentObjectGeometry');
  const { client, engine, initial, point } = await openWorker({ objects: true });
  try {
    const [first, second] = pictureFlags(initial).map(([handle]) => handle);
    const range = { anchor: { ...point, offset: 0 }, focus: { ...point, offset: 2 } };
    const kept = await editWithFrame(client, intent(1, 0, 'select', { selection: range }));
    expect(kept.frame!.payload.geometryKept).toBe(true);
    expect(kept.frame!.payload.selectionRects?.length).toBeGreaterThan(0);
    const fresh = await readResidentFrameGeometry(engine, applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame)),
      range, kept.frame!.payload.layoutRevision);
    expect(fresh.objects.filter(object => object.kind === 'image').map(object => object.selected))
      .toEqual([undefined, undefined]);
    const picture = await editWithFrame(client, intent(2, 0, 'select', { object: {
      handle: first!, expectVersion: initial.frame.payload.documentVersion!,
    } }));
    expect(pictureFlags(picture)).toEqual([[first!, true], [second!, undefined]]);
    const around = await editWithFrame(client, intent(3, 0, 'select', { selection: range }));
    expect(around.frame!.payload.geometryKept).toBeUndefined();
    expect(pictureFlags(around)).toEqual([[first!, undefined], [second!, undefined]]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('leaving a selected picture reads fresh frame geometry that clears its flag under the same handle', async () => {
  const { client, initial } = await openWorker({ objects: true });
  try {
    const [first, second] = pictureFlags(initial).map(([handle]) => handle);
    const picture = await editWithFrame(client, intent(1, 0, 'select', { object: {
      handle: first!, expectVersion: initial.frame.payload.documentVersion!,
    } }));
    expect(pictureFlags(picture)).toEqual([[first!, true], [second!, undefined]]);
    const left = await editWithFrame(client, intent(2, 0, 'navigate', { unit: 'character', direction: 'forward', extend: false }));
    expect(left.selection).toMatchObject({ anchor: { offset: 2 }, focus: { offset: 2 } });
    expect(left.frame!.payload.geometryKept).toBeUndefined();
    expect(pictureFlags(left)).toEqual([[first!, undefined], [second!, undefined]]);
    const moved = await editWithFrame(client, intent(3, 0, 'navigate', { unit: 'character', direction: 'forward', extend: false }));
    expect(moved.frame!.payload.geometryKept).toBe(true);
  } finally { client.destroy(); }
}, TIMEOUT);

test('the public session has no embed move, so collaborating replicas cannot duplicate a picture', async () => {
  const session = await createYrsSession({ clientId: 8321 });
  try { expect('moveEmbed' in session).toBe(false); } finally { session.destroy(); }
});

for (const destination of ['forward', 'backward', 'self'] as const) {
  test(`worker moveEmbed same paragraph ${destination} preserves the picture`, async () => {
    const { client, engine, initial } = await openWorker({ prepare(engine) {
      engine.applyRawOps('body', [{ op: 'insertEmbed', index: 1, kind: 'image', payload: { id: 'inline', src: 'data:image/png;base64,', width: 40, height: 20 } }]);
      return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 0 };
    } });
    try {
      const image = initial.frame.payload.geometry!.objects.find(o => o.kind === 'image')!;
      const frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
      const glyphs = frame.displayList.pages[0]!.primitives.filter(p => p.kind === 'glyphRun' || p.kind === 'text');
      const box = destination === 'self' ? { x: image.rects[0]!.x, y: image.rects[0]!.y, w: image.rects[0]!.width, h: image.rects[0]!.height }
        : displayPrimitiveRect(glyphs[destination === 'backward' ? 0 : glyphs.length - 1]!);
      const drop = { page: { pageId: String(frame.pages[0]!.pageId), pageIndex: 0 }, x: box.x + (destination === 'forward' ? box.w : 0), y: box.y + box.h / 2,
        frameEpoch: frame.frameEpoch, layoutRevision: initial.frame.payload.layoutRevision, clickCount: 1,
        modifiers: { shift: false, alt: false, ctrl: false, meta: false } };
      const moved = await client.edit(intent(1, 0, 'moveEmbed', { handle: image.handle, expectVersion: initial.frame.payload.documentVersion!, drop } as never));
      expect(moved.outcomes[0]?.status).toBe(destination === 'self' ? 'noop' : 'applied');
      expect(moved.version).toBe(destination === 'self' ? 0 : 1);
      if (destination === 'self') expect(engine.canUndo()).toBe(false);
      else {
        expect(moved.selection!.anchor.offset).toBe(destination === 'backward' ? 0 : 4);
        expect(moved.selection!.focus.offset).toBe(moved.selection!.anchor.offset + 1);
      }
    } finally { client.destroy(); }
  }, TIMEOUT);
}

for (const refusal of ['unsupported-suggesting', 'read-only', 'stale-version', 'unsupported-object', 'stale-object', 'stale-epoch', 'locked-target'] as const) {
  test(`worker moveEmbed refuses ${refusal === 'locked-target' ? 'tracked deletion with locked-target' : refusal} without mutation`, async () => {
    const { client, engine, initial } = await openWorker({ prepare(engine) {
      engine.applyRawOps('body', [{ op: 'insertEmbed', index: 1, kind: 'image', payload: {
        id: 'inline', src: 'data:image/png;base64,', width: 40, height: 20,
        ...(refusal === 'unsupported-object' ? { displayMode: 'float', wrapType: 'square', position: { horizontal: { relativeTo: 'page', posOffset: 0 }, vertical: { relativeTo: 'page', posOffset: 0 } } } : {}),
      } }]);
      return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 0 };
    } });
    try {
      const frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
      const image = initial.frame.payload.geometry!.objects.find(o => o.kind === 'image');
      const glyph = frame.displayList.pages[0]!.primitives.find(p => p.kind === 'glyphRun' || p.kind === 'text')!;
      const box = displayPrimitiveRect(glyph);
      const drop = { page: { pageId: String(frame.pages[0]!.pageId), pageIndex: 0 }, x: box.x, y: box.y + box.h / 2,
        frameEpoch: frame.frameEpoch, layoutRevision: initial.frame.payload.layoutRevision, clickCount: 1,
        modifiers: { shift: false, alt: false, ctrl: false, meta: false } };
      if (refusal === 'read-only') await client.edit(intent(1, 0, 'setReadOnly', { readOnly: true }));
      if (refusal === 'locked-target') engine.applyRawOps('body', [{ op: 'format', index: 1, len: 1, attrs: { del: { id: 'pending-removal', author: 'Ada', date: '2026-01-01' } } }]);
      const before = engine.encodeStateVector();
      const request = intent(2, 0, 'moveEmbed', { handle: refusal === 'stale-object' ? 'missing' : image?.handle ?? 'missing',
        expectVersion: refusal === 'stale-version' ? 'stale' : engine.proposalEngine.version(), drop,
        ...(refusal === 'unsupported-suggesting' ? { suggesting: { name: 'Ada', date: '2026-01-01' } } : {}) } as never);
      if (refusal === 'stale-epoch') request.basis.epoch = 0;
      const result = await client.edit(request);
      expect(result.outcomes[0]).toMatchObject({ status: 'refused', reason: refusal });
      expect(result.version).toBe(0);
      expect(engine.encodeStateVector()).toEqual(before);
    } finally { client.destroy(); }
  }, TIMEOUT);
}

for (const stale of ['layoutRevision', 'frameEpoch', 'pageId', 'pageIndex', 'collaboration'] as const) {
  test(`worker moveEmbed ${stale === 'frameEpoch' ? 'accepts a drop from an earlier frame of the same layout' : `refuses stale drop ${stale}`}`, async () => {
    const { client, engine, initial } = await openWorker({ collaboration: stale === 'collaboration', objects: true });
    try {
      const frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
      const glyph = frame.displayList.pages[0]!.primitives.find(p => p.kind === 'glyphRun' || p.kind === 'text')!;
      const box = displayPrimitiveRect(glyph);
      const drop = { page: { pageId: String(frame.pages[0]!.pageId), pageIndex: 0 }, x: box.x + box.w, y: box.y + box.h / 2,
        frameEpoch: frame.frameEpoch, layoutRevision: initial.frame.payload.layoutRevision, clickCount: 1,
        modifiers: { shift: false, alt: false, ctrl: false, meta: false } };
      if (stale === 'layoutRevision') drop.layoutRevision++;
      if (stale === 'frameEpoch') drop.frameEpoch++;
      if (stale === 'pageId') drop.page.pageId = 'obsolete';
      if (stale === 'pageIndex') drop.page.pageIndex++;
      const before = engine.encodeStateVector();
      const result = await client.edit(intent(1, 0, 'moveEmbed', { handle: initial.frame.payload.geometry!.objects.find(o => o.kind === 'image')!.handle,
        expectVersion: initial.frame.payload.documentVersion!, drop } as never));
      if (stale === 'frameEpoch') {
        // A selection-only frame does not move text, so a drop captured on the previous frame still applies.
        expect(result.outcomes[0]!.status).not.toBe('refused');
        return;
      }
      expect(result.outcomes[0]).toMatchObject({ status: 'refused', reason: stale === 'collaboration' ? 'unsupported-command' : 'stale-anchor' });
      expect(result.version).toBe(0);
      expect(engine.encodeStateVector()).toEqual(before);
    } finally { client.destroy(); }
  }, TIMEOUT);
}

for (const tracked of ['source', 'destination'] as const) {
  test(`worker moveEmbed refuses a tracked row at the ${tracked}`, async () => {
    const { client, engine, initial } = await openWorker({ bodyXml: '<w:p><w:r><w:t>Body</w:t></w:r></w:p><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1440"/></w:tblGrid><w:tr><w:trPr><w:ins w:id="7" w:author="Ada" w:date="2026-01-01T00:00:00Z"/></w:trPr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>', prepare(engine) {
      const story = tracked === 'source' ? 'body:t0:r0c0' : 'body';
      engine.applyRawOps(story, [{ op: 'insertEmbed', index: 1, kind: 'image', payload: { id: 'inline', src: 'data:image/png;base64,', width: 40, height: 20 } }]);
      return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 0 };
    } });
    try {
      const frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
      const story = tracked === 'source' ? 'body' : 'body:t0:r0c0';
      const rect = initial.frame.payload.geometry!.objects.find(o => o.kind === 'text' && o.story === story)!.rects[0]!;
      const drop = { page: { pageId: String(frame.pages[0]!.pageId), pageIndex: 0 }, x: rect.x + rect.width / 2, y: rect.y + rect.height / 2,
        frameEpoch: frame.frameEpoch, layoutRevision: initial.frame.payload.layoutRevision, clickCount: 1,
        modifiers: { shift: false, alt: false, ctrl: false, meta: false } };
      const before = engine.encodeStateVector();
      const result = await client.edit(intent(1, 0, 'moveEmbed', { handle: initial.frame.payload.geometry!.objects.find(o => o.kind === 'image')!.handle,
        expectVersion: initial.frame.payload.documentVersion!, drop } as never));
      expect(result.outcomes[0]).toMatchObject({ status: 'refused', reason: 'tracked-revision-conflict' });
      expect(result.version).toBe(0);
      expect(engine.encodeStateVector()).toEqual(before);
    } finally { client.destroy(); }
  }, TIMEOUT);
}

for (const tracked of [false, true]) {
  test(`worker moveEmbed moves across paragraphs in one undo step with a tracked insertion: ${tracked}`, async () => {
    const { client, engine, initial } = await openWorker({ bodyXml: '<w:p><w:r><w:t>AB</w:t></w:r></w:p><w:p><w:r><w:t>CD</w:t></w:r></w:p>', prepare(engine) {
      engine.applyRawOps('body', [{ op: 'insertEmbed', index: tracked ? 0 : 1, kind: 'image', payload: { id: 'inline', src: 'data:image/png;base64,', width: 40, height: 20, nested: { locks: [true, false] } }, attrs: { bold: true, ...(tracked ? { ins: { id: 'pending-image', author: 'Ada', date: '2026-01-01' } } : {}) } }]);
      return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 0 };
    } });
    try {
      const before = engine.storySegments('body');
      const frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
      const glyphs = frame.displayList.pages[0]!.primitives.filter(p => p.kind === 'glyphRun' || p.kind === 'text');
      const box = displayPrimitiveRect(glyphs[glyphs.length - 1]!);
      const drop = { page: { pageId: String(frame.pages[0]!.pageId), pageIndex: 0 }, x: box.x + box.w, y: box.y + box.h / 2,
        frameEpoch: frame.frameEpoch, layoutRevision: initial.frame.payload.layoutRevision, clickCount: 1,
        modifiers: { shift: false, alt: false, ctrl: false, meta: false } };
      const moved = await client.edit(intent(1, 0, 'moveEmbed', { handle: initial.frame.payload.geometry!.objects.find(o => o.kind === 'image')!.handle, expectVersion: initial.frame.payload.documentVersion!, drop } as never));
      expect(moved.outcomes[0]).toMatchObject({ status: 'applied' });
      expect(moved.selection!.focus.offset - moved.selection!.anchor.offset).toBe(1);
      expect(moved.selection!.anchor.paraId).toBe(engine.geometryReader.paragraphSpans('body')[1]!.paraId);
      const after = engine.storySegments('body');
      expect(after.filter(s => s.kind === 'embed')).toEqual(before.filter(s => s.kind === 'embed'));
      const undone = await client.edit(intent(2, 1, 'undo', {}));
      expect(undone.outcomes[0]?.status).toBe('applied');
      expect(engine.storySegments('body')).toEqual(before);
      const redone = await client.edit(intent(3, 2, 'redo', {}));
      expect(redone.outcomes[0]?.status).toBe('applied');
      expect(engine.storySegments('body')).toEqual(after);
    } finally { client.destroy(); }
  }, TIMEOUT);
}

test('Delete behind a picture that moved is for the picture, and a resize for an older version takes it along', async () => {
  for (const resized of [false, true]) {
    const { client, engine, initial } = await openWorker({ bodyXml: '<w:p><w:r><w:t>AB</w:t></w:r></w:p><w:p><w:r><w:t>CD</w:t></w:r></w:p>', prepare(engine) {
      engine.applyRawOps('body', [{ op: 'insertEmbed', index: 1, kind: 'image', payload: { id: 'inline', src: 'data:image/png;base64,', width: 40, height: 20 } }]);
      return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 0 };
    } });
    try {
      const { payload } = initial.frame, frame = applyFrameDeltaOwned(null, decodeFrameDelta(payload.frame));
      const box = displayPrimitiveRect(frame.displayList.pages[0]!.primitives.filter(p => p.kind === 'glyphRun' || p.kind === 'text').at(-1)!);
      const { paraId } = engine.geometryReader.paragraphSpans('body')[0]!, at = (offset: number) => ({ story: 'body', paraId, offset });
      const named = { handle: payload.geometry!.objects.find(o => o.kind === 'image')!.handle, expectVersion: payload.documentVersion! };
      const sent = [
        intent(1, 0, 'select', { selection: { anchor: at(0), focus: at(1) } }),
        intent(2, 0, 'moveEmbed', { ...named, drop: { page: { pageId: String(frame.pages[0]!.pageId), pageIndex: 0 }, x: box.x + box.w, y: box.y + box.h / 2,
          frameEpoch: frame.frameEpoch, layoutRevision: payload.layoutRevision, clickCount: 1, modifiers: { shift: false, alt: false, ctrl: false, meta: false } } }),
        ...(resized ? [intent(3, 0, 'resizeObject', { ...named, widthEmu: 381000, heightEmu: 190500 })] : []),
        intent(4, 0, 'deleteForward', {}),
      ];
      const outcomes = [];
      for (const [index, command] of sent.entries()) outcomes.push((await client.edit({ ...command, ...(index > 0 ? { afterSeq: sent[index - 1]!.seq } : {}) })).outcomes[0]!);
      expect(outcomes.map(({ status }) => status)).toEqual(resized ? ['noop', 'applied', 'refused', 'cancelled'] : ['noop', 'applied', 'applied']);
      expect(engine.storySegments('body').filter(segment => segment.kind === 'embed')).toHaveLength(resized ? 1 : 0);
      expect(engine.paragraphs('body').map(({ text }) => text)).toEqual(['AB', 'CD']);
    } finally { client.destroy(); }
  }
}, TIMEOUT);

test('worker moveEmbed moves from body text into a table cell in the body part', async () => {
  const { client, engine, initial } = await openWorker({ bodyXml: '<w:p><w:r><w:t>Body</w:t></w:r></w:p><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1440"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>', prepare(engine) {
    engine.applyRawOps('body', [{ op: 'insertEmbed', index: 1, kind: 'image', payload: { id: 'inline', src: 'data:image/png;base64,', width: 40, height: 20 } }]);
    return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 0 };
  } });
  try {
    const frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
    const rect = initial.frame.payload.geometry!.objects.find(o => o.kind === 'text' && o.story === 'body:t0:r0c0')?.rects[0];
    if (!rect) throw new Error('Cell text rectangle unavailable');
    const box = { x: rect.x, y: rect.y, w: rect.width, h: rect.height };
    const drop = { page: { pageId: String(frame.pages[0]!.pageId), pageIndex: 0 }, x: box.x + box.w / 2, y: box.y + box.h / 2,
      frameEpoch: frame.frameEpoch, layoutRevision: initial.frame.payload.layoutRevision, clickCount: 1,
      modifiers: { shift: false, alt: false, ctrl: false, meta: false } };
    const moved = await client.edit(intent(1, 0, 'moveEmbed', { handle: initial.frame.payload.geometry!.objects.find(o => o.kind === 'image')!.handle, expectVersion: initial.frame.payload.documentVersion!, drop } as never));
    expect(moved.outcomes[0]?.status).toBe('applied');
    expect(moved.selection!.anchor.story).toBe('body:t0:r0c0');
    expect(engine.storySegments('body').filter(s => s.kind === 'embed' && s.embedKind === 'image')).toHaveLength(0);
    expect(engine.storySegments('body:t0:r0c0').filter(s => s.kind === 'embed' && s.embedKind === 'image')).toHaveLength(1);
    await client.edit(intent(2, 1, 'undo', {}));
    expect(engine.storySegments('body').filter(s => s.kind === 'embed' && s.embedKind === 'image')).toHaveLength(1);
    expect(engine.storySegments('body:t0:r0c0').filter(s => s.kind === 'embed' && s.embedKind === 'image')).toHaveLength(0);
  } finally { client.destroy(); }
}, TIMEOUT);

for (const locked of ['source', 'destination'] as const) {
  test(`worker moveEmbed refuses a locked content control at the ${locked}`, async () => {
    const { client, engine, initial } = await openWorker({ bodyXml: '<w:p><w:r><w:t>Body</w:t></w:r></w:p><w:sdt><w:sdtPr><w:id w:val="7"/><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Locked</w:t></w:r></w:p></w:sdtContent></w:sdt>', prepare(engine) {
      const story = locked === 'source' ? engine.geometryReader.storyIds().find(id => id.startsWith('body:'))! : 'body';
      engine.applyRawOps(story, [{ op: 'insertEmbed', index: 1, kind: 'image', payload: { id: 'inline', src: 'data:image/png;base64,', width: 40, height: 20 } }]);
      return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 0 };
    } });
    try {
      const frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
      const story = locked === 'source' ? 'body' : engine.geometryReader.storyIds().find(id => id.startsWith('body:'));
      const rect = initial.frame.payload.geometry!.objects.find(o => o.kind === 'text' && o.story === story)?.rects[0];
      if (!rect) throw new Error('Control text rectangle unavailable');
      const box = { x: rect.x, y: rect.y, w: rect.width, h: rect.height };
      const drop = { page: { pageId: String(frame.pages[0]!.pageId), pageIndex: 0 }, x: box.x + box.w / 2, y: box.y + box.h / 2,
        frameEpoch: frame.frameEpoch, layoutRevision: initial.frame.payload.layoutRevision, clickCount: 1,
        modifiers: { shift: false, alt: false, ctrl: false, meta: false } };
      const before = engine.encodeStateVector();
      const moved = await client.edit(intent(1, 0, 'moveEmbed', { handle: initial.frame.payload.geometry!.objects.find(o => o.kind === 'image')!.handle, expectVersion: initial.frame.payload.documentVersion!, drop } as never));
      expect(moved.outcomes[0]).toMatchObject({ status: 'refused', reason: 'locked-target' });
      expect(engine.encodeStateVector()).toEqual(before);
    } finally { client.destroy(); }
  }, TIMEOUT);
}

test('worker moveEmbed save and reopen retain one drawing and its relationship', async () => {
  const drawing = '<w:r><w:rPr><w:b/></w:rPr><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><wp:extent cx="381000" cy="190500"/><wp:docPr id="9" name="Picture"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  const bodyXml = `<w:p><w:r><w:t>A</w:t></w:r>${drawing}</w:p><w:p><w:r><w:t>Destination</w:t></w:r></w:p>`;
  const { client, engine, initial, init } = await openWorker({ imageMedia: true, bodyXml });
  const baseline = await openWorker({ imageMedia: true, bodyXml });
  const reopened = new ResidentEngineWorkerClient(startWorker(8302));
  try {
    const original = engine.storySegments('body').filter(s => s.kind === 'embed');
    expect(original.map(s => s.kind === 'embed' && s.payload.docPr)).toEqual([expect.objectContaining({ docPrId: '9', name: 'Picture' })]);
    const frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
    const glyphs = frame.displayList.pages[0]!.primitives.filter(p => p.kind === 'glyphRun' || p.kind === 'text');
    const box = displayPrimitiveRect(glyphs[glyphs.length - 1]!);
    const drop = { page: { pageId: String(frame.pages[0]!.pageId), pageIndex: 0 }, x: box.x + box.w, y: box.y + box.h / 2,
      frameEpoch: frame.frameEpoch, layoutRevision: initial.frame.payload.layoutRevision, clickCount: 1,
      modifiers: { shift: false, alt: false, ctrl: false, meta: false } };
    const moved = await client.edit(intent(1, 0, 'moveEmbed', { handle: initial.frame.payload.geometry!.objects.find(o => o.kind === 'image')!.handle, expectVersion: initial.frame.payload.documentVersion!, drop } as never));
    expect(moved.outcomes[0]?.status).toBe('applied');
    expect(engine.storySegments('body').filter(s => s.kind === 'embed')).toEqual(original);
    const saved = await client.save({ comments: [] });
    const parts = unzipContainer(new Uint8Array(saved.bytes));
    const xml = new TextDecoder().decode(parts['word/document.xml']!);
    expect(xml.match(/<w:drawing[ >]/g)).toHaveLength(1);
    expect(xml.match(/r:embed="rIdImage"/g)).toHaveLength(1);
    const ids = [...xml.matchAll(/<wp:docPr\b[^>]*\bid="([^"]*)"/g)].map(match => match[1]);
    expect(ids).toHaveLength(1);
    expect(new Set(ids).size).toBe(ids.length);
    await baseline.client.edit(intent(1, 0, 'insertText', { text: 'X' }));
    const edited = unzipContainer(new Uint8Array((await baseline.client.save({ comments: [] })).bytes));
    const editedXml = new TextDecoder().decode(edited['word/document.xml']!);
    expect(xml.match(/<w:drawing[ >][\s\S]*?<\/w:drawing>/g)).toEqual(editedXml.match(/<w:drawing[ >][\s\S]*?<\/w:drawing>/g));
    expect(xml).toContain('noChangeAspect="1"');
    const rels = new TextDecoder().decode(parts['word/_rels/document.xml.rels']!);
    expect(rels.match(/Id="rIdImage"/g)).toHaveLength(1);
    expect(Object.keys(parts).filter(key => key === 'word/media/picture.png')).toHaveLength(1);
    await reopened.open(new Uint8Array(saved.bytes), { generation: 'd1-command-worker' });
    const restored = await reopened.commandInit({ ...init, selection: null });
    expect(restored.frame.payload.geometry!.objects.filter(o => o.kind === 'image')).toHaveLength(1);
  } finally { baseline.client.destroy(); reopened.destroy(); client.destroy(); }
}, TIMEOUT);

test('worker orders versioned image resize and move with undo and stale-handle refusal', async () => {
  const { client, engine, initial, point } = await openWorker({ objects: true });
  try {
    const handle = initial.frame.payload.geometry!.objects.find(object => object.kind === 'image')!.handle;
    const expectVersion = initial.frame.payload.documentVersion!;
    const request = intent(1, 0, 'resizeObject', { handle, widthEmu: 762000, heightEmu: 381000, expectVersion });
    const resized = await client.edit(request);
    expect(resized).toMatchObject({ version: 1, outcomes: [{ status: 'applied' }] });
    expect((await client.edit(request)).version).toBe(1);
    const imageRects = (response: typeof resized) => response.frame!.payload.geometry!.objects
      .filter(object => object.kind === 'image').map(object => object.rects[0]!);
    expect(imageRects(resized).map(rect => [rect.width, rect.height])).toEqual([[80, 40], [40, 20]]);
    const stale = await client.edit(intent(2, 0, 'moveObject', { handle, hOffsetEmu: 95250, vOffsetEmu: 190500, expectVersion }));
    expect(stale.outcomes[0]).toMatchObject({ status: 'refused', reason: 'stale-version' });
    const moved = await client.edit(intent(3, 1, 'moveObject', {
      handle, hOffsetEmu: 95250, vOffsetEmu: 190500, expectVersion: resized.frame!.payload.documentVersion!,
    }));
    expect(moved.outcomes[0]?.status).toBe('applied');
    expect(imageRects(moved)[0]).toMatchObject({ x: 10, y: 20, width: 80, height: 40 });
    const undone = await client.edit(intent(4, 2, 'undo', {}));
    expect(undone.outcomes[0]?.status).toBe('applied');
    expect(imageRects(undone)).toEqual(imageRects(resized));
    const deleted = await client.edit(intent(5, 3, 'deleteForward', { selection: {
      anchor: { ...point, offset: 1 }, focus: { ...point, offset: 1 },
    } }));
    const refused = await client.edit(intent(6, 4, 'resizeObject', {
      handle, widthEmu: 381000, heightEmu: 190500, expectVersion: deleted.frame!.payload.documentVersion!,
    }));
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'stale-object' });
    expect(engine.storySegments('body').filter(segment => segment.kind === 'embed')).toHaveLength(1);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker moves a floating image without changing its wrap and flags which images float', async () => {
  const image = { src: 'data:image/png;base64,', width: 40, height: 20 };
  const { client, engine, initial } = await openWorker({ prepare: engine => {
    engine.applyRawOps('body', [
      { op: 'insertEmbed', index: 1, kind: 'image', payload: { ...image, id: 'floating-image', wrapType: 'behind', displayMode: 'float', cssFloat: 'none',
        position: { behindDoc: true, horizontal: { relativeTo: 'margin', posOffset: 0 }, vertical: { relativeTo: 'margin', posOffset: 0 } } } },
      { op: 'insertEmbed', index: 2, kind: 'image', payload: { ...image, id: 'inline-image' } },
    ]);
    return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 0 };
  } });
  try {
    const images = (response: { frame?: typeof initial.frame }) => response.frame!.payload.geometry!.objects.filter(object => object.kind === 'image');
    expect(images(initial).map(object => object.floating)).toEqual([true, false]);
    expect(images(initial).map(object => object.behindText)).toEqual([true, undefined]);
    const payload = (id: string) => engine.storySegments('body').find(segment => segment.kind === 'embed' && segment.payload.id === id)!;
    const original = structuredClone(payload('floating-image'));
    const moved = await client.edit(intent(1, 0, 'moveObject', {
      handle: images(initial)[0]!.handle, hOffsetEmu: 95250, vOffsetEmu: 190500, expectVersion: initial.frame.payload.documentVersion!,
    }));
    expect(moved.outcomes[0]?.status).toBe('applied');
    expect(payload('floating-image')).toMatchObject({ payload: { wrapType: 'behind', displayMode: 'float', position: {
      behindDoc: true, horizontal: { relativeTo: 'page', posOffset: 95250 }, vertical: { relativeTo: 'page', posOffset: 190500 },
    } } });
    const undone = await client.edit(intent(2, 1, 'undo', {}));
    expect(undone.outcomes[0]?.status).toBe('applied');
    expect(payload('floating-image')).toEqual(original);
    const floated = await client.edit(intent(3, 2, 'moveObject', {
      handle: images(undone)[1]!.handle, hOffsetEmu: 0, vOffsetEmu: 0, expectVersion: undone.frame!.payload.documentVersion!,
    }));
    expect(floated.outcomes[0]?.status).toBe('applied');
    expect(payload('inline-image')).toMatchObject({ payload: { wrapType: 'square', displayMode: 'float' } });
    expect(images(floated).map(object => object.floating)).toEqual([true, true]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker preserves picture aspect locks through resize, move, save and reopen', async () => {
  const picture = (container: 'inline' | 'anchor', id: number, lock: 'frame' | 'picture' | undefined) =>
    `<w:p><w:r><w:drawing><wp:${container} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    (container === 'anchor' ? '<wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' : '') +
    '<wp:extent cx="381000" cy="190500"/>' + (container === 'anchor' ? '<wp:wrapNone/>' : '') +
    `<wp:docPr id="${id}"/>` + (lock === 'frame' ? '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>' : '') +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPicPr>' +
    (lock === 'picture' ? '<a:picLocks noChangeAspect="1"/>' : '') +
    '</pic:cNvPicPr></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic>' +
    `</wp:${container}></w:drawing></w:r></w:p>`;
  const { client, engine, initial, init } = await openWorker({ bodyXml:
    picture('inline', 1, 'frame') + picture('anchor', 2, 'picture') + picture('inline', 3, undefined) + picture('anchor', 4, undefined),
  });
  const reopened = new ResidentEngineWorkerClient(startWorker(8302));
  try {
    const images = (response: { frame?: typeof initial.frame }) => response.frame!.payload.geometry!.objects.filter(object => object.kind === 'image');
    const expectLocks = (response: { frame?: typeof initial.frame }) => {
      expect(images(response)).toHaveLength(4);
      expect(images(response).map(object => object.noChangeAspect)).toEqual([true, true, undefined, undefined]);
      for (const object of images(response).slice(2)) expect(object).not.toHaveProperty('noChangeAspect');
    };
    expectLocks(initial);
    const { readResidentFrameGeometry: referenceGeometry } = await import('./residentObjectGeometry.reference');
    const reference = await referenceGeometry(engine,
      applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame)), init.selection ?? null, init.layoutRevision);
    expect(reference.objects.filter(object => object.kind === 'image').map(object => object.noChangeAspect))
      .toEqual(images(initial).map(object => object.noChangeAspect));
    expect(engine.storySegments('body').flatMap(segment => segment.kind === 'embed' && segment.embedKind === 'image'
      ? [segment.payload.noChangeAspect] : [])).toEqual([true, true, undefined, undefined]);
    expect((engine.yrsBlocksForStory('body') as LayoutBlock[])
      .flatMap(block => block.kind === 'paragraph' ? block.runs : [])
      .flatMap(run => run.kind === 'image' ? [run.noChangeAspect] : [])).toEqual([true, true, undefined, undefined]);
    const resized = await client.edit(intent(1, 0, 'resizeObject', {
      handle: images(initial)[0]!.handle, widthEmu: 762000, heightEmu: 381000, expectVersion: initial.frame.payload.documentVersion!,
    }));
    expect(resized.outcomes[0]?.status).toBe('applied');
    expectLocks(resized);
    const moved = await client.edit(intent(2, 1, 'moveObject', {
      handle: images(resized)[1]!.handle, hOffsetEmu: 95250, vOffsetEmu: 190500, expectVersion: resized.frame!.payload.documentVersion!,
    }));
    expect(moved.outcomes[0]?.status).toBe('applied');
    expectLocks(moved);
    // Edits rewrite the unlocked pictures' paragraphs too; saving them must not invent a lock.
    const resizedUnlocked = await client.edit(intent(3, 2, 'resizeObject', {
      handle: images(moved)[2]!.handle, widthEmu: 762000, heightEmu: 95250, expectVersion: moved.frame!.payload.documentVersion!,
    }));
    expect(resizedUnlocked.outcomes[0]?.status).toBe('applied');
    const movedUnlocked = await client.edit(intent(4, 3, 'moveObject', {
      handle: images(resizedUnlocked)[3]!.handle, hOffsetEmu: 190500, vOffsetEmu: 285750, expectVersion: resizedUnlocked.frame!.payload.documentVersion!,
    }));
    expect(movedUnlocked.outcomes[0]?.status).toBe('applied');
    expectLocks(movedUnlocked);
    const saved = await client.save({ comments: [] });
    const { parseDocx } = await import('../docx/parser');
    const { documentToYrs } = await import('./documentToYrs');
    const parsed = await parseDocx(saved.bytes, { preloadFonts: false });
    const projected = await createYrsSession();
    try {
      documentToYrs(projected, parsed);
      expect(projected.storySegments('body').flatMap(segment => segment.kind === 'embed' && segment.embedKind === 'image'
        ? [segment.payload.noChangeAspect] : [])).toEqual([true, true, undefined, undefined]);
      expect(projectionModule.yrsToDocument(projected, parsed).package.document.content
        .flatMap(block => block.type === 'paragraph' ? block.content : [])
        .flatMap(content => content.type === 'run' ? content.content : [])
        .flatMap(content => content.type === 'drawing' ? [content.image.noChangeAspect] : [])).toEqual([true, true, undefined, undefined]);
    } finally { projected.destroy(); }
    await reopened.open(new Uint8Array(saved.bytes), { generation: 'd1-command-worker' });
    const restored = await reopened.commandInit(init);
    expectLocks(restored);
    expect(images(restored)[0]!.rects[0]).toMatchObject({ width: 80, height: 40 });
  } finally { reopened.destroy(); client.destroy(); }
}, TIMEOUT);

test('worker selects a picture by its handle, refuses a stale version, and flags the selected embed', async () => {
  const drawing = (id: number) => `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<wp:extent cx="381000" cy="190500"/><wp:docPr id="${id}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPicPr/></pic:nvPicPr>` +
    '<pic:blipFill><a:blip r:embed="rIdImage"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  // The second picture is alone in its paragraph, whose selection rects also carry an empty-line marker.
  const { client, engine, initial } = await openWorker({ bodyXml: `<w:p><w:r><w:t>ab</w:t></w:r>${drawing(1)}</w:p><w:p>${drawing(2)}</w:p>` });
  try {
    const images = (response: { frame?: typeof initial.frame }) => response.frame!.payload.geometry!.objects.filter(object => object.kind === 'image');
    expect(images(initial).map(object => object.selected)).toEqual([undefined, undefined]);
    const [first, second] = images(initial).map(object => object.handle);
    const staleVersion = initial.frame.payload.documentVersion!;
    const paraId = engine.geometryReader.paragraphSpans('body')[0]!.paraId;
    const start = { story: 'body', paraId, offset: 0 };
    await editWithFrame(client, intent(1, 0, 'select', { selection: { anchor: start, focus: start } }));
    const typed = await client.edit(intent(2, 0, 'insertText', { text: 'x' }));
    expect(typed.outcomes[0]?.status).toBe('applied');
    // A press on the picture as drawn before the edit: its version is stale, so nothing is selected and no text can be.
    const stale = await client.edit(intent(3, 1, 'select', { object: { handle: first!, expectVersion: staleVersion } }));
    expect(stale.outcomes[0]).toMatchObject({ status: 'refused', reason: 'stale-version' });
    // The handle follows the picture to offset 3 after the insert before it.
    const selected = await editWithFrame(client, intent(4, 1, 'select', { object: { handle: first!, expectVersion: typed.frame!.payload.documentVersion! } }));
    expect(images(selected).map(object => object.selected)).toEqual([true, undefined]);
    const alone = await editWithFrame(client, intent(5, 1, 'select', { object: { handle: second!, expectVersion: typed.frame!.payload.documentVersion! } }));
    expect(images(alone).map(object => object.selected)).toEqual([undefined, true]);
    const removed = await client.edit(intent(6, 1, 'deleteForward', {}));
    expect(removed.outcomes[0]?.status).toBe('applied');
    // Delete removes the selected picture only; the text before the first picture is intact.
    expect(engine.storySegments('body').filter(segment => segment.kind === 'embed')).toHaveLength(1);
    expect(engine.storySegments('body').filter(segment => segment.kind === 'text').map(segment => segment.text).join('')).toBe('xab');
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker moves a Top and Bottom picture by floating it, since layout keeps that wrap in the text flow', async () => {
  const image = { src: 'data:image/png;base64,', width: 40, height: 20 };
  const { client, engine, initial } = await openWorker({ prepare: engine => {
    engine.applyRawOps('body', [
      { op: 'insertEmbed', index: 1, kind: 'image', payload: { ...image, id: 'top-bottom-image', wrapType: 'topAndBottom', displayMode: 'block',
        position: { behindDoc: false, horizontal: { relativeTo: 'column', posOffset: 0 }, vertical: { relativeTo: 'paragraph', posOffset: 0 } } } },
    ]);
    return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 0 };
  } });
  try {
    const image = initial.frame.payload.geometry!.objects.find(object => object.kind === 'image')!;
    const moved = await client.edit(intent(1, 0, 'moveObject', {
      handle: image.handle, hOffsetEmu: 95250, vOffsetEmu: 190500, expectVersion: initial.frame.payload.documentVersion!,
    }));
    expect(moved.outcomes[0]?.status).toBe('applied');
    const segment = engine.storySegments('body').find(part => part.kind === 'embed' && part.payload.id === 'top-bottom-image')!;
    expect(segment).toMatchObject({ payload: { wrapType: 'square', displayMode: 'float', position: {
      horizontal: { relativeTo: 'page', posOffset: 95250 }, vertical: { relativeTo: 'page', posOffset: 190500 },
    } } });
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker cell and text handles survive input and resize the issued cell column', async () => {
  const { client, engine, initial, point } = await openWorker({ bodyXml:
    '<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r></w:p>' +
    '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1440"/><w:gridCol w:w="1440"/></w:tblGrid>' +
    '<w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
  });
  try {
    const objects = initial.frame.payload.geometry!.objects;
    const cells = objects.filter(object => object.kind === 'cell');
    expect(cells).toHaveLength(2);
    expect(cells.every(cell => cell.rects.length > 0)).toBe(true);
    const text = objects.find(object => object.kind === 'text' && object.story === 'body')!;
    const typed = await client.edit(intent(1, 0, 'insertText', { text: '+', selection: {
      anchor: { ...point, offset: 0 }, focus: { ...point, offset: 0 },
    } }));
    expect(typed.frame!.payload.geometry!.objects.find(object => object.kind === 'text' && object.story === 'body')!.handle).toBe(text.handle);
    expect(typed.frame!.payload.geometry!.objects.filter(object => object.kind === 'cell').map(object => object.handle))
      .toEqual(cells.map(object => object.handle));
    const resized = await client.edit(intent(2, 1, 'resizeObject', {
      handle: cells[1]!.handle, widthTwips: 2160, expectVersion: typed.frame!.payload.documentVersion!,
    }));
    expect(resized.outcomes[0]?.status).toBe('applied');
    expect(engine.tablePayload('body', 0)).toHaveProperty('grid', [1440, 2160]);
    expect(resized.frame!.payload.geometry!.objects.find(object => object.handle === cells[1]!.handle)!.rects[0]!.width)
      .toBeGreaterThan(cells[1]!.rects[0]!.width);
    const denied = await client.edit(intent(3, 2, 'moveObject', {
      handle: text.handle, hOffsetEmu: 0, vOffsetEmu: 0, expectVersion: resized.frame!.payload.documentVersion!,
    }));
    expect(denied.outcomes[0]).toMatchObject({ status: 'refused', reason: 'unsupported-object' });
    const cellRects = (response: typeof resized) => response.frame!.payload.geometry!.objects
      .find(object => object.handle === cells[1]!.handle)!.rects;
    const undone = await client.edit(intent(4, 2, 'undo', {}));
    expect(undone.outcomes[0]?.status).toBe('applied');
    expect(cellRects(undone)).toEqual(cellRects(typed));
    const redone = await client.edit(intent(5, 3, 'redo', {}));
    expect(redone.outcomes[0]?.status).toBe('applied');
    expect(cellRects(redone)).toEqual(cellRects(resized));
  } finally { client.destroy(); }
}, TIMEOUT);

const THREE_COLUMNS = '<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r></w:p>' +
  '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1440"/><w:gridCol w:w="1440"/><w:gridCol w:w="1440"/></w:tblGrid>' +
  '<w:tr>' + ['A', 'B', 'C'].map(text => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`).join('') + '</w:tr></w:tbl>';

const LATE_ROW = THREE_COLUMNS.replace('</w:tbl>',
  '<w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr>' +
  '<w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>E</w:t></w:r></w:p></w:tc></w:tr></w:tbl>');

test('worker accepts typing after undo in the first cell of a row with gridBefore', async () => {
  const { client, engine } = await openWorker({ bodyXml: LATE_ROW });
  try {
    const { story, selection } = cellPoint(engine, 'D');
    expect((await client.edit(intent(1, 0, 'select', { selection }))).outcomes[0]?.status).toBe('noop');
    expect((await client.edit(intent(2, 0, 'insertText', { text: 'x' }))).outcomes[0]?.status).toBe('applied');
    expect(engine.paragraphs(story)[0]?.text).toBe('xD');
    expect((await client.edit(intent(3, 1, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect(engine.paragraphs(story)[0]?.text).toBe('D');
    expect((await client.edit(intent(4, 2, 'insertText', { text: 'y' }))).outcomes[0]?.status).toBe('applied');
    expect(engine.paragraphs(story)[0]?.text).toBe('yD');
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker column edge drags move one border in one undo step and clamp at the minimum width', async () => {
  const { client, engine, initial } = await openWorker({ bodyXml: THREE_COLUMNS });
  try {
    const cells = initial.frame.payload.geometry!.objects.filter(object => object.kind === 'cell');
    cells.forEach((cell, column) => expect(cell.cell).toMatchObject({ table: 'body#0', row: 0, column, rowspan: 1, colspan: 1, columns: 3 }));
    const version = (response: { frame?: { payload: { documentVersion?: string } } | null }) => response.frame!.payload.documentVersion!;
    const drag = (seq: number, base: number, expectVersion: string, columnEdge: number, deltaTwips: number) =>
      client.edit(intent(seq, base, 'resizeObject', { handle: cells[0]!.handle, expectVersion, columnEdge, deltaTwips }));
    const first = await drag(1, 0, initial.frame.payload.documentVersion!, 1, 600);
    expect(first.outcomes[0]?.status).toBe('applied');
    expect(engine.tablePayload('body', 0)).toHaveProperty('grid', [2040, 840, 1440]);
    expect((engine.tablePayload('body', 0) as { tblPr: Record<string, unknown> }).tblPr).toMatchObject({ tableLayout: 'fixed' });
    expect((engine.tablePayload('body', 0) as { tblPr: Record<string, unknown> }).tblPr.width ?? null).toBeNull();
    const clamped = await drag(2, 1, version(first), 2, 5000);
    expect(clamped.outcomes[0]?.status).toBe('applied');
    expect(engine.tablePayload('body', 0)).toHaveProperty('grid', [2040, 1980, 300]);
    const pinned = await drag(3, 2, version(clamped), 3, -5000);
    expect(pinned.outcomes[0]?.status).toBe('noop');
    const widened = await drag(4, 2, version(clamped), 3, 900);
    expect(widened.outcomes[0]?.status).toBe('applied');
    expect(engine.tablePayload('body', 0)).toHaveProperty('grid', [2040, 1980, 1200]);
    expect((engine.tablePayload('body', 0) as { tblPr: Record<string, unknown> }).tblPr).toMatchObject({ tableLayout: 'fixed', width: 5220, widthType: 'dxa' });
    const undone = await client.edit(intent(5, 3, 'undo', {}));
    expect(undone.outcomes[0]?.status).toBe('applied');
    expect(engine.tablePayload('body', 0)).toHaveProperty('grid', [2040, 1980, 300]);
    expect((engine.tablePayload('body', 0) as { tblPr: Record<string, unknown> }).tblPr.width ?? null).toBeNull();
    expect((await client.edit(intent(6, 4, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect(engine.tablePayload('body', 0)).toHaveProperty('grid', [2040, 840, 1440]);
    expect((await client.edit(intent(7, 5, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect(engine.tablePayload('body', 0)).toHaveProperty('grid', [1440, 1440, 1440]);
    expect((engine.tablePayload('body', 0) as { tblPr: Record<string, unknown> }).tblPr.tableLayout ?? null).toBeNull();
    expect((await client.edit(intent(8, 6, 'redo', {}))).outcomes[0]?.status).toBe('applied');
    expect(engine.tablePayload('body', 0)).toHaveProperty('grid', [2040, 840, 1440]);
    const current = engine.proposalEngine.version();
    expect((await drag(9, 5, current, 4, 100)).outcomes[0]).toMatchObject({ status: 'refused', reason: 'unsupported-object' });
    for (const [index, payload] of [{ columnEdge: 0, deltaTwips: 100 }, { columnEdge: 1, deltaTwips: 1.5 }, { columnEdge: 1 },
      { columnEdge: 1, deltaTwips: 100, widthTwips: 2000 }].entries()) {
      expect((await client.edit(intent(10 + index, 5, 'resizeObject', { handle: cells[0]!.handle, expectVersion: current, ...payload } as never))).outcomes[0])
        .toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    }
    expect(engine.tablePayload('body', 0)).toHaveProperty('grid', [2040, 840, 1440]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker column edge drags converge with a concurrent edit in a cell of the same table', async () => {
  const { client, engine, initial } = await openWorker({ bodyXml: THREE_COLUMNS });
  const remote = await createResidentEngineSession(undefined, 8302);
  try {
    remote.loadState(engine.encodeState());
    const cell = initial.frame.payload.geometry!.objects.find(object => object.kind === 'cell')!;
    const remoteVector = remote.encodeStateVector();
    const story = 'body:t0:r0c1';
    remote.insertText({ story, paraId: remote.geometryReader.paragraphSpans(story)[0]!.paraId, offset: 1 }, '+');
    const resized = await client.edit(intent(1, 0, 'resizeObject', {
      handle: cell.handle, expectVersion: initial.frame.payload.documentVersion!, columnEdge: 1, deltaTwips: 600,
    }));
    expect(resized.outcomes[0]?.status).toBe('applied');
    const localVector = engine.encodeStateVector();
    engine.applyUpdate(remote.encodeStateAsUpdate(localVector));
    remote.applyUpdate(engine.encodeStateAsUpdate(remoteVector));
    for (const peer of [engine, remote]) {
      expect(peer.tablePayload('body', 0)).toHaveProperty('grid', [2040, 840, 1440]);
      expect(peer.paragraphs(story)[0]?.text).toBe('B+');
    }
  } finally {
    remote.destroy();
    client.destroy();
  }
}, TIMEOUT);

test('a cell holding only a block control has a working object handle', async () => {
  const cellXml = (content: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
  const text = (value: string) => `<w:p><w:r><w:t>${value}</w:t></w:r></w:p>`;
  const bodyXml = '<w:p/><w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
    `<w:tr>${cellXml(text('A'))}${cellXml(`<w:sdt><w:sdtPr><w:id w:val="9"/></w:sdtPr><w:sdtContent>${text('B')}</w:sdtContent></w:sdt>`)}</w:tr></w:tbl><w:p/>`;
  const { client, engine, initial } = await openWorker({ bodyXml });
  try {
    const cell = initial.frame.payload.geometry!.objects.find(object => object.kind === 'cell' && object.story === 'body:t0:r0c1');
    if (!cell) throw new Error('Control-only cell has no object');
    const resized = await client.edit(intent(1, 0, 'resizeObject', {
      handle: cell.handle, expectVersion: initial.frame.payload.documentVersion!, columnEdge: 1, deltaTwips: 200,
    }));
    expect(resized.outcomes[0]?.status).toBe('applied');
    expect(engine.tablePayload('body', 0)).toHaveProperty('grid', [2200, 1800]);
    expect(engine.paragraphs('body:t0:r0c1:sdt0')[0]?.text).toBe('B');
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker refuses to drag the borders of a table in a locked content control and takes the next command', async () => {
  const bodyXml = THREE_COLUMNS.replace('<w:tbl>', '<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent><w:tbl>') +
    '<w:p><w:r><w:t>Held</w:t></w:r></w:p></w:sdtContent></w:sdt><w:p><w:r><w:t>After</w:t></w:r></w:p>';
  const { client, engine, initial } = await openWorker({ bodyXml });
  try {
    const cell = initial.frame.payload.geometry!.objects.find(object => object.kind === 'cell')!;
    const held = JSON.stringify(engine.tablePayload('body:sdt0', 0));
    for (const [index, drag] of [{ columnEdge: 1, deltaTwips: 600 }, { paintedRowTwips: 300, rowDeltaTwips: 450 }].entries()) {
      const refused = await client.edit(intent(index + 1, 0, 'resizeObject', {
        handle: cell.handle, expectVersion: initial.frame.payload.documentVersion!, ...drag,
      }));
      expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'locked-target' });
    }
    expect(JSON.stringify(engine.tablePayload('body:sdt0', 0))).toBe(held);
    const at = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 0 };
    expect((await client.edit(intent(3, 0, 'select', { selection: { anchor: at, focus: at } }))).outcomes[0]?.status).toBe('noop');
    expect((await client.edit(intent(4, 0, 'insertText', { text: 'x' }))).outcomes[0]?.status).toBe('applied');
    expect(engine.paragraphs('body')[0]?.text).toBe('xSeed');
  } finally { client.destroy(); }
}, TIMEOUT);

test('what hangs on a change goes on when a lock refused it in this very document, and not when anything else did', async () => {
  const bodyXml = THREE_COLUMNS.replace('<w:tbl>', '<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent><w:tbl>') +
    '<w:p><w:r><w:t>Held</w:t></w:r></w:p></w:sdtContent></w:sdt><w:p><w:r><w:t>After</w:t></w:r></w:p>';
  const { client, engine, initial } = await openWorker({ bodyXml });
  try {
    const at = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 0 };
    const drag = { handle: initial.frame.payload.geometry!.objects.find(object => object.kind === 'cell')!.handle, columnEdge: 1, deltaTwips: 600 };
    const both = async (seq: number, basis: number, expectVersion: string) => {
      const refused = await client.edit(intent(seq, basis, 'resizeObject', { ...drag, expectVersion }));
      const typed = await client.edit({ ...intent(seq + 1, basis, 'insertText', { text: 'x' }), afterSeq: seq });
      return { typed, told: [refused, typed].map(({ outcomes: [outcome] }) => [outcome!.status, outcome!.reason, outcome!.inert]) };
    };
    await client.edit(intent(1, 0, 'select', { selection: { anchor: at, focus: at } }));
    const first = initial.frame.payload.documentVersion!, here = await both(2, 0, first);
    expect(here.told).toEqual([['refused', 'locked-target', true], ['applied', undefined, undefined]]);
    const now = here.typed.frame!.payload.documentVersion!;
    expect((await both(4, 1, first)).told).toEqual([['refused', 'stale-version', undefined], ['cancelled', 'dependency-refused', undefined]]);
    expect((await both(6, 0, now)).told).toEqual([['refused', 'locked-target', undefined], ['cancelled', 'dependency-refused', undefined]]);
    expect(engine.paragraphs('body')[0]?.text).toBe('xSeed');
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker drags the borders of a table in an open field of a locked content control', async () => {
  const control = (properties: string, content: string) => `<w:sdt><w:sdtPr>${properties}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
  const [seed, held] = [THREE_COLUMNS.slice(0, THREE_COLUMNS.indexOf('<w:tbl>')), THREE_COLUMNS.slice(THREE_COLUMNS.indexOf('<w:tbl>'))];
  const end = '<w:p><w:r><w:t>End</w:t></w:r></w:p>';
  const { client, engine, initial } = await openWorker({ bodyXml: seed +
    control('<w:id w:val="9"/><w:lock w:val="contentLocked"/>', control('<w:id w:val="10"/>', held + end) + end) + end });
  try {
    const cell = initial.frame.payload.geometry!.objects.find(object => object.kind === 'cell')!;
    const dragged = await client.edit(intent(1, 0, 'resizeObject', {
      handle: cell.handle, expectVersion: initial.frame.payload.documentVersion!, columnEdge: 1, deltaTwips: 600,
    }));
    expect(dragged.outcomes[0]?.status).toBe('applied');
    expect(engine.tablePayload('body:sdt0:sdt0', 0)).toHaveProperty('grid', [2040, 840, 1440]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker row border drags set an at-least height in one undo step and never start below the stored height', async () => {
  const { client, engine, initial } = await openWorker({ bodyXml: THREE_COLUMNS });
  try {
    const cell = initial.frame.payload.geometry!.objects.find(object => object.kind === 'cell')!;
    const trPr = () => (engine.tablePayload('body', 0) as { rows: { trPr: Record<string, unknown> }[] }).rows[0]!.trPr;
    const drag = (seq: number, paintedRowTwips: number, rowDeltaTwips: number) => client.edit(intent(seq, seq - 1, 'resizeObject', {
      handle: cell.handle, expectVersion: engine.proposalEngine.version(), paintedRowTwips, rowDeltaTwips,
    }));
    expect((await drag(1, 300, 450)).outcomes[0]?.status).toBe('applied');
    expect(trPr()).toMatchObject({ height: 750, heightRule: 'atLeast' });
    expect((await drag(2, 100, 150)).outcomes[0]?.status).toBe('applied');
    expect(trPr()).toMatchObject({ height: 900, heightRule: 'atLeast' });
    expect((await drag(3, 900, 0)).outcomes[0]?.status).toBe('noop');
    expect((await client.edit(intent(4, 3, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect(trPr()).toMatchObject({ height: 750 });
    expect((await client.edit(intent(5, 4, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect(trPr().height ?? null).toBeNull();
    expect(trPr().heightRule ?? null).toBeNull();
    expect((await drag(6, 300, -5000)).outcomes[0]?.status).toBe('applied');
    expect(trPr()).toMatchObject({ height: 15, heightRule: 'atLeast' });
    const current = engine.proposalEngine.version();
    for (const [index, payload] of [{ paintedRowTwips: 300 }, { rowDeltaTwips: 100 }, { paintedRowTwips: -1, rowDeltaTwips: 100 },
      { paintedRowTwips: 300, rowDeltaTwips: 1.5 }, { paintedRowTwips: 300, rowDeltaTwips: 100, columnEdge: 1, deltaTwips: 100 },
      { paintedRowTwips: 300, rowDeltaTwips: 100, widthTwips: 2000 }].entries()) {
      expect((await client.edit(intent(7 + index, 6, 'resizeObject', { handle: cell.handle, expectVersion: current, ...payload } as never))).outcomes[0])
        .toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    }
    expect(trPr()).toMatchObject({ height: 15 });
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker row border drags follow their cell when a peer inserts a row above', async () => {
  const { client, engine, initial } = await openWorker({ bodyXml: THREE_COLUMNS });
  const remote = await createResidentEngineSession(undefined, 8302);
  try {
    remote.loadState(engine.encodeState());
    const cell = initial.frame.payload.geometry!.objects.find(object => object.kind === 'cell')!;
    const vector = engine.encodeStateVector();
    remote.insertRow({ story: 'body', tableIndex: 0, row: 0, column: 0 }, 'above');
    engine.applyUpdate(remote.encodeStateAsUpdate(vector));
    const resized = await client.edit(intent(1, 0, 'resizeObject', {
      handle: cell.handle, expectVersion: engine.proposalEngine.version(), paintedRowTwips: 300, rowDeltaTwips: 450,
    }));
    expect(resized.outcomes[0]?.status).toBe('applied');
    const rows = (engine.tablePayload('body', 0) as { rows: { trPr: Record<string, unknown> }[] }).rows;
    expect(rows).toHaveLength(2);
    expect(rows[0]!.trPr.height ?? null).toBeNull();
    expect(rows[1]!.trPr).toMatchObject({ height: 750, heightRule: 'atLeast' });
  } finally {
    remote.destroy();
    client.destroy();
  }
}, TIMEOUT);

for (const kind of ['insertPageBreak', 'insertSectionBreak'] as const) {
  test(`worker safety refuses ${kind} in a cell before mutation and keeps commands usable`, async () => {
    const { client, engine, point } = await openWorker({ bodyXml: '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1440"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>', prepare(engine) {
      const story = 'body:t0:r0c0';
      return { story, paraId: engine.geometryReader.paragraphSpans(story)[0]!.paraId, offset: 4 };
    } });
    try {
      const version = engine.proposalEngine.version();
      const vector = engine.encodeStateVector();
      const at = { ...point, offset: kind === 'insertPageBreak' ? 4 : 0 };
      const refused = await client.edit(intent(1, 0, kind, {
        ...(kind === 'insertSectionBreak' ? { type: 'nextPage' } : {}),
        selection: { anchor: at, focus: at },
      }));
      expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-selection' });
      expect(refused.version).toBe(0);
      expect(engine.proposalEngine.version()).toBe(version);
      expect(engine.encodeStateVector()).toEqual(vector);
      const selected = await client.edit(intent(2, 0, kind, {
        ...(kind === 'insertSectionBreak' ? { type: 'continuous' } : {}),
        selection: { anchor: { ...point, offset: 0 }, focus: point },
      }));
      expect(selected.outcomes[0]?.status).toBe('refused');
      expect(engine.paragraphs(point.story)[0]!.text).toBe('Cell');
      expect((await client.edit(intent(3, 0, 'insertText', { text: '!' }))).outcomes[0]?.status).toBe('applied');
    } finally { client.destroy(); }
  }, TIMEOUT);
}

test('worker safety resizes the issued cell rather than the table story suffix ordinal', async () => {
  const { client, engine, point } = await openWorker({ bodyXml:
    '<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r></w:p>' +
    '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1440"/><w:gridCol w:w="1440"/></w:tblGrid>' +
    '<w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
  });
  try {
    const inserted = await client.edit(intent(1, 0, 'insertTable', { rows: 1, columns: 1, selection: { anchor: point, focus: point } }));
    const cell = inserted.frame!.payload.geometry!.objects.find(object => object.kind === 'cell' && object.story === inserted.selection!.focus.story)!;
    expect(cell.story).toMatch(/^body:t1:r0c0~\d+$/);
    const resized = await client.edit(intent(2, 1, 'resizeObject', { handle: cell.handle, widthTwips: 1234, expectVersion: inserted.frame!.payload.documentVersion! }));
    expect(resized.outcomes[0]?.status).toBe('applied');
    expect(engine.tablePayload('body', 0)).toHaveProperty('grid', [1234]);
    expect(engine.tablePayload('body', 1)).toHaveProperty('grid', [1440, 1440]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker safety refuses removed cell handles when a new table reuses the story', async () => {
  const { client, engine } = await openWorker();
  try {
    const inserted = await client.edit(intent(1, 0, 'insertTable', { rows: 1, columns: 1 }));
    const old = inserted.frame!.payload.geometry!.objects.find(object => object.kind === 'cell')!;
    await client.edit(intent(2, 1, 'undo', {}));
    const replacement = await client.edit(intent(3, 2, 'insertTable', { rows: 1, columns: 1 }));
    const current = replacement.frame!.payload.geometry!.objects.find(object => object.kind === 'cell')!;
    expect(current.story).toBe(old.story);
    const before = engine.tablePayload('body', 0);
    const refused = await client.edit(intent(4, 3, 'resizeObject', { handle: old.handle, widthTwips: 1234, expectVersion: replacement.frame!.payload.documentVersion! }));
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'stale-object' });
    expect(current.handle).not.toBe(old.handle);
    expect(engine.tablePayload('body', 0)).toEqual(before);
    expect((await client.edit(intent(5, 3, 'resizeObject', { handle: current.handle, widthTwips: 1234, expectVersion: replacement.frame!.payload.documentVersion! }))).outcomes[0]?.status).toBe('applied');
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker safety refuses malformed proposal anchors atomically without poisoning commands', async () => {
  const { client, engine } = await openWorker();
  try {
    const identities = await client.documentRead({ kind: 'paragraphIdentities' });
    const paragraph = identities.value.paragraphs[0]!.session!;
    const suggest = { author: 'Ada', date: '2026-01-01' };
    const refused = await client.edit(intent(1, 0, 'propose', { expectVersion: identities.version, proposals: [
      { id: 'valid', op: 'insertText', at: 'end', paragraph, text: '!', suggest },
      { id: 'invalid', op: 'insertText', at: 'end', paragraph: {} as typeof paragraph, text: '!', suggest },
    ] }));
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    expect(engine.proposalEngine.version()).toBe(identities.version);
    expect((await client.documentRead({ kind: 'reviewSnapshot' })).value!.proposals.proposals).toEqual([]);
    expect((await client.edit(intent(2, 0, 'insertText', { text: '!' }))).outcomes[0]?.status).toBe('applied');
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker safety never labels an old frame with a queued proposal preview version', async () => {
  const { client, point } = await openWorker();
  try {
    const identities = await client.documentRead({ kind: 'paragraphIdentities' });
    await client.edit(intent(1, 0, 'propose', { expectVersion: identities.version, proposals: [{
      id: 'one', op: 'replaceText', paragraph: identities.value.paragraphs[0]!.session!,
      search: 'Seed', replaceWith: 'Bud', suggest: { author: 'Ada', date: '2026-01-01' },
    }] }));
    const before = (await client.documentRead({ kind: 'reviewSnapshot' })).value!;
    expect(before.proposals.proposals[0]!.revisionIds.length).toBeGreaterThan(0);
    expect(await client.documentRead({ kind: 'readReview' })).toEqual({
      version: before.version, value: { revisions: [], comments: [] },
    });
    const decided = client.edit(intent(2, 1, 'setProposalStates', { expectVersion: before.version, expectPreviewVersion: before.previewVersion, changes: [{ id: 'one', state: 'accepted' }] }));
    const read = client.documentRead({ kind: 'reviewSnapshot', expectPreviewVersion: before.previewVersion + 1 });
    const selected = editWithFrame(client, { ...intent(3, 2, 'select', { selection: { anchor: point, focus: point } }), afterSeq: 2 });
    const [decision, snapshot, selection] = await Promise.all([decided, read, selected]);
    expect(decision.outcomes[0]?.status).toBe('applied');
    expect(snapshot.value === null || snapshot.value.frameEpoch > before.frameEpoch).toBe(true);
    const current = (await client.documentRead({ kind: 'reviewSnapshot', expectPreviewVersion: before.previewVersion + 1 })).value!;
    expect(current.frameEpoch).toBe(selection.frame!.revision);
    expect(current.previewVersion).toBe(before.previewVersion + 1);
  } finally { client.destroy(); }
}, TIMEOUT);

test.each([
  ['acceptRevision', 'insertion'],
  ['rejectRevision', 'insertion'],
  ['acceptRevision', 'deletion'],
  ['rejectRevision', 'deletion'],
] as const)('worker %s can resolve one source revision beside another (%s survives save and reopen)', async (kind, survivorKind) => {
  const survivor = { author: 'Bea', date: '2026-01-02T00:00:00Z', kind: survivorKind, preview: 'Second' };
  const survivorAttributes = `w:id="2" w:author="${survivor.author}" w:date="${survivor.date}"`;
  const survivorXml = survivorKind === 'insertion'
    ? `<w:ins ${survivorAttributes}><w:r><w:t>Second</w:t></w:r></w:ins>`
    : `<w:del ${survivorAttributes}><w:r><w:delText>Second</w:delText></w:r></w:del>`;
  const { client, engine } = await openWorker({ bodyXml:
    '<w:p w14:paraId="00000001"><w:ins w:id="1" w:author="Ada" w:date="2026-01-01T00:00:00Z">' +
    `<w:r><w:t>First</w:t></w:r></w:ins><w:r><w:t>|</w:t></w:r>${survivorXml}</w:p>`,
  });
  const reopened = new ResidentEngineWorkerClient(startWorker(8302));
  try {
    const before = await client.documentRead({ kind: 'readRevisions' });
    expect(before.value.map(({ preview }) => preview).sort()).toEqual(['First', 'Second']);
    const target = before.value.find(({ preview }) => preview === 'First')!;
    const survivorId = before.value.find(({ preview }) => preview === 'Second')!.revisionId;
    const result = await client.edit(intent(1, 0, kind, { revisionId: target.revisionId, expectVersion: before.version }));
    expect(result.outcomes[0]?.status).toBe('applied');
    const after = await client.documentRead({ kind: 'readRevisions' });
    expect(after.value).toEqual([expect.objectContaining({ ...survivor, revisionId: survivorId })]);
    const resolvedText = kind === 'acceptRevision' ? 'First' : '';
    expect(engine.paragraphs('body')[0]?.text).toBe(`${resolvedText}|Second`);

    const bytes = new Uint8Array((await client.save({ comments: [] })).bytes);
    const { hostJson } = await reopened.open(bytes, { generation: 'd1-command-worker' });
    expect(facadeModule.decodeDocxHostJson(hostJson, bytes).document.warnings ?? []).toEqual([]);
    const revisions = await reopened.documentRead({ kind: 'readRevisions' });
    expect(revisions.value).toEqual([expect.objectContaining(survivor)]);
    const paragraphs = await reopened.documentRead({ kind: 'readParagraphs', request: { view: 'accepted' } });
    expect(paragraphs.value).toMatchObject({ ok: true, paragraphs: [
      { text: `${resolvedText}|${survivorKind === 'insertion' ? 'Second' : ''}` },
    ] });
  } finally { reopened.destroy(); client.destroy(); }
}, TIMEOUT);

test('worker safety repairs selection after rejecting a suggested table before ordered typing', async () => {
  const { client, engine } = await openWorker();
  try {
    const inserted = await client.edit(intent(1, 0, 'insertTable', { rows: 1, columns: 1, suggesting: { name: 'Ada', date: '2026-01-01' } }));
    expect(inserted.selection!.focus.story).toMatch(/^body:t0:r0c0~\d+$/);
    const revisionId = engine.geometryReader.listRevisions()[0]!.revisionId;
    const rejected = await client.edit(intent(2, 1, 'rejectRevision', { revisionId, expectVersion: engine.proposalEngine.version() }));
    expect(rejected.outcomes[0]?.status).toBe('applied');
    expect(rejected.selection).toMatchObject({ focus: { story: 'body' } });
    expect((await client.edit({ ...intent(3, 2, 'insertText', { text: '!' }), afterSeq: 2 })).outcomes[0]?.status).toBe('applied');
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker withdrawal ignores missing targets and retries after settlement as a no-op', async () => {
  const { client, engine } = await openWorker();
  try {
    const identities = await client.documentRead({ kind: 'paragraphIdentities' });
    await client.edit(intent(1, 0, 'propose', { expectVersion: identities.version, proposals: [{
      id: 'one', op: 'insertText', at: 'end', paragraph: identities.value.paragraphs[0]!.session!,
      text: '!', suggest: { author: 'Ada', date: '2026-01-01' },
    }] }));
    const before = (await client.documentRead({ kind: 'reviewSnapshot' })).value!;
    const withdrawn = await client.edit(intent(2, 1, 'withdrawProposals', { ids: ['one', 'missing'], expectVersion: before.version }));
    expect(withdrawn.outcomes[0]).toMatchObject({ status: 'applied' });
    const after = (await client.documentRead({ kind: 'reviewSnapshot' })).value!;
    expect(after.proposals.proposals).toEqual([]);
    expect(after.revisions).toEqual([]);
    const settled = engine.encodeState();
    expect((await client.edit(intent(3, 2, 'withdrawProposals', { ids: ['one'], expectVersion: after.version }))).outcomes[0]?.status).toBe('noop');
    expect(engine.encodeState()).toEqual(settled);
  } finally { client.destroy(); }
}, TIMEOUT);

const OUTER_TABLE = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1440"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>';
const syntheticParagraphs = (count: number) => Array.from({ length: count }, (_, index) =>
  '<w:p w14:paraId="' + (index + 1).toString(16).padStart(8, '0') + '"><w:r><w:t>Seed paragraph ' + index + '</w:t></w:r></w:p>').join('');

test('equal rows use the layout after typed text and repeat as a noop', async () => {
  const row = (index: number, properties: string) => `<w:tr>${properties}<w:tc><w:p><w:r><w:t>Row ${index}</w:t></w:r></w:p></w:tc></w:tr>`;
  const bodyXml = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1440"/></w:tblGrid>${Array.from({ length: 80 }, (_, index) =>
    row(index, index === 79 ? '<w:trPr><w:trHeight w:val="600" w:hRule="atLeast"/></w:trPr>' : '')).join('')}</w:tbl><w:p/>`;
  const { client, engine } = await openWorker({ bodyXml, prepare(engine) {
    const story = 'body:t0:r0c0';
    return { story, paraId: engine.geometryReader.paragraphSpans(story)[0]!.paraId, offset: 5 };
  } });
  const heights = () => (engine.tablePayload('body', 0) as unknown as { rows: { trPr?: { height?: number } }[] }).rows.map(({ trPr }) => trPr?.height);
  try {
    const typed = await client.edit(intent(1, 0, 'insertText', { text: '!' }));
    const equal = await client.edit(intent(2, typed.version, 'setTableProperties', { op: 'equalRows' }));
    expect(equal.outcomes[0]?.status).toBe('applied');
    expect(heights()).toEqual(new Array(80).fill(600));
    const again = await client.edit(intent(3, equal.version, 'setTableProperties', { op: 'equalRows' }));
    expect(again.outcomes[0]?.status).toBe('noop');
  } finally { client.destroy(); }
}, TIMEOUT);

test('round two page release retains a matching review preview frame', async () => {
  const { client } = await openWorker({ bodyXml: syntheticParagraphs(120), displayWindow: [0, 2] });
  try {
    const full = await client.requestFullFrame();
    const frame = applyFrameDeltaOwned(null, decodeFrameDelta(full.frame!.payload.frame));
    expect(frame.pages[1]!.page.unbuilt).not.toBe(true);
    const before = (await client.documentRead({ kind: 'reviewSnapshot' })).value!;
    const released = await client.releasePages([{ index: 1, pageId: frame.pages[1]!.pageId.toString() }], frame.frameEpoch);
    expect('superseded' in released).toBe(false);
    const review = (await client.documentRead({ kind: 'reviewSnapshot', expectPreviewVersion: before.previewVersion })).value;
    expect(review).not.toBeNull();
    expect(review!.previewVersion).toBe(before.previewVersion);
    expect(review!.frameEpoch).toBeGreaterThan(before.frameEpoch);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a proposal decision computes its review once for all the reads of its frame', async () => {
  const { client, engine } = await openWorker();
  try {
    const ids = await client.documentRead({ kind: 'paragraphIdentities' });
    await client.edit(intent(1, 0, 'propose', { expectVersion: ids.version, proposals: [{
      id: 'one', op: 'replaceText', paragraph: ids.value.paragraphs[0]!.session!,
      search: 'Seed', replaceWith: 'Bud', suggest: { author: 'Ada', date: '2026-01-01' },
    }] }));
    const before = (await client.documentRead({ kind: 'reviewSnapshot' })).value!;
    const computed = spyOn(engine, 'commentProjection');
    try {
      for (const [seq, state] of [[2, 'rejected'], [3, 'proposed']] as const) {
        computed.mockClear();
        const decided = await client.edit(intent(seq, seq - 1, 'setProposalStates', {
          expectVersion: before.version, expectPreviewVersion: before.previewVersion + seq - 2, changes: [{ id: 'one', state }],
        }));
        expect(decided.outcomes[0]?.status).toBe('applied');
        const reads = await Promise.all([
          client.documentRead({ kind: 'reviewSnapshot' }),
          client.documentRead({ kind: 'reviewSnapshot', expectPreviewVersion: before.previewVersion + seq - 1 }),
          client.documentRead({ kind: 'reviewSnapshot' }),
        ]);
        expect(reads.map(read => read.value?.proposals.proposals[0]?.state)).toEqual([state, state, state]);
        expect(computed.mock.calls.length).toBeLessThanOrEqual(new Set(reads.map(read => read.value!.frameEpoch)).size);
      }
    } finally { computed.mockRestore(); }
  } finally { client.destroy(); }
}, TIMEOUT);

test('repeated review reads follow proposal decisions, comments, edits and undo', async () => {
  const { client, engine } = await openWorker({ bodyXml: syntheticParagraphs(2) });
  try {
    const review = async () => {
      const [first, second] = await Promise.all([
        client.documentRead({ kind: 'reviewSnapshot' }), client.documentRead({ kind: 'reviewSnapshot' }),
      ]);
      expect(second.value).toEqual(first.value);
      expect(first.value!.version).toBe(engine.proposalEngine.version());
      expect(first.value!.comments).toEqual(engine.listComments());
      expect(first.value!.revisions).toEqual(engine.geometryReader.listRevisions());
      return first.value!;
    };
    const ids = await client.documentRead({ kind: 'paragraphIdentities' });
    await client.edit(intent(1, 0, 'propose', { expectVersion: ids.version, proposals: [{
      id: 'one', op: 'replaceText', paragraph: ids.value.paragraphs[0]!.session!,
      search: 'Seed', replaceWith: 'Bud', suggest: { author: 'Ada', date: '2026-01-01' },
    }] }));
    const proposed = await review();
    expect(proposed.proposals.proposals[0]?.state).toBe('proposed');
    await client.edit(intent(2, 1, 'setProposalStates', {
      expectVersion: proposed.version, expectPreviewVersion: proposed.previewVersion, changes: [{ id: 'one', state: 'rejected' }],
    }));
    const rejected = await review();
    expect(rejected.version).toBe(proposed.version);
    expect(rejected.previewVersion).toBe(proposed.previewVersion + 1);
    expect(rejected.proposals.proposals[0]?.state).toBe('rejected');
    const paraId = engine.geometryReader.paragraphSpans('body')[1]!.paraId;
    const range = { story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 4 } };
    await client.edit(intent(3, 2, 'addComment', { ranges: [range], author: 'Ada', date: '2026-01-01', body: 'Note', expectVersion: rejected.version }));
    const commented = await review();
    expect(commented.comments).toHaveLength(1);
    expect(commented.uiComments).toHaveLength(1);
    const id = commented.comments[0]!.id;
    expect(commented.commentGeometry[id]!.length).toBeGreaterThan(0);
    await client.edit(intent(4, 3, 'updateComment', { id, patch: { done: true }, expectVersion: commented.version }));
    const resolved = await review();
    expect(resolved.comments[0]).toMatchObject({ id, done: true });
    expect(resolved.uiComments?.[0]?.done).toBe(true);
    const at = { story: 'body', paraId, offset: 0 };
    await client.edit(intent(5, 4, 'insertText', {
      text: 'New ', selection: { anchor: at, focus: at }, suggesting: { name: 'Ada', date: '2026-01-01' },
    }));
    const edited = await review();
    expect(edited.version).not.toBe(resolved.version);
    expect(edited.revisions.length).toBeGreaterThan(resolved.revisions.length);
    expect((await client.edit(intent(6, 5, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    const undone = await review();
    expect(undone.version).not.toBe(edited.version);
    expect(undone.revisions.length).toBeLessThan(edited.revisions.length);
  } finally { client.destroy(); }
}, TIMEOUT);

test('round two rejected inner table repairs to the nearest live cell story', async () => {
  const { client, engine } = await openWorker({ bodyXml: OUTER_TABLE, prepare(engine) {
    const story = 'body:t0:r0c0';
    return { story, paraId: engine.geometryReader.paragraphSpans(story)[0]!.paraId, offset: 4 };
  } });
  try {
    await client.edit(intent(1, 0, 'insertTable', { rows: 1, columns: 1, suggesting: { name: 'Ada', date: '2026-01-01' } }));
    const revisionId = engine.geometryReader.listRevisions()[0]!.revisionId;
    const rejected = await client.edit(intent(2, 1, 'rejectRevision', { revisionId, expectVersion: engine.proposalEngine.version() }));
    expect(rejected.selection!.focus.story).toBe('body:t0:r0c0');
    expect((await client.edit({ ...intent(3, 2, 'insertText', { text: '!' }), afterSeq: 2 })).outcomes[0]?.status).toBe('applied');
  } finally { client.destroy(); }
}, TIMEOUT);

for (const kind of ['header', 'footer', 'footnote', 'nested'] as const) {
  test('round two accepted table deletion repairs text and cell selection in ' + kind, async () => {
    const parent = kind === 'nested' ? 'body:t0:r0c0' : kind === 'footnote' ? 'fn:1' : kind === 'header' ? 'hf:rIdHeader' : 'hf:rIdFooter';
    const { client, engine } = await openWorker({ headersFooters: kind === 'header' || kind === 'footer', notes: kind === 'footnote',
      ...(kind === 'nested' ? { bodyXml: OUTER_TABLE } : {}), prepare(engine) {
        const paraId = engine.geometryReader.paragraphSpans(parent)[0]!.paraId;
        const inserted = engine.insertTable({ story: parent, paraId, offset: 0 }, 1, 1);
        const spans = engine.geometryReader.paragraphSpans(parent);
        const owner = spans.find((_, index) => engine.paragraphSegments(parent, [index])[0]!.some(segment => segment.kind === 'embed' && segment.embedKind === 'table'))!;
        engine.deleteRange({ story: parent, start: { paraId: owner.paraId, offset: 0 }, end: { paraId: owner.paraId, offset: 1 } }, { name: 'Ada', date: '2026-01-01' });
        const cell = { ...inserted.table, row: 0, column: 0 };
        engine.setCellSelection({ anchor: cell, head: cell });
        const story = inserted.createdStoryIds[0]!;
        return { story, paraId: engine.geometryReader.paragraphSpans(story)[0]!.paraId, offset: 0 };
      } });
    try {
      const revisionId = engine.geometryReader.listRevisions()[0]!.revisionId;
      const accepted = await client.edit(intent(1, 0, 'acceptRevision', { revisionId, expectVersion: engine.proposalEngine.version() }));
      expect(accepted.outcomes[0]?.status).toBe('applied');
      expect(accepted.selection!.focus.story).toBe(parent);
      expect(() => engine.cellSelection()).not.toThrow();
      expect((await client.edit({ ...intent(2, 1, 'insertText', { text: '!' }), afterSeq: 1 })).outcomes[0]?.status).toBe('applied');
    } finally { client.destroy(); }
  }, TIMEOUT);
}

test('round two repair helper works after an external story removal', async () => {
  const actions = await import('./residentCommandActions');
  const repair = (actions as unknown as { repairCommandSelection: (engine: unknown, state: unknown) => boolean }).repairCommandSelection;
  expect(typeof repair).toBe('function');
  const { client, engine, initial } = await openWorker({ bodyXml: OUTER_TABLE, prepare(engine) {
    return { story: 'body:t0:r0c0', paraId: engine.geometryReader.paragraphSpans('body:t0:r0c0')[0]!.paraId, offset: 4 };
  } });
  try {
    const inserted = await client.edit(intent(1, 0, 'insertTable', { rows: 1, columns: 1, suggesting: { name: 'Ada', date: '2026-01-01' } }));
    const state = { readOnly: false, selection: inserted.selection, storedMarks: null, stickyPositions: new Map() };
    engine.rejectChange({ revisionId: engine.geometryReader.listRevisions()[0]!.revisionId });
    expect(repair(engine, state)).toBe(true);
    expect(state.selection!.focus.story).toBe('body:t0:r0c0');
    expect(() => engine.cellSelection()).not.toThrow();
    expect(initial.selection).not.toBeNull();
  } finally { client.destroy(); }
}, TIMEOUT);

test('round two object geometry reads only paragraphs on resident pages', async () => {
  const { readResidentFrameGeometry } = await import('./residentObjectGeometry');
  const { client, engine, initial } = await openWorker({ bodyXml: syntheticParagraphs(1000), displayWindow: [0, 1] });
  try {
    const frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
    const read = spyOn(engine, 'paragraphSegments'), positions = spyOn(engine as PositionReader, 'positionSegments');
    try {
      await readResidentFrameGeometry(engine, frame, initial.selection ?? null, 1);
      expect([...read.mock.calls, ...positions.mock.calls].reduce((total, [, indices]) => total + indices.length, 0)).toBeLessThan(100);
    } finally { read.mockRestore(); positions.mockRestore(); }
  } finally { client.destroy(); }
}, TIMEOUT);

test('frame geometry reads the resident layout without a second display list or segment reads for text', async () => {
  const { readResidentFrameGeometry } = await import('./residentObjectGeometry');
  const { loadRustDisplayListQueryEngine } = await import('../layout/render/rustDisplayList');
  const { client, engine, initial } = await openWorker({ bodyXml: syntheticParagraphs(200), displayWindow: [0, 1] });
  try {
    const frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
    const opened = spyOn(await loadRustDisplayListQueryEngine(), 'openDisplayList');
    const segments = spyOn(engine, 'paragraphSegments'), positions = spyOn(engine as PositionReader, 'positionSegments');
    try {
      const geometry = await readResidentFrameGeometry(engine, frame, initial.selection ?? null, 1);
      expect(geometry.objects.filter(object => object.kind === 'text').length).toBeGreaterThan(10);
      expect(opened.mock.calls).toHaveLength(0);
      expect(segments.mock.calls).toHaveLength(0);
      expect(positions.mock.calls).toHaveLength(0);
    } finally { opened.mockRestore(); segments.mockRestore(); positions.mockRestore(); }
  } finally { client.destroy(); }
}, TIMEOUT);

for (const offset of [0, 4]) {
  test('round two break page insertion persists and undoes at offset ' + offset, async () => {
    const { client, engine, point } = await openWorker();
    try {
      const at = { ...point, offset };
      const inserted = await client.edit(intent(1, 0, 'insertPageBreak', { selection: { anchor: at, focus: at } }));
      expect(inserted.outcomes[0]?.status).toBe('applied');
      expect(inserted.version).toBe(1);
      expect(inserted.selection!.focus.offset).toBe(1);
      expect(engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(offset ? ['Seed', '', ''] : ['Seed']);
      const { parseDocx } = await import('../docx/parser');
      const reopened = await parseDocx((await client.save({ comments: [] })).bytes);
      expect(JSON.stringify(reopened.package.document)).toContain('"breakType":"page"');
      expect((await client.edit(intent(2, 1, 'undo', {}))).outcomes[0]?.status).toBe('applied');
      expect(engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['Seed']);
      expect((await client.edit(intent(3, 2, 'insertText', { text: '!' }))).outcomes[0]?.status).toBe('applied');
    } finally { client.destroy(); }
  }, TIMEOUT);
}

test('a page break at the end of the document keeps two pages after saving and reopening', async () => {
  const text = 'Seed';
  const { client, engine, init } = await openWorker({
    bodyXml: `<w:p w14:paraId="00000001">${textRun(text)}</w:p>`,
  });
  const reopened = await createResidentEngineSession();
  try {
    const at = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: text.length };
    const inserted = await client.edit(intent(1, 0, 'insertPageBreak', { selection: { anchor: at, focus: at } }));
    expect(inserted.outcomes[0]?.status).toBe('applied');
    expect(JSON.parse(engine.retainedLayoutJson()).layout.pages).toHaveLength(2);
    const bytes = (await client.save({ comments: [] })).bytes;
    const paragraphs = savedBody(bytes).match(/<w:p\b[^>]*(?:\/>|>[\s\S]*?<\/w:p>)/g)!;
    expect(paragraphs.at(-2)).toContain('<w:br w:type="page"/>');
    expect(paragraphs.at(-1)).not.toMatch(/<w:(?:r|hyperlink|sdt)\b/);
    reopened.openDocx(new Uint8Array(bytes));
    const fontBytes = init.fonts[0]!;
    if (!(fontBytes instanceof Uint8Array)) throw new Error('Font bytes unavailable');
    const font = reopened.registerFont(fontBytes);
    const request = JSON.parse(init.layoutInput);
    request.measurement.fontChains = { 'liberation sans|0|0': [font] };
    reopened.layoutDocumentWithRegionsRetained(JSON.stringify(request));
    expect(JSON.parse(reopened.retainedLayoutJson()).layout.pages).toHaveLength(2);
  } finally { reopened.destroy(); client.destroy(); }
}, TIMEOUT);

test('round two break commands refuse a cell before mutation', async () => {
  const { client, engine } = await openWorker({ bodyXml: OUTER_TABLE, prepare(engine) {
    const story = 'body:t0:r0c0';
    return { story, paraId: engine.geometryReader.paragraphSpans(story)[0]!.paraId, offset: 4 };
  } });
  try {
    const before = engine.proposalEngine.version();
    for (const [index, kind] of ['insertPageBreak', 'insertSectionBreak'].entries()) {
      const result = await client.edit(intent(index + 1, 0, kind!, kind === 'insertSectionBreak' ? { type: 'nextPage' } : {}));
      expect(result.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-selection' });
      expect(engine.proposalEngine.version()).toBe(before);
    }
  } finally { client.destroy(); }
}, TIMEOUT);

for (const type of ['nextPage', 'continuous'] as const) {
  test('round two break section insertion persists and undoes for ' + type, async () => {
    const { client, engine } = await openWorker();
    try {
      const inserted = await client.edit(intent(1, 0, 'insertSectionBreak', { type }));
      expect(inserted.outcomes[0]?.status).toBe('applied');
      expect(inserted.version).toBe(1);
      expect(inserted.selection!.focus.offset).toBe(0);
      expect(engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['Seed', '']);
      const sections = (await client.documentRead({ kind: 'sectionProperties' })).value.sections;
      expect(sections).toHaveLength(2);
      expect(sections.map(section => section.properties.sectionStart ?? null)).toEqual([null, type]);
      const { parseDocx } = await import('../docx/parser');
      const reopened = await parseDocx((await client.save({ comments: [] })).bytes);
      expect(reopened.package.document.sections).toHaveLength(2);
      expect(reopened.package.document.sections!.map(section => section.properties.sectionStart ?? null)).toEqual([null, type]);
      const undo = await client.edit(intent(2, 1, 'undo', {}));
      expect(undo.outcomes[0]?.status).toBe('applied');
      expect(engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['Seed']);
      expect(engine.sectionProperties().sections).toHaveLength(1);
      expect((await client.edit(intent(3, 2, 'insertText', { text: '!' }))).outcomes[0]?.status).toBe('applied');
    } finally { client.destroy(); }
  }, TIMEOUT);
}

test('round two break sections preserve current and existing closing properties', async () => {
  const { client, engine } = await openWorker({ bodyXml: '<w:p w14:paraId="00000001"><w:pPr><w:sectPr><w:type w:val="continuous"/><w:pgMar w:left="1800"/></w:sectPr></w:pPr><w:r><w:t>Seed</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>', prepare(engine) {
    const paraId = engine.geometryReader.paragraphSpans('body')[0]!.paraId;
    engine.setSectionMargins(paraId, { marginLeft: 1800 });
    return { story: 'body', paraId, offset: 4 };
  } });
  try {
    const inserted = await client.edit(intent(1, 0, 'insertSectionBreak', { type: 'nextPage' }));
    expect(inserted.outcomes[0]?.status).toBe('applied');
    const sections = engine.sectionProperties().sections;
    expect(sections).toHaveLength(3);
    expect(sections[0]!.properties).toMatchObject({ sectionStart: 'continuous', marginLeft: 1800 });
    expect(sections[1]!.properties).toMatchObject({ sectionStart: 'nextPage', marginLeft: 1800 });
    const { parseDocx } = await import('../docx/parser');
    expect((await parseDocx((await client.save({ comments: [] })).bytes)).package.document.sections).toHaveLength(3);
    expect((await client.edit(intent(2, 1, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect(engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['Seed', 'Tail']);
    expect(engine.sectionProperties().sections).toHaveLength(2);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a section read limited to paragraphs matches the full read through typing and section edits', async () => {
  const { client, engine } = await openWorker({ bodyXml: '<w:p w14:paraId="00000001"><w:pPr><w:tabs><w:tab w:val="right" w:pos="4320"/></w:tabs><w:sectPr><w:type w:val="continuous"/></w:sectPr></w:pPr><w:r><w:t>Seed</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>' });
  try {
    const expectLimitedMatchesFull = async () => {
      const full = (await client.documentRead({ kind: 'sectionProperties' })).value;
      const wanted = engine.paragraphs('body').slice(0, 1).map(({ paraId }) => ({ story: 'body', paraId }));
      const limited = (await client.documentRead({ kind: 'sectionProperties', paragraphs: [...wanted, { story: 'body', paraId: 'missing' }] })).value;
      expect(limited).toEqual({ ...full, paragraphs: full.paragraphs.filter(({ paraId }) => paraId === wanted[0]!.paraId) });
      return limited;
    };
    expect((await expectLimitedMatchesFull()).paragraphs[0]!.tabs).toEqual([expect.objectContaining({ alignment: 'right' })]);
    expect((await client.edit(intent(1, 0, 'insertText', { text: '!' }))).outcomes[0]?.status).toBe('applied');
    expect((await expectLimitedMatchesFull()).sections).toHaveLength(2);
    expect((await client.edit(intent(2, 1, 'insertSectionBreak', { type: 'nextPage' }))).outcomes[0]?.status).toBe('applied');
    expect((await expectLimitedMatchesFull()).sections).toHaveLength(3);
    expect((await client.edit(intent(3, 2, 'insertSectionBreak', { type: 'nextPage' }))).outcomes[0]?.status).toBe('applied');
    expect((await expectLimitedMatchesFull()).sections).toHaveLength(4);
    expect((await client.edit(intent(4, 3, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect((await expectLimitedMatchesFull()).sections).toHaveLength(3);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a section read limited to paragraphs puts header and footnote stories after the body', async () => {
  const { client, engine } = await openWorker({ headersFooters: true, notes: true,
    sectPr: '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:footerReference w:type="default" r:id="rIdFooter"/></w:sectPr>',
    bodyXml: '<w:p w14:paraId="00000001"><w:pPr><w:sectPr><w:type w:val="continuous"/></w:sectPr></w:pPr><w:r><w:t>Seed</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>' });
  try {
    const [closing, tail] = engine.paragraphs('body').map(({ paraId }) => paraId);
    const header = engine.paragraphs('hf:rIdHeader')[0]!.paraId;
    const note = engine.paragraphs('fn:1')[0]!.paraId;
    const limited = (await client.documentRead({ kind: 'sectionProperties', paragraphs: [
      { story: 'fn:1', paraId: note }, { story: 'hf:rIdHeader', paraId: header },
      { story: 'body', paraId: tail! }, { story: 'body', paraId: closing! },
    ] })).value;
    expect(limited.sections).toHaveLength(2);
    expect(limited.paragraphs.map(({ story, paraId }) => `${story}:${paraId}`)).toEqual([
      `body:${closing}`, `body:${tail}`, `fn:1:${note}`, `hf:rIdHeader:${header}`,
    ]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a section read limited to paragraphs follows a remote paragraph id change', async () => {
  const { client, engine } = await openWorker({ bodyXml: '<w:p w14:paraId="00000001"><w:pPr><w:sectPr><w:type w:val="continuous"/></w:sectPr></w:pPr><w:r><w:t>Seed</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>' });
  const remote = await createYrsSession({ clientId: 8322 });
  try {
    const before = engine.paragraphs('body')[0]!.paraId;
    expect((await client.documentRead({ kind: 'sectionProperties', paragraphs: [] })).value.sections[0]!.section).toBe(before);
    remote.loadState(engine.encodeState());
    remote.applyRawOps('body', [{ op: 'setEmbedAttr', index: remote.paragraphs('body')[0]!.text.length, key: 'paraId', value: 'remote-first' }]);
    await client.applyRemoteUpdate(remote.encodeStateAsUpdate(engine.encodeStateVector()));
    const after = engine.paragraphs('body')[0]!.paraId;
    expect(after).not.toBe(before);
    const full = (await client.documentRead({ kind: 'sectionProperties' })).value;
    const limited = (await client.documentRead({ kind: 'sectionProperties', paragraphs: [] })).value;
    expect(full.sections[0]!.section).toBe(after);
    expect(limited.sections[0]!.section).toBe(after);
    expect(limited.sections).toEqual(full.sections);
  } finally { remote.destroy(); client.destroy(); }
}, TIMEOUT);

test('a section read limited to paragraphs follows a local paragraph id change', async () => {
  const { client, engine } = await openWorker({ bodyXml: '<w:p w14:paraId="00000001"><w:pPr><w:sectPr><w:type w:val="continuous"/></w:sectPr></w:pPr><w:r><w:t>Seed</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>' });
  try {
    const before = engine.paragraphs('body')[0]!.paraId;
    expect((await client.documentRead({ kind: 'sectionProperties', paragraphs: [] })).value.sections[0]!.section).toBe(before);
    engine.applyRawOps('body', [{ op: 'setEmbedAttr', index: engine.paragraphs('body')[0]!.text.length, key: 'paraId', value: 'local-first' }]);
    expect(engine.paragraphs('body')[0]!.paraId).toBe('local-first');
    const full = (await client.documentRead({ kind: 'sectionProperties' })).value;
    const limited = (await client.documentRead({ kind: 'sectionProperties', paragraphs: [] })).value;
    expect(full.sections[0]!.section).toBe('local-first');
    expect(limited.sections[0]!.section).toBe('local-first');
    expect(limited.sections).toEqual(full.sections);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a legacy section break lowers on the worker as a section split', async () => {
  const { client, engine } = await openWorker({ bodyXml: '<w:p w14:paraId="00000001"><w:pPr><w:sectPr><w:type w:val="continuous"/><w:pgMar w:left="1800"/></w:sectPr></w:pPr><w:r><w:t>Seed</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>' });
  const remote = await createYrsSession({ clientId: 8311 });
  try {
    remote.loadState(engine.encodeState());
    remote.insertSectionBreak({ story: 'body', paraId: remote.paragraphs('body')[0]!.paraId, offset: 2 }, 'nextPage');
    await client.applyRemoteUpdate(remote.encodeStateAsUpdate(engine.encodeStateVector()));
    expect(engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['Se', 'ed', 'Tail']);
    expect(remote.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['Se', 'ed', 'Tail']);
    const sections = engine.sectionProperties().sections;
    expect(sections).toHaveLength(3);
    expect(sections[0]!.properties).toMatchObject({ sectionStart: 'continuous', marginLeft: 1800 });
    expect(sections[1]!.properties).toMatchObject({ sectionStart: 'nextPage', marginLeft: 1800 });
    const { parseDocx } = await import('../docx/parser');
    expect((await parseDocx((await client.save({ comments: [] })).bytes)).package.document.sections).toHaveLength(3);
  } finally { remote.destroy(); client.destroy(); }
}, TIMEOUT);

test('a legacy section break in the final section copies its properties and keeps its start', async () => {
  const bodyXml = '<w:p><w:r><w:t>Seed</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>';
  const sectPr = '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:type w:val="evenPage"/><w:pgMar w:left="2000"/></w:sectPr>';
  const { client, engine } = await openWorker({ bodyXml, sectPr, headersFooters: true });
  const remote = await createYrsSession({ clientId: 8312 });
  try {
    remote.openDocx(syntheticDocument(true, false, false, bodyXml, sectPr), false);
    remote.loadState(engine.encodeState());
    remote.insertSectionBreak({ story: 'body', paraId: remote.paragraphs('body')[1]!.paraId, offset: 2 }, 'nextPage');
    await client.applyRemoteUpdate(remote.encodeStateAsUpdate(engine.encodeStateVector()));
    expect(engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['Seed', 'Ta', 'il']);
    const sections = engine.sectionProperties().sections;
    expect(sections).toHaveLength(2);
    expect(sections[0]!.properties).toMatchObject({ sectionStart: 'evenPage', marginLeft: 2000 });
    expect(sections[1]!.properties).toMatchObject({ sectionStart: 'nextPage', marginLeft: 2000 });
    const { parseDocx } = await import('../docx/parser');
    expect((await parseDocx((await client.save({ comments: [] })).bytes)).package.headers?.size).toBe(1);
  } finally { remote.destroy(); client.destroy(); }
}, TIMEOUT);

test('a resident section break undoes in one step', async () => {
  const { client, engine } = await openWorker({ sectPr: '<w:sectPr><w:pgMar w:left="1800"/></w:sectPr>' });
  try {
    const paraId = engine.paragraphs('body')[0]!.paraId;
    engine.insertSectionBreak({ story: 'body', paraId, offset: 2 }, 'nextPage');
    expect(engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['Se', 'ed']);
    expect(engine.undo()).toBe(true);
    expect(engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['Seed']);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a legacy section break keeps the closing section margins on both halves', async () => {
  const { client, engine } = await openWorker({ bodyXml: '<w:p><w:pPr><w:sectPr><w:pgMar w:left="1800"/></w:sectPr></w:pPr><w:r><w:t>Seed</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>' });
  const remote = await createYrsSession({ clientId: 8314 });
  try {
    engine.setSectionMargins(engine.sectionProperties().sections[0]!.section, { marginLeft: 2400 });
    remote.loadState(engine.encodeState());
    const paraId = remote.paragraphs('body')[0]!.paraId;
    remote.setParagraphAttrs({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 0 } }, { other: { sectPr: { marginLeft: 1800 } } });
    remote.insertSectionBreak({ story: 'body', paraId, offset: 2 }, 'nextPage');
    await client.applyRemoteUpdate(remote.encodeStateAsUpdate(engine.encodeStateVector()));
    const sections = engine.sectionProperties().sections;
    expect(sections).toHaveLength(3);
    expect(sections[0]!.properties).toMatchObject({ marginLeft: 2400 });
    expect(sections[1]!.properties).toMatchObject({ sectionStart: 'nextPage', marginLeft: 2400 });
  } finally { remote.destroy(); client.destroy(); }
}, TIMEOUT);

test('a legacy section break refuses table cells and state-only final sections', async () => {
  const bodyXml = '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>Tail</w:t></w:r></w:p>';
  const { client, engine } = await openWorker({ bodyXml });
  const remote = await createYrsSession({ clientId: 8315 });
  try {
    remote.loadState(engine.encodeState());
    const cell = remote.paragraphs('body:t0:r0c0');
    expect(cell.map(paragraph => paragraph.text)).toEqual(['Cell']);
    expect(() => remote.insertSectionBreak({ story: 'body:t0:r0c0', paraId: cell[0]!.paraId, offset: 2 }, 'nextPage')).toThrow('body paragraphs');
    expect(remote.paragraphs('body:t0:r0c0')).toHaveLength(1);
    expect(remote.paragraphs('body').map(paragraph => paragraph.text)).toEqual(engine.paragraphs('body').map(paragraph => paragraph.text));
  } finally { remote.destroy(); client.destroy(); }
  const origin = await createYrsSession({ clientId: 8316 });
  const stateOnly = await createYrsSession({ clientId: 8317 });
  try {
    origin.openDocx(syntheticDocument(false, false, false, bodyXml), true);
    stateOnly.loadState(origin.encodeState());
    const tail = stateOnly.paragraphs('body').at(-1)!;
    expect(() => stateOnly.insertSectionBreak({ story: 'body', paraId: tail.paraId, offset: 2 }, 'nextPage')).toThrow('section properties');
    expect(stateOnly.paragraphs('body').map(paragraph => paragraph.text)).toEqual(origin.paragraphs('body').map(paragraph => paragraph.text));
  } finally { stateOnly.destroy(); origin.destroy(); }
}, TIMEOUT);

test('a legacy section break in a final section with an empty sectPr lowers on the worker', async () => {
  const { client, engine } = await openWorker();
  const remote = await createYrsSession({ clientId: 8318 });
  try {
    remote.openDocx(syntheticDocument(), false);
    remote.loadState(engine.encodeState());
    remote.insertSectionBreak({ story: 'body', paraId: remote.paragraphs('body')[0]!.paraId, offset: 2 }, 'nextPage');
    await client.applyRemoteUpdate(remote.encodeStateAsUpdate(engine.encodeStateVector()));
    expect(engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['Se', 'ed']);
    const sections = engine.sectionProperties().sections;
    expect(sections).toHaveLength(2);
    expect(sections[1]!.properties).toMatchObject({ sectionStart: 'nextPage' });
  } finally { remote.destroy(); client.destroy(); }
}, TIMEOUT);

test('a legacy final-section break gives the closed section the headers it inherits', async () => {
  const bodyXml = '<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr></w:pPr><w:r><w:t>First</w:t></w:r></w:p><w:p><w:r><w:t>Seed</w:t></w:r></w:p>';
  const { client, engine } = await openWorker({ bodyXml, sectPr: '<w:sectPr/>', headersFooters: true });
  const remote = await createYrsSession({ clientId: 8319 });
  try {
    remote.openDocx(syntheticDocument(true, false, false, bodyXml, '<w:sectPr/>'), false);
    remote.loadState(engine.encodeState());
    const sectPr = (text: string) => {
      const properties = remote.paragraphs('body').find(paragraph => paragraph.text === text)!.properties;
      return (properties.sectPr ?? properties._sectionProperties) as SectionProperties;
    };
    remote.insertSectionBreak({ story: 'body', paraId: remote.paragraphs('body')[1]!.paraId, offset: 2 }, 'nextPage');
    expect(sectPr('Se').headerReferences).toEqual(sectPr('First').headerReferences);
    await client.applyRemoteUpdate(remote.encodeStateAsUpdate(engine.encodeStateVector()));
    expect(engine.sectionProperties().sections).toHaveLength(3);
  } finally { remote.destroy(); client.destroy(); }
}, TIMEOUT);

test('a legacy final-section break after an earlier split keeps each section on the worker', async () => {
  const bodyXml = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr><w:r><w:t>First</w:t></w:r></w:p><w:p><w:r><w:t>Seed</w:t></w:r></w:p>';
  const sectPr = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';
  const { client, engine } = await openWorker({ bodyXml, sectPr });
  const remote = await createYrsSession({ clientId: 8320 });
  try {
    remote.openDocx(syntheticDocument(false, false, false, bodyXml, sectPr), false);
    remote.loadState(engine.encodeState());
    remote.insertSectionBreak({ story: 'body', paraId: remote.paragraphs('body')[0]!.paraId, offset: 2 }, 'continuous');
    const seed = remote.paragraphs('body').find(paragraph => paragraph.text === 'Seed')!;
    remote.insertSectionBreak({ story: 'body', paraId: seed.paraId, offset: 2 }, 'nextPage');
    await client.applyRemoteUpdate(remote.encodeStateAsUpdate(engine.encodeStateVector()));
    expect(engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['Fi', 'rst', 'Se', 'ed']);
    const sections = engine.sectionProperties().sections;
    expect(sections.map(section => section.properties.pageWidth)).toEqual([12240, 12240, 11906, 11906]);
    expect(sections.at(-1)!.properties).toMatchObject({ sectionStart: 'nextPage' });
  } finally { remote.destroy(); client.destroy(); }
}, TIMEOUT);

test('page breaks land past leading blocks on both session kinds', async () => {
  const bodyXml = '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>Tail</w:t></w:r></w:p><w:p><w:r><w:t>Seed</w:t></w:r></w:p>';
  const { client, engine } = await openWorker({ bodyXml });
  const remote = await createYrsSession({ clientId: 8316 });
  try {
    remote.loadState(engine.encodeState());
    const spans = engine.geometryReader.paragraphSpans('body').length;
    const tail = remote.paragraphs('body').findIndex(paragraph => paragraph.text === 'Tail');
    remote.insertPageBreak({ story: 'body', paraId: remote.paragraphs('body')[tail]!.paraId, offset: 0 });
    await client.applyRemoteUpdate(remote.encodeStateAsUpdate(engine.encodeStateVector()));
    expect(engine.geometryReader.paragraphSpans('body')).toHaveLength(spans);
    expect(engine.paragraphSegments('body', [tail])[0]!.slice(0, 2).map(segment => segment.kind === 'embed' ? segment.embedKind : segment.kind)).toEqual(['table', 'pageBreak']);
    const seed = engine.paragraphs('body').findIndex(paragraph => paragraph.text === 'Seed');
    const target = engine.insertPageBreak({ story: 'body', paraId: engine.paragraphs('body')[seed]!.paraId, offset: 2 });
    expect(engine.geometryReader.paragraphSpans('body')).toHaveLength(spans + 1);
    expect(target).toMatchObject({ paraId: engine.paragraphs('body')[seed + 1]!.paraId, offset: 0 });
    expect(engine.paragraphSegments('body', [seed + 1])[0]![0]).toMatchObject({ kind: 'embed', embedKind: 'pageBreak' });
    expect((await client.save({ comments: [] })).bytes.byteLength).toBeGreaterThan(0);
  } finally { remote.destroy(); client.destroy(); }
}, TIMEOUT);

const alone = test.skipIf(!readFieldsInChanges);

test('a legacy page break inside a paragraph splits it before the break', async () => {
  const { client, engine } = await openWorker({ bodyXml: '<w:p><w:r><w:t>Seed</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>' });
  const remote = await createYrsSession({ clientId: 8313 });
  try {
    remote.loadState(engine.encodeState());
    remote.insertPageBreak({ story: 'body', paraId: remote.paragraphs('body')[0]!.paraId, offset: 2 });
    await client.applyRemoteUpdate(remote.encodeStateAsUpdate(engine.encodeStateVector()));
    expect(engine.geometryReader.paragraphSpans('body')).toHaveLength(3);
    const segments = engine.paragraphSegments('body', [1])[0]!;
    expect(segments[0]).toMatchObject({ kind: 'embed', embedKind: 'pageBreak' });
    expect(segments.flatMap(segment => segment.kind === 'text' ? [segment.text] : []).join('')).toBe('ed');
  } finally { remote.destroy(); client.destroy(); }
}, TIMEOUT);

test('round two break sections remain editable through section property commands', async () => {
  const { client, engine } = await openWorker();
  try {
    expect((await client.edit(intent(1, 0, 'insertSectionBreak', { type: 'nextPage' }))).outcomes[0]?.status).toBe('applied');
    const snapshot = (await client.documentRead({ kind: 'sectionProperties' })).value;
    const properties = await client.edit(intent(2, 1, 'setSectionProperties', {
      section: snapshot.sections[0]!.section, patch: { marginLeft: 1800, sectionStart: 'continuous' }, expectVersion: snapshot.version,
    }));
    if (properties.outcomes[0]?.status !== 'applied') throw new Error(JSON.stringify(properties.outcomes[0]));
    expect(properties.outcomes[0]?.status).toBe('applied');
    expect(engine.sectionProperties().sections[0]!.properties).toMatchObject({ marginLeft: 1800, sectionStart: 'continuous' });
    const { parseDocx } = await import('../docx/parser');
    const saved = await parseDocx((await client.save({ comments: [] })).bytes);
    expect(saved.package.document.sections![0]!.properties).toMatchObject({ marginLeft: 1800, sectionStart: 'continuous' });
    expect((await client.edit(intent(3, 2, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect(engine.sectionProperties().sections[0]!.properties.sectionStart).toBe(snapshot.sections[0]!.properties.sectionStart);
    expect((await client.edit(intent(4, 3, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect(engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['Seed']);
  } finally { client.destroy(); }
}, TIMEOUT);

type BreakStart = 'continuous' | 'nextPage' | 'oddPage' | 'evenPage';
const otherStart = (type: BreakStart) => type === 'continuous' ? 'nextPage' : 'continuous';
const sectPrXml = (type: string) => `<w:sectPr><w:type w:val="${type}"/></w:sectPr>`;
const sectionParagraph = (id: number, text: string, sectPr = '') =>
  `<w:p w14:paraId="${id.toString(16).padStart(8, '0')}">${sectPr ? `<w:pPr>${sectPr}</w:pPr>` : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const SECTION_BREAK_CASES: {
  name: string; paragraph: number; body: (type: BreakStart) => string; sectPr: string;
  pages: Record<BreakStart, string[]>; sections: (type: BreakStart) => [string, string | null][];
}[] = [{
  name: 'the final section', paragraph: 0,
  body: () => sectionParagraph(1, 'BeforeAfter'),
  sectPr: '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>',
  pages: { continuous: ['BeforeAfter'], nextPage: ['Before', 'After'], oddPage: ['Before', '', 'After'], evenPage: ['Before', 'After'] },
  sections: type => [['Before', null], ['', type]],
}, {
  name: 'a paragraph ending a section', paragraph: 0,
  body: type => sectionParagraph(1, 'BeforeAfter', sectPrXml(otherStart(type))) + sectionParagraph(2, 'Tail'),
  sectPr: sectPrXml('continuous'),
  pages: { continuous: ['BeforeAfterTail'], nextPage: ['Before', 'AfterTail'], oddPage: ['Before', '', 'AfterTail'], evenPage: ['Before', 'AfterTail'] },
  sections: type => [['Before', otherStart(type)], ['After', type], ['', 'continuous']],
}, {
  name: 'the middle of three sections', paragraph: 1,
  body: type => sectionParagraph(1, 'One', sectPrXml('continuous')) + sectionParagraph(2, 'BeforeAfter') +
    sectionParagraph(3, 'Mid', sectPrXml(otherStart(type))) + sectionParagraph(4, 'Three'),
  sectPr: sectPrXml('continuous'),
  pages: { continuous: ['One', 'BeforeAfterMidThree'], nextPage: ['OneBefore', 'AfterMidThree'], oddPage: ['OneBefore', '', 'AfterMidThree'], evenPage: ['OneBefore', 'AfterMidThree'] },
  sections: type => [['One', 'continuous'], ['Before', otherStart(type)], ['Mid', type], ['', 'continuous']],
}];

function pageTexts(frame: RetainedFrame): string[] {
  return frame.displayList.pages.map(({ primitives }) => primitives
    .map(primitive => primitive.kind === 'glyphRun' || primitive.kind === 'text' ? primitive.text : '').join(''));
}

function savedDocumentXml(bytes: ArrayBuffer): string {
  return new TextDecoder().decode(unzipContainer(new Uint8Array(bytes))['word/document.xml']!);
}

function savedBody(bytes: ArrayBuffer): string {
  const xml = savedDocumentXml(bytes);
  return xml.slice(xml.indexOf('<w:body>'), xml.indexOf('</w:body>'));
}

function savedSectionStarts(bytes: ArrayBuffer): [string, string | null][] {
  const sectPr = /<w:sectPr\b(?:[^>]*\/>|[\s\S]*?<\/w:sectPr>)/;
  const start = (xml: string) => /<w:type\b[^>]*\bw:val="([^"]*)"/.exec(xml)?.[1] ?? null;
  const sections: [string, string | null][] = [];
  const rest = savedDocumentXml(bytes).replace(/<w:p(?:\s[^>]*[^/>])?>[\s\S]*?<\/w:p>/g, paragraph => {
    const found = sectPr.exec(paragraph)?.[0];
    if (found) sections.push([[...paragraph.matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/g)].map(match => match[1]).join(''), start(found)]);
    return '';
  });
  const final = sectPr.exec(rest)?.[0];
  return final ? [...sections, ['', start(final)]] : sections;
}

for (const scenario of SECTION_BREAK_CASES) {
  for (const type of ['continuous', 'nextPage', 'oddPage', 'evenPage'] as const) {
    test(`section break ${type} starts the section after the caret in ${scenario.name}`, async () => {
      const open = () => openWorker({ bodyXml: scenario.body(type), sectPr: scenario.sectPr, prepare(engine) {
        return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[scenario.paragraph]!.paraId, offset: 6 };
      } });
      const neutralXml = await open().then(async ({ client, initial }) => {
        try {
          const margins = { section: 'final', margins: { marginLeft: 2880 }, expectVersion: initial.frame.payload.documentVersion! };
          expect((await client.edit(intent(1, 0, 'setSectionMargins', margins))).outcomes[0]?.status).toBe('applied');
          await client.save({ comments: [] });
          expect((await client.edit(intent(2, 1, 'undo', {}))).outcomes[0]?.status).toBe('applied');
          return savedDocumentXml((await client.save({ comments: [] })).bytes);
        } finally { client.destroy(); }
      });
      const { client, engine, initial } = await open();
      try {
        const original = savedBody((await client.save({ comments: [] })).bytes);
        const inserted = await client.edit(intent(1, 0, 'insertSectionBreak', { type }));
        expect(inserted).toMatchObject({ version: 1, outcomes: [{ status: 'applied' }] });
        const acked = [...inserted.frame!.payload.pageFrames ?? [], inserted.frame!.payload.frame]
          .reduce((frame, delta) => applyFrameDeltaOwned(frame, decodeFrameDelta(delta)), applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame)));
        const frame = applyFrameDeltaOwned(null, decodeFrameDelta((await client.requestFullFrame()).frame!.payload.frame));
        const pages = scenario.pages[type];
        expect(pageTexts(acked)).toEqual(pages);
        expect(pageTexts(frame)).toEqual(pages);
        const layout = JSON.parse(engine.retainedLayoutJson()) as { layout: { pages: { parityFiller?: boolean }[] } };
        expect(layout.layout.pages.map(page => page.parityFiller === true)).toEqual(pages.map(text => text === ''));
        const expected = scenario.sections(type);
        const snapshot = (await client.documentRead({ kind: 'sectionProperties' })).value;
        expect(snapshot.sections.map((section): string | null => section.properties.sectionStart ?? null)).toEqual(expected.map(([, start]) => start));
        for (const { properties } of engine.paragraphs('body')) {
          const sectPr = (properties.sectPr ?? properties._sectionProperties) as { sectionStart?: string } | undefined;
          expect(properties.sectionBreakType ?? null).toBe(sectPr?.sectionStart ?? null);
        }
        expect(savedSectionStarts((await client.save({ comments: [] })).bytes)).toEqual(expected);
        const undone = await client.edit(intent(2, 1, 'undo', {}));
        expect(undone).toMatchObject({ version: 2, outcomes: [{ status: 'applied' }], editState: { canUndo: false } });
        const restored = (await client.save({ comments: [] })).bytes;
        expect(savedBody(restored)).toBe(original);
        expect(savedDocumentXml(restored)).toBe(neutralXml);
      } finally { client.destroy(); }
    }, TIMEOUT);
  }
}

const UNTYPED_FOLLOWER_PAGES: Record<BreakStart, string[]> = {
  continuous: ['BeforeAfter', 'Tail'], nextPage: ['Before', 'After', 'Tail'],
  oddPage: ['Before', '', 'After', 'Tail'], evenPage: ['Before', 'After', 'Tail'],
};

for (const type of ['continuous', 'nextPage', 'oddPage', 'evenPage'] as const) {
  test(`section break ${type} leaves a following untyped section on a new page`, async () => {
    const { client } = await openWorker({ bodyXml: sectionParagraph(1, 'BeforeAfter', '<w:sectPr/>') + sectionParagraph(2, 'Tail'),
      sectPr: '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>', prepare(engine) {
        return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 6 };
      } });
    const fullFrame = async () => applyFrameDeltaOwned(null, decodeFrameDelta((await client.requestFullFrame()).frame!.payload.frame));
    try {
      expect(pageTexts(await fullFrame())).toEqual(['BeforeAfter', 'Tail']);
      expect((await client.edit(intent(1, 0, 'insertSectionBreak', { type }))).outcomes[0]?.status).toBe('applied');
      expect(pageTexts(await fullFrame())).toEqual(UNTYPED_FOLLOWER_PAGES[type]);
      expect(savedSectionStarts((await client.save({ comments: [] })).bytes)).toEqual([['Before', null], ['After', type], ['', null]]);
    } finally { client.destroy(); }
  }, TIMEOUT);
}

const commentXml = (id: number) => `<w:comment w:id="${id}" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:p><w:r><w:t>Note ${id}</w:t></w:r></w:p></w:comment>`;
const commented = (id: number, content: string) =>
  `<w:commentRangeStart w:id="${id}"/>${content}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
const textRun = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const savedMarks = (xml: string) => ({
  page: xml.match(/<w:br w:type="page"\/>/g)?.length ?? 0,
  column: xml.match(/<w:br w:type="column"\/>/g)?.length ?? 0,
  ranges: xml.match(/<w:commentRangeStart\b/g)?.length ?? 0,
});

async function sourceComments(bodyXml: string, comments: string) {
  const { parseDocx } = await import('../docx/parser');
  return (await parseDocx(syntheticDocument(false, false, false, bodyXml, undefined, comments).buffer as ArrayBuffer)).package.document.comments ?? [];
}

for (const comment of [false, true]) {
  test(`remote page and column breaks survive worker saves without a local break command${comment ? ' beside a saved comment' : ''}`, async () => {
    const bodyXml = sectionParagraph(1, 'One') + `<w:p w14:paraId="00000002">${comment ? commented(1, textRun('Two')) : textRun('Two')}</w:p>` +
      sectionParagraph(3, 'Three');
    const comments = comment ? commentXml(1) : undefined;
    const { client, engine } = await openWorker({ bodyXml, comments });
    const remote = await createResidentEngineSession();
    try {
      remote.loadState(engine.encodeState());
      const two = remote.geometryReader.paragraphSpans('body')[1]!;
      remote.insertPageBreak({ story: 'body', paraId: two.paraId, offset: 0 });
      const three = remote.geometryReader.paragraphSpans('body').slice(0, 2).reduce((index, span) => index + span.length + 1, 0);
      remote.applyRawOps('body', [{ op: 'insertEmbed', index: three, kind: 'columnBreak', payload: {} }]);
      await client.applyRemoteUpdate(remote.encodeStateAsUpdate(engine.encodeStateVector()));
      const host = comment ? await sourceComments(bodyXml, comments!) : [];
      for (let save = 0; save < 2; save += 1) {
        const xml = savedDocumentXml((await client.save({ comments: host })).bytes);
        expect(savedMarks(xml)).toEqual({ page: 1, column: 1, ranges: comment ? 1 : 0 });
        expect(xml.indexOf('w:type="page"')).toBeLessThan(xml.indexOf('>Two<'));
        expect(xml.indexOf('w:type="column"')).toBeGreaterThan(xml.indexOf('>Two<'));
        expect(xml.indexOf('w:type="column"')).toBeLessThan(xml.indexOf('>Three<'));
      }
    } finally { remote.destroy(); client.destroy(); }
  }, TIMEOUT);
}

for (const kind of ['pageBreak', 'columnBreak'] as const) {
  test(`a remote ${kind} after the final paragraph survives worker saves and a reopen`, async () => {
    const { client, engine } = await openWorker({ bodyXml: sectionParagraph(1, 'Tail') });
    const remote = await createResidentEngineSession();
    const [own, other] = kind === 'pageBreak' ? ['page', 'column'] as const : ['column', 'page'] as const;
    try {
      remote.loadState(engine.encodeState());
      const end = remote.storySegments('body').reduce((index, segment) => index + (segment.kind === 'text' ? segment.text.length : 1), 0);
      remote.applyRawOps('body', [{ op: 'insertEmbed', index: end, kind, payload: {} }]);
      await client.applyRemoteUpdate(remote.encodeStateAsUpdate(engine.encodeStateVector()));
      for (let save = 0; save < 2; save += 1) {
        const bytes = (await client.save({ comments: [] })).bytes;
        const xml = savedDocumentXml(bytes);
        const marks = savedMarks(xml);
        expect([marks[own], marks[other]]).toEqual([1, 0]);
        expect(xml.indexOf(`<w:br w:type="${own}"/>`)).toBeGreaterThan(xml.indexOf('>Tail<'));
        const reopened = await createResidentEngineSession();
        try {
          reopened.openDocx(new Uint8Array(bytes));
          expect(reopened.storySegments('body').filter(segment => segment.kind === 'embed' && segment.embedKind === kind)).toHaveLength(1);
        } finally { reopened.destroy(); }
      }
    } finally { remote.destroy(); client.destroy(); }
  }, TIMEOUT);
}

test('a commanded page break and an authored column break survive comment saves', async () => {
  const bodyXml = `<w:p w14:paraId="00000001">${commented(1, textRun('First'))}</w:p>` +
    `<w:p w14:paraId="00000002">${commented(2, textRun('Col') + '<w:r><w:br w:type="column"/></w:r>' + textRun('umn'))}</w:p>` +
    sectionParagraph(3, 'Tail');
  const comments = commentXml(1) + commentXml(2);
  const { client } = await openWorker({ bodyXml, comments, prepare(engine) {
    return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 2 };
  } });
  try {
    const host = await sourceComments(bodyXml, comments);
    const inserted = await client.edit(intent(1, 0, 'insertPageBreak', {}));
    expect(inserted.outcomes[0]?.status).toBe('applied');
    let version = inserted.version;
    const snapshot = await client.documentRead({ kind: 'reviewSnapshot' });
    const ids = snapshot.value!.comments.map(({ id }) => id);
    expect(ids).toHaveLength(2);
    for (const [index, id] of ids.entries()) {
      const read = await client.documentRead({ kind: 'reviewSnapshot' });
      const updated = await client.edit(intent(index + 2, version, 'updateComment', { id, patch: { body: `Updated ${id}` }, expectVersion: read.version }));
      expect(updated.outcomes[0]?.status).toBe('applied');
      version = updated.version;
      expect(savedMarks(savedDocumentXml((await client.save({ comments: host })).bytes))).toEqual({ page: 1, column: 1, ranges: 2 });
    }
  } finally { client.destroy(); }
}, TIMEOUT);

for (const comment of [true, false]) {
  test(`an authored page break stays in its edited paragraph through worker saves${comment ? ' beside a saved comment' : ''}`, async () => {
    const content = textRun('Left') + '<w:r><w:br w:type="page"/></w:r>' + textRun('Right');
    const bodyXml = `<w:p w14:paraId="00000001">${comment ? commented(1, content) : content}</w:p>` + sectionParagraph(2, 'Tail');
    const comments = comment ? commentXml(1) : undefined;
    const { client, engine } = await openWorker({ bodyXml, comments });
    const texts = (xml: string) => [...xml.matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/g)].map(match => match[1]).join('');
    try {
      const host = comment ? await sourceComments(bodyXml, comments!) : [];
      const at = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 1 };
      expect((await client.edit(intent(1, 0, 'insertText', { text: '+', selection: { anchor: at, focus: at } }))).outcomes[0]?.status).toBe('applied');
      for (let save = 0; save < 2; save += 1) {
        const xml = savedDocumentXml((await client.save({ comments: host })).bytes);
        expect(savedMarks(xml)).toEqual({ page: 1, column: 0, ranges: comment ? 1 : 0 });
        const paragraphs = xml.match(/<w:p(?:\s[^>]*[^/>])?>[\s\S]*?<\/w:p>/g) ?? [];
        const owner = paragraphs.find(paragraph => paragraph.includes('w14:paraId="00000001"')) ?? '';
        expect(owner.split('<w:br w:type="page"/>').map(texts)).toEqual(['L+eft', 'Right']);
        expect(paragraphs.find(paragraph => paragraph.includes('>Tail<'))).not.toContain('<w:br');
      }
    } finally { client.destroy(); }
  }, TIMEOUT);
}

async function openAuthoredBreakRegression(comment: boolean, type: 'page' | 'column' = 'page') {
  const content = textRun('Left') + `<w:r><w:br w:type="${type}"/></w:r>` + textRun('Right');
  const bodyXml = `<w:p w14:paraId="00000001">${comment ? commented(1, content) : content}</w:p>` + sectionParagraph(2, 'Tail');
  const comments = comment ? commentXml(1) : undefined;
  const host = comment ? await sourceComments(bodyXml, comments!) : [];
  return { ...await openWorker({ bodyXml, comments }), host };
}

function nativeBreakCounts(engine: Awaited<ReturnType<typeof createResidentEngineSession>>): [number, number] {
  const segments = engine.storySegments('body');
  return ['pageBreak', 'columnBreak'].map(kind => segments.filter(segment =>
    segment.kind === 'embed' && segment.embedKind === kind).length) as [number, number];
}

async function expectAuthoredBreakSaves(
  opened: Awaited<ReturnType<typeof openAuthoredBreakRegression>>,
  expected: [number, number]
) {
  for (let save = 0; save < 2; save += 1) {
    expect(nativeBreakCounts(opened.engine)).toEqual(expected);
    const marks = savedMarks(savedDocumentXml((await opened.client.save({ comments: opened.host })).bytes));
    expect([marks.page, marks.column]).toEqual(expected);
    expect(nativeBreakCounts(opened.engine)).toEqual(expected);
  }
}

for (const comment of [true, false]) {
  const suffix = comment ? ' beside a saved comment' : '';
  test(`a locally deleted authored page break stays deleted after editing its paragraph${suffix}`, async () => {
    const opened = await openAuthoredBreakRegression(comment);
    const { client, engine } = opened;
    try {
      expect(nativeBreakCounts(engine)).toEqual([1, 0]);
      const tail = { story: 'body', paraId: engine.paragraphs('body')[1]!.paraId, offset: 0 };
      const deleted = await client.edit(intent(1, 0, 'deleteForward', { selection: { anchor: tail, focus: tail } }));
      expect(deleted.outcomes[0]?.status).toBe('applied');
      expect(nativeBreakCounts(engine)).toEqual([0, 0]);
      const first = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 1 };
      expect((await client.edit(intent(2, deleted.version, 'insertText', {
        text: '+', selection: { anchor: first, focus: first },
      }))).outcomes[0]?.status).toBe('applied');
      await expectAuthoredBreakSaves(opened, [0, 0]);
    } finally { client.destroy(); }
  });

  test(`an authored page break is written once after Enter splits its paragraph${suffix}`, async () => {
    const opened = await openAuthoredBreakRegression(comment);
    const { client, engine } = opened;
    try {
      expect(nativeBreakCounts(engine)).toEqual([1, 0]);
      const at = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 2 };
      expect((await client.edit(intent(1, 0, 'paragraphBreak', {
        selection: { anchor: at, focus: at },
      }))).outcomes[0]?.status).toBe('applied');
      expect(engine.paragraphs('body')).toHaveLength(3);
      await expectAuthoredBreakSaves(opened, [1, 0]);
    } finally { client.destroy(); }
  });

  test(`a deleted authored column break is not replayed when its paragraph is edited${suffix}`, async () => {
    const opened = await openAuthoredBreakRegression(comment, 'column');
    const { client, engine } = opened;
    try {
      expect(nativeBreakCounts(engine)).toEqual([0, 1]);
      const tail = { story: 'body', paraId: engine.paragraphs('body')[1]!.paraId, offset: 0 };
      const deleted = await client.edit(intent(1, 0, 'deleteForward', { selection: { anchor: tail, focus: tail } }));
      expect(deleted.outcomes[0]?.status).toBe('applied');
      expect(nativeBreakCounts(engine)).toEqual([0, 0]);
      const first = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 1 };
      expect((await client.edit(intent(2, deleted.version, 'insertText', {
        text: '+', selection: { anchor: first, focus: first },
      }))).outcomes[0]?.status).toBe('applied');
      await expectAuthoredBreakSaves(opened, [0, 0]);
    } finally { client.destroy(); }
  });

  test(`an authored page break is written once through split undo and redo${suffix}`, async () => {
    const opened = await openAuthoredBreakRegression(comment);
    const { client, engine } = opened;
    try {
      expect(nativeBreakCounts(engine)).toEqual([1, 0]);
      const at = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 2 };
      expect((await client.edit(intent(1, 0, 'paragraphBreak', {
        selection: { anchor: at, focus: at },
      }))).outcomes[0]?.status).toBe('applied');
      expect(engine.paragraphs('body')).toHaveLength(3);
      await expectAuthoredBreakSaves(opened, [1, 0]);
      const beforeUndo = await client.requestFullFrame();
      expect((await client.edit(intent(2, beforeUndo.version, 'undo', {}))).outcomes[0]?.status).toBe('applied');
      expect(engine.paragraphs('body')).toHaveLength(2);
      await expectAuthoredBreakSaves(opened, [1, 0]);
      const beforeRedo = await client.requestFullFrame();
      expect((await client.edit(intent(3, beforeRedo.version, 'redo', {}))).outcomes[0]?.status).toBe('applied');
      expect(engine.paragraphs('body')).toHaveLength(3);
      await expectAuthoredBreakSaves(opened, [1, 0]);
    } finally { client.destroy(); }
  });

  test(`a peer-deleted authored page break stays deleted after a local paragraph edit${suffix}`, async () => {
    const opened = await openAuthoredBreakRegression(comment);
    const { client, engine } = opened;
    const remote = await createResidentEngineSession();
    try {
      remote.loadState(engine.encodeState());
      expect(nativeBreakCounts(remote)).toEqual([1, 0]);
      const segments = remote.storySegments('body');
      const embed = segments.findIndex(segment => segment.kind === 'embed' && segment.embedKind === 'pageBreak');
      expect(embed).toBeGreaterThanOrEqual(0);
      const index = segments.slice(0, embed).reduce((offset, segment) =>
        offset + (segment.kind === 'text' ? segment.text.length : 1), 0);
      remote.applyRawOps('body', [{ op: 'delete', index, len: 1 }]);
      expect(nativeBreakCounts(remote)).toEqual([0, 0]);
      await client.applyRemoteUpdate(remote.encodeStateAsUpdate(engine.encodeStateVector()));
      expect(nativeBreakCounts(engine)).toEqual([0, 0]);
      const basis = await client.requestFullFrame();
      const first = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 1 };
      expect((await client.edit(intent(1, basis.version, 'insertText', {
        text: '+', selection: { anchor: first, focus: first },
      }))).outcomes[0]?.status).toBe('applied');
      await expectAuthoredBreakSaves(opened, [0, 0]);
    } finally { remote.destroy(); client.destroy(); }
  });
}

test('a source-recorded page break survives deletion undo and a later comment-paragraph edit', async () => {
  const opened = await openAuthoredBreakRegression(true);
  const { client, engine } = opened;
  try {
    expect(nativeBreakCounts(engine)).toEqual([1, 0]);
    const tail = { story: 'body', paraId: engine.paragraphs('body')[1]!.paraId, offset: 0 };
    const deleted = await client.edit(intent(1, 0, 'deleteForward', { selection: { anchor: tail, focus: tail } }));
    expect(deleted.outcomes[0]?.status).toBe('applied');
    expect(nativeBreakCounts(engine)).toEqual([0, 0]);
    engine.addUndoBoundary();
    const first = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 1 };
    expect((await client.edit(intent(2, deleted.version, 'insertText', {
      text: '+', selection: { anchor: first, focus: first },
    }))).outcomes[0]?.status).toBe('applied');
    await expectAuthoredBreakSaves(opened, [0, 0]);
    const beforeUndoText = await client.requestFullFrame();
    expect((await client.edit(intent(3, beforeUndoText.version, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    await expectAuthoredBreakSaves(opened, [0, 0]);
    const beforeUndoBreak = await client.requestFullFrame();
    const restored = await client.edit(intent(4, beforeUndoBreak.version, 'undo', {}));
    expect(restored.outcomes[0]?.status).toBe('applied');
    expect(nativeBreakCounts(engine)).toEqual([1, 0]);
    expect((await client.edit(intent(5, restored.version, 'insertText', {
      text: '+', selection: { anchor: first, focus: first },
    }))).outcomes[0]?.status).toBe('applied');
    await expectAuthoredBreakSaves(opened, [1, 0]);
  } finally { client.destroy(); }
});

const sectionXml = (type: string, left: number) => `<w:sectPr><w:type w:val="${type}"/><w:pgMar w:left="${left}"/></w:sectPr>`;

function savedSectionMargins(bytes: ArrayBuffer): [string, string | null, number | null][] {
  const sectPr = /<w:sectPr\b(?:[^>]*\/>|[\s\S]*?<\/w:sectPr>)/;
  const read = (xml: string): [string | null, number | null] => {
    const left = /<w:pgMar\b[^>]*\bw:left="(\d+)"/.exec(xml)?.[1];
    return [/<w:type\b[^>]*\bw:val="([^"]*)"/.exec(xml)?.[1] ?? null, left === undefined ? null : Number(left)];
  };
  const sections: [string, string | null, number | null][] = [];
  const rest = savedDocumentXml(bytes).replace(/<w:p(?:\s[^>]*[^/>])?>[\s\S]*?<\/w:p>/g, paragraph => {
    const found = sectPr.exec(paragraph)?.[0];
    if (found) sections.push([[...paragraph.matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/g)].map(match => match[1]).join(''), ...read(found)]);
    return '';
  });
  const final = sectPr.exec(rest)?.[0];
  return final ? [...sections, ['', ...read(final)]] : sections;
}

const sectionStarts = (engine: Awaited<ReturnType<typeof openWorker>>['engine']) => engine.sectionProperties().sections
  .map(({ properties }): [string | null, number | null] => [properties.sectionStart ?? null, properties.marginLeft ?? null]);

const endingSection = {
  alone: true as const,
  bodyXml: sectionParagraph(1, 'Ending', sectionXml('nextPage', 1800)) + sectionParagraph(2, 'Tail'),
  sectPr: '<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="10500" w:h="15840"/><w:pgMar w:left="2100"/></w:sectPr>',
};

alone('Enter in a closing paragraph keeps two pages and Backspace restores the same sections and margins', async () => {
  const { client, engine, point } = await openWorker({ ...endingSection, prepare(engine) {
    const paraId = engine.paragraphs('body')[0]!.paraId;
    engine.setSectionMargins(paraId, { marginLeft: 2400 });
    return { story: 'body', paraId, offset: 3 };
  } });
  try {
    const before = engine.sectionProperties().sections;
    const split = await client.edit(intent(1, 0, 'paragraphBreak', {}));
    expect(split.selection!.focus).toMatchObject({ paraId: point.paraId, offset: 0 });
    expect(engine.paragraphs('body').map(p => p.text)).toEqual(['End', 'ing', 'Tail']);
    expect(engine.sectionProperties().sections).toEqual(before);
    const frame = applyFrameDeltaOwned(null, decodeFrameDelta((await client.requestFullFrame()).frame!.payload.frame));
    expect(pageTexts(frame)).toEqual(['Ending', 'Tail']);
    expect(savedSectionMargins((await client.save({ comments: [] })).bytes)).toEqual([
      ['ing', 'nextPage', 2400], ['', 'nextPage', 2100],
    ]);
    const joined = await client.edit(intent(2, split.version, 'deleteBackward', {}));
    expect(joined.selection!.focus).toMatchObject(point);
    expect(engine.paragraphs('body').map(p => p.text)).toEqual(['Ending', 'Tail']);
    expect(engine.sectionProperties().sections).toEqual(before);
    expect(savedSectionMargins((await client.save({ comments: [] })).bytes)).toEqual([
      ['Ending', 'nextPage', 2400], ['', 'nextPage', 2100],
    ]);
  } finally { client.destroy(); }
}, TIMEOUT);

alone('the scroll position stays on the first half when Enter splits a section end', async () => {
  const { client, engine, point } = await openWorker(endingSection);
  try {
    const viewport = engine.encodeStickyPosition({ ...point, offset: 1 });
    const at = { ...point, offset: 3 };
    await client.edit(intent(1, 0, 'paragraphBreak', { selection: { anchor: at, focus: at } }));
    const first = engine.paragraphs('body')[0]!;
    expect(first.text).toBe('End');
    expect(first.paraId).not.toBe(point.paraId);
    expect(engine.resolveStickyPosition(viewport)).toEqual({ story: 'body', paraId: first.paraId, offset: 1 });
  } finally { client.destroy(); }
}, TIMEOUT);

test('a remote section boundary shift keeps every section its own properties through a local break', async () => {
  const bodyXml = sectionParagraph(1, 'FirstMore', sectionXml('continuous', 1800)) + sectionParagraph(2, 'Second', sectionXml('nextPage', 2800)) +
    sectionParagraph(3, 'Tail');
  const { client, engine } = await openWorker({ bodyXml, sectPr: sectionXml('evenPage', 3800) });
  const remote = await createResidentEngineSession();
  try {
    remote.loadState(engine.encodeState());
    const first = remote.paragraphs('body')[0]!;
    remote.splitSection({ story: 'body', paraId: first.paraId, offset: 5 }, first.properties.sectPr as SectionProperties, 'oddPage');
    await client.applyRemoteUpdate(remote.encodeStateAsUpdate(engine.encodeStateVector()));
    expect(engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['First', 'More', 'Second', 'Tail']);
    expect(sectionStarts(engine)).toEqual([['continuous', 1800], ['oddPage', 1800], ['nextPage', 2800], ['evenPage', 3800]]);
    const at = { story: 'body', paraId: engine.paragraphs('body')[1]!.paraId, offset: 2 };
    const inserted = await client.edit(intent(1, 0, 'insertSectionBreak', { type: 'continuous', selection: { anchor: at, focus: at } }));
    expect(inserted.outcomes[0]?.status).toBe('applied');
    expect(sectionStarts(engine)).toEqual([['continuous', 1800], ['oddPage', 1800], ['continuous', 1800], ['nextPage', 2800], ['evenPage', 3800]]);
    expect(savedSectionMargins((await client.save({ comments: [] })).bytes)).toEqual([
      ['First', 'continuous', 1800], ['Mo', 'oddPage', 1800], ['re', 'continuous', 1800], ['Second', 'nextPage', 2800], ['', 'evenPage', 3800],
    ]);
  } finally { remote.destroy(); client.destroy(); }
}, TIMEOUT);

test('a remote start type change on an existing closing paragraph survives a local break', async () => {
  const bodyXml = sectionParagraph(1, 'ZeroMore') + sectionParagraph(2, 'Closing', sectionXml('continuous', 1800)) + sectionParagraph(3, 'Tail');
  const { client, engine } = await openWorker({ bodyXml, sectPr: sectionXml('nextPage', 2800) });
  const remote = await createResidentEngineSession();
  try {
    remote.loadState(engine.encodeState());
    const [zero, closing] = remote.paragraphs('body');
    remote.splitSection({ story: 'body', paraId: zero!.paraId, offset: 4 }, closing!.properties.sectPr as SectionProperties, 'oddPage');
    await client.applyRemoteUpdate(remote.encodeStateAsUpdate(engine.encodeStateVector()));
    expect(sectionStarts(engine)).toEqual([['continuous', 1800], ['oddPage', 1800], ['nextPage', 2800]]);
    const at = { story: 'body', paraId: engine.paragraphs('body')[1]!.paraId, offset: 2 };
    const inserted = await client.edit(intent(1, 0, 'insertSectionBreak', { type: 'continuous', selection: { anchor: at, focus: at } }));
    expect(inserted.outcomes[0]?.status).toBe('applied');
    expect(sectionStarts(engine)).toEqual([['continuous', 1800], ['oddPage', 1800], ['continuous', 1800], ['nextPage', 2800]]);
    expect(savedSectionMargins((await client.save({ comments: [] })).bytes)).toEqual([
      ['Zero', 'continuous', 1800], ['Mo', 'oddPage', 1800], ['Closing', 'continuous', 1800], ['', 'nextPage', 2800],
    ]);
  } finally { remote.destroy(); client.destroy(); }
}, TIMEOUT);

test('a section break over a selection across a section boundary splits the section the deletion leaves', async () => {
  const bodyXml = sectionParagraph(1, 'Zero') + sectionParagraph(2, 'First', sectionXml('continuous', 1800)) + sectionParagraph(3, 'Second') +
    sectionParagraph(4, 'Third', sectionXml('nextPage', 2800)) + sectionParagraph(5, 'Tail');
  const { client, engine } = await openWorker({ bodyXml, sectPr: sectionXml('evenPage', 3800) });
  try {
    const [zero, , second] = engine.geometryReader.paragraphSpans('body');
    const selection = { anchor: { story: 'body', paraId: zero!.paraId, offset: 2 }, focus: { story: 'body', paraId: second!.paraId, offset: 3 } };
    const deleted = await client.edit(intent(1, 0, 'deleteBackward', { selection }));
    expect(deleted.outcomes[0]?.status).toBe('applied');
    const merged = engine.sectionProperties();
    const body = merged.paragraphs.filter(({ story }) => story === 'body').map(({ paraId }) => paraId);
    const ordinal = body.indexOf(deleted.selection!.focus.paraId);
    const index = merged.sections.findIndex(({ section }) => section === 'final' || body.indexOf(section) >= ordinal);
    const containing = merged.sections[index]!.properties;
    const left = sectionStarts(engine);
    expect((await client.edit(intent(2, 1, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    const inserted = await client.edit(intent(3, 2, 'insertSectionBreak', { type: 'oddPage', selection }));
    expect(inserted.outcomes[0]?.status).toBe('applied');
    expect(sectionStarts(engine)).toEqual([...left.slice(0, index),
      [containing.sectionStart ?? null, containing.marginLeft ?? null], ['oddPage', containing.marginLeft ?? null], ...left.slice(index + 1)]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('an edited paragraph keeps an empty section mark through save and reopen', async () => {
  const mark = '<w:pPr><w:sectPr/></w:pPr>';
  const marked = `<w:p w14:paraId="00000001">${mark}<w:r><w:t>Seed</w:t></w:r></w:p><w:p w14:paraId="00000002"><w:r><w:t>Tail</w:t></w:r></w:p>`;
  const save = async (bodyXml: string) => {
    const { client } = await openWorker({ bodyXml });
    try {
      expect((await client.edit(intent(1, 0, 'insertText', { text: '!' }))).outcomes[0]?.status).toBe('applied');
      return (await client.save({ comments: [] })).bytes;
    } finally { client.destroy(); }
  };
  const saved = await save(marked);
  expect(savedDocumentXml(await save(marked.replace(mark, '')))).toBe(savedDocumentXml(saved).replace(mark, ''));
  expect(savedSectionStarts(saved)).toEqual([['Seed!', null], ['', null]]);
  const { parseDocx } = await import('../docx/parser');
  expect((await parseDocx(saved)).package.document.sections).toHaveLength(2);
}, TIMEOUT);

test('section break typing reuses unchanged section projections', async () => {
  const { client, engine } = await openWorker({ bodyXml: syntheticParagraphs(1000), displayWindow: [0, 1] });
  try {
    expect((await client.edit(intent(1, 0, 'insertSectionBreak', { type: 'continuous' }))).outcomes[0]?.status).toBe('applied');
    expect((await client.edit(intent(2, 1, 'insertText', { text: '+' }))).outcomes[0]?.status).toBe('applied');
    const paragraphs = spyOn(engine, 'paragraphs');
    try {
      expect((await client.edit(intent(3, 2, 'insertText', { text: '+' }))).outcomes[0]?.status).toBe('applied');
      expect(paragraphs.mock.calls).toHaveLength(0);
    } finally { paragraphs.mockRestore(); }
  } finally { client.destroy(); }
}, TIMEOUT);

for (const part of ['header', 'footer', 'footnote'] as const) {
  test('round two break commands refuse non-body ' + part + ' stories', async () => {
    const story = part === 'footnote' ? 'fn:1' : part === 'header' ? 'hf:rIdHeader' : 'hf:rIdFooter';
    const { client, engine } = await openWorker({ headersFooters: part !== 'footnote', notes: part === 'footnote', prepare(engine) {
      return { story, paraId: engine.geometryReader.paragraphSpans(story)[0]!.paraId, offset: 0 };
    } });
    try {
      const before = engine.proposalEngine.version();
      for (const [index, kind] of ['insertPageBreak', 'insertSectionBreak'].entries()) {
        const refused = await client.edit(intent(index + 1, 0, kind!, kind === 'insertSectionBreak' ? { type: 'continuous' } : {}));
        expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-selection' });
        expect(engine.proposalEngine.version()).toBe(before);
      }
      expect((await client.edit(intent(3, 0, 'insertText', { text: '!' }))).outcomes[0]?.status).toBe('applied');
    } finally { client.destroy(); }
  }, TIMEOUT);
}

test.skipIf(process.env.NATIVE_BREAK_PROBE !== '1')('round two native section insertion probe mirrors the hybrid call', async () => {
  const { client, engine, point, init } = await openWorker();
  try {
    engine.insertSectionBreak(point, 'nextPage');
    const { parseDocx } = await import('../docx/parser');
    try {
      engine.layoutDocumentWithRegionsRetained(init.layoutInput);
      const reopened = await parseDocx((await client.save({ comments: [] })).bytes);
      console.log('NATIVE_SECTION_PROBE', JSON.stringify({ lowers: true, sections: reopened.package.document.sections?.length }));
    } catch (error) {
      console.log('NATIVE_SECTION_PROBE', JSON.stringify({ lowers: false, error: String(error) }));
    }
  } finally { client.destroy(); }
}, TIMEOUT);

test('round two highlight formatting persists through worker save and reopen', async () => {
  const { client, point } = await openWorker();
  try {
    const selected = { anchor: { ...point, offset: 0 }, focus: point };
    expect((await client.edit(intent(1, 0, 'formatSelection', { selection: selected, delta: { highlight: 'yellow' } }))).outcomes[0]?.status).toBe('applied');
    const { parseDocx } = await import('../docx/parser');
    const reopened = await parseDocx((await client.save({ comments: [] })).bytes);
    expect(JSON.stringify(reopened.package.document)).toContain('"highlight":"yellow"');
  } finally { client.destroy(); }
}, TIMEOUT);

test('round two highlight save projection retains existing string attributes', async () => {
  const { client } = await openWorker({ prepare(engine) {
    engine.applyRawOps('body', [{ op: 'format', index: 0, len: 4, attrs: { highlight: 'yellow' } }]);
    return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 4 };
  } });
  try {
    const { parseDocx } = await import('../docx/parser');
    const reopened = await parseDocx((await client.save({ comments: [] })).bytes);
    expect(JSON.stringify(reopened.package.document)).toContain('"highlight":"yellow"');
  } finally { client.destroy(); }
}, TIMEOUT);

test('round two resident geometry matches the reference walk on built pages', async () => {
  const { readResidentFrameGeometry } = await import('./residentObjectGeometry');
  const { readResidentFrameGeometry: reference } = await import('./residentObjectGeometry.reference');
  const inner = OUTER_TABLE.slice(0, -6);
  const table = OUTER_TABLE.replace('<w:tc>', '<w:tc>' + inner);
  const bodyXml = syntheticParagraphs(100).replace('</w:p>', '<w:r><w:footnoteReference w:id="1"/></w:r></w:p>' + table);
  const { client, engine, initial } = await openWorker({ headersFooters: true, notes: true, objects: true,
    bodyXml, displayWindow: [0, 2] });
  try {
    const frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
    const before = await reference(engine, frame, initial.selection ?? null, 1);
    const after = await readResidentFrameGeometry(engine, frame, initial.selection ?? null, 1);
    const normalize = (value: typeof before) => ({ ...value,
      objects: value.objects.map(({ handle, ...object }) => object),
    });
    expect(normalize(after)).toEqual(normalize(before));
    expect(after.objects.some(object => object.kind === 'image')).toBe(true);
    expect(after.objects.some(object => object.kind === 'cell')).toBe(true);
    expect(after.objects.some(object => object.story === 'fn:1')).toBe(true);
    const at = initial.selection!.focus;
    const range = { anchor: { ...at, offset: 0 }, focus: at };
    expect(normalize(await readResidentFrameGeometry(engine, frame, range, 1))).toEqual(normalize(await reference(engine, frame, range, 1)));
    const unresolved = { ...frame, displayList: { ...frame.displayList,
      pages: frame.displayList.pages.map(page => ({ ...page,
        header: page.header ? { ...page.header, rId: 'missing' } : undefined,
      })),
    } };
    expect(normalize(await readResidentFrameGeometry(engine, unresolved, range, 1)))
      .toEqual(normalize(await reference(engine, unresolved, range, 1)));
  } finally { client.destroy(); }
}, TIMEOUT);

test('gridBefore shifts the caret and the insert target but keeps the published cell column', async () => {
  const { createYrsPositionProjection } = await import('./yrsPositionProjection');
  const { client, engine, initial } = await openWorker({ bodyXml: LATE_ROW });
  try {
    const { story, selection } = cellPoint(engine, 'E');
    const object = cellObjects(initial).find(cell => cell.story === story)!;
    expect(object.cell).toMatchObject({ row: 1, column: 1 });
    const projection = createYrsPositionProjection(engine.geometryReader, 'body')!;
    const table = projection.allTables()[0]!;
    const cell = table.cells.find(cell => cell.story === story)!;
    expect(cell).toMatchObject({ column: 1, gridColumn: 2 });
    expect(projection.cellPosition(table.start, 1, 2)).toBe(cell.start);
    expect(projection.targetAt(cell.contentStart + 1).cell).toMatchObject({ row: 1, column: 2 });
    expect((await client.edit(intent(1, 0, 'select', { selection }))).outcomes[0]?.status).toBe('noop');
    expect(engine.cellSelection()?.head).toMatchObject({ row: 1, column: 2 });
  } finally { client.destroy(); }
}, TIMEOUT);

test('published part geometry reads header and footer aliases once per call', async () => {
  const bodyXml = Array.from({ length: 8 }, (_, index) => '<w:p>' +
    (index === 0 ? '' : '<w:pPr><w:pageBreakBefore/></w:pPr>') +
    `<w:r><w:t>Page ${index + 1}</w:t></w:r></w:p>`).join('');
  const { client, engine } = await openWorker({ headersFooters: true, bodyXml });
  const aliases = spyOn(EngineEditSession.prototype, 'header_footer_aliases_json');
  try {
    const { frame: published } = await client.requestFullFrame();
    const frame = applyFrameDeltaOwned(null, decodeFrameDelta(published!.payload.frame));
    expect(frame.pages).toHaveLength(8);
    expect(new Set(frame.pages.map(({ page }) => page.header?.rId))).toEqual(new Set(['rIdHeader']));
    expect(new Set(frame.pages.map(({ page }) => page.footer?.rId))).toEqual(new Set(['rIdFooter']));

    const cold = frame.pages.flatMap(page => engine.partGeometry({ ...frame, pages: [page] }));
    expect(cold).toHaveLength(16);
    expect(published!.payload.parts).toEqual(cold);

    aliases.mockClear();
    const bodyOnlyPages = frame.pages.map(page => ({ ...page, page: { ...page.page, header: undefined, footer: undefined } }));
    expect(engine.partGeometry({ ...frame, pages: bodyOnlyPages })).toEqual([]);
    expect(aliases).not.toHaveBeenCalled();
    expect(engine.partGeometry(frame)).toEqual(cold);
    expect(aliases).toHaveBeenCalledTimes(1);

    aliases.mockClear();
    aliases.mockReturnValueOnce('{"rIdHeader":"rIdCanonicalHeader"}');
    expect(engine.partGeometry(frame)).toEqual(cold.map(part => ({
      ...part, story: part.kind === 'header' ? 'hf:rIdCanonicalHeader' : 'hf:rIdFooter',
    })));
    expect(aliases).toHaveBeenCalledTimes(1);

    aliases.mockReturnValueOnce('{"rIdHeader":false,"rIdFooter":"rIdCanonicalFooter"}');
    expect(engine.partGeometry(frame)).toEqual(cold.map(part => ({
      ...part, story: part.kind === 'header' ? 'hf:rIdHeader' : 'hf:rIdCanonicalFooter',
    })));
  } finally {
    aliases.mockRestore();
    client.destroy();
  }
}, TIMEOUT);

test('round two resident geometry after edits matches a cold read and the reference walk', async () => {
  const { readResidentFrameGeometry } = await import('./residentObjectGeometry');
  const { readResidentFrameGeometry: reference } = await import('./residentObjectGeometry.reference');
  const paragraph = (index: number, text = 'Seed paragraph ' + index) => '<w:p w14:paraId="' + (index + 1).toString(16).padStart(8, '0') +
    '"><w:r><w:t>' + text + '</w:t></w:r></w:p>';
  const row = (text: string, header = false) => '<w:tr>' + (header ? '<w:trPr><w:tblHeader/></w:trPr>' : '') +
    '<w:tc><w:p><w:r><w:t>' + text + '</w:t></w:r></w:p></w:tc></w:tr>';
  const table = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1440"/></w:tblGrid>' + row('Head', true) +
    Array.from({ length: 50 }, (_, index) => row('Row ' + index)).join('') + '</w:tbl>';
  const bodyXml = Array.from({ length: 40 }, (_, index) => paragraph(index)).join('')
    .replace('</w:p>', '<w:r><w:footnoteReference w:id="1"/></w:r></w:p>') +
    paragraph(40, 'Crossing words '.repeat(300)) + table + Array.from({ length: 40 }, (_, index) => paragraph(41 + index)).join('');
  const { client, engine, initial } = await openWorker({ headersFooters: true, notes: true, objects: true, bodyXml,
    displayWindow: [0, 12], prepare: () => ({ story: 'body', paraId: '00000003', offset: 4 }) });
  try {
    let frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
    const normalize = (value: Awaited<ReturnType<typeof reference>>) => ({ ...value,
      objects: value.objects.map(({ handle, ...object }) => object),
    });
    const pages = new Set<number>();
    let published = initial.frame.payload.geometry!;
    let handles = (await readResidentFrameGeometry(engine, frame, initial.selection ?? null, published.layoutRevision)).objects
      .filter(object => object.kind === 'text').map(object => object.handle);
    let version = 0;
    let seq = 0;
    const steps: Array<[string, Record<string, unknown>]> = [
      ['insertText', { text: 'x' }], ['insertText', { text: 'y' }], ['deleteBackward', {}],
      ['paragraphBreak', {}], ['insertText', { text: 'Break ' }], ['deleteBackward', { count: 7 }],
      ...Array.from({ length: 6 }, () => ['insertText', { text: 'Long words to push the pages along. '.repeat(30) }] as [string, Record<string, unknown>]),
      ['deleteBackward', { count: 400 }], ['insertText', { text: 'z' }],
    ];
    for (const [kind, payload] of steps) {
      const response = await client.edit(intent(++seq, version, kind, payload));
      expect(response.outcomes[0]?.status).toBe('applied');
      version = response.version;
      for (const bytes of [...response.frame!.payload.pageFrames ?? [], response.frame!.payload.frame]) {
        frame = applyFrameDeltaOwned(frame, decodeFrameDelta(bytes));
      }
      pages.add(frame.pages.length);
      published = response.frame!.payload.geometry!;
      const selection = response.selection ?? null;
      const cold = await readResidentFrameGeometry(engine, frame, selection, published.layoutRevision);
      expect(JSON.stringify(normalize(published))).toBe(JSON.stringify(normalize(cold)));
      expect(normalize(published)).toEqual(normalize(await reference(engine, frame, selection, published.layoutRevision)));
      const after = cold.objects.filter(object => object.kind === 'text').map(object => object.handle);
      if (kind === 'insertText' && String(payload.text).length === 1) expect(after).toEqual(handles);
      expect(new Set(after).size).toBe(after.length);
      handles = after;
    }
    expect(pages.size).toBeGreaterThan(1);
    expect(published.objects.some(object => object.kind === 'cell' && object.rects.some(rect => rect.repeatedHeader))).toBe(true);
    expect(published.objects.some(object => object.kind === 'text' && new Set(object.rects.map(rect => rect.pageId)).size > 1)).toBe(true);
    expect(published.objects.some(object => object.story === 'fn:1')).toBe(true);
    expect(published.objects.some(object => object.story.startsWith('hf:'))).toBe(true);
  } finally { client.destroy(); }
}, TIMEOUT);

const WRAPPED = 'Wrapped' + ' echo words'.repeat(40);

test('typing in a wrapped paragraph under an active display window carries echo context', async () => {
  const bodyXml = Array.from({ length: 120 }, (_, index) => '<w:p w14:paraId="' + (index + 1).toString(16).padStart(8, '0') +
    '"><w:r><w:t>' + (index === 2 ? WRAPPED : 'Seed paragraph ' + index) + '</w:t></w:r></w:p>').join('');
  const { client, initial } = await openWorker({ bodyXml, displayWindow: [0, 2],
    prepare: () => ({ story: 'body', paraId: '00000003', offset: 200 }) });
  try {
    await client.requestViewport({ start: 0, end: 3, frameEpoch: initial.frame!.revision });
    const typed = (await client.edit(intent(1, 0, 'insertText', { text: 'x' }))).frame!.payload.echoContext;
    expect(typed).toBeDefined();
    const text = WRAPPED.slice(0, 200) + 'x' + WRAPPED.slice(200);
    expect(text).toContain(typed!.text);
    expect(typed!.text.length).toBeLessThan(text.length);
    expect(typed!.boundaries[typed!.selection.focusGrapheme]!.utf16).toBe(typed!.text.indexOf('x') + 1);
    const removed = (await client.edit(intent(2, 1, 'deleteBackward', {}))).frame!.payload.echoContext;
    expect(removed).toBeDefined();
    expect(WRAPPED).toContain(removed!.text);
  } finally { client.destroy(); }
}, TIMEOUT);

test('typing after a paragraph that holds only a page break echoes the caret paragraph, not one character off', async () => {
  const bodyXml = '<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r></w:p>' +
    '<w:p w14:paraId="00000002"><w:r><w:br w:type="page"/></w:r></w:p>' +
    '<w:p w14:paraId="00000003"><w:r><w:t>After a page break</w:t></w:r></w:p>';
  const { client, engine } = await openWorker({ bodyXml, prepare: (engine) => {
    const paraId = engine.paragraphs('body').find((paragraph) => paragraph.text.includes('After'))!.paraId;
    return { story: 'body', paraId, offset: engine.geometryReader.locateParagraph('body', paraId).end -
      engine.geometryReader.locateParagraph('body', paraId).start - 3 };
  } });
  try {
    const typed = (await client.edit(intent(1, 0, 'insertText', { text: 'x' }))).frame!.payload.echoContext;
    const paragraph = engine.paragraphs('body').find((paragraph) => paragraph.text.includes('After'))!;
    // the page break leads this paragraph as a block embed: offsets count it, the paragraph text does not
    expect(paragraph.text).toBe('After a page brxeak');
    expect(typed?.text).toBe('After a page brxeak');
    expect(typed!.boundaries[typed!.selection.focusGrapheme]!.utf16).toBe(16);
    expect(typed!.selection.anchorGrapheme).toBe(typed!.selection.focusGrapheme);
    expect(typed!.glyphs).toBeDefined();
  } finally { client.destroy(); }
}, TIMEOUT);

/**
 * What the main thread's echo paints for one more key on the context's line, by the same rules:
 * typed characters take the faces the engine routes them to, the line keeps its line metrics faces,
 * and each character advances by its own face's glyph set. Undefined where the echo declines.
 */
function predictEcho(context: DocxCommandEchoContext, sets: ReadonlyMap<string, DocxEchoGlyphSet>,
  edit: { insert: string } | { deleteBackward: true }) {
  const line = context.glyphs;
  if (!line?.faces || !line.charFaces || line.shapingSize === undefined) return undefined;
  const focus = context.boundaries.find((boundary) => boundary.grapheme === context.selection.focusGrapheme)!.utf16;
  const chars = [...context.text];
  const offsets = chars.reduce<number[]>((all, char) => [...all, all.at(-1)! + char.length], [0]);
  const at = offsets.indexOf(focus);
  let faces = [...line.charFaces];
  let text: string;
  if ('insert' in edit) {
    const typed = [...edit.insert].map((char) => line.typed?.findIndex((chars) => chars.includes(char)) ?? -1);
    if (typed.some((face) => face < 0) || !line.typedRun || at === 0 || offsets[at - 1]! < line.typedRun[0] ||
      offsets[at - 1]! >= line.typedRun[1]) return undefined;
    faces = [...faces.slice(0, at), ...typed, ...faces.slice(at)];
    text = context.text.slice(0, focus) + edit.insert + context.text.slice(focus);
  } else {
    if (at === 0) return undefined;
    faces.splice(at - 1, 1);
    text = context.text.slice(0, offsets[at - 1]!) + context.text.slice(focus);
  }
  const metrics = (of: number[]) => [...new Set(of.map((face) => line.faces![face]!.metrics))].sort().join();
  if (metrics(faces) !== metrics(line.charFaces as number[])) return undefined;
  const indexed = line.faces.map((face) => indexEchoGlyphSet(sets.get(face.glyphSet)!));
  const placement = placeEchoFaceGlyphs({ sets: indexed, charFaces: faces,
    ...(line.nextFace === undefined ? {} : { nextFace: line.nextFace }),
    ...(line.letterSpacing === undefined ? {} : { letterSpacing: line.letterSpacing }),
    ...(line.autoSpaceOff === undefined ? {} : { autoSpaceOff: line.autoSpaceOff }),
    size: line.shapingSize }, text, line.next, line.x);
  if (!placement || placement.end > line.right - 1) return undefined;
  return { text, y: line.y, glyphs: placement.glyphIds.map((id, index) =>
    ({ id, x: placement.xs[index]!, fontId: line.faces![faces[index]!]!.fontId })) };
}

/** The glyphs the frame paints on the baseline `y` left of `right` for `text`, in document order. */
function paintedLine(frame: RetainedFrame, page: number, y: number, text: string, right = Infinity) {
  const runs = frame.pages[page]!.page.primitives.filter((primitive): primitive is GlyphRunPrimitive =>
    primitive.kind === 'glyphRun' && primitive.docStart !== undefined && primitive.glyphs[0]?.y === y &&
    primitive.glyphs[0].x < right)
    .sort((a, b) => a.docStart! - b.docStart!);
  expect(runs.map((run) => run.text).join('')).toBe(text);
  return { text, y, glyphs: runs.flatMap((run) => run.glyphs.map((glyph) => ({ id: glyph.id, x: glyph.x, fontId: run.fontId }))) };
}

test('typed Hangul and Latin echo glyph for glyph where the engine then paints them, in mixed-font body and cell lines', async () => {
  // Latin slots name the Latin font and the East Asian slot the Korean one, as Korean documents do
  const korean = '<w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:eastAsia="Noto Sans KR"/>';
  const paragraph = (id: string, properties: string, text: string) =>
    `<w:p w14:paraId="${id}"><w:r><w:rPr>${properties}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const bodyXml = paragraph('00000001', korean, '가나 echo 한국 text') +
    // two cells side by side: the other cell's text shares the line's baseline
    '<w:tbl><w:tblGrid><w:gridCol w:w="3600"/><w:gridCol w:w="3600"/></w:tblGrid><w:tr>' +
    '<w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/></w:tcPr>' +
    paragraph('00000002', `${korean}<w:spacing w:val="-4"/>`, '표 시간 cell 가나') + '</w:tc>' +
    '<w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/></w:tcPr>' + paragraph('00000004', korean, '옆 칸 side') + '</w:tc>' +
    '</w:tr></w:tbl>' +
    paragraph('00000003', korean, '가나다');
  const { client, engine, initial } = await openWorker({ bodyXml, korean: true,
    prepare: () => ({ story: 'body', paraId: '00000001', offset: 2 }) });
  try {
    const sets = new Map<string, DocxEchoGlyphSet>();
    let frame: RetainedFrame | null = null;
    let context: DocxCommandEchoContext | undefined;
    let seq = 0;
    const receive = (ack: Pick<DocxCommandAck, 'frame'>) => {
      for (const set of ack.frame!.payload.echoGlyphSets ?? []) {
        const base = set.extends === undefined ? undefined : sets.get(set.extends);
        if (set.extends !== undefined && !base) throw new Error('a grown set arrived before its base');
        sets.set(set.key, base ? { ...set, kerning: [...base.kerning, ...set.kerning],
          unsafePairs: [...base.unsafePairs, ...set.unsafePairs], outlines: { ...base.outlines, ...set.outlines } } : set);
      }
      frame = applyFrameDeltaOwned(frame, decodeFrameDelta(ack.frame!.payload.frame));
      context = ack.frame!.payload.echoContext;
    };
    receive(initial);
    let version = 0;
    const send = async (kind: string, payload: DocxCommandEnvelope['payload']) => {
      seq += 1;
      const ack = await editWithFrame(client, intent(seq, version, kind, payload));
      expect(ack.outcomes[0]?.status).toBe(kind === 'select' ? 'noop' : 'applied');
      version = ack.version;
      receive(ack);
    };
    let echoed = 0;
    const key = async (edit: { insert: string } | { deleteBackward: true }) => {
      const predicted = context && predictEcho(context, sets, edit);
      const page = context?.page.pageIndex ?? 0;
      // a cell's line ends at its right edge; the next cell's text shares its baseline
      const right = context?.glyphs?.right ?? Infinity;
      await send('insert' in edit ? 'insertText' : 'deleteBackward', 'insert' in edit ? { text: edit.insert } : {});
      if (!predicted) return false;
      expect(paintedLine(frame!, page, predicted.y, predicted.text, right)).toEqual(predicted);
      echoed += 1;
      return true;
    };
    // the first key only brings the line's echo context
    await send('insertText', { text: '나' });
    expect(context?.glyphs?.faces?.length).toBeGreaterThan(1);
    // Hangul after Hangul, Latin after Hangul (auto-spaced), a digit, a space, and backspaces
    for (const edit of [{ insert: '한' }, { insert: 'e' }, { insert: '가' }, { insert: '1' }, { insert: ' ' },
      { deleteBackward: true as const }, { deleteBackward: true as const }]) {
      expect(await key(edit)).toBe(true);
    }
    // a table cell: its own story, clipped, with letter spacing
    const cellParagraph = engine.paragraphs('body:t0:r0c0')[0]!.paraId;
    const inCell = { story: 'body:t0:r0c0', paraId: cellParagraph, offset: 1 };
    await send('select', { selection: { anchor: inCell, focus: inCell } });
    await send('insertText', { text: '시' });
    expect(context?.glyphs?.letterSpacing).toBe(Math.fround(-4 / 20 * 96 / 72));
    // the echo paints inside the cell's clip, as the page raster does
    const clipped = frame!.pages[0]!.page.primitives.find((primitive): primitive is GlyphRunPrimitive =>
      primitive.kind === 'glyphRun' && primitive.clipGroup?.id?.endsWith(':t0:r0c0-r0-c0') === true);
    expect(context?.glyphs?.clip).toEqual(clipped!.clipGroup!.clip as { x: number; y: number; w: number; h: number });
    for (const edit of [{ insert: '간' }, { insert: 'c' }, { deleteBackward: true as const }]) {
      expect(await key(edit)).toBe(true);
    }
    // a line of Hangul alone has no Latin line metrics face to type a letter with
    const hangulLine = engine.paragraphs('body').find((paragraph) => paragraph.text === '가나다')!.paraId;
    const inHangul = { story: 'body', paraId: hangulLine, offset: 3 };
    await send('select', { selection: { anchor: inHangul, focus: inHangul } });
    await send('insertText', { text: '다' });
    expect(context?.glyphs?.typed?.join('')).toContain('가');
    expect(context?.glyphs?.typed?.join('')).not.toContain('e');
    expect(await key({ insert: '나' })).toBe(true);
    expect(await key({ insert: 'e' })).toBe(false);
    expect(echoed).toBe(11);
  } finally { client.destroy(); }
}, TIMEOUT);

/**
 * Sends commands as the main thread does, holding the frame, the echo context and the glyph sets
 * the worker ships, and checks every key the context predicts against the frame that follows.
 */
function echoParity(client: ResidentEngineWorkerClient, initial: Pick<DocxCommandAck, 'frame'>) {
  const sets = new Map<string, DocxEchoGlyphSet>();
  const state = {
    frame: null as RetainedFrame | null, context: undefined as DocxCommandEchoContext | undefined, echoed: 0,
    seq: 0, version: 0,
  };
  const receive = (ack: Pick<DocxCommandAck, 'frame'>) => {
    for (const set of ack.frame!.payload.echoGlyphSets ?? []) {
      const base = set.extends === undefined ? undefined : sets.get(set.extends);
      if (set.extends !== undefined && !base) throw new Error('a grown set arrived before its base');
      sets.set(set.key, base ? { ...set, kerning: [...base.kerning, ...set.kerning],
        unsafePairs: [...base.unsafePairs, ...set.unsafePairs], outlines: { ...base.outlines, ...set.outlines } } : set);
    }
    state.frame = applyFrameDeltaOwned(state.frame, decodeFrameDelta(ack.frame!.payload.frame));
    state.context = ack.frame!.payload.echoContext;
  };
  receive(initial);
  const send = async (kind: string, payload: DocxCommandEnvelope['payload']) => {
    state.seq += 1;
    const ack = await editWithFrame(client, intent(state.seq, state.version, kind, payload));
    expect(ack.outcomes[0]?.status).toBe(kind === 'select' ? 'noop' : 'applied');
    state.version = ack.version;
    receive(ack);
  };
  const key = async (edit: { insert: string } | { deleteBackward: true }) => {
    const context = state.context;
    const predicted = context && predictEcho(context, sets, edit);
    const page = context?.page.pageIndex ?? 0;
    // a cell's line ends at its right edge; the next cell's text shares its baseline
    const right = context?.glyphs?.right ?? Infinity;
    await send('insert' in edit ? 'insertText' : 'deleteBackward', 'insert' in edit ? { text: edit.insert } : {});
    if (!predicted) return false;
    expect(paintedLine(state.frame!, page, predicted.y, predicted.text, right)).toEqual(predicted);
    state.echoed += 1;
    return true;
  };
  return {
    send, key,
    get frame() { return state.frame; },
    get context() { return state.context; },
    get echoed() { return state.echoed; },
  };
}

test('Hangul measured through a Dotum view of the face that draws it echoes glyph for glyph', async () => {
  // Korean documents name a Latin font for Latin text and Dotum for Hangul; the Dotum substitute is
  // the Korean face with Dotum's line metrics, which the display list draws through the Latin
  // font's fallback, the face it views
  const dotum = '<w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:eastAsia="돋움"/>';
  const { client, initial } = await openWorker({ korean: true, dotum: true,
    bodyXml: `<w:p w14:paraId="00000001"><w:r><w:rPr>${dotum}</w:rPr><w:t xml:space="preserve">가나 echo 한국 text</w:t></w:r></w:p>`,
    prepare: () => ({ story: 'body', paraId: '00000001', offset: 2 }) });
  try {
    const parity = echoParity(client, initial);
    const { send, key } = parity;
    await send('insertText', { text: '나' });
    const glyphs = parity.context?.glyphs;
    expect(glyphs?.faces?.length).toBeGreaterThan(1);
    // Hangul takes its line metrics from the view and draws with the face it views
    const hangul = glyphs!.faces!.find((face) => face.metrics !== face.fontId);
    expect(hangul).toBeDefined();
    expect(glyphs!.typed![glyphs!.faces!.indexOf(hangul!)]).toContain('가');
    for (const edit of [{ insert: '한' }, { insert: 'e' }, { insert: '가' }, { insert: ' ' },
      { deleteBackward: true as const }, { deleteBackward: true as const }]) {
      expect(await key(edit)).toBe(true);
    }
    expect(parity.echoed).toBe(6);
  } finally { client.destroy(); }
}, TIMEOUT);

test('resident geometry, object rects and selection after inline controls match the layout', async () => {
  const { createDisplayListQueries } = await import('../layout/render/displayListQueries');
  const { loadRustDisplayListQueryEngine } = await import('../layout/render/rustDisplayList');
  const r = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
  const p = (id: string, content: string) => `<w:p w14:paraId="${id}">${content}</w:p>`;
  const sdt = (properties: string, content: string) => `<w:sdt><w:sdtPr>${properties}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
  const checkbox = (id: number) => sdt(`<w:id w:val="${id}"/><w14:checkbox><w14:checked w14:val="0"/></w14:checkbox>`, r('☐'));
  const bodyXml = p('00000001', checkbox(1) + r('A')) + p('00000002', checkbox(2) + r('B')) +
    sdt('<w:id w:val="3"/><w:tag w:val="block"/>', p('00000003', r('Block'))) +
    p('00000004', r('Text') + sdt('<w:id w:val="4"/><w:tag w:val="name"/><w:text/>', r('Name')) + r('End')) +
    `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${p('00000005', checkbox(5) + r('C'))}</w:tc></w:tr></w:tbl>` +
    p('00000006', r('Tail'));
  const { client, engine, initial } = await openWorker({ bodyXml, objects: true });
  const frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
  const queries = createDisplayListQueries(frame.displayList, await loadRustDisplayListQueryEngine());
  try {
    interface Block {
      kind: string; paraId?: string; pmStart?: number; pmEnd?: number; sdtGroups?: { id: string }[];
      runs?: { kind: string; text?: string; pmStart?: number; pmEnd?: number; inlineSdtWidget?: { pos: number } }[];
      rows?: { cells: { blocks: Block[] }[] }[];
    }
    const layout: Block[] = [];
    const walk = (blocks: Block[]): void => {
      for (const block of blocks) {
        if (block.kind === 'paragraph') layout.push(block);
        for (const row of block.rows ?? []) for (const cell of row.cells) walk(cell.blocks);
      }
    };
    walk(engine.yrsBlocksForStory('body') as Block[]);
    expect(layout).toHaveLength(6);
    const located = <T extends { pageIndex: number }>(rects: T[]) => rects.map(rect => ({ ...rect, pageId: frame.pages[rect.pageIndex]!.pageId.toString() }));
    const sorted = (values: unknown[]) => values.map(value => JSON.stringify(value)).sort();

    const geometry = engine.storyGeometry('body', [[0, 10_000]]);
    expect(sorted(geometry.paragraphs.map(({ paraId, from, to }) => ({ paraId, from, to }))))
      .toEqual(sorted(layout.map(block => ({ paraId: block.paraId, from: block.pmStart! + 1, to: block.pmEnd! - 1 }))));
    const storyOf = (paraId: string | undefined) => geometry.paragraphs.find(paragraph => paragraph.paraId === paraId)!.story;
    const control = layout.find(block => block.paraId === '00000003')!;
    expect(geometry.controls.map(({ story, contentStory, from }) => ({ story, contentStory, group: `sdt@${from}` })))
      .toEqual([{ story: 'body', contentStory: storyOf('00000003'), group: control.sdtGroups![0]!.id }]);
    const widgets = layout.flatMap(block => (block.runs ?? []).flatMap(run => run.inlineSdtWidget ? [`${block.paraId}@${run.inlineSdtWidget.pos}`] : []));
    const inline = geometry.paragraphs.flatMap(paragraph => (paragraph.controls ?? []).map(({ from }) => `${paragraph.paraId}@${from}`));
    expect(widgets).toHaveLength(3);
    expect(inline).toHaveLength(4);
    expect(inline).toEqual(expect.arrayContaining(widgets));

    const objects = initial.frame.payload.geometry!.objects;
    expect(sorted(objects.filter(object => object.kind === 'text').map(({ story, rects }) => ({ story, rects }))))
      .toEqual(sorted(layout.map(block => ({ story: storyOf(block.paraId), rects: located(queries.rangeRects(block.pmStart! + 1, block.pmEnd! - 1)) }))
        .filter(object => object.rects.length > 0)));
    const images = layout.flatMap(block => (block.runs ?? []).filter(run => run.kind === 'image').map(run => run.pmStart!));
    expect(images).toHaveLength(2);
    expect(sorted(objects.filter(object => object.kind === 'image').map(object => object.rects)))
      .toEqual(sorted(images.map(position => located([queries.imageByPos(position, 'body')!.rect]))));

    const end = layout.find(block => block.paraId === '00000004')!.runs!.find(run => run.text === 'End')!;
    const selection = {
      anchor: { story: 'body', paraId: '00000004', offset: 6 }, focus: { story: 'body', paraId: '00000004', offset: 9 },
    };
    const selected = await editWithFrame(client, intent(1, 0, 'select', { selection }));
    const expected = located(queries.rangeRects(end.pmStart!, end.pmEnd!));
    expect(expected.length).toBeGreaterThan(0);
    expect(selected.frame!.payload.geometryKept).toBe(true);
    expect(located(selected.frame!.payload.selectionRects!)).toEqual(expected);
    const { readResidentFrameGeometry } = await import('./residentObjectGeometry');
    expect((await readResidentFrameGeometry(engine, frame, selection, selected.frame!.payload.layoutRevision)).selection).toEqual(expected);
  } finally { queries.dispose(); client.destroy(); }
}, TIMEOUT);

const TABLE_BODY =
  '<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r></w:p>' +
  '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1440"/><w:gridCol w:w="1440"/></w:tblGrid>' +
  '<w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr>' +
  '<w:tr><w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
  '<w:p w14:paraId="00000002"><w:r><w:t>After</w:t></w:r></w:p>';

function cellPoint(engine: { paragraphs(story: string): { paraId: string; text: string }[]; geometryReader: { storyIds(): string[] } }, text: string) {
  const story = engine.geometryReader.storyIds()
    .find((story) => story.includes(':t') && engine.paragraphs(story)[0]?.text === text)!;
  const paraId = engine.paragraphs(story)[0]!.paraId;
  return { story, selection: { anchor: { story, paraId, offset: 0 }, focus: { story, paraId, offset: 0 } } };
}

function cellObjects(response: { frame?: DocxCommandFrame | null }) {
  return response.frame!.payload.geometry!.objects.filter((object) => object.kind === 'cell');
}

test('a refused equation leaves two cells selected', async () => {
  const { client, engine } = await openWorker({ bodyXml: TABLE_BODY });
  try {
    await client.edit(intent(1, 0, 'select', { selection: cellPoint(engine, 'A').selection }));
    const at = (column: number) => ({ story: 'body', tableIndex: 0, row: 0, column });
    engine.setCellSelection({ anchor: at(0), head: at(1) });
    const selected = engine.cellSelection();
    expect((await client.edit(intent(2, 0, 'insertEquation', { omml: '<m:oMath><w:p/></m:oMath>' }))).outcomes[0]).toMatchObject({ status: 'noop', declined: true });
    expect(engine.cellSelection()).toEqual(selected);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a Backspace after an equation put into two selected cells takes the equation alone', async () => {
  const { client, engine } = await openWorker({ bodyXml: TABLE_BODY });
  try {
    await client.edit(intent(1, 0, 'select', { selection: cellPoint(engine, 'A').selection }));
    const at = (column: number) => ({ story: 'body', tableIndex: 0, row: 0, column });
    engine.setCellSelection({ anchor: at(0), head: at(1) });
    expect((await client.edit(intent(2, 0, 'insertEquation', { omml: EQUATION }))).outcomes[0]?.status).toBe('applied');
    expect((await client.edit(intent(3, 1, 'deleteBackward', {}))).outcomes[0]?.status).toBe('applied');
    const saved = await savedWorkerDocumentXml(client);
    expect(saved).toContain('>A<');
    expect(saved).toContain('>B<');
    expect(saved).not.toContain('<m:oMath');
  } finally { client.destroy(); }
}, TIMEOUT);

const PICTURE = { src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==', width: 10, height: 10 };
for (const [name, kind, payload, left] of [
  ['a picture is put', 'insertImage', { image: PICTURE }, { deleteBackward: ['A', 0], deleteForward: ['', 1] }],
  ['a shape is put', 'insertShape', { shape: { preset: 'rect', width: 914400, height: 457200 } }, { deleteBackward: ['A', 0], deleteForward: ['', 1] }],
  ['text is pasted', 'pasteFragment', { fragment: { paragraphs: [{ text: 'xy' }] } }, { deleteBackward: ['xA', 0], deleteForward: ['xy', 0] }],
] as const) for (const key of ['deleteBackward', 'deleteForward'] as const) test(`${key} after ${name} into two selected cells acts at the caret`, async () => {
  const { client, engine } = await openWorker({ bodyXml: TABLE_BODY });
  try {
    const { story, selection } = cellPoint(engine, 'A');
    await client.edit(intent(1, 0, 'select', { selection }));
    const at = (column: number) => ({ story: 'body', tableIndex: 0, row: 0, column });
    engine.setCellSelection({ anchor: at(0), head: at(1) });
    expect((await client.edit(intent(2, 0, kind, payload as never))).outcomes[0]?.status).toBe('applied');
    expect((await client.edit(intent(3, 1, key, {}))).outcomes[0]?.status).toBe('applied');
    const segments = engine.storySegments(story);
    expect([
      segments.flatMap(segment => segment.kind === 'text' ? [segment.text] : []).join(''),
      segments.filter(segment => segment.kind === 'embed').length,
    ]).toEqual([...left[key]]);
    for (const text of ['B', 'C', 'D']) expect(cellPoint(engine, text).story).toContain(':t0');
  } finally { client.destroy(); }
}, TIMEOUT);

test('merging cells across a block control keeps the control through save and reopen', async () => {
  const text = (value: string) => `<w:p><w:r><w:t>${value}</w:t></w:r></w:p>`;
  const bodyXml = '<w:p/><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
    `<w:tr><w:tc>${text('A')}</w:tc><w:tc><w:sdt><w:sdtPr><w:id w:val="9"/><w:tag w:val="keep"/></w:sdtPr><w:sdtContent>${text('B')}</w:sdtContent></w:sdt></w:tc></w:tr></w:tbl><w:p/>`;
  const { client, engine } = await openWorker({ bodyXml });
  let reopened: Awaited<ReturnType<typeof openWorker>> | undefined;
  try {
    const inside = cellPoint(engine, 'B');
    expect(inside.story).toContain(':sdt');
    expect((await client.edit(intent(1, 0, 'select', { selection: inside.selection }))).outcomes[0]?.status).toBe('noop');
    const at = (column: number) => ({ story: 'body', tableIndex: 0, row: 0, column });
    engine.setCellSelection({ anchor: at(0), head: at(1) });
    expect((await client.edit(intent(2, 0, 'mergeTableCells', {}))).outcomes[0]?.status).toBe('applied');
    const saved = await savedWorkerDocumentXml(client);
    const control = /<w:sdt[ >][\s\S]*?<\/w:sdt>/.exec(saved)?.[0];
    if (!control) throw new Error('Merge lost the block control');
    expect(control).toContain('w:val="keep"');
    expect(control).toContain('>B<');
    expect(saved).toContain('>A<');
    expect(saved.match(/<w:tc[ >]/g)).toHaveLength(1);
    const body = /<w:body>([\s\S]*?)(?:<w:sectPr[\s\S]*)?<\/w:body>/.exec(saved)![1]!;
    reopened = await openWorker({ bodyXml: body });
    expect(cellPoint(reopened.engine, 'B').story).toContain(':sdt');
  } finally { reopened?.client.destroy(); client.destroy(); }
}, TIMEOUT);

test('worker orders table structure commands with single version steps duplicates and refusals', async () => {
  const { client, engine, initial } = await openWorker({ bodyXml: TABLE_BODY });
  try {
    expect(cellObjects(initial)).toHaveLength(4);
    const cellA = cellPoint(engine, 'A');
    const selected = await client.edit(intent(1, 0, 'select', { selection: cellA.selection }));
    expect(selected.outcomes[0]?.status).toBe('noop');
    expect(selected.version).toBe(0);
    const inserted = await client.edit(intent(2, 0, 'insertTableColumn', { side: 'right' }));
    expect(inserted).toMatchObject({ version: 1, outcomes: [{ status: 'applied' }] });
    expect(engine.selection()?.head.story).toBe(cellA.story);
    expect(cellObjects(inserted)).toHaveLength(6);
    expect(cellObjects(inserted).map((cell) => cell.rects[0]))
      .not.toEqual(cellObjects(initial).map((cell) => cell.rects[0]));
    const duplicate = await client.edit(intent(2, 0, 'insertTableColumn', { side: 'right' }));
    expect(duplicate.outcomes).toEqual(inserted.outcomes);
    expect(duplicate.version).toBe(1);
    expect(cellObjects(await client.requestFullFrame())).toHaveLength(6);
    const refused = await client.edit(intent(3, 1, 'mergeTableCells', {}));
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-selection' });
    expect(refused.version).toBe(1);
    const stale = await client.edit({ ...intent(4, 1, 'insertTableRow', { side: 'below' }), basis: { epoch: 2, version: 1 } });
    expect(stale.outcomes[0]).toMatchObject({ status: 'refused', reason: 'stale-epoch' });
    expect(stale.version).toBe(1);
    expect(engine.proposalEngine.version()).toBe(inserted.frame!.payload.documentVersion!);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker refreshes deleted cell handles and resizes merged cells', async () => {
  const { client, engine, initial } = await openWorker({ bodyXml: TABLE_BODY });
  try {
    const before = cellObjects(initial);
    expect(before).toHaveLength(4);
    const cellB = cellPoint(engine, 'B');
    const deleted = await client.edit(intent(1, 0, 'deleteTableColumn', { selection: cellB.selection }));
    expect(deleted.outcomes[0]?.status).toBe('applied');
    const staleHandle = before.find((cell) => cell.story === cellB.story)!.handle;
    const refused = await client.edit(intent(2, 1, 'resizeObject', {
      handle: staleHandle, widthTwips: 2160, expectVersion: deleted.frame!.payload.documentVersion!,
    }));
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'stale-object' });
    expect(refused.version).toBe(1);
    const undone = await client.edit(intent(3, 1, 'undo', {}));
    expect(undone.outcomes[0]?.status).toBe('applied');
    expect((await client.edit(intent(4, 2, 'select', { selection: cellPoint(engine, 'A').selection }))).outcomes[0]?.status).toBe('noop');
    engine.setCellSelection({
      anchor: { story: 'body', tableIndex: 0, row: 0, column: 0 }, head: { story: 'body', tableIndex: 0, row: 0, column: 1 },
    });
    const merged = await client.edit(intent(5, 2, 'mergeTableCells', {}));
    expect(merged.outcomes[0]?.status).toBe('applied');
    const mergedCell = cellObjects(merged).find((cell) => cell.story === cellPoint(engine, 'A').story)!;
    const resized = await client.edit(intent(6, 3, 'resizeObject', {
      handle: mergedCell.handle, widthTwips: 2160, expectVersion: merged.frame!.payload.documentVersion!,
    }));
    expect(resized.outcomes[0]?.status).toBe('applied');
    expect(engine.tablePayload('body', 0)).toHaveProperty('grid', [2160, 1440]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker saves table cell shading and reopens it from the bytes', async () => {
  const { client, engine } = await openWorker({ bodyXml: TABLE_BODY });
  try {
    const cellA = cellPoint(engine, 'A');
    const shaded = await client.edit(intent(1, 0, 'setTableCellShading', { selection: cellA.selection, color: 'AABBCC' }));
    expect(shaded.outcomes[0]?.status).toBe('applied');
    expect(shaded.editState?.tableContext).toMatchObject({ cellBackgroundColor: 'AABBCC' });
    const saved = await client.save({ comments: [] });
    const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(saved.bytes))['word/document.xml']!);
    expect(xml).toContain('AABBCC');
    const { parseDocx } = await import('../docx');
    const reopened = await parseDocx(saved.bytes, { preloadFonts: false });
    const tables = reopened.package.document.content.filter((block): block is Extract<typeof block, { type: 'table' }> => block.type === 'table');
    expect(tables).toHaveLength(1);
    expect(JSON.stringify(tables[0]!.rows[0]!.cells[0]!.formatting?.shading)).toContain('AABBCC');
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker_table_formatting_saves_and_reopens', async () => {
  const { client, engine } = await openWorker({ bodyXml: TABLE_BODY });
  try {
    const cellA = cellPoint(engine, 'A');
    await client.edit(intent(1, 0, 'select', { selection: cellA.selection }));
    const line = { style: 'single', size: 4, color: { rgb: '000000' } };
    const bordered = await client.edit(intent(2, 0, 'setTableBorders', {
      borders: { top: line, bottom: line, left: line, right: line, insideH: line, insideV: line },
    }));
    expect(bordered.outcomes[0]?.status).toBe('applied');
    const styled = await client.edit(intent(3, 1, 'setTableProperties', {
      op: 'patch', patch: { width: 2500, widthType: 'pct', justification: 'center' },
    }));
    expect(styled.outcomes[0]?.status).toBe('applied');
    const duplicate = await client.edit(intent(3, 1, 'setTableProperties', {
      op: 'patch', patch: { width: 2500, widthType: 'pct', justification: 'center' },
    }));
    expect(duplicate.outcomes).toEqual(styled.outcomes);
    const saved = await client.save({ comments: [] });
    const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(saved.bytes))['word/document.xml']!);
    expect(xml).toContain('w:tcBorders');
    expect(xml).toContain('<w:tblW w:w="2500" w:type="pct"/>');
    expect(xml).toContain('<w:jc w:val="center"/>');
    expect(xml).not.toContain('w:tblStyle');
    const { parseDocx } = await import('../docx');
    const reopened = await parseDocx(saved.bytes, { preloadFonts: false });
    const tables = reopened.package.document.content.filter((block): block is Extract<typeof block, { type: 'table' }> => block.type === 'table');
    expect(tables).toHaveLength(1);
    expect(JSON.stringify(tables[0]!.formatting)).toContain('2500');
  } finally { client.destroy(); }
}, TIMEOUT);

describe('autoFitTable', () => {
  const BORDERS = '<w:tblBorders><w:left w:val="single" w:sz="4" w:color="000000"/><w:insideV w:val="single" w:sz="4" w:color="000000"/></w:tblBorders>';
  const table = (cells: string[], layout = '<w:tblLayout w:type="fixed"/>') =>
    `<w:tbl><w:tblPr><w:tblW w:w="2880" w:type="dxa"/>${BORDERS}${layout}</w:tblPr><w:tblGrid><w:gridCol w:w="1440"/><w:gridCol w:w="1440"/></w:tblGrid><w:tr>${
      cells.map((content) => `<w:tc><w:tcPr><w:tcW w:w="1440" w:type="dxa"/></w:tcPr>${content}</w:tc>`).join('')}</w:tr></w:tbl>`;
  const text = (value: string) => `<w:p><w:r><w:t>${value}</w:t></w:r></w:p>`;
  const body = (content: string) => `<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r></w:p>${content}<w:p w14:paraId="00000002"/>`;
  type Client = Awaited<ReturnType<typeof openWorker>>['client'];
  const savedXml = async (client: Client) => {
    const { bytes } = await client.save({ comments: [] });
    return { bytes, xml: new TextDecoder().decode(unzipContainer(new Uint8Array(bytes))['word/document.xml']!) };
  };
  const grid = (xml: string) => [...xml.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((match) => Number(match[1]));
  const cellWidths = (xml: string) => [...xml.matchAll(/<w:tcW [^>]*>/g)].map(([tag]) => tag);
  const AUTO_CELL = '<w:tcW w:w="0" w:type="auto"/>';

  test('fits the columns, saves automatic widths and undoes in one step', async () => {
    const bodyXml = body(table([text('A'), text('Word')]));
    const { client, engine } = await openWorker({ bodyXml });
    try {
      await client.edit(intent(1, 0, 'select', { selection: cellPoint(engine, 'A').selection }));
      const fitted = await client.edit(intent(2, 0, 'autoFitTable', {}));
      expect(fitted.outcomes[0]?.status).toBe('applied');
      const { bytes, xml } = await savedXml(client);
      expect(xml).toContain('<w:tblW w:w="0" w:type="auto"/>');
      expect(xml).toContain('<w:tblLayout w:type="autofit"/>');
      expect(cellWidths(xml)).toEqual([AUTO_CELL, AUTO_CELL]);
      const [narrow, wide] = grid(xml);
      expect(narrow!).toBeLessThan(wide!);
      expect(wide!).toBeLessThan(1440);

      const again = await client.edit(intent(3, fitted.version, 'autoFitTable', {}));
      expect(again.outcomes[0]?.status).toBe('noop');
      expect(again.version).toBe(fitted.version);

      const undone = await client.edit(intent(4, fitted.version, 'undo', {}));
      const restored = (await savedXml(client)).xml;
      expect(grid(restored)).toEqual([1440, 1440]);
      expect(restored).toContain('<w:tblW w:w="2880" w:type="dxa"/>');
      expect(restored).toContain('<w:tblLayout w:type="fixed"/>');
      expect(undone.editState?.canUndo).toBe(false);
      await client.edit(intent(5, undone.version, 'redo', {}));
      expect(grid((await savedXml(client)).xml)).toEqual([narrow!, wide!]);

      const reopened = await parseDocx(bytes, { preloadFonts: false });
      const saved = reopened.package.document.content.find((block) => block.type === 'table');
      expect(saved?.type === 'table' && saved.columnWidths).toEqual([narrow!, wide!]);
    } finally { client.destroy(); }
  }, TIMEOUT);

  test('keeps the margins and no-wrap of the cells and makes room for them', async () => {
    const off = '<w:noWrap w:val="0"/>';
    const bodyXml = body(table([text('A'), text('Word')]).replace(/(<w:tcW [^>]*>)(<\/w:tcPr><w:p><w:r><w:t>Word)/, `$1${off}$2`));
    const { client, engine } = await openWorker({ bodyXml });
    try {
      await client.edit(intent(1, 0, 'select', { selection: cellPoint(engine, 'A').selection }));
      const set = await client.edit(intent(2, 0, 'setTableProperties', {
        op: 'format', patch: { cells: { margins: { left: 600 }, noWrap: true, verticalAlign: 'center' } } }));
      expect(set.outcomes[0]?.status).toBe('applied');
      const fitted = await client.edit(intent(3, set.version, 'autoFitTable', {}));
      expect(fitted.outcomes[0]?.status).toBe('applied');
      const { xml } = await savedXml(client);
      const settings = /<w:noWrap\/><w:tcMar><w:(left|start) w:w="600" w:type="dxa"\/><\/w:tcMar><w:vAlign w:val="center"\/>/;
      expect(xml).toMatch(settings);
      expect(xml).toContain(`${AUTO_CELL}${off}`);
      expect(grid(xml)[0]!).toBeGreaterThan(600);
      await client.edit(intent(4, fitted.version, 'undo', {}));
      const undone = (await savedXml(client)).xml;
      expect(grid(undone)).toEqual([1440, 1440]);
      expect(undone).toMatch(settings);
    } finally { client.destroy(); }
  }, TIMEOUT);

  test('fits a column to the margin of its cell', async () => {
    const fitted = async (left: number) => {
      const { client, engine } = await openWorker({ bodyXml: body(table([text('A'), text('Word')])) });
      try {
        await client.edit(intent(1, 0, 'select', { selection: cellPoint(engine, 'A').selection }));
        const set = await client.edit(intent(2, 0, 'setTableProperties', { op: 'format', patch: { cells: { margins: { left } } } }));
        expect((await client.edit(intent(3, set.version, 'autoFitTable', {}))).outcomes[0]?.status).toBe('applied');
        return grid((await savedXml(client)).xml)[0]!;
      } finally { client.destroy(); }
    };
    const [narrow, wide] = [await fitted(200), await fitted(700)];
    expect([narrow, wide]).not.toContain(1440);
    expect(Math.abs(wide - narrow - 500)).toBeLessThan(20);
  }, TIMEOUT);

  const hanging = '<w:p><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr><w:r><w:t>A</w:t></w:r></w:p>';
  const nested = table([text('Alpha beta gamma delta'), text('Beta')], '<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>')
    .replace('w:w="2880" w:type="dxa"', 'w:w="0" w:type="auto"').replaceAll('w:w="1440" w:type="dxa"', 'w:w="0" w:type="auto"');
  test.each([['a hanging indent', hanging], ['a nested table', `${nested}<w:p/>`]])('a second click changes nothing beside %s', async (_name, content) => {
    const { client, engine } = await openWorker({ bodyXml: body(table([content, text('Word')])) });
    try {
      await client.edit(intent(1, 0, 'select', { selection: cellPoint(engine, 'Word').selection }));
      const fitted = await client.edit(intent(2, 0, 'autoFitTable', {}));
      expect(fitted.outcomes[0]?.status).toBe('applied');
      const once = grid((await savedXml(client)).xml);
      const again = await client.edit(intent(3, fitted.version, 'autoFitTable', {}));
      expect(again.outcomes[0]?.status).toBe('noop');
      expect(again.version).toBe(fitted.version);
      expect(grid((await savedXml(client)).xml)).toEqual(once);
      expect((await client.edit(intent(4, fitted.version, 'undo', {}))).editState?.canUndo).toBe(false);
    } finally { client.destroy(); }
  }, TIMEOUT);

  test('saves the fitted widths of skipped columns and leaves a table without room alone', async () => {
    const skipping = `<w:tr><w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="1440" w:type="dxa"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="1440" w:type="dxa"/></w:tcPr>${text('Low')}</w:tc></w:tr></w:tbl>`;
    const { client, engine } = await openWorker({ bodyXml: body(`${table([text('A'), text('Word')]).replace('</w:tbl>', skipping)}<w:p/>${
      table([text('Far'), text('Off')], '<w:tblInd w:w="20000" w:type="dxa"/>')}`) });
    try {
      await client.edit(intent(1, 0, 'select', { selection: cellPoint(engine, 'A').selection }));
      const fitted = await client.edit(intent(2, 0, 'autoFitTable', {}));
      expect(fitted.outcomes[0]?.status).toBe('applied');
      const { xml } = await savedXml(client);
      expect(xml).toContain(`<w:wBefore w:w="${grid(xml)[0]}" w:type="dxa"/>`);
      await client.edit(intent(3, fitted.version, 'select', { selection: cellPoint(engine, 'Far').selection }));
      const kept = await client.edit(intent(4, fitted.version, 'autoFitTable', {}));
      expect(kept.outcomes[0]?.status).toBe('noop');
      expect(kept.version).toBe(fitted.version);
      expect(grid((await savedXml(client)).xml).slice(2)).toEqual([1440, 1440]);
    } finally { client.destroy(); }
  }, TIMEOUT);

  test('fits only the innermost table holding the caret', async () => {
    const { client, engine } = await openWorker({ bodyXml: body(table([`${table([text('A'), text('B')])}<w:p/>`, text('Out')])) });
    try {
      await client.edit(intent(1, 0, 'select', { selection: cellPoint(engine, 'A').selection }));
      expect((await client.edit(intent(2, 0, 'autoFitTable', {}))).outcomes[0]?.status).toBe('applied');
      const { xml } = await savedXml(client);
      const [outerFirst, outerSecond, ...inner] = grid(xml);
      expect([outerFirst, outerSecond]).toEqual([1440, 1440]);
      expect(inner.every((width) => width < 1440)).toBe(true);
      expect(cellWidths(xml).filter((tag) => tag === AUTO_CELL)).toHaveLength(2);
    } finally { client.destroy(); }
  }, TIMEOUT);

  test('widths read for one table are not given to another that took its place', async () => {
    const { client, engine } = await openWorker({ bodyXml: body(table([text('A'), text('Word')])) });
    try {
      const at = { story: 'body', tableIndex: 0 };
      const widths = engine.fittedColumnWidths(at)!;
      expect(widths).toHaveLength(2);
      engine.insertTable({ story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 0 }, 1, 2);
      expect(() => engine.fitTableColumns(at, widths)).toThrow('another table took this place');
    } finally { client.destroy(); }
  }, TIMEOUT);

  test('a read that gave no widths does not keep another table from being fitted', async () => {
    const { client, engine } = await openWorker({ bodyXml: body(table([text('A'), text('Word')])) });
    try {
      const at = { story: 'body', tableIndex: 0 };
      const widths = engine.fittedColumnWidths(at)!;
      engine.fitTableColumns(at, widths);
      expect(engine.fittedColumnWidths(at)).toBeNull();
      engine.insertTable({ story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 0 }, 1, 2);
      expect(() => engine.fitTableColumns(at, widths)).not.toThrow();
    } finally { client.destroy(); }
  }, TIMEOUT);

  test('fits the same table when a colleague puts another one before it at that moment', async () => {
    const { client, engine } = await openWorker({ collaboration: true, bodyXml: body(table([text('A'), text('Word')])) });
    const colleague = await createResidentEngineSession(undefined, 8302);
    try {
      await client.edit(intent(1, 0, 'select', { selection: cellPoint(engine, 'A').selection }));
      colleague.applyUpdate(engine.encodeStateAsUpdate(colleague.encodeStateVector()));
      colleague.insertTable({ story: 'body', paraId: colleague.paragraphs('body')[0]!.paraId, offset: 0 }, 1, 2);
      const update = colleague.encodeStateAsUpdate(engine.encodeStateVector()).slice().buffer;
      const [merged, fitted] = await Promise.all([
        client.edit(intent(2, 0, 'applyRemoteUpdate', { update })), client.edit(intent(3, 0, 'autoFitTable', {})),
      ]);
      expect([merged.outcomes[0]?.status, fitted.outcomes[0]?.status]).toEqual(['applied', 'applied']);
      const [first, second] = (await savedXml(client)).xml.split('</w:tbl>');
      expect(cellWidths(first!)).not.toContain(AUTO_CELL);
      expect(cellWidths(second!)).toEqual([AUTO_CELL, AUTO_CELL]);
      expect((await client.edit(intent(4, fitted.version, 'insertText', { text: 'x' }))).outcomes[0]?.status).toBe('applied');
    } finally { colleague.destroy(); client.destroy(); }
  }, TIMEOUT);

  test('a fit asked for in a deleted table changes no other table', async () => {
    const { client, engine } = await openWorker({ bodyXml: body(['A', 'B', 'C'].map((name) => `${table([text(name), text('Word')])}<w:p/>`).join('')) });
    try {
      const [a, b] = ['A', 'B'].map((name) => cellPoint(engine, name).selection);
      await client.edit(intent(1, 0, 'select', { selection: a! }));
      const deleted = await client.edit(intent(2, 0, 'deleteTable', {}));
      expect(deleted.outcomes[0]?.status).toBe('applied');
      await client.edit(intent(3, deleted.version, 'select', { selection: b! }));
      expect((await client.edit(intent(4, deleted.version, 'autoFitTable', { selection: a! }))).outcomes[0]?.status).toBe('refused');
      expect(grid((await savedXml(client)).xml)).toEqual([1440, 1440, 1440, 1440]);

      expect((await client.edit(intent(5, deleted.version, 'autoFitTable', { selection: b! }))).outcomes[0]?.status).toBe('applied');
      const widths = grid((await savedXml(client)).xml);
      expect(widths[0]!).toBeLessThan(1440);
      expect(widths.slice(2)).toEqual([1440, 1440]);
    } finally { client.destroy(); }
  }, TIMEOUT);

  test('is refused outside a table and in suggesting mode', async () => {
    const { client, engine } = await openWorker({ bodyXml: body(table([text('A'), text('B')])) });
    try {
      const refused = await client.edit(intent(1, 0, 'autoFitTable', {}));
      expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-cell-target' });
      expect(refused.version).toBe(0);
      await client.edit(intent(2, 0, 'select', { selection: cellPoint(engine, 'A').selection }));
      const suggested = await client.edit(intent(3, 0, 'autoFitTable', { suggesting: { name: 'W', date: '2026-01-01' } }));
      expect(suggested.outcomes[0]).toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
    } finally { client.destroy(); }
  }, TIMEOUT);
});

test('worker refuses table structure commands in header stories', async () => {
  const { client, engine } = await openWorker({ headersFooters: true });
  try {
    const paragraph = engine.geometryReader.paragraphSpans('hf:rIdHeader')[0]!;
    const at = { story: 'hf:rIdHeader', paraId: paragraph.paraId, offset: 0 };
    const inserted = await client.edit(intent(1, 0, 'insertTable', {
      selection: { anchor: at, focus: at }, rows: 1, columns: 1,
    }));
    expect(inserted.outcomes[0]?.status).toBe('applied');
    expect(inserted.selection?.focus.story.startsWith('hf:rIdHeader')).toBe(true);
    const refused = await client.edit(intent(2, 1, 'insertTableRow', { side: 'below' }));
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-selection' });
    expect(refused.version).toBe(1);
  } finally { client.destroy(); }
}, TIMEOUT);

const TRACKED_PARAGRAPH = '<w:p w14:paraId="00000003"><w:r><w:t>Old </w:t></w:r>' +
  '<w:ins w:id="9" w:author="A" w:date="2026-10-01T00:00:00Z"><w:r><w:t>new</w:t></w:r></w:ins></w:p>';

test('one layout-independent review read returns revisions and live comment threads at the engine version', async () => {
  const worker = startWorker(8301);
  const client = new ResidentEngineWorkerClient(worker);
  const source = syntheticDocument(true, false, false, RESOLVED_THREAD.bodies[0] + TRACKED_PARAGRAPH, undefined,
    RESOLVED_THREAD.comments.replace('<w:p w14:paraId="0C000001"><w:r><w:t>Parent',
      '<w:p><w:r><w:t>Parent</w:t></w:r></w:p><w:p w14:paraId="0C000001"><w:r><w:t>Second line') +
    '<w:comment w:id="2" w:author="C"><w:p><w:r><w:t>Unanchored</w:t></w:r></w:p></w:comment>',
    RESOLVED_THREAD.extended, false,
    '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Head</w:t></w:r>' +
    '<w:ins w:id="10" w:author="D"><w:r><w:t>er</w:t></w:r></w:ins></w:p></w:hdr>');
  try {
    await client.open(source, { generation: 'review-read' });
    const engine = worker.sessions[0]!;
    const body = engine.paragraphs('body')[0]!.paraId;
    const story = 'hf:rIdHeader';
    const at = { paraId: engine.paragraphs(story)[0]!.paraId, offset: 1 };
    const collapsed = { story, start: at, end: at };
    const { commentId } = engine.addComment([collapsed], 'D', '', ' Header ');
    const requestCount = worker.requests.length;
    const spans = spyOn(engine.geometryReader, 'paragraphSpans');
    const { version, value } = await client.documentRead({ kind: 'readReview' });
    expect(worker.requests.slice(requestCount)).toEqual(['documentRead']);
    expect(version).toBe(engine.proposalEngine.version());
    expect(value.revisions).toEqual(engine.geometryReader.listRevisions());
    expect(value.revisions.map(revision => revision.story).sort()).toEqual(['body', story]);
    const anchors = [{ story: 'body', start: { paraId: body, offset: 0 }, end: { paraId: body, offset: 4 } }];
    expect(value.comments).toEqual([
      { id: 0, parentId: null, author: 'A', date: '2026-01-01T00:00:00Z', text: 'Parent\nSecond line', done: true, anchors },
      { id: 1, parentId: 0, author: 'B', date: '2026-01-02T00:00:00Z', text: 'Reply', done: true, anchors },
      { id: 2, parentId: null, author: 'C', date: null, text: 'Unanchored', done: false, anchors: [] },
      { id: engine.commentProjection()!.ids[commentId]!, parentId: null, author: 'D', date: null,
        text: ' Header ', done: false, anchors: [collapsed] },
    ]);
    expect(spans.mock.calls).toEqual([['body'], [story]]);
    engine.updateComment('0', { body: 'Updated comment' });
    expect((await client.documentRead({ kind: 'readReview' })).value.comments[0]?.text).toBe('Updated comment');
  } finally { client.destroy(); }
}, TIMEOUT);

test('review target reads resolve a comment by its public id and a revision by its id', async () => {
  const { client, engine } = await openWorker({ bodyXml: SOURCE_COMMENT.body + TRACKED_PARAGRAPH, commentsXml: SOURCE_COMMENT.comments });
  try {
    const [comment] = engine.listComments();
    const [revision] = engine.geometryReader.listRevisions();
    if (!comment || !revision) throw new Error('Source review items unavailable');
    const publicId = engine.commentProjection()!.ids[comment.id]!;
    const first = engine.paragraphs('body')[0]!.paraId;
    const read = async (target: DocxReviewTarget) => (await client.documentRead({ kind: 'reviewTarget', target })).value;
    expect(await read({ kind: 'comment', id: publicId })).toEqual({ id: comment.id,
      ranges: [{ story: 'body', start: { paraId: first, offset: 0 }, end: { paraId: first, offset: 4 } }] });
    expect(await read({ kind: 'revision', revisionId: revision.revisionId })).toEqual({ id: revision.revisionId,
      ranges: [{ story: revision.story, start: revision.range.start, end: revision.range.end }] });
    expect(await read({ kind: 'comment', id: publicId + 40 })).toBeNull();
    expect(await read({ kind: 'revision', revisionId: 'missing' })).toBeNull();
  } finally { client.destroy(); }
}, TIMEOUT);

test('text range target reads map the requested view without layout', async () => {
  const worker = startWorker(8301);
  const client = new ResidentEngineWorkerClient(worker);
  try {
    await client.open(syntheticDocument(false, false, false, TRACKED_PARAGRAPH), { generation: 'text-range-read' });
    const paraId = '00000003';
    const range: DocxTextRange = {
      story: 'body', start: { paraId, offset: 4 }, end: { paraId, offset: 7 }, view: 'accepted',
    };
    const read = (range: DocxTextRange) => client.documentRead({ kind: 'textRangeTarget', range });
    expect(await read(range)).toEqual({
      version: worker.sessions[0]!.proposalEngine.version(),
      value: { start: { story: 'body', paraId, offset: 4 }, end: { story: 'body', paraId, offset: 7 } },
    });
    expect((await read({ ...range, view: 'original' })).value).toBeNull();
    const at = { paraId, offset: 4 };
    const end = { story: 'body', paraId, offset: 7 };
    expect((await read({ ...range, start: at, end: at, view: 'original' })).value).toEqual({ start: end, end });
    const missing = { paraId: '00000004', offset: 0 };
    expect((await read({ ...range, start: missing, end: missing })).value).toBeNull();
  } finally { client.destroy(); }
}, TIMEOUT);

test('a reply comment links its parent in one undo step and comment commands report every comment', async () => {
  const { client, engine } = await openWorker({ bodyXml: SOURCE_COMMENT.body, commentsXml: SOURCE_COMMENT.comments });
  try {
    const [parent] = engine.listComments();
    if (!parent) throw new Error('Source comment unavailable');
    const parentId = engine.commentProjection()!.ids[parent.id]!;
    const { ranges } = (await client.documentRead({ kind: 'reviewTarget', target: { kind: 'comment', id: parentId } })).value!;
    const reply = (seq: number, version: number, parent: string) => client.edit(intent(seq, version, 'addComment', {
      ranges, author: 'B', date: '2026-01-02', body: 'Reply', parentId: parent, expectVersion: engine.proposalEngine.version() }));
    const unknown = await reply(1, 0, 'missing');
    expect(unknown.outcomes[0]).toMatchObject({ status: 'refused', reason: 'unknown-comment' });
    const replied = await reply(2, unknown.version, parent.id);
    expect(replied.outcomes[0]?.status).toBe('applied');
    const added = engine.listComments().find(comment => comment.id !== parent.id)!;
    expect(added.parentId).toBe(parent.id);
    const replyId = replied.editState!.comment!.id;
    expect(replied.editState!.comment!.comments.find(comment => comment.id === replyId)).toMatchObject({ parentId, author: 'B' });
    const done = await client.edit(intent(3, replied.version, 'updateComment', { id: parent.id, patch: { done: true }, expectVersion: engine.proposalEngine.version() }));
    expect(done.editState!.commentChange).toMatchObject({ seq: 3, comments: expect.arrayContaining([expect.objectContaining({ id: parentId, done: true })]) });
    expect(done.editState!.comment).toBeUndefined();
    const undone = await client.edit(intent(4, done.version, 'undo', {}));
    expect(undone.outcomes[0]?.status).toBe('applied');
    const undoneReply = await client.edit(intent(5, undone.version, 'undo', {}));
    expect(undoneReply.outcomes[0]?.status).toBe('applied');
    expect(engine.listComments().map(comment => comment.id)).toEqual([parent.id]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker saves a reply added through comment commands with its parent and the parent done state', async () => {
  const { parseDocx } = await import('../docx/parser');
  const { client, engine } = await openWorker({ bodyXml: SOURCE_COMMENT.body, commentsXml: SOURCE_COMMENT.comments });
  try {
    const [parent] = engine.listComments();
    if (!parent) throw new Error('Source comment unavailable');
    const parentId = engine.commentProjection()!.ids[parent.id]!;
    const { ranges } = (await client.documentRead({ kind: 'reviewTarget', target: { kind: 'comment', id: parentId } })).value!;
    const replied = await client.edit(intent(1, 0, 'addComment', { ranges, author: 'B', date: '2026-01-02T00:00:00Z', body: 'Reply',
      parentId: parent.id, expectVersion: engine.proposalEngine.version() }));
    const done = await client.edit(intent(2, replied.version, 'updateComment', { id: parent.id, patch: { done: true }, expectVersion: engine.proposalEngine.version() }));
    expect(done.outcomes[0]?.status).toBe('applied');
    const saved = (await parseDocx((await client.save({ comments: [] })).bytes)).package.document.comments ?? [];
    expect(saved.find(comment => comment.id === parentId)).toMatchObject({ done: true });
    expect(saved.find(comment => comment.id === replied.editState!.comment!.id)).toMatchObject({ parentId, author: 'B' });
  } finally { client.destroy(); }
}, TIMEOUT);


test('reopening an imported resolved comment updates the projection and saved extended metadata', async () => {
  const { parseDocx } = await import('../docx/parser');
  const { client, engine } = await openWorker({ bodyXml: RESOLVED_THREAD.bodies[0], commentsXml: RESOLVED_THREAD.comments, commentsExtendedXml: RESOLVED_THREAD.extended,
    prepare: engine => {
      expect(engine.commentProjection()?.comments.find(comment => comment.id === 0)?.done).toBe(true);
      return { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 0 };
    } });
  try {
    const result = await client.edit(intent(1, 0, 'updateComment', { id: '0', patch: { done: false }, expectVersion: engine.proposalEngine.version() }));
    expect(result.outcomes[0]?.status).toBe('applied');
    expect(result.editState?.commentChange?.comments.find(comment => comment.id === 0)?.done).toBe(false);
    const bytes = (await client.save({ comments: [] })).bytes;
    const comments = (await parseDocx(bytes)).package.document.comments!;
    expect(comments.find(comment => comment.id === 0)?.done ?? false).toBe(false);
    const parts = unzipContainer(new Uint8Array(bytes));
    expect(new TextDecoder().decode(parts['word/commentsExtended.xml'])).toMatch(/w15:paraId="0C000001"[^>]*w15:done="0"/);
    expect((await client.edit(intent(2, 1, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect(engine.commentProjection()?.comments.find(comment => comment.id === 0)?.done).toBe(true);
    expect((await parseDocx((await client.save({ comments: [] })).bytes)).package.document.comments?.find(comment => comment.id === 0)?.done).toBe(true);
  } finally { client.destroy(); }
}, TIMEOUT);

test('an imported reply without range markers inherits its ancestor anchor and supports reply resolve and removal', async () => {
  const { parseDocx } = await import('../docx/parser');
  const { client, engine } = await openWorker({ bodyXml: RESOLVED_THREAD.bodies[0], commentsXml: RESOLVED_THREAD.comments, commentsExtendedXml: RESOLVED_THREAD.extended });
  try {
    const parent = (await client.documentRead({ kind: 'reviewTarget', target: { kind: 'comment', id: 0 } })).value!;
    const reply = (await client.documentRead({ kind: 'reviewTarget', target: { kind: 'comment', id: 1 } })).value;
    expect(reply).toEqual({ id: '1', ranges: parent.ranges });
    const added = await client.edit(intent(1, 0, 'addComment', { ranges: reply!.ranges, parentId: reply!.id, body: 'Nested reply', author: 'C', date: '2026-01-03', expectVersion: engine.proposalEngine.version() }));
    expect(added.outcomes[0]?.status).toBe('applied');
    expect(added.editState?.comment?.comments.find(comment => comment.id === added.editState?.comment?.id)?.parentId).toBe(1);
    const reopened = await client.edit(intent(2, 1, 'updateComment', { id: reply!.id, patch: { done: false }, expectVersion: engine.proposalEngine.version() }));
    expect(reopened.outcomes[0]?.status).toBe('applied');
    expect(reopened.editState?.commentChange?.comments.find(comment => comment.id === 1)?.done).toBe(false);
    const removed = await client.edit(intent(3, 2, 'removeComment', { id: reply!.id, expectVersion: engine.proposalEngine.version() }));
    expect(removed.outcomes[0]?.status).toBe('applied');
    expect(removed.editState?.commentChange?.comments.some(comment => comment.id === 1)).toBe(false);
    expect((await parseDocx((await client.save({ comments: [] })).bytes)).package.document.comments?.some(comment => comment.id === 1)).toBe(false);
    expect((await client.edit(intent(4, 3, 'undo', {}))).outcomes[0]?.status).toBe('applied');
    expect((await client.documentRead({ kind: 'reviewTarget', target: { kind: 'comment', id: 1 } })).value).toEqual(reply);
    const restored = (await parseDocx((await client.save({ comments: [] })).bytes)).package.document.comments?.find(comment => comment.id === 1);
    expect(restored).toMatchObject({ parentId: 0 });
    expect(restored?.done ?? false).toBe(false);
  } finally { client.destroy(); }
}, TIMEOUT);

const note = (id: number, text: string) => ({ id, author: 'Host', date: '2026-02-01T00:00:00Z',
  content: [{ type: 'paragraph' as const, formatting: {}, content: [{ type: 'run' as const, formatting: {}, content: [{ type: 'text' as const, text }] }] }] });

test('a host comment list wins over the worker comment projection on save and keeps native anchors', async () => {
  const { client, engine } = await openWorker({ bodyXml: SOURCE_COMMENT.body, commentsXml: SOURCE_COMMENT.comments });
  try {
    const [source] = engine.listComments();
    const id = engine.commentProjection()!.ids[source!.id]!;
    const part = async (request: Parameters<typeof client.save>[0], name: string) =>
      new TextDecoder().decode(unzipContainer(new Uint8Array((await client.save(request)).bytes))[name] ?? new Uint8Array());
    const hosted = { comments: [note(id, 'Host note'), note(id + 40, 'Host only')], commentsSource: 'host' as const };
    const comments = await part(hosted, 'word/comments.xml');
    expect(comments).toContain('Host note');
    expect(comments).toContain('Host only');
    expect(comments).not.toContain('Parent');
    const anchored = comments.match(/<w:comment [^>]*w:id="(\d+)"(?:(?!<\/w:comment>)[\s\S])*Host note/)?.[1];
    expect(await part(hosted, 'word/document.xml')).toContain(`<w:commentRangeStart w:id="${anchored}"`);
    expect(await part({ comments: [], commentsSource: 'host' }, 'word/comments.xml')).not.toContain('Parent');
    expect(await part({ comments: [note(id, 'Ignored')] }, 'word/comments.xml')).toContain('Parent');
  } finally { client.destroy(); }
}, TIMEOUT);

test('a host comment list saves on the comment ids the worker handed out after a removal', async () => {
  const { client, engine } = await openWorker({ bodyXml: SOURCE_COMMENT.body, commentsXml: SOURCE_COMMENT.comments });
  try {
    const paraId = engine.paragraphs('body')[1]!.paraId;
    const range = { story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 5 } };
    const ids: number[] = [];
    for (const [index, body] of ['First', 'Second'].entries()) {
      const added = await client.edit(intent(index + 1, index, 'addComment', { ranges: [range], author: 'A', date: '2026-01-01', body,
        expectVersion: engine.proposalEngine.version() }));
      ids.push(added.editState!.comment!.id);
    }
    const first = (await client.documentRead({ kind: 'reviewTarget', target: { kind: 'comment', id: ids[0]! } })).value!;
    expect((await client.edit(intent(3, 2, 'removeComment', { id: first.id, expectVersion: engine.proposalEngine.version() }))).outcomes[0]?.status).toBe('applied');
    const parts = unzipContainer(new Uint8Array((await client.save({ comments: [note(0, 'Host parent'), note(ids[1]!, 'Host second')], commentsSource: 'host' })).bytes));
    const part = (name: string) => new TextDecoder().decode(parts[name] ?? new Uint8Array());
    const saved = part('word/comments.xml').match(/<w:comment [^>]*w:id="(\d+)"(?:(?!<\/w:comment>)[\s\S])*Host second/)?.[1];
    expect(saved).toBeDefined();
    expect(part('word/document.xml')).toContain(`<w:commentRangeStart w:id="${saved}"`);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a comment selection range follows its issued sticky positions across later edits', async () => {
  const { client, engine, point } = await openWorker();
  try {
    const locs = [{ ...point, offset: 1 }, { ...point, offset: 3 }];
    const [anchor, focus] = (await client.documentRead({ kind: 'stickyAnchors', locs, version: engine.proposalEngine.version() })).value;
    const atStart = { ...point, offset: 0 };
    expect((await client.edit(intent(1, 0, 'insertText', { text: '--', selection: { anchor: atStart, focus: atStart } }))).outcomes[0]?.status).toBe('applied');
    const read = await client.documentRead({ kind: 'commentSelectionRange', selection: {
      anchor: { ...locs[0]!, sticky: anchor!.encoded }, focus: { ...locs[1]!, sticky: focus!.encoded } } });
    expect(read.value).toEqual({ story: point.story, start: { paraId: point.paraId, offset: 3 }, end: { paraId: point.paraId, offset: 5 } });
    expect(read.version).toBe(engine.proposalEngine.version());
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker picture geometry carries renderer paint order across document order and relativeHeight', async () => {
  const image = { src: 'data:image/png;base64,', width: 40, height: 20, displayMode: 'float', cssFloat: 'none' };
  const { client, initial } = await openWorker({ prepare: engine => {
    engine.applyRawOps('body', [
      { op: 'insertEmbed', index: 1, kind: 'image', payload: { ...image, id: 'front', wrapType: 'inFront',
        position: { relativeHeight: 1, horizontal: { relativeTo: 'page', posOffset: 952500 }, vertical: { relativeTo: 'page', posOffset: 476250 } } } },
      { op: 'insertEmbed', index: 2, kind: 'image', payload: { ...image, id: 'high-behind', wrapType: 'behind',
        position: { behindDoc: true, relativeHeight: 9, horizontal: { relativeTo: 'page', posOffset: 952500 }, vertical: { relativeTo: 'page', posOffset: 476250 } } } },
      { op: 'insertEmbed', index: 3, kind: 'image', payload: { ...image, id: 'low-behind', wrapType: 'behind',
        position: { behindDoc: true, relativeHeight: 2, horizontal: { relativeTo: 'page', posOffset: 952500 }, vertical: { relativeTo: 'page', posOffset: 476250 } } } },
    ]);
    return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 0 };
  } });
  try {
    const images = initial.frame.payload.geometry!.objects.filter(object => object.kind === 'image');
    expect(images).toHaveLength(3);
    expect(images.map(object => object.paintOrder)).toEqual([2, 1, 0]);
    expect(images.map(object => object.rects[0])).toEqual(Array(3).fill(images[0]!.rects[0]));
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker picture geometry marks cell anchors as nested', async () => {
  const { client, initial } = await openWorker({ bodyXml: OUTER_TABLE, prepare: engine => {
    const story = 'body:t0:r0c0';
    engine.applyRawOps(story, [{ op: 'insertEmbed', index: 1, kind: 'image', payload: {
      src: 'data:image/png;base64,', width: 40, height: 20, displayMode: 'float', wrapType: 'inFront',
      position: { horizontal: { relativeTo: 'page', posOffset: 0 }, vertical: { relativeTo: 'page', posOffset: 0 } },
    } }]);
    return { story, paraId: engine.geometryReader.paragraphSpans(story)[0]!.paraId, offset: 0 };
  } });
  try {
    const images = initial.frame.payload.geometry!.objects.filter(object => object.kind === 'image');
    expect(images).toHaveLength(1);
    expect(images[0]).toMatchObject({ floating: true, nested: true });
  } finally { client.destroy(); }
}, TIMEOUT);

test('worker commits floating resize position and dimensions in one undo step', async () => {
  const { client, engine, initial, init } = await openWorker({ prepare: engine => {
    engine.applyRawOps('body', [{ op: 'insertEmbed', index: 1, kind: 'image', payload: {
      id: 'resize-position', src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==', width: 40, height: 20, displayMode: 'float', wrapType: 'behind',
      position: { behindDoc: true, horizontal: { relativeTo: 'page', posOffset: 952500 }, vertical: { relativeTo: 'page', posOffset: 476250 } },
    } }]);
    return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 0 };
  } });
  const reopened = new ResidentEngineWorkerClient(startWorker(8399));
  try {
    const image = (response: { frame?: typeof initial.frame }) => response.frame!.payload.geometry!.objects.find(object => object.kind === 'image')!;
    const original = image(initial).rects[0]!;
    expect(original).toMatchObject({ x: 100, y: 50, width: 40, height: 20 });
    let seq = 0;
    for (const position of [{ hOffsetEmu: 0 }, { vOffsetEmu: 0 }, { hOffsetEmu: 0, vOffsetEmu: Infinity }]) {
      const refused = await client.edit(intent(++seq, 0, 'resizeObject', {
        handle: image(initial).handle, expectVersion: initial.frame.payload.documentVersion!,
        widthEmu: 285750, heightEmu: 142875, ...position,
      }));
      expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
      expect(engine.storySegments('body').find(segment => segment.kind === 'embed' && segment.embedKind === 'image'))
        .toMatchObject({ payload: { width: 40, height: 20 } });
    }
    const resized = await client.edit(intent(++seq, 0, 'resizeObject', {
      handle: image(initial).handle, expectVersion: initial.frame.payload.documentVersion!,
      widthEmu: 285750, heightEmu: 142875, hOffsetEmu: 1047750, vOffsetEmu: 523875,
    }));
    expect(resized.outcomes[0]?.status).toBe('applied');
    expect(image(resized).rects[0]).toMatchObject({ x: 110, y: 55, width: 30, height: 15 });
    const saved = await client.save({ comments: [] });
    await reopened.open(new Uint8Array(saved.bytes), { generation: 'd1-command-worker' });
    const restored = await reopened.commandInit(init);
    expect(image(restored).rects[0]).toMatchObject({ x: 110, y: 55, width: 30, height: 15 });
    const undone = await client.edit(intent(++seq, 1, 'undo', {}));
    expect(image(undone).rects[0]).toEqual(original);
    const redone = await client.edit(intent(++seq, 2, 'redo', {}));
    expect(image(redone).rects[0]).toEqual(image(resized).rects[0]);
  } finally { reopened.destroy(); client.destroy(); }
}, TIMEOUT);

test('worker geometry exposes picture rotation for resize admission', async () => {
  const { client, initial } = await openWorker({ prepare: engine => {
    engine.applyRawOps('body', [{ op: 'insertEmbed', index: 1, kind: 'image', payload: {
      id: 'rotated', src: 'data:image/png;base64,', width: 100, height: 50, transform: 'rotate(90deg)',
    } }]);
    return { story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[0]!.paraId, offset: 0 };
  } });
  try {
    expect(initial.frame.payload.geometry!.objects.find(object => object.kind === 'image')).toMatchObject({ rotation: 90 });
  } finally { client.destroy(); }
}, TIMEOUT);

test('typing a character used elsewhere still hints when its run chain lacks coverage', async () => {
  const { worker, client, engine } = await openWorker({ bodyXml:
    '<w:p w14:paraId="00000001"><w:r><w:t>A</w:t></w:r></w:p>' +
    '<w:p w14:paraId="00000002"><w:r><w:rPr><w:rFonts w:ascii="Subset" w:hAnsi="Subset"/></w:rPr><w:t>א</w:t></w:r></w:p>',
  });
  const hints: unknown[] = [];
  const receive = worker.onmessage!;
  worker.onmessage = event => {
    if (event.data.ok && event.data.fontRequirementsHint) hints.push(event.data.fontRequirementsHint);
    receive(event);
  };
  try {
    const data = (path: string) => new Uint8Array(readFileSync(resolve(process.cwd(), path)));
    await client.edit(intent(1, 0, 'setFontEnvironment', {
      faces: [
        { family: 'Liberation Sans', data: data('crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf') },
        { family: 'Subset', data: data('packages/fonts/assets/NotoSansHebrew-Regular.ttf') },
      ], chains: { 'liberation sans|0|0': [0], 'subset|0|0': [1] }, families: ['Liberation Sans', 'Subset'],
    }));
    await client.fontRequirements(LAYOUT);
    const at = { story: 'body', paraId: engine.paragraphs('body')[1]!.paraId, offset: 1 };
    await client.edit(intent(2, 0, 'select', { selection: { anchor: at, focus: at } }));
    expect(hints).toEqual([]);
    await client.edit(intent(3, 0, 'insertText', { text: 'A' }));
    expect(hints).toEqual([{ session: 'd1-command-worker', incarnation: 1, epoch: 1 }]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('text typed with a new caret style hints once, and paged export waits for its face', async () => {
  const { worker, client, point } = await openWorker();
  const hints: unknown[] = [];
  const receive = worker.onmessage!;
  worker.onmessage = event => {
    if (event.data.ok && event.data.fontRequirementsHint) hints.push(event.data.fontRequirementsHint);
    receive(event);
  };
  const data = (name: string) => new Uint8Array(readFileSync(resolve(process.cwd(), 'packages/fonts/assets', name)));
  const faces = [{ family: 'Liberation Sans', data: data('LiberationSans-Regular.ttf') }];
  const exported = async () => JSON.parse((await client.documentRead({
    kind: 'exportStructuredWithPages', options: { revisionView: 'markup' }, currentRequest: LAYOUT, workerFonts: true,
  })).value as string);
  try {
    await client.edit(intent(1, 0, 'setFontEnvironment', {
      faces, chains: { 'liberation sans|0|0': [0] }, families: ['Liberation Sans'],
    }));
    await client.edit(intent(2, 0, 'select', { selection: { anchor: point, focus: point } }));
    await client.edit(intent(3, 0, 'toggleMark', { mark: { type: 'bold' } } as never));
    await client.fontRequirements(LAYOUT);
    hints.length = 0;
    expect((await exported()).ok).toBe(true);
    const typed = await client.edit(intent(4, 0, 'insertText', { text: 'a' }));
    expect(hints).toHaveLength(1);
    const refused = await exported();
    expect(refused).toMatchObject({ ok: false, failure: { code: 'layout-unavailable' } });
    expect(refused.failure.message).toContain('liberation sans|1|0');
    await client.fontRequirements(LAYOUT);
    await client.edit(intent(5, typed.version, 'insertText', { text: 'b' }));
    expect(hints).toHaveLength(1);
    await client.edit(intent(6, 0, 'setFontEnvironment', {
      faces: [...faces, { family: 'Liberation Sans', data: data('LiberationSans-Bold.ttf'), weight: 'bold' }],
      chains: { 'liberation sans|0|0': [0], 'liberation sans|1|0': [1] }, families: ['Liberation Sans'],
    }));
    expect((await exported()).ok).toBe(true);
  } finally { client.destroy(); }
}, TIMEOUT);

for (const [name, kind, payload] of [
  ['a deletion', 'deleteBackward', {}],
  ['an emptied composition', 'insertText', { text: '', replaceBefore: 'a' }],
] as const) test(`text retyped in a caret style hints again after ${name} took the first text away`, async () => {
  const { worker, client, point } = await openWorker();
  const hints: unknown[] = [];
  const receive = worker.onmessage!;
  worker.onmessage = event => {
    if (event.data.ok && event.data.fontRequirementsHint) hints.push(event.data.fontRequirementsHint);
    receive(event);
  };
  const keys = async () => (JSON.parse(await client.fontRequirements(LAYOUT)) as { key: string }[]).map(({ key }) => key);
  try {
    await client.edit(intent(1, 0, 'select', { selection: { anchor: point, focus: point } }));
    await client.edit(intent(2, 0, 'toggleMark', { mark: { type: 'bold' } } as never));
    await keys();
    hints.length = 0;
    const typed = await client.edit(intent(3, 0, 'insertText', { text: 'a' }));
    expect(hints).toHaveLength(1);
    const removed = await client.edit(intent(4, typed.version, kind, payload as never));
    expect((await keys()).some(key => key.endsWith('|1|0'))).toBe(false);
    hints.length = 0;
    await client.edit(intent(5, removed.version, 'insertText', { text: 'b' }));
    expect(hints).toHaveLength(1);
    expect((await keys()).some(key => key.endsWith('|1|0'))).toBe(true);
  } finally { client.destroy(); }
}, TIMEOUT);

test('text typed into a paragraph that is bold itself hints for its face, and only while the face is missing', async () => {
  const { worker, client } = await openWorker({ bodyXml: '<w:p w14:paraId="00000001"><w:r><w:t>Plain</w:t></w:r></w:p>' +
    '<w:p w14:paraId="00000002"><w:pPr><w:rPr><w:b/></w:rPr></w:pPr></w:p>' });
  let hints = 0;
  const receive = worker.onmessage!;
  worker.onmessage = event => {
    if (event.data.ok && event.data.fontRequirementsHint) hints += 1;
    receive(event);
  };
  const data = (name: string) => new Uint8Array(readFileSync(resolve(process.cwd(), 'packages/fonts/assets', name)));
  const faces = [{ family: 'Liberation Sans', data: data('LiberationSans-Regular.ttf') }];
  const at = { story: 'body', paraId: '00000002', offset: 0 };
  try {
    await client.edit(intent(1, 0, 'setFontEnvironment', {
      faces, chains: { 'liberation sans|0|0': [0] }, families: ['Liberation Sans'],
    }));
    await client.edit(intent(2, 0, 'select', { selection: { anchor: { ...at, paraId: '00000001' }, focus: { ...at, paraId: '00000001' } } }));
    const plain = await client.edit(intent(3, 0, 'insertText', { text: 'a' }));
    expect(hints).toBe(0);
    await client.edit(intent(4, plain.version, 'select', { selection: { anchor: at, focus: at } }));
    const typed = await client.edit(intent(5, plain.version, 'insertText', { text: 'a' }));
    expect(hints).toBe(1);
    const needed = JSON.parse(await client.fontRequirements(LAYOUT)) as { key: string }[];
    expect(needed.map(({ key }) => key)).toContain('liberation sans|1|0');
    const more = await client.edit(intent(6, typed.version, 'insertText', { text: 'b' }));
    expect(hints).toBe(1);
    await client.edit(intent(7, 0, 'setFontEnvironment', {
      faces: [...faces, { family: 'Liberation Sans', data: data('LiberationSans-Bold.ttf'), weight: 'bold' }],
      chains: { 'liberation sans|0|0': [0], 'liberation sans|1|0': [1] }, families: ['Liberation Sans'],
    }));
    await client.edit(intent(8, more.version, 'select', { selection: { anchor: at, focus: at } }));
    await client.edit(intent(9, more.version, 'insertText', { text: 'c' }));
    expect(hints).toBe(1);
  } finally { client.destroy(); }
}, TIMEOUT);

test('bold text in a second script keeps the letters only the first family has', async () => {
  const { client } = await openWorker({ bodyXml: '<w:p w14:paraId="00000001"><w:r><w:rPr>' +
    '<w:rFonts w:ascii="Selawik" w:hAnsi="Selawik" w:cs="Noto Sans Hebrew"/><w:b/><w:bCs/></w:rPr><w:t>\u0633\u0644\u0645</w:t></w:r></w:p>' });
  const face = (family: string, file: string, weight?: 'bold') => ({ family, weight,
    data: new Uint8Array(readFileSync(resolve(process.cwd(), 'packages/fonts/assets', file))) });
  try {
    // Only the bold face of Selawik holds Arabic letters; Noto Sans Hebrew borrows its bold from a face without them.
    await client.edit(intent(1, 0, 'setFontEnvironment', {
      faces: [face('Liberation Sans', 'LiberationSans-Regular.ttf'), face('Noto Sans Arabic', 'NotoSansArabic-Bold.ttf', 'bold'),
        face('Noto Sans Hebrew', 'NotoSansHebrew-Regular.ttf')],
      chains: { 'liberation sans|0|0': [0], 'selawik|0|0': [0], 'selawik|1|0': [1], 'noto sans hebrew|0|0': [2] },
      families: ['Selawik', 'Noto Sans Hebrew'],
    } as never));
    const frame = applyFrameDeltaOwned(null, decodeFrameDelta((await client.requestFullFrame()).frame!.payload.frame));
    const glyphs = frame.displayList.pages[0]!.primitives.flatMap(item => item.kind === 'glyphRun' ? item.glyphs.map(({ id }) => id) : []);
    expect(glyphs.length).toBeGreaterThan(0);
    expect(glyphs).not.toContain(0);
  } finally { client.destroy(); }
}, TIMEOUT);

test('bold in the next document hints for its face although the last one never read its fonts', async () => {
  const { worker, client, init, point } = await openWorker();
  let hints = 0;
  const receive = worker.onmessage!;
  worker.onmessage = event => {
    if (event.data.ok && event.data.fontRequirementsHint) hints += 1;
    receive(event);
  };
  const bold = intent(1, 0, 'formatSelection', { selection: { anchor: { ...point, offset: 0 }, focus: point }, delta: { bold: true } });
  try {
    const { state } = await client.checkpoint();
    expect((await client.edit(bold)).outcomes[0]?.status).toBe('applied');
    expect(hints).toBe(1);
    await client.bootstrap({
      clientId: 8302, state, selection: null, fonts: init.fonts, fontsRevision: 0, renderInputs: [], measureInputs: [],
      layoutInput: init.layoutInput, layoutWithRegions: true, layoutRevision: 2,
    }, '{}');
    expect((await client.edit({ ...bold, basis: { epoch: 2, version: 0 } })).outcomes[0]?.status).toBe('applied');
    expect(hints).toBe(2);
  } finally { client.destroy(); }
}, TIMEOUT);

test('stand-in styles leave the exported font set and the staleness check alone', async () => {
  const { client } = await openWorker();
  const family = 'Liberation Sans';
  const data = new Uint8Array(readFileSync(resolve(process.cwd(), 'packages/fonts/assets/LiberationSans-Regular.ttf')));
  const own = { 'liberation sans|0|0': [0] };
  const all = { ...own, 'liberation sans|0|1': [0], 'liberation sans|1|0': [0], 'liberation sans|1|1': [0] };
  const layout = JSON.parse(LAYOUT);
  const exported = async (workerFonts: boolean, fontChains?: Record<string, number[]>) => JSON.parse((await client.documentRead({
    kind: 'exportStructuredWithPages', options: { revisionView: 'markup' }, workerFonts,
    currentRequest: JSON.stringify({ ...layout, measurement: { ...layout.measurement, ...(fontChains && { fontChains }) } }),
  })).value as string);
  const print = (result: { content: { layout: { provenance: { fontSetFingerprint: string } } } }) =>
    result.content.layout.provenance.fontSetFingerprint;
  try {
    await client.edit(intent(1, 0, 'setFontEnvironment', { faces: [{ family, data }], chains: own, families: [family] }));
    const one = await exported(true);
    expect(one.ok).toBe(true);
    expect(await exported(false, own)).toMatchObject({ ok: true });
    await client.edit(intent(2, 0, 'setFontEnvironment', { faces: [{ family, data }], chains: all, families: [family] }));
    const four = await exported(true);
    expect(four.ok).toBe(true);
    expect(print(four)).not.toBe(print(one));
  } finally { client.destroy(); }
}, TIMEOUT);

for (const [name, bodyXml, text, family] of [
  ['a tab typed into a bold paragraph', '<w:p w14:paraId="00000001"><w:pPr><w:rPr><w:b/></w:rPr></w:pPr></w:p>', '\t'],
  ['a space typed into a bold paragraph', '<w:p w14:paraId="00000001"><w:pPr><w:rPr><w:b/></w:rPr></w:pPr></w:p>', ' '],
  ['text typed in a family chosen at the caret', '<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r></w:p>', 'a', 'Georgia'],
  ['bold set by an edit', '<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r></w:p>', null],
] as const) test(`${name} hints for its face, again after it was gone when the fonts were read`, async () => {
  const { worker, client, engine, initial } = await openWorker({ bodyXml });
  let hints = 0;
  const receive = worker.onmessage!;
  worker.onmessage = event => {
    if (event.data.ok && event.data.fontRequirementsHint) hints += 1;
    receive(event);
  };
  const face = family ? 'georgia|0|0' : 'liberation sans|1|0';
  let version = initial.version;
  let seq = 0;
  const edit = async (kind: string, payload: unknown) => {
    const ack = await client.edit(intent(++seq, version, kind, payload as never));
    expect(ack.outcomes[0]?.status).toMatch(/applied|noop/);
    version = ack.version;
  };
  const bold = async (on: boolean) => {
    const read = engine.proposalEngine.readParagraphs({ view: 'accepted' });
    if (!read.ok) throw new Error(read.failure.message);
    const target = { kind: 'paragraph', story: 'body', paraId: engine.paragraphs('body')[0]!.paraId };
    await edit('applyEdits', { request: { expectVersion: read.version, steps: [{ op: 'formatText', target, set: { bold: on } }] } });
  };
  const style = async () => {
    if (text === null) { await bold(true); return; }
    if (family) await edit('formatSelection', { delta: { fontFamily: { ascii: family, hAnsi: family } } });
    await client.fontRequirements(LAYOUT);
    hints = 0;
    await edit('insertText', { text });
  };
  const fonts = () => client.fontRequirements(LAYOUT);
  try {
    await edit('setFontEnvironment', {
      faces: [{ family: 'Liberation Sans', data: new Uint8Array(readFileSync(resolve(process.cwd(), 'packages/fonts/assets/LiberationSans-Regular.ttf'))) }],
      chains: { 'liberation sans|0|0': [0] }, families: ['Liberation Sans'],
    });
    expect(hints).toBe(0);
    await style();
    expect(hints).toBe(1);
    await (text === null ? bold(false) : edit('deleteBackward', {}));
    expect(await fonts()).not.toContain(face);
    hints = 0;
    await style();
    expect(hints).toBe(1);
    expect(await fonts()).toContain(face);
  } finally { client.destroy(); }
}, TIMEOUT);

for (const coverage of [false, true]) test(`typing a character late in a paragraph that starts with an uncovered emoji hints when its run chain lacks it${coverage ? ' (coverage-only chain)' : ''}`, async () => {
  const text = `\u{1F600}${'\u05d0'.repeat(300)}`;
  const { worker, client, engine } = await openWorker({ bodyXml:
    '<w:p w14:paraId="00000001"><w:r><w:t>A</w:t></w:r></w:p>' +
    `<w:p w14:paraId="00000002"><w:r><w:rPr><w:rFonts w:ascii="Subset" w:hAnsi="Subset"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`,
  });
  const hints: unknown[] = [];
  const receive = worker.onmessage!;
  worker.onmessage = event => {
    if (event.data.ok && event.data.fontRequirementsHint) hints.push(event.data.fontRequirementsHint);
    receive(event);
  };
  try {
    const data = (path: string) => new Uint8Array(readFileSync(resolve(process.cwd(), path)));
    await client.edit(intent(1, 0, 'setFontEnvironment', {
      faces: [
        { family: 'Liberation Sans', data: data('crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf') },
        { family: 'Subset', data: data('packages/fonts/assets/NotoSansHebrew-Regular.ttf') },
      ], chains: { 'liberation sans|0|0': [0], 'subset|0|0': [1], ...(coverage ? { '@betteroffice/fonts/coverage': [1] } : {}) }, families: ['Liberation Sans', 'Subset'],
    }));
    await client.fontRequirements(LAYOUT);
    const at = { story: 'body', paraId: engine.paragraphs('body')[1]!.paraId, offset: [...text].reduce((n, c) => n + c.length, 0) };
    await client.edit(intent(2, 0, 'select', { selection: { anchor: at, focus: at } }));
    expect(hints).toEqual([]);
    await client.edit(intent(3, 0, 'insertText', { text: '\u03a9' }));
    expect(hints).toEqual([{ session: 'd1-command-worker', incarnation: 1, epoch: 1 }]);
  } finally { client.destroy(); }
}, TIMEOUT);

test('an edit in a script without a fallback face in the requirements hints the host once until it asks again', async () => {
  const { worker, client } = await openWorker();
  const hints: unknown[] = [];
  const receive = worker.onmessage!;
  worker.onmessage = (event) => {
    if (event.data.ok && event.data.fontRequirementsHint) hints.push(event.data.fontRequirementsHint);
    receive(event);
  };
  const scripts = async () => (JSON.parse(await client.fontRequirements(LAYOUT)) as { scripts?: string[] }[])
    .flatMap(({ scripts }) => scripts ?? []);
  try {
    expect(await scripts()).toEqual([]);
    await client.edit(intent(1, 0, 'insertText', { text: 'abc \u00e9' }));
    expect(hints).toEqual([]);
    await client.edit(intent(2, 1, 'insertText', { text: '\u65e5\u672c\u8a9e' }));
    expect(hints).toEqual([{ session: 'd1-command-worker', incarnation: 1, epoch: 1 }]);
    await client.edit(intent(3, 2, 'insertText', { text: '\u304b\u306a' }));
    expect(hints).toHaveLength(1);
    expect(await scripts()).toContain('cjk-jp');
    await client.edit(intent(4, 3, 'insertText', { text: '\ud55c' }));
    expect(hints).toHaveLength(2);
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('showing hidden text in a script without a fallback face hints, and requirements follow the shown text', async () => {
  const { worker, client } = await openWorker({ bodyXml:
    '<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r>' +
    '<w:r><w:rPr><w:vanish/></w:rPr><w:t>\u304b\u306a</w:t></w:r></w:p>',
  });
  const hints: unknown[] = [];
  const receive = worker.onmessage!;
  worker.onmessage = (event) => {
    if (event.data.ok && event.data.fontRequirementsHint) hints.push(event.data.fontRequirementsHint);
    receive(event);
  };
  const scripts = async () => (JSON.parse(await client.fontRequirements(LAYOUT)) as { scripts?: string[] }[])
    .flatMap(({ scripts }) => scripts ?? []);
  try {
    expect(await scripts()).toEqual([]);
    await client.edit(intent(1, 0, 'setRenderEnvironment', { themeColors: {}, showHiddenText: true } as never));
    expect(hints).toHaveLength(1);
    expect(await scripts()).toContain('cjk-jp');
    await client.edit(intent(2, 0, 'setRenderEnvironment', { themeColors: { accent1: 'FF0000' }, showHiddenText: true } as never));
    expect(hints).toHaveLength(1);
    await client.edit(intent(3, 0, 'setRenderEnvironment', { themeColors: {}, showHiddenText: false } as never));
    expect(hints).toHaveLength(2);
    expect(await scripts()).toEqual([]);
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('worker command sessions name OffscreenCanvas when the runtime lacks it', async () => {
  const factory = await residentWorkerFactory({ offscreenCanvas: undefined });
  await expect(openWorker({ factory })).rejects.toThrow('DOCX worker editing paints frames and needs OffscreenCanvas');
}, TIMEOUT);

const FLOATING_SHAPE = { preset: 'ellipse', width: 914400, height: 457200, fill: '4472C4', text: 'Label', position: { x: 0, y: 0 }, wrap: 'square' } as const;

for (const story of ['body', 'header'] as const) for (const shape of [
  FLOATING_SHAPE,
  { preset: 'rect', width: 457200, height: 228600, outline: { color: 'FF0000', width: 12700 } },
  { preset: 'textBox', width: 914400, height: 457200, text: 'Label' },
  { preset: 'line', width: 457200, height: 0, outline: { endArrow: 'triangle' } },
] as const) {
  test(`a ${shape.preset} shape in the ${story} is drawn at once, undoes, redoes, saves and can be deleted`, async () => {
    const { client, engine, initial } = await openWorker({ headersFooters: true });
    try {
      let version = 0, seq = 0;
      let frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
      const edit = async (command: string, payload: object = {}, status = 'applied') => {
        const receipt = await client.edit(intent(++seq, version, command, payload as never));
        expect(receipt.outcomes[0]?.status, JSON.stringify(receipt.outcomes[0])).toBe(status as never);
        version = receipt.version;
        if (receipt.frame) frame = applyFrameDeltaOwned(frame, decodeFrameDelta(receipt.frame.payload.frame));
        return receipt;
      };
      if (story === 'header') await edit('openPart', { kind: 'header', section: 'final', page: 0, expectVersion: initial.frame.payload.documentVersion! }, 'noop');
      const typed = await edit('insertText', { text: 'old' });
      const { story: at, paraId, offset } = typed.selection!.focus;
      const select = (from: number, to: number) => edit('select', { selection: { anchor: { story: at, paraId, offset: from }, focus: { story: at, paraId, offset: to } } }, 'noop');
      const drawn = () => JSON.stringify(frame.displayList).split('"kind":"shape"').length - 1;
      const xml = async () => {
        const files = unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes));
        return new TextDecoder().decode(files[story === 'body' ? 'word/document.xml' : Object.keys(files).find(name => /^word\/header/.test(name))!]!);
      };
      const written = (text: string) => text.split('<wps:wsp ').length - 1;
      const before = drawn();
      await select(offset - 3, offset);
      const placed = await edit('insertShape', { shape });
      expect(placed.selection!.focus).toMatchObject({ story: at, offset: offset - 2 });
      expect(drawn()).toBeGreaterThan(before);
      if ('text' in shape) expect([...JSON.stringify(frame.displayList).matchAll(/"text":"([^"]*)"/g)].map(([, text]) => text).join('')).toContain('Label');
      const saved = await xml();
      expect(written(saved)).toBe(1);
      expect(saved).toContain('position' in shape ? '<wp:anchor ' : '<wp:inline ');
      const reopened = await parseDocx((await client.save({ comments: [] })).bytes);
      const content = story === 'body' ? reopened.package.document.content : [...reopened.package.headers!.values()];
      expect(JSON.stringify(content)).toContain(`"shapeType":"${shape.preset === 'textBox' ? 'rect' : shape.preset}"`);

      await edit('undo');
      expect([drawn(), written(await xml())]).toEqual([before, 0]);
      expect(await xml()).toContain('old');
      await edit('redo');
      expect(written(await xml())).toBe(1);
      await select(offset - 3, offset - 2);
      await edit('deleteBackward');
      expect([drawn(), written(await xml())]).toEqual([before, 0]);

      const segments = engine.storySegments(at);
      const refused = await client.edit(intent(++seq, version, 'insertShape', { shape: { ...shape, preset: 'cloudy' } as never }));
      expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid shape: unknown preset "cloudy"' });
      expect((await client.edit(intent(++seq, version, 'insertShape', { shape: 'rect' } as never))).outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
      expect(engine.storySegments(at)).toEqual(segments);
    } finally { client.destroy(); }
  }, TIMEOUT);
}

const WORD_SHAPE = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>127000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="457200" cy="228600"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="41" name="Rectangle 1"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="228600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:effectLst><a:glow rad="63500"><a:srgbClr val="FF0000"/></a:glow></a:effectLst></wps:spPr><wps:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></wps:style><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><v:rect id="Rectangle 1" style="position:absolute;margin-left:10pt;margin-top:0;width:36pt;height:18pt;z-index:251659264;mso-position-horizontal:absolute;mso-position-horizontal-relative:text;mso-position-vertical:absolute;mso-position-vertical-relative:text" fillcolor="#4472c4 [3204]" strokecolor="#1f3763 [1604]"/></w:pict></mc:Fallback></mc:AlternateContent>';

test('in a shared document a shape inserted there changes and one that came with the file stays', async () => {
  const { client, engine } = await openWorker({ collaboration: true, bodyXml: `<w:p><w:r><w:t>Text</w:t></w:r></w:p><w:p><w:r>${WORD_SHAPE}</w:r></w:p>` });
  try {
    const segments = engine.storySegments('body');
    const refused = (await client.edit(intent(1, 0, 'setShape', { id: '41', change: { width: 914400 } } as never))).outcomes[0];
    expect(refused).toMatchObject({ status: 'refused', reason: 'invalid shape: one that came with the file can be changed in a document you edit alone' });
    expect(engine.storySegments('body')).toEqual(segments);
    const { paraId } = engine.paragraphs('body')[0]!;
    const at = (from: number, to: number) => ({ anchor: { story: 'body', paraId, offset: from }, focus: { story: 'body', paraId, offset: to } });
    const inserted = await client.edit(intent(2, 0, 'insertShape', { selection: at(0, 0), shape: FLOATING_SHAPE } as never));
    expect(inserted.outcomes[0]?.status, JSON.stringify(inserted.outcomes[0])).toBe('applied');
    const changed = await client.edit(intent(3, inserted.version, 'setShape', { selection: at(0, 1), change: { width: 1828800 } } as never));
    expect(changed.outcomes[0]?.status, JSON.stringify(changed.outcomes[0])).toBe('applied');
    const [stored] = engine.storySegments('body').flatMap(part => part.kind === 'embed' && part.embedKind === 'shape' ? [part.payload as { shapeJson: string }] : []);
    const { shapeJson } = stored!;
    expect(JSON.parse(shapeJson).size.width).toBe(1828800);
    expect(shapeJson).not.toMatch(/drawingXml|shapeSource/);
  } finally { client.destroy(); }
}, TIMEOUT);

for (const story of ['body', 'header'] as const) {
  test(`a shape Word wrote in the ${story} changes in place, undoes, redoes and saves`, async () => {
    const paragraph = `<w:p><w:r>${WORD_SHAPE}</w:r></w:p>`;
    const { client, engine, initial } = await openWorker({ headersFooters: true, ...(story === 'body' ? { bodyXml: `${paragraph}<w:p><w:r><w:t>Tail</w:t></w:r></w:p>` }
      : { headerXml: `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${paragraph}</w:hdr>` }) });
    try {
      let version = 0, seq = 0;
      let frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
      const edit = async (command: string, payload: object = {}, status = 'applied') => {
        const receipt = await client.edit(intent(++seq, version, command, payload as never));
        expect(receipt.outcomes[0]?.status, JSON.stringify(receipt.outcomes[0])).toBe(status as never);
        version = receipt.version;
        if (receipt.frame) frame = applyFrameDeltaOwned(frame, decodeFrameDelta(receipt.frame.payload.frame));
        return receipt;
      };
      const read = async (from: object = { id: '41' }) => (await client.documentRead({ kind: 'shape', ...from })).value;
      const xml = async () => new TextDecoder().decode(unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes))[story === 'body' ? 'word/document.xml' : 'word/header.xml']!);
      const drawn = () => JSON.stringify(frame.displayList);
      const source = { read: await read(), xml: await xml(), drawn: drawn() };
      expect(source.xml).toContain(WORD_SHAPE);
      expect(source.read).toMatchObject({ id: '41', preset: 'rect', width: 457200, position: { x: 127000 }, wrap: 'inFront', fill: 'accent1' });
      await edit('setShape', { id: '41', change: { width: 457200 } }, 'noop');

      await edit('setShape', { id: '41', change: { width: 914400, position: { x: 254000 }, fill: 'FFC000' } });
      const changed = await read();
      expect(changed).toMatchObject({ width: 914400, height: 228600, position: { x: 254000, y: 0 }, fill: 'FFC000' });
      expect(drawn()).not.toBe(source.drawn);
      const expected = source.xml.replaceAll('cx="457200"', 'cx="914400"').replace('<wp:posOffset>127000<', '<wp:posOffset>254000<')
        .replace('<a:effectLst>', '<a:solidFill><a:srgbClr val="FFC000"/></a:solidFill><a:effectLst>')
        .replace('margin-left:10pt', 'margin-left:20pt').replace('width:36pt', 'width:72pt').replace('fillcolor="#4472c4 [3204]"', 'fillcolor="#ffc000"');
      expect(await xml()).toBe(expected);
      await edit('undo');
      expect([await read(), await xml()]).toEqual([source.read, source.xml]);
      await edit('redo');
      expect([await read(), await xml()]).toEqual([changed, expected]);

      if (story === 'header') await edit('openPart', { kind: 'header', section: 'final', page: 0, expectVersion: engine.proposalEngine.version() }, 'noop');
      const at = story === 'body' ? 'body' : engine.geometryReader.storyIds().find(id => id.startsWith('hf:') && engine.storySegments(id).some(part => part.kind === 'embed'))!;
      const { paraId } = engine.paragraphs(at)[0]!;
      const selection = { anchor: { story: at, paraId, offset: 0 }, focus: { story: at, paraId, offset: 1 } };
      expect(await read({ selection })).toEqual(changed);
      expect(await read({ selection: { ...selection, focus: selection.anchor } })).toBeNull();
      await edit('select', { selection }, 'noop');
      await edit('setShape', { change: { position: null, outline: { width: 25400 } } });
      expect(await read()).toMatchObject({ position: null, wrap: null, outline: { width: 25400 } });
      const inline = await xml();
      expect(inline).toContain('<wp:inline ');
      expect(inline).toContain('strokeweight="2pt"');
      expect(inline).toContain('<a:glow rad="63500">');

      const segments = engine.storySegments(at);
      for (const [payload, reason] of [
        [{ change: { wrap: 'square' } }, 'invalid shape: '], [{ id: '99', change: { width: 1 } }, 'invalid shape: no shape has the id "99"'],
        [{ change: 'wide' }, 'invalid-payload'], [{ change: { width: 1 }, suggesting: { name: 'Reviewer', date: '2026-01-01T00:00:00Z' } }, 'invalid-payload'],
      ] as const) {
        const outcome = (await client.edit(intent(++seq, version, 'setShape', payload as never))).outcomes[0];
        expect(outcome?.status).toBe('refused');
        expect(outcome?.reason).toStartWith(reason);
      }
      expect(engine.storySegments(at)).toEqual(segments);
    } finally { client.destroy(); }
  }, TIMEOUT);
}

test('a suggested shape saves as an insertion beside the struck-out text', async () => {
  const { client, point } = await openWorker();
  try {
    const receipt = await client.edit(intent(1, 0, 'insertShape', {
      selection: { anchor: { ...point, offset: 0 }, focus: { ...point, offset: 2 } }, shape: FLOATING_SHAPE,
      suggesting: { name: 'Reviewer', date: '2026-01-01T00:00:00Z' },
    }));
    expect(receipt.outcomes[0]?.status).toBe('applied');
    const saved = new Uint8Array((await client.save({ comments: [] })).bytes);
    const xml = (bytes: Uint8Array) => new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']!);
    const inserted = /<w:del [\s\S]*<\/w:del><w:ins [^>]*><w:r><w:drawing>[\s\S]*Label[\s\S]*?<\/w:drawing><\/w:r><\/w:ins>/;
    expect(xml(saved)).toMatch(inserted);
    const reopened = await createYrsSession();
    try {
      reopened.openDocx(saved, true);
      reopened.insertText({ story: 'body', paraId: reopened.paragraphs('body')[0]!.paraId, offset: 0 }, 'Typed ');
      const typed = xml((await saveYrsDocx(reopened)).bytes);
      expect(typed).toContain('Typed ');
      expect(typed).toMatch(inserted);
    } finally { reopened.destroy(); }
  } finally { client.destroy(); }
}, TIMEOUT);

test('selected text is no shape to read or change, and the next command still works', async () => {
  const { client, engine, point } = await openWorker();
  try {
    const selection = { anchor: { ...point, offset: 0 }, focus: { ...point, offset: 1 } };
    const before = engine.storySegments('body');
    expect((await client.documentRead({ kind: 'shape', selection })).value).toBeNull();
    const refused = await client.edit(intent(1, 0, 'setShape', { selection, change: { width: 914400 } } as never));
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid shape: there is no shape there' });
    expect(engine.storySegments('body')).toEqual(before);
    const placed = await client.edit(intent(2, 0, 'insertShape', { selection, shape: FLOATING_SHAPE }));
    expect(placed.outcomes[0]?.status).toBe('applied');
  } finally { client.destroy(); }
}, TIMEOUT);

test('a locked content control keeps its text and its shape', async () => {
  const { client, engine } = await openWorker({ bodyXml: '<w:p><w:r><w:t>Body</w:t></w:r></w:p><w:sdt><w:sdtPr><w:id w:val="7"/><w:lock w:val="contentLocked"/></w:sdtPr>' +
    `<w:sdtContent><w:p><w:r><w:t>Locked</w:t></w:r><w:r>${WORD_SHAPE}</w:r></w:p></w:sdtContent></w:sdt>` });
  try {
    const story = engine.geometryReader.storyIds().find(id => id.startsWith('body:'))!;
    const before = engine.storySegments(story);
    const { paraId } = engine.paragraphs(story)[0]!;
    const selection = { anchor: { story, paraId, offset: 0 }, focus: { story, paraId, offset: 6 } };
    for (const command of [
      intent(1, 0, 'insertShape', { selection, shape: FLOATING_SHAPE }), intent(2, 0, 'setShape', { id: '41', change: { width: 914400 } } as never),
    ]) {
      expect((await client.edit(command)).outcomes[0]).toMatchObject({ status: 'refused', reason: 'locked-target' });
    }
    expect(engine.storySegments(story)).toEqual(before);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a refused shape leaves the caret and the selected cells where they were', async () => {
  const locked = '<w:sdt><w:sdtPr><w:id w:val="7"/><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Locked</w:t></w:r></w:p></w:sdtContent></w:sdt>';
  const { client, engine } = await openWorker({ bodyXml: `<w:p><w:r><w:t>Body</w:t></w:r></w:p>${locked}${TABLE_BODY}` });
  try {
    const story = engine.geometryReader.storyIds().find(id => id.startsWith('body:sdt'))!, at = { story, paraId: engine.paragraphs(story)[0]!.paraId, offset: 2 };
    const caret = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 4 }, cell = (column: number) => ({ story: 'body', tableIndex: 0, row: 0, column });
    await client.edit(intent(1, 0, 'select', { selection: { anchor: caret, focus: caret } }));
    engine.setCellSelection({ anchor: cell(0), head: cell(1) });
    const refused = (await client.edit(intent(2, 0, 'insertShape', { selection: { anchor: at, focus: at }, shape: FLOATING_SHAPE }))).outcomes[0];
    expect(refused).toMatchObject({ status: 'refused', reason: 'locked-target' });
    expect(engine.cellSelection()).toMatchObject({ anchor: cell(0), head: cell(1) });
    engine.clearCellSelection();
    expect((await client.edit(intent(3, 0, 'insertText', { text: '!' }))).outcomes[0]?.status).toBe('applied');
    expect([engine.paragraphs('body')[0]!.text, engine.paragraphs(story)[0]!.text]).toEqual(['Body!', 'Locked']);
  } finally { client.destroy(); }
}, TIMEOUT);

test('a selection that reaches over a control locked against deletion takes no shape', async () => {
  for (const lock of ['sdtLocked', 'sdtContentLocked']) {
    const bodyXml = `<w:p><w:r><w:t>A</w:t></w:r></w:p><w:sdt><w:sdtPr><w:id w:val="7"/><w:lock w:val="${lock}"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Held</w:t></w:r></w:p></w:sdtContent></w:sdt><w:p><w:r><w:t>B</w:t></w:r></w:p>`;
    const { client, engine } = await openWorker({ bodyXml });
    try {
      const [first, last] = [engine.paragraphs('body')[0]!, engine.paragraphs('body').at(-1)!], before = engine.storySegments('body');
      const selection = { anchor: { story: 'body', paraId: first.paraId, offset: 0 }, focus: { story: 'body', paraId: last.paraId, offset: last.text.length } };
      const refused = await client.edit(intent(1, 0, 'insertShape', { selection, shape: FLOATING_SHAPE }));
      expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'locked-target' });
      expect(engine.storySegments('body')).toEqual(before);
    } finally { client.destroy(); }
  }
}, TIMEOUT);

test('a footnote takes no shape', async () => {
  const { client, engine } = await openWorker({ notes: true });
  try {
    const story = engine.geometryReader.storyIds().find(id => id.startsWith('fn:'))!;
    const before = engine.storySegments(story);
    const at = { story, paraId: engine.paragraphs(story)[0]!.paraId, offset: 0 };
    const refused = await client.edit(intent(1, 0, 'insertShape', { selection: { anchor: at, focus: at }, shape: FLOATING_SHAPE }));
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid shape: a footnote or endnote takes no shape' });
    expect(engine.storySegments(story)).toEqual(before);
  } finally { client.destroy(); }
}, TIMEOUT);

const EQUATION = '<m:oMath><m:f><m:num><m:r><m:t>q</m:t></m:r></m:num><m:den><m:r><m:t>7</m:t></m:r></m:den></m:f></m:oMath>';
const equationsOf = (xml: string) => [...xml.matchAll(/<m:oMath(?:Para)? xmlns:m=[\s\S]*?<\/m:oMath>(?:<\/m:oMathPara>)?/g)].map(([math]) => math.replace(/ xmlns:m="[^"]*"/, ''));

for (const story of ['body', 'header'] as const) {
  test(`an equation in the ${story} replaces the selection, is drawn at once, undoes, redoes and saves`, async () => {
    const { client, engine, initial } = await openWorker({ headersFooters: true });
    try {
      let version = 0, seq = 0;
      let frame = applyFrameDeltaOwned(null, decodeFrameDelta(initial.frame.payload.frame));
      const edit = async (command: string, payload: object = {}, status = 'applied') => {
        const receipt = await client.edit(intent(++seq, version, command, payload as never));
        expect(receipt.outcomes[0]?.status).toBe(status as never);
        version = receipt.version;
        if (receipt.frame) frame = applyFrameDeltaOwned(frame, decodeFrameDelta(receipt.frame.payload.frame));
        return receipt;
      };
      if (story === 'header') await edit('openPart', { kind: 'header', section: 'final', page: 0, expectVersion: initial.frame.payload.documentVersion! }, 'noop');
      const typed = await edit('insertText', { text: 'old' });
      const { story: at, paraId, offset } = typed.selection!.focus;
      const select = (from: number, to: number) => edit('select', { selection: { anchor: { story: at, paraId, offset: from }, focus: { story: at, paraId, offset: to } } }, 'noop');
      await select(offset - 3, offset);
      const placed = await edit('insertEquation', { omml: EQUATION });
      expect(placed.selection!.focus).toMatchObject({ story: at, offset: offset - 2 });
      const drawn = () => frame.displayList.pages[0]!.primitives.flatMap(primitive =>
        primitive.kind === 'text' || primitive.kind === 'glyphRun' ? [primitive.text] : []);
      const headerDrawn = () => JSON.stringify(frame.displayList);
      const shows = (text: string) => story === 'body' ? drawn().includes(text) : headerDrawn().includes(`"text":"${text}"`);
      expect([shows('q'), shows('7')]).toEqual([true, true]);
      const xml = async () => {
        const files = unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes));
        return new TextDecoder().decode(files[story === 'body' ? 'word/document.xml' : Object.keys(files).find(name => /^word\/header/.test(name))!]!);
      };
      expect(equationsOf(await xml())).toEqual([EQUATION]);

      const display = `<m:oMathPara>${EQUATION.replaceAll('q', 'z')}</m:oMathPara>`;
      await select(offset - 3, offset - 2);
      await edit('insertEquation', { omml: display });
      expect([shows('q'), shows('z')]).toEqual([false, true]);
      expect(equationsOf(await xml())).toEqual([display]);
      await edit('undo');
      expect(equationsOf(await xml())).toEqual([EQUATION]);
      await edit('undo');
      expect(await xml()).toContain('old');
      expect(equationsOf(await xml())).toEqual([]);
      await edit('redo'); await edit('redo');
      expect(equationsOf(await xml())).toEqual([display]);
      const reopened = await parseDocx((await client.save({ comments: [] })).bytes);
      const content = story === 'body' ? reopened.package.document.content : [...reopened.package.headers!.values()];
      expect(JSON.stringify(content).match(/"mathEquation"/g)).toHaveLength(1);

      const before = engine.storySegments(at), file = await xml();
      await select(offset - 3, offset - 2);
      const refused = await client.edit(intent(++seq, version, 'insertEquation', { omml: '<m:oMath><w:p/></m:oMath>' }));
      expect(refused.outcomes[0]).toMatchObject({ status: 'noop', declined: true, reason: expect.stringMatching(/^invalid equation: w:p/) });
      expect(engine.storySegments(at)).toEqual(before);
      expect(await xml()).toBe(file);
      expect((await client.edit(intent(++seq, version, 'insertEquation', { omml: 1 } as never))).outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    } finally { client.destroy(); }
  }, TIMEOUT);
}

test('a suggested equation saves as an insertion beside the struck-out text', async () => {
  const { client, point } = await openWorker();
  try {
    const receipt = await client.edit(intent(1, 0, 'insertEquation', {
      selection: { anchor: { ...point, offset: 0 }, focus: { ...point, offset: 2 } }, omml: EQUATION,
      suggesting: { name: 'Reviewer', date: '2026-01-01T00:00:00Z' },
    }));
    expect(receipt.outcomes[0]?.status).toBe('applied');
    const xml = new TextDecoder().decode(unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes))['word/document.xml']!);
    expect(xml).toMatch(/<w:del [\s\S]*<\/w:del><m:oMath [^>]*>(?:(?!<\/m:oMath>)[\s\S])*<w:ins /);
  } finally { client.destroy(); }
}, TIMEOUT);

const BY_ADA = { name: 'Ada', date: '2026-01-02T00:00:00Z' };
const BLOCK_INS = 'w:id="90" w:author="Ben" w:date="2026-01-01T00:00:00Z"';
const blockLine = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const BLOCK_LINES = blockLine('Seed') + blockLine('Next');
const BLOCK_CONTROL = `<w:sdt><w:sdtPr><w:id w:val="5"/><w:tag w:val="box"/></w:sdtPr><w:sdtContent>${blockLine('Box')}</w:sdtContent></w:sdt>`;
const suggestedTable = (id: number) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:trPr><w:ins ${BLOCK_INS.replace('90', String(id))}/></w:trPr>` +
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:ins ${BLOCK_INS.replace('90', String(id + 1))}><w:r><w:t>Cell</w:t></w:r></w:ins></w:p></w:tc></w:tr></w:tbl>`;
const settledTable = suggestedTable(90).replace(/<w:trPr>.*?<\/w:trPr>/, '').replace(/<\/?w:ins[^>]*>/g, '');
const BLOCK_BODIES = {
  'a suggested table': BLOCK_LINES + suggestedTable(90) + blockLine('Last'),
  'a suggested table and a control': BLOCK_LINES + suggestedTable(90) + BLOCK_CONTROL + blockLine('Last'),
  'a control and a suggested table': BLOCK_LINES + BLOCK_CONTROL + suggestedTable(90) + blockLine('Last'),
  'two suggested tables': BLOCK_LINES + suggestedTable(90) + blockLine('Mid') + suggestedTable(94) + blockLine('Last'),
  'a passage over the line above': BLOCK_LINES.replace('<w:p><w:r><w:t>Next', '<w:p><w:permStart w:id="7" w:edGrp="everyone"/><w:r><w:t>Next').replace(/<\/w:p>$/, '<w:permEnd w:id="7"/></w:p>') + suggestedTable(90) + blockLine('Last'),
};
const BLOCK_KEYS = {
  letter: ['insertText', { text: 'n' }], Delete: ['deleteForward', {}], Backspace: ['deleteBackward', {}], Enter: ['paragraphBreak', {}],
  cut: ['replaceSelection', { text: '', cut: true }], 'Shift+Enter': ['lineBreak', {}], 'page break': ['insertPageBreak', {}],
  paste: ['pasteFragment', { fragment: { paragraphs: [{ text: 'p' }] } }], 'paste of two lines': ['pasteFragment', { fragment: { paragraphs: [{ text: 'p' }, { text: 'q' }] } }],
  picture: ['insertImage', { image: { src: positionPicture.src, widthEmu: 381000, heightEmu: 190500 } }],
  equation: ['insertEquation', { omml: '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>' }],
  table: ['insertTable', { rows: 1, columns: 1 }],
} as const;

/** The body as text: `/` ends a line, `#` is a block such as a table, `~` stands in the line. */
const bodyText = (engine: ResidentEngineSession) => engine.storySegments('body').map((segment) => segment.kind === 'pilcrow' ? '/' : segment.kind === 'text' ? segment.text
  : ['table', 'blockSdt', 'pageBreak', 'columnBreak'].includes(segment.embedKind) ? '#' : '~').join('');

async function openBeside(bodyXml: string, collaboration: boolean) {
  const opened = await openWorker({ bodyXml, ...(collaboration ? { collaboration } : { source: 'bytes' as const }) });
  const { client, engine } = opened;
  let seq = 0, version = 0;
  const run = async (kind: string, payload: unknown, afterSeq?: number) => {
    const ack = await client.edit({ ...intent(++seq, version, kind, payload as never), ...(afterSeq === undefined ? {} : { afterSeq }) });
    version = ack.version;
    // No line holds a block behind text.
    expect(bodyText(engine)).not.toMatch(/[^/#]#/);
    return { ...ack.outcomes.find((outcome) => outcome.seq === seq)!, selection: ack.selection! };
  };
  const at = ([index, offset]: [number, number]): YrsLoc => ({ story: 'body', paraId: engine.geometryReader.paragraphSpans('body')[index]!.paraId, offset });
  return { ...opened, run, at, choose: (selection: DocxCommandSelection) => run('select', { selection }), changes: () => engine.proposalEngine.listRevisions() };
}

/** What can be chosen: the line end in front of the first block, with Shift and an arrow, and each change as its card and "Next change" choose it. */
async function choicesBeside(bodyXml: string): Promise<(DocxCommandSelection | 'line end')[]> {
  const { client, changes } = await openBeside(bodyXml, false);
  try {
    const chosen: DocxCommandSelection[] = [];
    for (const { revisionId } of changes()) {
      const { value } = await client.documentRead({ kind: 'reviewTarget', target: { kind: 'revision', revisionId } });
      const { story, start, end } = value!.ranges[0]!;
      chosen.push({ anchor: { story, ...start }, focus: { story, ...end } });
    }
    return ['line end', ...chosen];
  } finally { client.destroy(); }
}

for (const [body, bodyXml] of Object.entries(BLOCK_BODIES)) for (const collaboration of body.startsWith('a suggested table') ? [false, true] : [false]) {
  test(`text typed, deleted or pasted over a line end or a change beside ${body} stays in a line of its own${collaboration ? ', in a shared document' : ''}`, async () => {
    for (const choice of await choicesBeside(bodyXml)) for (const [key, [kind, payload]] of Object.entries(BLOCK_KEYS)) for (const author of kind === 'insertPageBreak' ? [undefined] : [undefined, BY_ADA]) {
      const { client, engine, run, at, choose, changes } = await openBeside(bodyXml, collaboration);
      const told = JSON.stringify([choice, key, author?.name]);
      try {
        const take = async () => {
          if (choice !== 'line end') return choose(choice);
          await choose({ anchor: at([1, 4]), focus: at([1, 4]) });
          return run('navigate', { unit: 'character', direction: 'forward', extend: true });
        };
        await take();
        const before = bodyText(engine);
        const by = author ? { suggesting: author } : {};
        const first = await run(kind, { ...payload, ...by });
        if (kind === 'insertPageBreak' && first.status === 'refused') {
          expect({ told, text: bodyText(engine) }).toEqual({ told, text: before });
          continue;
        }
        expect({ told, status: first.status }).not.toMatchObject({ status: 'refused' });
        const after = bodyText(engine);
        if (after !== before) {
          await run('undo', {});
          expect({ told, text: bodyText(engine) }).toEqual({ told, text: before });
          await take();
          await run(kind, { ...payload, ...by });
          expect({ told, text: bodyText(engine) }).toEqual({ told, text: after });
        }
        // What is typed right behind it lands.
        expect({ told, status: (await run('insertText', { text: 'x', ...by })).status }).toEqual({ told, status: 'applied' });
        expect(bodyText(engine)).toContain('x');
        for (const decision of ['acceptRevision', 'rejectRevision']) {
          const change = changes()[0];
          if (change) await run(decision, { revisionId: change.revisionId, expectVersion: engine.proposalEngine.version() });
        }
        const saved = await parseDocx((await client.save({ comments: [] })).bytes);
        expect(JSON.stringify(saved.package.document.content)).toContain('Seed');
      } catch (error) {
        throw new Error(`${told}: ${error instanceof Error ? error.message : String(error)}`);
      } finally { client.destroy(); }
    }
  }, 240_000);
}

test('lines deleted right before a suggested table leave the sections that those before a settled one do', async () => {
  const ends = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr>';
  for (const [kind, payload, left] of [['deleteForward', {}, 'Seed/Ne/#Last/'], ['insertText', { text: 'n' }, 'Seed/Nen/#Last/']] as const) for (const closes of [0, 1, 2]) {
    const sections: number[] = [];
    for (const block of [settledTable, suggestedTable(90)]) {
      const lines = ['Next', 'Mid', 'End'].map((text, index) => index === closes ? blockLine(text).replace('<w:p>', ends) : blockLine(text));
      const { client, engine, run, at, choose } = await openBeside(blockLine('Seed') + lines.join('') + block + blockLine('Last'), false);
      try {
        await choose({ anchor: at([1, 2]), focus: at([4, 0]) });
        expect((await run(kind, payload)).status).toBe('applied');
        expect(bodyText(engine)).toBe(left);
        const xml = new TextDecoder().decode(unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes))['word/document.xml']!);
        sections.push(xml.match(/<w:sectPr\b/g)!.length);
      } finally { client.destroy(); }
    }
    // The one that closes in the last of the lines stays, as does the one whose line begins the joined one.
    expect({ kind, closes, sections }).toEqual({ kind, closes, sections: closes === 1 ? [1, 1] : [2, 2] });
  }
}, 20_000);

test.each([
  ['a passage', '<w:permStart w:id="7" w:edGrp="everyone"/>', '<w:permEnd w:id="7"/>'],
  ['a bookmark', '<w:bookmarkStart w:id="7" w:name="Here"/>', '<w:bookmarkEnd w:id="7"/>'],
])('%s over two lines before a table does not reach behind it when both line ends are deleted', async (_name, begins, ends) => {
  const saved: string[] = [];
  for (const block of [settledTable, suggestedTable(90)]) {
    const lines = blockLine('Next').replace('<w:r>', `${begins}<w:r>`) + blockLine('Mid').replace('</w:p>', `${ends}</w:p>`);
    const { client, engine, run, at, choose } = await openBeside(blockLine('Seed') + lines + block + blockLine('Last'), false);
    try {
      await choose({ anchor: at([1, 2]), focus: at([3, 0]) });
      await run('deleteForward', {});
      expect(bodyText(engine)).toBe('Seed/Ne/#Last/');
      const xml = new TextDecoder().decode(unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes))['word/document.xml']!);
      const [before, behind] = xml.split(/<w:tbl>.*<\/w:tbl>/s);
      expect(before).toContain(begins.match(/^<[\w:]+/)![0]);
      expect(behind).not.toContain(ends.match(/^<[\w:]+/)![0]);
      saved.push(`${before}#${behind}`);
    } finally { client.destroy(); }
  }
  expect(saved[1]).toBe(saved[0]!);
}, 20_000);

test('what somebody types into a line before a table while its line ends are deleted stays in front of the table', async () => {
  for (const block of [settledTable, suggestedTable(90)]) {
    const { client, engine, run, at, choose } = await openBeside(BLOCK_LINES + blockLine('Mid') + block + blockLine('Last'), true);
    const other = await createYrsSession({ clientId: 8402 });
    try {
      other.loadState(engine.encodeState());
      other.insertText({ ...at([2, 0]), offset: 1 }, 'XY');
      await choose({ anchor: at([1, 2]), focus: at([3, 0]) });
      await run('deleteForward', {});
      await run('applyRemoteUpdate', { update: other.encodeStateAsUpdate(engine.encodeStateVector()).slice().buffer });
      expect(bodyText(engine)).toBe('Seed/NeXY/#Last/');
    } finally { client.destroy(); other.destroy(); }
  }
}, 20_000);

test('Delete after the first of two tables was cut stops at the second one', async () => {
  const { client, engine, run, at, choose } = await openBeside(BLOCK_LINES + settledTable + BLOCK_CONTROL + blockLine('Last'), false);
  try {
    await choose({ anchor: at([2, 0]), focus: at([2, 1]) });
    const cut = await run('replaceSelection', { text: '', cut: true });
    expect(cut.selection.focus).toMatchObject({ offset: 0 });
    await run('deleteForward', {});
    expect(bodyText(engine)).toBe('Seed/Next/#Last/');
  } finally { client.destroy(); }
}, 20_000);

test('a letter over a line end or a suggested table leaves the blocks in their lines', async () => {
  for (const [body, choice, author, left] of [
    ['a suggested table', [[1, 4], [2, 0]], undefined, 'Seed/Nextn/#Last/'],
    ['a suggested table', [[1, 2], [2, 0]], undefined, 'Seed/Nen/#Last/'],
    ['a suggested table', [[2, 0], [2, 1]], undefined, 'Seed/Next/nLast/'],
    ['a suggested table and a control', [[2, 0], [2, 1]], undefined, 'Seed/Next/#nLast/'],
    ['a suggested table and a control', [[2, 0], [2, 1]], BY_ADA, 'Seed/Next/##nLast/'],
    ['a control and a suggested table', [[2, 0], [2, 1]], undefined, 'Seed/Next/#nLast/'],
  ] as const) {
    const { client, engine, run, at, choose } = await openBeside(BLOCK_BODIES[body], false);
    try {
      await choose({ anchor: at([...choice[0]]), focus: at([...choice[1]]) });
      await run('insertText', { text: 'n', ...(author ? { suggesting: author } : {}) });
      expect({ body, choice, text: bodyText(engine) }).toEqual({ body, choice, text: left });
    } finally { client.destroy(); }
  }
}, 240_000);
