import { beforeAll, describe, expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import JSZip from 'jszip';
import type { CommandKind, Commands } from '../../packages/pptx/src/wasm/editMessages';
import initWasm, * as wasmPptx from '../../packages/pptx/src/wasm/generated/pptx_wasm.js';
import initPreflight, { font_preflight as wasmFontPreflight } from '../../packages/pptx/src/wasm/generated/preflight/pptx_preflight.js';
import { FORMATS, parseSurface } from '../../scripts/check-engine-surface';
import { pptxExtras, pptxWasmOnly } from '../native-extras';
import {
  coverageProblems,
  defineRow,
  oneEngineExports,
  oneEngineProblems,
  printParityCounts,
  rowName,
  runKnownDifference,
  runRow,
  surfaceMethods,
  ZipReturn,
  type EngineHandle,
  type Exclusion,
  type KnownDifference,
  type MaskedPath,
  type OneEngineOnly,
  type Row,
} from './harness';
import { anchors } from './pptxAnchors';
import { deckSnapshot, publishChange, slideSnapshot } from './pptxDeck';
import { runCommand } from './pptxEdits';
import { exportSlide, hitTest, hitTestSlide, layoutProposalSlide, layoutSlide, layoutSlideToSend, previewShapeRect, requestedFontFaces, snapshotWithLayoutKeys } from './pptxMessages';

type PptxEngine = typeof wasmPptx & { font_preflight: typeof wasmFontPreflight };
type Doc = wasmPptx.PptxDocument;
type Renderer = wasmPptx.PptxRenderer;

interface Pptx {
  engine: PptxEngine;
  doc: Doc;
  renderer: Renderer;
}

const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const PML = 'application/vnd.openxmlformats-officedocument.presentationml';
const NS = `xmlns:a="${A}" xmlns:r="${REL}" xmlns:p="${P}"`;
const MAIN_PART = 'ppt/presentation.xml';
const PNG_BASE64 = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
const PNG = Uint8Array.from(Buffer.from(PNG_BASE64, 'base64'));
const DATE = '2025-01-01T00:00:00Z';
const CLIENT = 4321;
const RECT = { x: 914400, y: 1828800, width: 2743200, height: 914400 };

const rels = (entries: [string, string, string][]) =>
  `<Relationships xmlns="${PKG_REL}">${entries.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
const tree = (shapes: string) => `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes}</p:spTree>`;
const run = (text: string) => `<a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r>`;
const paragraphs = (...texts: string[]) => texts.map((text) => `<a:p>${run(text)}</a:p>`).join('');
const xfrm = (x: number, y: number, cx: number, cy: number) => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;
const placeholder = (id: number, name: string, ph: string, body: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${body}</p:txBody></p:sp>`;
const textShape = (id: number, name: string, y: number, body: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(457200, y, 6000000, 900000)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${body}</p:txBody></p:sp>`;
const cell = (text: string) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${paragraphs(text)}</a:txBody><a:tcPr/></a:tc>`;

const TABLE = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="457200" y="3200400"/><a:ext cx="4000000" cy="800000"/></p:xfrm>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/><a:tblGrid><a:gridCol w="2000000"/><a:gridCol w="2000000"/></a:tblGrid>` +
  `<a:tr h="400000">${cell('A')}${cell('B')}</a:tr><a:tr h="400000">${cell('C')}${cell('D')}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
const PICTURE = '<p:pic><p:nvPicPr><p:cNvPr id="5" name="Picture" descr="Parity pixel"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
  `<p:spPr>${xfrm(6400800, 3200400, 914400, 914400)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;

const SLIDE1 = `<p:sld ${NS}><p:cSld>${tree(
  placeholder(2, 'Title', '<p:ph type="title"/>', paragraphs('Parity title')) +
  textShape(3, 'Body', 1371600, paragraphs('First parity paragraph', 'Second line of text')) +
  TABLE + PICTURE,
)}</p:cSld></p:sld>`;
const SLIDE2 = `<p:sld ${NS}><p:cSld name="Closing">${tree(textShape(2, 'Closing', 1371600, paragraphs('Closing parity slide')))}</p:cSld></p:sld>`;
const NOTES = `<p:notes ${NS}><p:cSld>${tree(placeholder(2, 'Notes', '<p:ph type="body" idx="1"/>', paragraphs('Speaker notes for parity')))}</p:cSld></p:notes>`;
const LAYOUT = `<p:sldLayout ${NS} type="obj"><p:cSld name="Content">${tree(
  placeholder(2, 'Title', '<p:ph type="title"/>', paragraphs('Layout title')) +
  placeholder(3, 'Body', '<p:ph type="body" idx="1"/>', paragraphs('Layout body')),
)}</p:cSld></p:sldLayout>`;
const MASTER = `<p:sldMaster ${NS}><p:cSld>${tree(
  placeholder(2, 'Title', '<p:ph type="title"/>', '<a:p/>') + placeholder(3, 'Body', '<p:ph type="body" idx="1"/>', '<a:p/>'),
)}</p:cSld><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>` +
  '<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="3200"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:bodyStyle><p:otherStyle><a:lvl1pPr/></p:otherStyle></p:txStyles></p:sldMaster>';
const THEME = `<a:theme xmlns:a="${A}" name="Parity"><a:themeElements><a:clrScheme name="Parity">` +
  ['dk1:000000', 'lt1:FFFFFF', 'dk2:222222', 'lt2:EEEEEE', 'accent1:4472C4', 'accent2:ED7D31', 'accent3:A5A5A5', 'accent4:FFC000', 'accent5:5B9BD5', 'accent6:70AD47', 'hlink:0563C1', 'folHlink:954F72']
    .map((entry) => entry.split(':')).map(([name, rgb]) => `<a:${name}><a:srgbClr val="${rgb}"/></a:${name}>`).join('') +
  '</a:clrScheme><a:fontScheme name="Parity"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme></a:themeElements></a:theme>';

async function buildFixture(): Promise<Uint8Array> {
  const zip = new JSZip();
  const date = new Date('2024-01-01T00:00:00Z');
  const override = (part: string, type: string) => `<Override PartName="/${part}" ContentType="${PML}.${type}"/>`;
  const parts: Record<string, string | Uint8Array> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>' +
      override(MAIN_PART, 'presentation.main+xml') + override('ppt/slides/slide1.xml', 'slide+xml') + override('ppt/slides/slide2.xml', 'slide+xml') +
      override('ppt/notesSlides/notesSlide1.xml', 'notesSlide+xml') + override('ppt/comments/comment1.xml', 'comments+xml') + override('ppt/commentAuthors.xml', 'commentAuthors+xml') +
      override('ppt/slideLayouts/slideLayout1.xml', 'slideLayout+xml') + override('ppt/slideMasters/slideMaster1.xml', 'slideMaster+xml') +
      '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>',
    '_rels/.rels': rels([['rId1', 'officeDocument', MAIN_PART]]),
    [MAIN_PART]: `<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>` +
      '<p:sldIdLst><p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId3"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
    'ppt/_rels/presentation.xml.rels': rels([
      ['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'], ['rId2', 'slide', 'slides/slide1.xml'], ['rId3', 'slide', 'slides/slide2.xml'],
      ['rId4', 'commentAuthors', 'commentAuthors.xml'], ['rId5', 'theme', 'theme/theme1.xml'],
    ]),
    'ppt/slides/slide1.xml': SLIDE1,
    'ppt/slides/_rels/slide1.xml.rels': rels([
      ['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'], ['rId2', 'notesSlide', '../notesSlides/notesSlide1.xml'],
      ['rId3', 'comments', '../comments/comment1.xml'], ['rIdImg', 'image', '../media/image1.png'],
    ]),
    'ppt/slides/slide2.xml': SLIDE2,
    'ppt/slides/_rels/slide2.xml.rels': rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]),
    'ppt/notesSlides/notesSlide1.xml': NOTES,
    'ppt/notesSlides/_rels/notesSlide1.xml.rels': rels([['rId1', 'slide', '../slides/slide1.xml']]),
    'ppt/comments/comment1.xml': `<p:cmLst ${NS}><p:cm authorId="0" dt="2024-01-01T00:00:00.000" idx="1"><p:pos x="10" y="10"/><p:text>Seeded comment</p:text></p:cm></p:cmLst>`,
    'ppt/commentAuthors.xml': `<p:cmAuthorLst ${NS}><p:cmAuthor id="0" name="Parity" initials="P" lastIdx="1" clrIdx="0"/></p:cmAuthorLst>`,
    'ppt/slideLayouts/slideLayout1.xml': LAYOUT,
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels': rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]),
    'ppt/slideMasters/slideMaster1.xml': MASTER,
    'ppt/slideMasters/_rels/slideMaster1.xml.rels': rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'], ['rId2', 'theme', '../theme/theme1.xml']]),
    'ppt/theme/theme1.xml': THEME,
    'ppt/media/image1.png': PNG,
  };
  for (const [name, content] of Object.entries(parts)) zip.file(name, content, { date });
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

const fontBytes = new Uint8Array(readFileSync(new URL('../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
const wasmEngine: PptxEngine = { ...wasmPptx, font_preflight: wasmFontPreflight };
const nativeEngine = createRequire(import.meta.url)('../pptx-native/index.js') as PptxEngine;
let fixture: Uint8Array;

beforeAll(async () => {
  await initWasm({ module_or_path: readFileSync(new URL('../../packages/pptx/src/wasm/generated/pptx_wasm_bg.wasm', import.meta.url)) });
  await initPreflight({ module_or_path: readFileSync(new URL('../../packages/pptx/src/wasm/generated/preflight/pptx_preflight_bg.wasm', import.meta.url)) });
  fixture = await buildFixture();
});

const bytes = () => fixture.slice();

// documentVersion() is "{nonce:016x}-{epoch}"; the nonce is minted per open.
function versionNonce(doc: Doc): string {
  const version = doc.documentVersion();
  if (!/^[0-9a-f]{16}-\d+$/.test(version)) throw new Error(`documentVersion ${JSON.stringify(version)} is not {nonce:016x}-{epoch}`);
  return version.slice(0, version.lastIndexOf('-'));
}

function engineFor(engine: PptxEngine) {
  return async (): Promise<EngineHandle<Pptx>> => {
    const doc = engine.PptxDocument.openCollaborative(bytes(), CLIENT);
    const renderer = new engine.PptxRenderer();
    const free = () => {
      renderer.free();
      doc.free();
    };
    try {
      renderer.registerFont('Arial', false, false, fontBytes);
      renderer.registerFallbackFont('Arial', false, false, fontBytes);
    } catch (error) {
      free();
      throw error;
    }
    return {
      target: { engine, doc, renderer },
      generated: () => [versionNonce(doc)],
      save: async () => doc.saveBytes(),
      free,
    };
  };
}

const makeWasm = engineFor(wasmEngine);
const makeNative = engineFor(nativeEngine);

function scoped<R>(doc: Doc, read: (doc: Doc) => R): R {
  try {
    return read(doc);
  } finally {
    doc.free();
  }
}

interface Snapshot {
  slides: { id: string; layoutPartPath: string | null; shapes: { id: string; name: string; mediaPartPath: string | null; textStories: { id: string }[] }[] }[];
  comments?: { id: string }[];
}

const json = (value: unknown) => JSON.stringify(value);
const snapshot = (doc: Doc) => JSON.parse(deckSnapshot(doc)) as Snapshot;
const slideId = (doc: Doc, index: number) => snapshot(doc).slides[index]!.id;
const layoutPart = (doc: Doc) => snapshot(doc).slides[0]!.layoutPartPath;

function shape(doc: Doc, name: string) {
  for (const slide of snapshot(doc).slides) {
    const found = slide.shapes.find((candidate) => candidate.name === name);
    if (found) return { slideId: slide.id, shapeId: found.id, storyId: found.textStories[0]?.id ?? '', mediaPartPath: found.mediaPartPath };
  }
  throw new Error(`no shape named ${name}`);
}

const ids = (doc: Doc, name: string) => {
  const { slideId: slide, shapeId } = shape(doc, name);
  return { slideId: slide, shapeId };
};
const story = (doc: Doc) => shape(doc, 'Body').storyId;
const seededComment = (doc: Doc) => snapshot(doc).comments![0]!.id;
const insertText = (doc: Doc, text = 'Inserted ') => runCommand(doc, 'insertText', { storyId: story(doc), index: 0, text, style: {} });
const addComment = (doc: Doc) => (JSON.parse(runCommand(doc, 'addComment', {
  slideId: slideId(doc, 0), author: 'Parity', initials: 'P', text: 'Added comment', created: DATE, xEmu: 31750, yEmu: 63500,
})) as { commentId: string }).commentId;
const removeSeededComment = (doc: Doc) => runCommand(doc, 'removeComment', { commentId: seededComment(doc) });
const modernComment = (doc: Doc) => {
  removeSeededComment(doc);
  runCommand(doc, 'setCommentFlavor', { flavor: 'modern' });
  return addComment(doc);
};
const FLAVOUR_FIXED = { name: 'string', reason: 'invalid comment: the comment flavour is fixed once a deck has comments' };
const editRequest = (doc: Doc) => {
  const body = shape(doc, 'Body');
  const closing = shape(doc, 'Closing');
  const step = (target: typeof body, text: string) => ({
    op: 'insertText',
    target: { kind: 'range', slideId: target.slideId, shapeId: target.shapeId, storyId: target.storyId, start: 0, end: 0 },
    at: 'start',
    text,
  });
  return json({ expectVersion: doc.documentVersion(), steps: [step(body, 'Draft: '), step(closing, 'Final: ')] });
};
const layout = ({ doc, renderer }: Pptx) => layoutSlide(renderer, doc, 0);
const PEER_FONTS = json([{ family: 'Arial', bold: false, italic: false, fallback: false, fingerprint: createHash('sha256').update(fontBytes).digest('hex') }]);
const sessionState = (doc: Doc) => ({
  documentVersion: doc.documentVersion(),
  clientId: doc.clientId,
  canUndo: doc.canUndo(),
  undoCaptureMode: doc.undoCaptureMode(),
  snapshot: JSON.parse(deckSnapshot(doc)) as unknown,
});
const replayBaseline = (engine: PptxEngine) => engine.PptxDocument.openReplayBaseline(bytes(), CLIENT, undefined);
const pinnedIdentity = (engine: PptxEngine) => scoped(replayBaseline(engine), (worker) =>
  json({ ...JSON.parse(worker.peerHydrationJson(PEER_FONTS)) as Record<string, unknown>, versionNonce: '1' }));
const openPeer = (engine: PptxEngine) => engine.PptxDocument.openPeerDeckJson(bytes(), pinnedIdentity(engine), undefined);
const adoptedPeer = (engine: PptxEngine) => {
  const doc = openPeer(engine);
  try {
    doc.registerPeerFontsJson(PEER_FONTS);
    doc.adoptPeerIdentity();
    return doc;
  } catch (error) {
    doc.free();
    throw error;
  }
};
const U64_MAX = 18446744073709551615n;
const openingVersion = (path: string): MaskedPath => ({
  path,
  shape: (value) => {
    if (typeof value !== 'string' || !/^[0-9a-f]{16}-0$/.test(value)) throw new Error(`${JSON.stringify(value)} is not {nonce:016x}-0`);
    return value.slice(value.lastIndexOf('-'));
  },
});
const decimalU64 = (path: string): MaskedPath => ({
  path,
  shape: (value) => {
    if (typeof value !== 'string' || !/^(0|[1-9][0-9]*)$/.test(value) || BigInt(value) > U64_MAX) throw new Error(`${JSON.stringify(value)} is not a decimal u64`);
    return 'u64';
  },
});

const command = <K extends CommandKind>(kind: K, args: (doc: Doc) => Commands[K][0]): Row<Pptx> => ({
  method: 'runCommand', name: kind, mutates: true, call: ({ doc }) => runCommand(doc, kind, args(doc)),
});

const rows: Row<Pptx>[] = [
  { method: 'PptxDocument.openCollaborative', call: ({ engine }) => scoped(engine.PptxDocument.openCollaborative(bytes(), CLIENT), (d) => [deckSnapshot(d), d.clientId]) },
  {
    method: 'PptxDocument.openCollaborative',
    name: 'PptxDocument.openCollaborative (client 0)',
    throws: { name: 'string', reason: 'a client id must be positive' },
    call: ({ engine }) => engine.PptxDocument.openCollaborative(bytes(), 0),
  },
  defineRow({
    method: 'PptxDocument.openCollaborativeFromUpdate',
    setup: ({ doc }: Pptx) => {
      insertText(doc);
      return doc.encodeStateAsUpdate();
    },
    call: ({ engine }, update) => scoped(engine.PptxDocument.openCollaborativeFromUpdate(update, CLIENT + 1, bytes()), (d) => [deckSnapshot(d), new ZipReturn(d.saveBytes())]),
  }),
  {
    method: 'PptxDocument.openReplayBaseline',
    masked: [openingVersion('documentVersion')],
    call: ({ engine }) => scoped(replayBaseline(engine), sessionState),
  },
  {
    method: 'PptxDocument.peerHydrationJson',
    masked: [decimalU64('hydration.versionNonce'), openingVersion('after.documentVersion')],
    call: ({ engine }) => scoped(replayBaseline(engine), (worker) => ({ hydration: JSON.parse(worker.peerHydrationJson(PEER_FONTS)) as unknown, after: sessionState(worker) })),
  },
  {
    method: 'PptxDocument.openPeerDeckJson',
    masked: [openingVersion('documentVersion')],
    call: ({ engine }) => scoped(openPeer(engine), sessionState),
  },
  {
    method: 'PptxDocument.registerPeerFontsJson',
    masked: [openingVersion('after.documentVersion')],
    call: ({ engine }) => scoped(openPeer(engine), (doc) => ({ returned: doc.registerPeerFontsJson(PEER_FONTS), after: sessionState(doc) })),
  },
  {
    method: 'PptxDocument.adoptPeerIdentity',
    call: ({ engine }) => scoped(openPeer(engine), (doc) => {
      doc.registerPeerFontsJson(PEER_FONTS);
      return { returned: doc.adoptPeerIdentity(), after: sessionState(doc) };
    }),
  },
  {
    method: 'PptxDocument.replayJson',
    call: ({ engine }) => scoped(adoptedPeer(engine), (doc) => {
      const envelope = { sequence: 1, baseVersion: doc.documentVersion(), op: { method: 'insertText', args: [story(doc), 0, 'Replayed '] } };
      return { reply: JSON.parse(doc.replayJson(json(envelope))) as unknown, after: sessionState(doc) };
    }),
  },
  { method: 'PptxDocument.saveBytes', call: ({ doc }) => new ZipReturn(doc.saveBytes()) },
  { method: 'PptxRenderer.saveBytes', call: ({ doc, renderer }) => new ZipReturn(renderer.saveBytes(doc)) },
  { method: 'PptxDocument.version', call: ({ engine }) => engine.PptxDocument.version() },
  { method: 'PptxDocument.clientId', call: ({ doc }) => doc.clientId },
  { method: 'parsePptxJson', call: ({ engine }) => engine.parsePptxJson(bytes()) },
  { method: 'parsePptxJsonWithoutMedia', call: ({ engine }) => engine.parsePptxJsonWithoutMedia(bytes()) },
  { method: 'exportPptxStructuredJson', call: ({ engine }) => engine.exportPptxStructuredJson(bytes(), json({ includeNotes: true, includeComments: true })) },
  { method: 'exportPptxMarkdownJson', call: ({ engine }) => engine.exportPptxMarkdownJson(bytes(), json({ includeNotes: true, includeComments: true })) },
  {
    method: 'renderPptxMarkdownJson',
    call: ({ engine }) => engine.renderPptxMarkdownJson(json((JSON.parse(wasmEngine.exportPptxStructuredJson(bytes(), '{}')) as { content: unknown }).content), '{}'),
  },
  { method: 'font_preflight', call: ({ engine }) => engine.font_preflight(bytes(), 0) },
  { method: 'rendererVersion', call: ({ engine }) => engine.rendererVersion() },
  { method: 'deckSnapshot', call: ({ doc }) => deckSnapshot(doc) },
  { method: 'slideSnapshot', call: ({ doc }) => [slideSnapshot(doc, slideId(doc, 1)), slideSnapshot(doc, 'missing')] },
  {
    method: 'publishChange',
    call: ({ doc }) => {
      runCommand(doc, 'addPicture', { slideId: slideId(doc, 1), name: 'Pixel', rect: RECT, contentType: 'image/png', mediaBase64: PNG_BASE64 });
      const selection = slideSnapshot(doc, slideId(doc, 1));
      const first = publishChange(doc);
      const second = publishChange(doc);
      expect(selection).not.toContain(PNG_BASE64);
      expect(first).toContain(PNG_BASE64);
      expect(second).not.toContain(PNG_BASE64);
      expect(deckSnapshot(doc)).toContain(PNG_BASE64);
      return [selection, first, second];
    },
  },
  { method: 'PptxDocument.readContentJson', call: ({ doc }) => [doc.readContentJson('{}'), doc.readContentJson(json({ slideIds: [slideId(doc, 1)] }))] },
  { method: 'PptxDocument.findTextJson', call: ({ doc }) => doc.findTextJson(json({ text: 'parity', limit: 10 })) },
  { method: 'PptxDocument.searchTextJson', call: ({ doc }) => [false, true].map((caseSensitive) => doc.searchTextJson(json({ query: 'Parity', caseSensitive, limit: 10 }))) },
  command('story', (doc) => ({ storyId: story(doc) })),
  command('storyFormatting', (doc) => {
    const { slideId: slide, shapeId, storyId } = shape(doc, 'Body');
    return { slideId: slide, shapeId, storyId };
  }),
  command('comments', () => ({})),
  { method: 'anchorCaret', call: ({ doc }) => anchors(doc).anchorCaret(doc as never, story(doc), 3) },
  {
    method: 'resolveCaret', mutates: true,
    call: ({ doc }) => {
      const { anchorCaret, resolveCaret } = anchors(doc), id = story(doc), places = [0, 3].map((index) => anchorCaret(doc as never, id, index));
      runCommand(doc, 'insertText', { storyId: id, index: 1, text: 'ab' });
      return [...places, { storyId: 'missing', position: places[0]!.position }].map((place) => resolveCaret(doc as never, place));
    },
  },
  { method: 'anchorRange', call: ({ doc }) => anchors(doc).anchorRange(doc as never, story(doc), 1, 4) },
  {
    method: 'resolveRange', mutates: true,
    call: ({ doc }) => {
      const { anchorRange, resolveRange } = anchors(doc), id = story(doc), range = anchorRange(doc as never, id, 1, 4);
      runCommand(doc, 'insertText', { storyId: id, index: 2, text: 'ab' });
      const found = [resolveRange(doc as never, range), resolveRange(doc as never, range, [0, 6])];
      runCommand(doc, 'deleteText', { storyId: id, start: 0, end: 6 });
      return [...found, resolveRange(doc as never, range), anchorRange(doc as never, id, 0, 1, range.seen).seen === range.seen];
    },
  },
  {
    method: 'anchorUnits',
    call: ({ doc }) => {
      const { storyId, units } = anchors(doc).anchorUnits(doc as never, story(doc))!;
      return { storyId, units: Array.from(units as Float64Array | number[][]).flat() };
    },
  },
  {
    method: 'resolveUnits', mutates: true,
    call: ({ doc }) => {
      const { anchorUnits, resolveUnits } = anchors(doc), id = story(doc), units = anchorUnits(doc as never, id)!;
      runCommand(doc, 'deleteText', { storyId: id, start: 1, end: 3 });
      return resolveUnits(doc as never, units, [0, 1, 3, null, 100_000]);
    },
  },
  { method: 'PptxDocument.mediaBytes', call: ({ doc }) => doc.mediaBytes(shape(doc, 'Picture').mediaPartPath!) },
  { method: 'PptxDocument.metafileSvg', voidReason: 'a PNG is not a metafile, so there is no SVG', call: ({ doc }) => doc.metafileSvg(shape(doc, 'Picture').mediaPartPath!) },
  command('insertText', (doc) => ({ storyId: story(doc), index: 0, text: 'Inserted ', style: {} })),
  { ...command('insertText', (doc) => ({ storyId: story(doc), index: 2, replaceEnd: 5, text: 'שלום 🙂', colorChosen: true, style: { bold: null as never, fontSizePt: 10.1 } })), name: 'insertText in place of text' },
  { ...command('insertText', () => ({ storyId: 'missing', index: 0, text: 'x' })), name: 'insertText refuses a story that is not there', throws: { name: 'string', reason: 'story "missing" was not found' } },
  command('deleteText', (doc) => ({ storyId: story(doc), start: 0, end: 6 })),
  command('formatText', (doc) => ({ storyId: story(doc), start: 0, end: 5, patch: { bold: true, color: '#C00000', fontSizePt: 24 } })),
  command('setParagraphAlignment', (doc) => ({ storyId: story(doc), start: 0, end: 5, alignment: 'ctr' })),
  command('setParagraphBullet', (doc) => ({ storyId: story(doc), start: 0, end: 5, bullet: { type: 'autoNumber', scheme: 'arabicPeriod' } })),
  command('insertParagraphBreak', (doc) => ({ storyId: story(doc), index: 5 })),
  command('setStoryParagraphs', (doc) => ({
    storyId: story(doc),
    paragraphs: [{ alignment: 'l', runs: [{ text: 'Replaced', style: { bold: true } }] }, { alignment: 'r', runs: [{ text: 'Second', style: { italic: true } }] }],
  })),
  { method: 'PptxDocument.validateEditsJson', call: ({ doc }) => doc.validateEditsJson(editRequest(doc)) },
  { method: 'PptxDocument.applyEditsJson', mutates: true, call: ({ doc }) => doc.applyEditsJson(editRequest(doc)) },
  command('insertTableRow', (doc) => ({ ...ids(doc, 'Table'), index: 0, position: 'after', cells: ['E', 'F'] })),
  command('deleteTableRow', (doc) => ({ ...ids(doc, 'Table'), index: 1 })),
  command('insertTableColumn', (doc) => ({ ...ids(doc, 'Table'), index: 0, position: 'after', cells: ['X', 'Y'], width: 'split' })),
  {
    ...command('insertTableColumn', (doc) => ({ ...ids(doc, 'Table'), index: 0, position: 'after', width: 'copy' })),
    name: 'insertTableColumn as wide as its neighbour',
  },
  command('deleteTableColumn', (doc) => ({ ...ids(doc, 'Table'), index: 1 })),
  command('checkTableEdit', (doc) => ({ ...ids(doc, 'Table'), edit: 'deleteRow', index: 0 })),
  {
    ...command('checkTableEdit', (doc) => ({ ...ids(doc, 'Table'), edit: 'insertRow', index: 0 })),
    name: 'checkTableEdit refuses an insert without a side', throws: { name: 'string', reason: 'position must be before or after' },
  },
  command('insertSlide', (doc) => ({ index: 1, layoutPartPath: layoutPart(doc) })),
  command('duplicateSlide', (doc) => ({ slideId: slideId(doc, 0), toIndex: 2 })),
  command('deleteSlide', (doc) => ({ slideId: slideId(doc, 1) })),
  command('moveSlide', (doc) => ({ slideId: slideId(doc, 1), toIndex: 0 })),
  command('setSlideLayout', (doc) => ({ slideId: slideId(doc, 1), layoutPartPath: layoutPart(doc), mapping: [] })),
  command('setSlideHidden', (doc) => ({ slideId: slideId(doc, 0), hidden: true })),
  {
    ...command('setSlideTransition', (doc) => ({ slideIds: [slideId(doc, 0)], transition: { effect: { type: 'none', direction: 'up' }, advanceAfterMs: 4000 } as never })),
    name: 'setSlideTransition to no effect with a field beside it',
  },
  command('setSlideTransition', (doc) => ({ slideIds: [slideId(doc, 0), slideId(doc, 1)], transition: { effect: { type: 'fade' }, durationMs: 700 } })),
  command('setSlideNotes', (doc) => ({ slideId: slideId(doc, 0), text: 'Rewritten notes' })),
  {
    ...command('setSlideNotes', (doc) => ({ slideId: slideId(doc, 1), text: 'First notes' })),
    name: 'PptxDocument.setSlideNotesJson (new notes part)',
  },
  command('addTextBox', (doc) => ({ slideId: slideId(doc, 1), draft: { name: 'Added box', rect: RECT, text: 'Added text', style: { bold: true } } })),
  command('addShape', (doc) => ({ slideId: slideId(doc, 1), draft: { name: 'Added shape', geometry: 'ellipse', rect: RECT, fill: '#123456' } })),
  command('addLine', (doc) => ({
    slideId: slideId(doc, 1),
    draft: {
      name: 'Added line',
      from: { x: 900000, y: 600000 },
      to: { x: 200000, y: 1200000 },
      stroke: { color: '#123456', widthPt: 2, dash: 'dash', tailEnd: { type: 'triangle', width: 'med', length: 'med' } },
    },
  })),
  command('addPicture', (doc) => ({ slideId: slideId(doc, 1), name: 'Added picture', rect: RECT, contentType: 'image/png', mediaBase64: PNG_BASE64 })),
  command('addTable', (doc) => ({
    slideId: slideId(doc, 1),
    draft: { name: 'Added table', rect: RECT, rows: 2, columns: 3, cells: [['Region', 'Q1', 'Q2'], ['North']] },
  })),
  command('groupShapes', (doc) => ({
    slideId: ids(doc, 'Body').slideId,
    shapeIds: ['Body', 'Picture'].map((name) => ids(doc, name).shapeId),
  })),
  command('ungroupShapes', (doc) => {
    const group = JSON.parse(runCommand(doc, 'groupShapes', {
      slideId: ids(doc, 'Body').slideId,
      shapeIds: ['Body', 'Picture'].map((name) => ids(doc, name).shapeId),
    })) as { slideId: string; shapeId: string };
    return { slideId: group.slideId, shapeId: group.shapeId };
  }),
  command('removeShape', (doc) => ids(doc, 'Picture')),
  command('bringShapeToFront', (doc) => ids(doc, 'Title')),
  command('sendShapeToBack', (doc) => ids(doc, 'Picture')),
  command('bringShapeForward', (doc) => ids(doc, 'Title')),
  command('sendShapeBackward', (doc) => ids(doc, 'Picture')),
  command('moveShape', (doc) => ({ ...ids(doc, 'Body'), x: 500000, y: 600000 })),
  command('resizeShape', (doc) => ({ ...ids(doc, 'Body'), width: 4000000, height: 800000 })),
  command('setShapeRect', (doc) => ({ ...ids(doc, 'Body'), rect: RECT })),
  command('setShapeRotation', (doc) => ({ ...ids(doc, 'Body'), degrees: -45 })),
  {
    ...command('setShapeAdjust', (doc) => ({ ...ids(doc, 'Round'), adjustments: { adj: 0.25 } })),
    setup: ({ doc }: Pptx) => runCommand(doc, 'addShape', { slideId: slideId(doc, 1), draft: { name: 'Round', geometry: 'roundRect', rect: RECT } }),
  },
  command('setShapeFill', (doc) => ({ ...ids(doc, 'Body'), color: '#3367D6' })),
  command('setShapeStroke', (doc) => ({ ...ids(doc, 'Body'), stroke: { color: '#112233', widthPt: 2 } })),
  command('addComment', (doc) => ({
    slideId: slideId(doc, 0), author: 'Parity', initials: 'P', text: 'Added comment', created: DATE, xEmu: 31750, yEmu: 63500,
  })),
  {
    ...command('replyToComment', (doc) => ({ commentId: seededComment(doc), author: 'Parity', initials: 'P', text: 'Reply', created: DATE })),
    setup: ({ doc }: Pptx) => modernComment(doc),
  },
  {
    ...command('replyToComment', (doc) => ({ commentId: snapshot(doc).comments![1]!.id, author: 'Parity', initials: 'P', text: 'Nested', created: DATE })),
    name: 'PptxDocument.replyToCommentJson refuses a reply to a reply',
    throws: { name: 'string', reason: 'invalid comment: replies cannot be nested below a reply' },
    setup: ({ doc }: Pptx) => (JSON.parse(runCommand(doc, 'replyToComment', {
      commentId: modernComment(doc), author: 'Parity', initials: 'P', text: 'Reply', created: DATE,
    })) as { commentId: string }).commentId,
  },
  command('setCommentPosition', (doc) => ({ commentId: seededComment(doc), xEmu: 95250, yEmu: 127000 })),
  {
    ...command('setCommentStatus', (doc) => ({ commentId: seededComment(doc), resolved: true })),
    setup: ({ doc }: Pptx) => modernComment(doc),
  },
  {
    ...command('setCommentStatus', (doc) => ({ commentId: seededComment(doc), resolved: true })),
    name: 'PptxDocument.setCommentStatusJson refuses legacy comments',
    throws: { name: 'string', reason: 'invalid comment: legacy comments cannot represent status' },
  },
  command('removeComment', (doc) => ({ commentId: seededComment(doc) })),
  command('setSlideSize', () => ({ width: 12_192_000, height: 6_858_000 })),
  {
    ...command('setCommentFlavor', () => ({ flavor: 'modern' })),
    setup: ({ doc }: Pptx) => removeSeededComment(doc),
  },
  {
    ...command('setCommentFlavor', () => ({ flavor: 'modern' })),
    name: 'PptxDocument.setCommentFlavorJson refuses on a commented deck',
    throws: FLAVOUR_FIXED,
  },
  defineRow({
    ...command('undo', () => ({})),
    setup: ({ doc }: Pptx) => insertText(doc),
  }),
  defineRow({
    ...command('redo', () => ({})),
    setup: ({ doc }: Pptx) => {
      insertText(doc);
      runCommand(doc, 'undo', {});
    },
  }),
  defineRow({
    ...command('undoReceipt', () => ({})),
    setup: ({ doc }: Pptx) => insertText(doc),
  }),
  defineRow({
    ...command('redoReceipt', () => ({})),
    setup: ({ doc }: Pptx) => {
      insertText(doc);
      runCommand(doc, 'undoReceipt', {});
    },
  }),
  defineRow({
    method: 'PptxDocument.canUndo',
    setup: ({ doc }: Pptx) => insertText(doc),
    call: ({ doc }) => doc.canUndo(),
  }),
  defineRow({
    method: 'PptxDocument.canRedo',
    setup: ({ doc }: Pptx) => {
      insertText(doc);
      runCommand(doc, 'undo', {});
    },
    call: ({ doc }) => doc.canRedo(),
  }),
  {
    method: 'PptxDocument.addUndoBoundary',
    mutates: true,
    call: ({ doc }) => {
      insertText(doc, 'One ');
      const result = doc.addUndoBoundary();
      insertText(doc, 'Two ');
      return { result, after: runCommand(doc, 'undo', {}) };
    },
  },
  { method: 'PptxDocument.undoCaptureMode', call: ({ doc }) => doc.undoCaptureMode() },
  {
    method: 'PptxDocument.setUndoCaptureMode',
    call: ({ doc }) => {
      const result = doc.setUndoCaptureMode('manual');
      return { result, after: doc.undoCaptureMode() };
    },
  },
  { method: 'layoutSlide', call: ({ doc, renderer }) => [0, 1].map((index) => layoutSlide(renderer, doc, index)) },
  { method: 'layoutSlideToSend', call: ({ doc, renderer }) => [0, 1].map((index) => layoutSlideToSend(renderer, doc, index)) },
  {
    method: 'previewShapeRect',
    call: ({ doc, renderer }) => {
      const target = shape(doc, 'Body');
      const before = JSON.parse(deckSnapshot(doc)) as unknown;
      const preview = JSON.parse(previewShapeRect(renderer, doc, {
        slideId: target.slideId,
        shapeId: target.shapeId,
        x: 685800,
        y: 1600200,
        width: 5486400,
        height: 1371600,
      })) as unknown;
      const after = JSON.parse(deckSnapshot(doc)) as unknown;
      expect(after).toStrictEqual(before);
      return { preview, before, after };
    },
  },
  {
    method: 'layoutProposalSlide',
    call: ({ doc, renderer }) => {
      const target = shape(doc, 'Body');
      const { id } = JSON.parse(doc.proposeJson(json({ agentId: 'parity-agent', note: 'parity', edits: [
        { type: 'setShapeRect', slideId: target.slideId, shapeId: target.shapeId, rect: RECT },
      ] }))) as { id: string };
      return [0, 1].map((index) => layoutProposalSlide(renderer, doc, id, index));
    },
  },
  { method: 'exportSlide', call: ({ doc, renderer }) => exportSlide(renderer, doc, 0) },
  defineRow({
    method: 'hitTest',
    setup: layout,
    call: ({ renderer }) => [[100, 60], [200, 200], [5, 5]].map(([x, y]) => hitTest(renderer, x!, y!)),
  }),
  {
    method: 'hitTestSlide',
    call: ({ doc, renderer }) => [[100, 60], [5, 5]].map(([x, y]) => hitTestSlide(renderer, doc, slideId(doc, 0), x!, y!)),
  },
  { method: 'PptxRenderer.slideLayoutKey', call: ({ doc, renderer }) => [0, 1].map((index) => renderer.slideLayoutKey(doc, index)) },
  { method: 'snapshotWithLayoutKeys', call: ({ doc, renderer }) => snapshotWithLayoutKeys(renderer, doc) },
  { method: 'requestedFontFaces', call: ({ doc, renderer }) => [requestedFontFaces(renderer, doc), requestedFontFaces(renderer, doc, slideId(doc, 1))] },
  defineRow({
    method: 'PptxRenderer.setActiveSlide',
    setup: ({ doc, renderer }: Pptx) => {
      layoutSlide(renderer, doc, 1);
      layoutSlide(renderer, doc, 0);
    },
    call: ({ doc, renderer }) => {
      const result = renderer.setActiveSlide(doc, slideId(doc, 1), renderer.slideLayoutKey(doc, 1));
      return { result, hits: [[100, 160], [5, 5]].map(([x, y]) => hitTest(renderer, x!, y!)) };
    },
  }),
  {
    method: 'PptxRenderer.registerFont',
    mutates: true,
    call: ({ doc, renderer }) => {
      const id = renderer.registerFont('Parity Sans', true, false, fontBytes);
      runCommand(doc, 'formatText', { storyId: story(doc), start: 0, end: 5, patch: { fontFamily: 'Parity Sans', bold: true } });
      return { id, after: layoutSlide(renderer, doc, 0) };
    },
  },
  {
    method: 'PptxRenderer.registerFallbackFont',
    mutates: true,
    call: ({ doc, renderer }) => {
      const id = renderer.registerFallbackFont('Parity Sans', false, true, fontBytes);
      runCommand(doc, 'formatText', { storyId: story(doc), start: 0, end: 5, patch: { fontFamily: 'Parity Sans', italic: true } });
      return { id, after: layoutSlide(renderer, doc, 0) };
    },
  },
  {
    method: 'PptxRenderer.setBrowserCoverageFallback',
    call: ({ doc, renderer }) => {
      const result = renderer.setBrowserCoverageFallback(true);
      return { result, after: layoutSlide(renderer, doc, 0) };
    },
  },
];

const GOLDEN = 'scripts/parity/pptx.ts drives it on both engines against parity/pptx/expected.json';
const TIMINGS = 'profiling twin of a covered call; only its wall-clock timings differ';
const exclusions: Exclusion[] = [
  { method: 'runProfiledCommand', reason: TIMINGS },
  { method: 'PptxDocument.free', reason: 'releases the object; the harness frees every document itself' },
  { method: 'PptxRenderer.free', reason: 'releases the object; the harness frees every renderer itself' },
  { method: 'layoutSlideProfiled', reason: TIMINGS },
  { method: 'PptxDocument.documentVersion', reason: GOLDEN },
  { method: 'PptxDocument.exportMarkdownJson', reason: GOLDEN },
  { method: 'PptxDocument.exportStructuredJson', reason: GOLDEN },
  { method: 'PptxDocument.readCommandContentJson', reason: GOLDEN },
];

const knownDifferences: KnownDifference[] = [];

const notYetCovered: string[] = [
  'PptxDocument.acceptProposalJson', 'applyUpdate', 'PptxDocument.clearUpdateObservation',
  'PptxDocument.drainUpdateEvent', 'PptxDocument.encodeDiff', 'PptxDocument.encodeStateAsUpdate', 'PptxDocument.encodeStateVector',
  'PptxDocument.listProposalsJson', 'PptxDocument.previewProposalJson', 'PptxDocument.proposalSlideStripJson', 'PptxDocument.proposeJson',
  'PptxDocument.rejectProposalJson', 'sessionMetadata', 'PptxDocument.setCollaborative',
  'PptxDocument.startUpdateObservation', 'PptxDocument.validateProposalJson',
  'PptxRenderer.layoutProposalDiffSlideByIdJson', 'PptxRenderer.layoutProposalDiffSlideJson',
  'decodeFontFace', 'decodeTiffPng',
];

const FONT_PACKS = 'native reads installed font pack directories; wasm has no filesystem and loads @betteroffice/fonts bytes in JS';
const oneEngineOnly: OneEngineOnly[] = [
  ...Object.entries(pptxExtras.members.PptxDocument).map(([name, { reason }]): OneEngineOnly => (
    { name: `PptxDocument.${name}`, side: 'native', reason: 'BY_DESIGN', note: reason })),
  ...[
    'exportSlideJson', 'hitTestJson', 'hitTestSlideJson', 'layoutProposalSlideJson', 'layoutSlideJson', 'layoutSlideProfiledJson', 'previewShapeRectJson',
    'requestedFontFacesJson', 'snapshotWithLayoutKeysJson',
  ].map((name): OneEngineOnly => (
    { name: `PptxRenderer.${name}`, side: 'native', reason: 'BY_DESIGN', note: pptxExtras.members.PptxRenderer.hitTestJson.reason })),
  ...Object.entries(pptxWasmOnly).map(([path, { reason }]): OneEngineOnly => (
    { name: path.replace('.prototype.', '.'), side: 'wasm', reason: 'BY_DESIGN', note: reason })),
  {
    name: 'PptxRenderer.exportPdf', side: 'native', reason: 'BY_DESIGN',
    note: 'Only the native renderer includes the PDF painter.',
  },
  {
    name: 'PptxDocument.applyUpdates', side: 'native', reason: 'BY_DESIGN',
    note: 'The WASM binding uses skip_typescript and is typed locally in recoveryUpdates.ts.',
  },
  {
    name: 'PptxRenderer.renderPngTarget', side: 'native', reason: 'BY_DESIGN',
    note: 'the wasm build carries no rasterizer; wasm draws PNG targets through the canvas in packages/pptx/src/wasm/enginePng.ts',
  },
  {
    name: 'PptxRenderer.registerDefaultFonts', side: 'native', reason: 'BY_DESIGN',
    note: `${FONT_PACKS}: registerDefaults (packages/pptx/src/wasm/enginePngFonts.ts:139) feeds requestedFontFaces to registerFont/registerFallbackFont`,
  },
  { name: 'compileSlideJson', side: 'native', reason: 'BY_DESIGN', note: 'Lays out one slide given as JSON; the browser packages lay out the slides of a deck.' },
  { name: 'configureFontPacks', side: 'native', reason: 'BY_DESIGN', note: `${FONT_PACKS} (packages/pptx/src/wasm/enginePngFonts.ts:139)` },
  { name: 'fontPackDiagnosticsJson', side: 'native', reason: 'BY_DESIGN', note: `${FONT_PACKS} (packages/pptx/src/wasm/enginePngFonts.ts:139)` },
  { name: 'engineVersion', side: 'native', reason: 'PARKED', note: 'engine build version; not exported by the wasm build yet' },
  { name: '__napiBindingTarget', side: 'native', reason: 'BUILD_METADATA', note: 'napi-rs build target marker' },
  {
    name: 'MetafileConverter', side: 'wasm', reason: 'PACKAGING',
    note: 'separate metafile_svg wasm module for the command host; native converts in the engine through PptxDocument.metafileSvg',
  },
];

function pptxSurfaces() {
  const read = (path: string) => parseSurface(readFileSync(new URL(`../../${path}`, import.meta.url), 'utf8'));
  const wasm = Object.entries(FORMATS).filter(([name]) => name === 'pptx' || name.startsWith('pptx-')).map(([, format]) => read(format.wasm));
  const native = read(FORMATS.pptx!.native);
  return { surface: surfaceMethods(wasm, native), oneEngine: oneEngineExports(wasm, native) };
}

describe('pptx native and wasm parity table', () => {
  test('every method on both engines is a row, an exclusion or not yet covered', () => {
    const { surface: shared, oneEngine } = pptxSurfaces();
    const surface = [...shared, 'runCommand', 'runProfiledCommand', 'applyUpdate', 'deckSnapshot', 'slideSnapshot', 'publishChange', 'sessionMetadata', 'anchorCaret', 'resolveCaret', 'anchorRange', 'resolveRange', 'anchorUnits', 'resolveUnits', 'exportSlide', 'hitTest', 'hitTestSlide', 'layoutProposalSlide', 'layoutSlide', 'layoutSlideProfiled', 'layoutSlideToSend', 'previewShapeRect', 'requestedFontFaces', 'snapshotWithLayoutKeys'];
    const plan = { rows, exclusions, notYetCovered, knownDifferences, oneEngineOnly };
    printParityCounts('pptx', surface, plan);
    expect(coverageProblems(surface, plan)).toEqual([]);
    expect(oneEngineProblems(oneEngine, oneEngineOnly)).toEqual([]);
  });

  test('the not yet covered list only shrinks', () => {
    expect(notYetCovered.length).toBe(20);
  });

  for (const row of rows) {
    const known = knownDifferences.find((entry) => entry.method === row.method);
    test(known ? `${rowName(row)} still differs: ${known.reason}` : `${rowName(row)} matches`, async () => {
      await (known ? runKnownDifference(row, makeWasm, makeNative, MAIN_PART) : runRow(row, makeWasm, makeNative, MAIN_PART));
    }, 30_000);
  }
});
