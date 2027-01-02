import { expect, spyOn, test } from 'bun:test';
import { pooledWriter } from 'hyperfly/pooled';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { createSessionClient } from '../../../../shared/office-session/client';
import { createSessionHost } from '../../../../shared/office-session/host';
import { createInProcessPair } from '../../../../shared/office-session/testing/inProcessTransport';
import schemas from '../wasm/deckMessages.json';
import { engineKind, type PptxDocument as Document } from '../wasm/engine';
import * as fontRequests from '../wasm/fontRequests';
import * as wasm from '../wasm/loader';
import limits from '../wasm/messageLimits.json';
import { schemaOf } from '../wasm/messages';
import * as recoveryUpdates from '../wasm/recoveryUpdates';
import type { ShapeRect } from '../types';
import { readPart, type DeckPart } from './commandChange';
import { decodeCommandDisplayList } from './commandGeometry';
import { registerPresentationCommandHandlers } from './commandHost';
import { PRESENTATION_COMMAND_METHODS, type PresentationCommandAck, type PresentationCommandEnvelope,
  type PresentationCommandEvents, type PresentationCommandIntent, type PresentationCommandMethods } from './commandProtocol';

const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const ns = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

function xml(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

async function deck(texts = ['alpha', 'beta', 'gamma']): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>${texts.map((_, index) => `<Override PartName="/ppt/slides/slide${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('')}</Types>`);
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
  zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst>${texts.map((_, index) => `<p:sldId id="${256 + index}" r:id="rId${index + 1}"/>`).join('')}</p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${texts.map((_, index) => `<Relationship Id="rId${index + 1}" Type="${rel}/slide" Target="slides/slide${index + 1}.xml"/>`).join('')}</Relationships>`);
  for (const [index, text] of texts.entries()) {
    const paragraphs = text.split('\n').map((paragraph) => `<a:p><a:r><a:rPr lang="en-US" sz="2400"><a:latin typeface="Liberation Sans"/></a:rPr><a:t>${xml(paragraph)}</a:t></a:r></a:p>`).join('');
    zip.file(`ppt/slides/slide${index + 1}.xml`, `<p:sld ${ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="100000" y="100000"/><a:ext cx="6000000" cy="1200000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${paragraphs}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
  }
  return zip.generateAsync({ type: 'uint8array' });
}

const identity = { session: 's6', incarnation: 's6-worker' };
const input = { inputTime: 1, undoGroup: 's6' };

test('command_host_does_not_import_react_source', async () => {
  const source = await readFile(new URL('./commandHost.ts', import.meta.url), 'utf8');
  expect(source).not.toMatch(/from ['"][^'"]*pptx-react/);
});

async function open(bytes?: Uint8Array) {
  const pair = createInProcessPair();
  const registration = registerPresentationCommandHandlers({ initWasm: async () => {
    await wasm.initWasm(await readFile(new URL('../wasm/generated/pptx_wasm_bg.wasm', import.meta.url)));
  } });
  let handle: wasm.PresentationHandle;
  const original = wasm.openPresentation;
  const opened = spyOn(wasm, 'openPresentation').mockImplementation((...args) => {
    handle = original(...args);
    return handle;
  });
  createSessionHost<PresentationCommandMethods, PresentationCommandEvents, null>(pair.host, {
    handlers: registration.handlers, policies: registration.policies, context: null, onDispose: registration.dispose,
  });
  const rpc = createSessionClient<PresentationCommandMethods, PresentationCommandEvents>(pair.client,
    { methods: PRESENTATION_COMMAND_METHODS });
  try {
    const font = await readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
    const state = await bounded(rpc.call.openCommandEditor(new Uint8Array(bytes ?? await bounded(deck(['alpha']))).buffer,
      { ...identity, fonts: [{ family: 'Liberation Sans', bytes: new Uint8Array(font).buffer }] }));
    const result = (await bounded(rpc.call.readEditor({ ...identity, seq: 0 }))).result;
    if (!result.ok) throw new Error(result.failure.message);
    return { state, story: result.stories[0]!, handle: () => handle!,
      command(state: PresentationCommandAck, seq: number, intent: unknown, afterSeq?: number) {
        return bounded(rpc.call.command({ ...identity, seq, basis: { epoch: state.epoch, version: state.version },
          ...(afterSeq === undefined ? {} : { afterSeq }), ...(intent as PresentationCommandIntent) } as PresentationCommandEnvelope));
      },
      preview(state: PresentationCommandAck, frame: NonNullable<PresentationCommandAck['frame']>,
        target: { slideId: string; shapeId: string; token: string }, rect: ShapeRect) {
        return bounded(rpc.call.previewShapeRect({ ...identity,
          basis: { epoch: state.epoch, version: state.version }, frame, target, rect }));
      },
      read(seq: number) { return bounded(rpc.call.readEditor({ ...identity, seq })); },
      async dispose() { try { await bounded(rpc.dispose()); } finally { opened.mockRestore(); registration.dispose(); pair.client.close(); } },
    };
  } catch (error) {
    opened.mockRestore();
    registration.dispose();
    pair.client.close();
    throw error;
  }
}

function bounded<T>(promise: Promise<T>): Promise<T> {
  let timer: ReturnType<typeof setTimeout>;
  return Promise.race([promise, new Promise<never>((_, reject) => {
    timer = setTimeout(() => reject(new Error('S6 command timed out')), 5000);
  })]).finally(() => clearTimeout(timer));
}

test('worker selectObject admits a rotated connector detour and rejects its empty frame', async () => {
  const source = await JSZip.loadAsync(await deck(['alpha']));
  const part = 'ppt/slides/slide1.xml';
  const slide = await source.file(part)!.async('string');
  source.file(part, slide.replace('</p:spTree>', `<p:cxnSp>
    <p:nvCxnSpPr><p:cNvPr id="3" name="Connector"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>
    <p:spPr><a:xfrm rot="5400000" flipH="1"><a:off x="952500" y="2857500"/><a:ext cx="952500" cy="952500"/></a:xfrm>
    <a:prstGeom prst="bentConnector3"><a:avLst><a:gd name="adj1" fmla="val 150000"/></a:avLst></a:prstGeom>
    <a:ln w="76200"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></p:spPr>
  </p:cxnSp></p:spTree>`));
  const session = await open(await source.generateAsync({ type: 'uint8array' }));
  try {
    const shape = session.handle().snapshot().slides[0]!.shapes.find((shape) => shape.name === 'Connector')!;
    const miss = await session.command(session.state, 1, { kind: 'selectObject', payload: {
      ...input, frame: session.state.frame, x: 150, y: 350, scale: 1,
    } });
    expect(miss.outcomes[0]).toMatchObject({ reason: 'bad-target' });
    const hit = await session.command(miss, 2, { kind: 'selectObject', payload: {
      ...input, frame: session.state.frame, x: 150, y: 253.5, scale: 1,
    } });
    expect(hit.selection).toMatchObject({ kind: 'object', shapeId: shape.id });
  } finally { await session.dispose(); }
});

async function smartArtDeck(): Promise<Uint8Array> {
  const source = await JSZip.loadAsync(await deck(['alpha']));
  const dgm = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
  const slidePart = 'ppt/slides/slide1.xml';
  const slide = await source.file(slidePart)!.async('string');
  source.file(slidePart, slide.replace('</p:spTree>', `<p:graphicFrame>
    <p:nvGraphicFramePr><p:cNvPr id="3" name="Diagram"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
    <p:xfrm><a:off x="952500" y="2857500"/><a:ext cx="2857500" cy="1905000"/></p:xfrm>
    <a:graphic><a:graphicData uri="${dgm}"><dgm:relIds xmlns:dgm="${dgm}" r:dm="rId1" r:lo="" r:qs="" r:cs=""/></a:graphicData></a:graphic>
  </p:graphicFrame></p:spTree>`));
  source.file('ppt/slides/_rels/slide1.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    <Relationship Id="rId1" Type="${rel}/diagramData" Target="../diagrams/data1.xml"/>
    <Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="../diagrams/drawing1.xml"/></Relationships>`);
  source.file('ppt/diagrams/data1.xml', `<dgm:dataModel xmlns:dgm="${dgm}"/>`);
  source.file('ppt/diagrams/drawing1.xml', `<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" ${ns}><dsp:spTree>
    <dsp:sp modelId="{1}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>
    <dsp:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2857500" cy="1905000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    <a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></dsp:spPr>
    <dsp:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2400"/><a:t>Label</a:t></a:r></a:p></dsp:txBody>
    <dsp:txXfrm><a:off x="0" y="0"/><a:ext cx="2857500" cy="1905000"/></dsp:txXfrm></dsp:sp></dsp:spTree></dsp:drawing>`);
  return source.generateAsync({ type: 'uint8array' });
}

test('a click on a SmartArt part selects and moves its frame', async () => {
  const session = await open(await smartArtDeck());
  try {
    const frame = () => session.handle().snapshot().slides[0]!.shapes.find((shape) => shape.name === 'Diagram')!;
    const { id, x } = frame();
    const selected = await session.command(session.state, 1, { kind: 'selectObject', payload: {
      ...input, frame: session.state.frame, x: 125, y: 320, scale: 1,
    } });
    expect(selected.selection).toMatchObject({ kind: 'object', shapeId: id, canMove: true });
    const moved = await session.command(selected, 2, { kind: 'moveShape', payload: {
      ...input, at: { source: 'afterSeq', seq: 1 }, frame: selected.frame, shapeId: `${id}:0`, delta: { x: 10, y: 0 },
    } }, 1);
    expect(moved.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(frame().x).toBe(x + 95250);
    const menu = await session.command(moved, 3, { kind: 'selectObject', payload: {
      ...input, frame: moved.frame, shapeId: `${id}:0`, x: 135, y: 320, scale: 1,
    } });
    expect(menu.selection).toMatchObject({ kind: 'object', shapeId: id });
  } finally { await session.dispose(); }
});

test('a shape edit without an id is refused on a slide with SmartArt', async () => {
  const session = await open(await smartArtDeck());
  try {
    const { slideId, shapeId } = session.story;
    const refused = await session.command(session.state, 1, { kind: 'invoke', payload: {
      ...input, method: 'removeShape', args: [slideId, undefined] } });
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload', committed: false });
    const removed = await session.command(refused, 2, { kind: 'invoke', payload: {
      ...input, method: 'removeShape', args: [slideId, shapeId] } });
    expect(removed.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
  } finally { await session.dispose(); }
});

test('SmartArt in a group and in a copied slide answers for its own object', async () => {
  const source = await JSZip.loadAsync(await smartArtDeck());
  const part = 'ppt/slides/slide1.xml';
  const slide = await source.file(part)!.async('string');
  source.file(part, slide.replace('<p:graphicFrame>', `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="952500" y="2857500"/><a:ext cx="2857500" cy="1905000"/><a:chOff x="952500" y="2857500"/><a:chExt cx="2857500" cy="1905000"/></a:xfrm></p:grpSpPr><p:graphicFrame>`)
    .replace('</p:graphicFrame>', `</p:graphicFrame><p:sp><p:nvSpPr><p:cNvPr id="5" name="Caption"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="952500" y="4857750"/><a:ext cx="952500" cy="190500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
      <a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></p:spPr></p:sp></p:grpSp>`));
  for (const [name, bytes] of [['Diagram', await smartArtDeck()],
    ['Group', await source.generateAsync({ type: 'uint8array' })]] as const) {
    const session = await open(bytes);
    try {
      const shape = (slide: number) => session.handle().snapshot().slides[slide]!.shapes.find((shape) => shape.name === name)!;
      const original = shape(0).id;
      const copied = await session.command(session.state, 1, { kind: 'invoke', payload: {
        ...input, method: 'duplicateSlide', args: [session.story.slideId, 1] } });
      expect(copied.frame?.slideId).toBe(session.handle().snapshot().slides[1]!.id);
      const press = { ...input, x: 125, y: 320, scale: 1 };
      const copy = await session.command(copied, 2, { kind: 'selectObject', payload: { ...press, frame: copied.frame } });
      if (copy.selection?.kind !== 'object') throw new Error('Object selection required');
      expect(copy.selection.shapeId).toBe(shape(1).id);
      const { x, y, width, height } = copy.selection.bounds;
      expect([x, y, width, height].map(Math.round)).toEqual([100, 300, 300, name === 'Group' ? 230 : 200]);
      const back = await session.command(copy, 3, { kind: 'activateSlide', payload: { slideId: session.story.slideId } });
      const first = await session.command(back, 4, { kind: 'selectObject', payload: { ...press, frame: back.frame } });
      expect(first.selection).toMatchObject({ kind: 'object', shapeId: original });
      const turned = await session.command(first, 5, { kind: 'invoke', payload: {
        ...input, method: 'setShapeRotation', args: [session.story.slideId, original, 90] } });
      expect(turned.outcomes[0]).toMatchObject(name === 'Group' ? { status: 'applied', committed: true }
        : { status: 'refused', reason: 'invalid-payload', committed: false });
      expect(turned.selection).toMatchObject({ kind: 'object', shapeId: original });
      const again = await session.command(turned, 6, { kind: 'selectObject', payload: {
        ...press, frame: turned.frame, ...(name === 'Group' ? { x: 330, y: 275 } : {}) } });
      expect(again.outcomes[0]!.status).not.toBe('refused');
      expect(again.selection).toMatchObject({ kind: 'object', shapeId: original });
    } finally { await session.dispose(); }
  }
});

test('SmartArt selected by its artwork moves but does not resize, selected by its id it does both', async () => {
  const session = await open(await smartArtDeck());
  try {
    const frame = () => session.handle().snapshot().slides[0]!.shapes.find((shape) => shape.name === 'Diagram')!;
    const { id, width } = frame();
    let state: PresentationCommandAck = session.state;
    let seq = 0;
    const select = async (target: { x: number; y: number; scale: number } | { shapeId: string }) => {
      state = await session.command(state, ++seq, { kind: 'selectObject', payload: { ...input, frame: state.frame, ...target } });
      const object = state.selection;
      if (object?.kind !== 'object') throw new Error('Object selection required');
      expect(object).toMatchObject({ shapeId: id, canMove: true });
      return object;
    };
    const halve = async (object: Awaited<ReturnType<typeof select>>) => {
      state = await session.command(state, ++seq, { kind: 'setShapeRect', payload: { ...input, frame: state.frame,
        target: { slideId: object.slideId, shapeId: id, token: object.token }, rect: { ...object.rect!, width: width / 2 } } });
      return state.outcomes[0];
    };
    const press = { x: 125, y: 320, scale: 1 };
    const part = { shapeId: `${id}:0` };
    state = await session.command(state, ++seq, { kind: 'selectObject', payload: { ...input, frame: state.frame, ...part } });
    expect(state.outcomes[0]).toMatchObject({ status: 'refused', reason: 'bad-target' });
    for (const target of [press, { ...press, ...part }]) {
      const object = await select(target);
      expect(object.canResize).toBe(false);
      expect(await halve(object)).toMatchObject({ status: 'refused', reason: 'unsupported', committed: false });
      expect(frame().width).toBe(width);
    }
    expect((await select({ shapeId: id })).canResize).toBe(true);
    const object = await select(press);
    expect(object.canResize).toBe(true);
    expect(await halve(object)).toMatchObject({ status: 'applied', committed: true });
    expect(frame().width).toBe(width / 2);
  } finally { await session.dispose(); }
});

/** The door of the engine that reads one slide. */
const slideDoor = (engineKind === 'native' ? 'changeSnapshotJson' : 'slideSnapshotMessage') as 'slideSnapshotMessage';

test('selecting, moving and resizing a shape reads its slide and never the whole deck', async () => {
  const session = await open(await deck(['alpha', 'beta', 'gamma']));
  const { PptxDocument } = await import('../wasm/engine');
  const slides = session.handle().snapshot().slides;
  expect(slides).toHaveLength(3);
  const whole = spyOn(session.handle(), 'snapshot');
  const slide = spyOn(PptxDocument.prototype, slideDoor);
  try {
    let ack: PresentationCommandAck = session.state;
    let seq = 0;
    for (const { id: slideId, shapes } of slides) {
      const shapeId = shapes[0]!.id;
      ack = await session.command(ack, ++seq, { kind: 'activateSlide', payload: { slideId } });
      slide.mockClear();
      const send = async (kind: string, payload: object, afterSeq?: number) => {
        ack = await session.command(ack, ++seq, { kind, payload: { ...input, frame: ack.frame, ...payload } }, afterSeq);
        expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: kind !== 'selectObject' });
        expect(ack.selection).toMatchObject({ kind: 'object', slideId, shapeId });
        expect(ack.editState?.object).toEqual(expect.anything());
      };
      await send('selectObject', { x: 11, y: 11, scale: 1 });
      await send('selectObject', { shapeId });
      await send('moveShape', { shapeId, delta: { x: 5, y: 5 }, at: { source: 'afterSeq', seq } }, seq);
      await send('setShapeRect', { shapeId, handle: 'se', delta: { x: 5, y: 5 }, at: { source: 'afterSeq', seq } }, seq);
      expect(whole).not.toHaveBeenCalled();
      expect(slide.mock.calls.length).toBeGreaterThan(0);
      expect(slide.mock.calls.every(([id]) => id === slideId)).toBe(true);
      for (const { value } of slide.mock.results) {
        expect(readPart(value as DeckPart).slides.map(({ id }) => id)).toEqual([slideId]);
      }
    }
    whole.mockRestore();
    const by = 5 * 9525;
    expect(session.handle().snapshot().slides.map(({ shapes: [shape] }) => shape)).toMatchObject(slides.map(({ shapes: [shape] }) =>
      ({ id: shape!.id, x: shape!.x + by, y: shape!.y + by, width: shape!.width + by, height: shape!.height + by })));
  } finally { slide.mockRestore(); whole.mockRestore(); await session.dispose(); }
});

test('every shape of a deck is selected, moved and shown as when the whole deck was read', async () => {
  const demo = await readFile(new URL('../../../../apps/demo/public/betteroffice-demo.pptx', import.meta.url));
  const { PptxDocument } = await import('../wasm/engine');
  const bySlide = spyOn(PptxDocument.prototype, slideDoor);
  const wholeDoor = (engineKind === 'native' ? 'snapshotJson' : 'snapshotMessage') as 'snapshotMessage';
  const answers = async () => {
    const session = await open(new Uint8Array(demo));
    try {
      const seen: unknown[] = [];
      let ack: PresentationCommandAck = session.state;
      let seq = 0;
      const send = async (kind: string, payload: object, afterSeq?: number) => {
        ack = await session.command(ack, ++seq, { kind, payload: { ...input, ...payload } }, afterSeq);
        seen.push([kind, ack.outcomes, ack.selection, ack.editState]);
      };
      for (const slide of session.handle().snapshot().slides) {
        await send('activateSlide', { slideId: slide.id });
        for (const { id: shapeId } of [...slide.shapes, ...slide.shapes.flatMap((shape) => shape.children), { id: 'none' }]) {
          await send('selectObject', { frame: ack.frame, shapeId });
          if (ack.selection?.kind !== 'object') continue;
          await send('moveShape', { frame: ack.frame, shapeId, delta: { x: 3, y: 2 }, at: { source: 'afterSeq', seq } }, seq);
        }
      }
      return seen;
    } finally { await session.dispose(); }
  };
  try {
    const now = await answers();
    bySlide.mockClear();
    bySlide.mockImplementation(function (this: Document) { return this[wholeDoor](); });
    const before = await answers();
    expect(bySlide).toHaveBeenCalled();
    expect(now.length).toBeGreaterThan(40);
    expect(now.filter((entry) => JSON.stringify(entry).includes('"committed":true')).length).toBeGreaterThan(10);
    expect(now).toEqual(before);
  } finally { bySlide.mockRestore(); }
}, 60_000);

test('stale_target_removed_or_replaced', async () => {
  for (const replacement of [false, true]) {
    const session = await open();
    let restoreSnapshot = () => {};
    try {
      const selected = await session.command(session.state, 1, { kind: 'selectObject', payload: {
        ...input, frame: session.state.frame, x: 11, y: 11, scale: 1,
      } });
      expect(selected.selection).toMatchObject({ kind: 'object', shapeId: session.story.shapeId });
      const object = selected.selection;
      if (object?.kind !== 'object') throw new Error('Object selection required');
      const snapshot = session.handle().snapshot();
      const shape = snapshot.slides[0]!.shapes[0]!;
      if (replacement) snapshot.slides[0]!.shapes[0] = { ...shape, sourceId: shape.sourceId + 100 };
      else snapshot.slides[0]!.shapes = [];
      const { PptxDocument } = await import('../wasm/engine');
      const snapshotSpy = spyOn(PptxDocument.prototype, slideDoor)
        .mockReturnValue(engineKind === 'native' ? JSON.stringify(snapshot) as never
          : pooledWriter(schemaOf(schemas.deck)(), { limits }).write(snapshot));
      restoreSnapshot = () => snapshotSpy.mockRestore();
      const move = spyOn(session.handle(), 'moveShape');
      try {
        const refused = await session.command(selected, 2, { kind: 'moveShape', payload: {
          ...input, frame: selected.frame, target: { slideId: object.slideId, shapeId: object.shapeId, token: object.token },
          x: 200000, y: 200000,
        } });
        expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'bad-target', committed: false });
        expect(move).not.toHaveBeenCalled();
      } finally { move.mockRestore(); }
    } finally { restoreSnapshot(); await session.dispose(); }
  }
});

test('shape_transform_read_only_and_frame_basis', async () => {
  const session = await open();
  try {
    const selected = await session.command(session.state, 1, { kind: 'selectObject', payload: {
      ...input, frame: session.state.frame, x: 11, y: 11, scale: 1,
    } });
    expect(selected.selection?.kind).toBe('object');
    const object = selected.selection;
    if (object?.kind !== 'object') throw new Error('Object selection required');
    const payload = { ...input, frame: selected.frame,
      target: { slideId: object.slideId, shapeId: object.shapeId, token: object.token }, x: 200000, y: 200000 };
    const stale = await session.command(selected, 2, { kind: 'moveShape',
      payload: { ...payload, frame: { ...selected.frame, incarnation: 'other' } } });
    expect(stale.outcomes[0]).toMatchObject({ reason: 'stale-basis', committed: false });
    const mode = await session.command(stale, 3, { kind: 'setReadOnly', payload: { ...input, readOnly: true } });
    const refused = await session.command(mode, 4, { kind: 'moveShape', payload });
    expect(refused.outcomes[0]).toMatchObject({ reason: 'read-only', committed: false });
  } finally { await session.dispose(); }
});

test('relative resize resolves the selected shape after its predecessor', async () => {
  const session = await open();
  try {
    const selected = await session.command(session.state, 1, { kind: 'selectObject', payload: {
      ...input, frame: session.state.frame, shapeId: session.story.shapeId,
    } });
    const object = selected.selection;
    if (object?.kind !== 'object' || !object.rect) throw new Error('Object selection required');
    const delta = { x: 30, y: 0 };
    const resized = await session.command(selected, 2, { kind: 'setShapeRect', payload: {
      ...input, at: { source: 'afterSeq', seq: 1 }, frame: selected.frame,
      shapeId: object.shapeId, handle: 'e', delta,
    } }, 1);
    expect(resized.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(resized.selection).toMatchObject({ kind: 'object', rect: {
      x: object.rect.x,
      width: object.rect.width + Math.round(delta.x * object.units.x),
    } });
    expect(session.handle().snapshot().slides[0]!.shapes[0]!.width)
      .toBe(object.rect.width + Math.round(delta.x * object.units.x));
  } finally { await session.dispose(); }
});

test('shape_identity_selection_checks_target_and_frame', async () => {
  const session = await open();
  try {
    const selected = await session.command(session.state, 1, { kind: 'selectObject', payload: {
      ...input, frame: session.state.frame, shapeId: session.story.shapeId,
    } });
    expect(selected.selection).toMatchObject({ kind: 'object', shapeId: session.story.shapeId });
    const missing = await session.command(selected, 2, { kind: 'selectObject', payload: {
      ...input, frame: selected.frame, shapeId: 'missing',
    } });
    expect(missing.outcomes[0]).toMatchObject({ status: 'refused', reason: 'bad-target', committed: false });
    const stale = await session.command(missing, 3, { kind: 'selectObject', payload: {
      ...input, frame: { ...missing.frame, incarnation: 'other' }, shapeId: session.story.shapeId,
    } });
    expect(stale.outcomes[0]).toMatchObject({ status: 'refused', reason: 'stale-basis', committed: false });
  } finally { await session.dispose(); }
});

/** A deck with a colleague: `change` is what happens between the picture the person sees and the act of the pointer on it. */
async function beside(change: 'key' | 'undo' | 'colleague' | 'replaced') {
  const bytes = await bounded(deck(['alpha']));
  const session = await open(bytes), own = session.handle();
  const peer = wasm.openPresentation(new Uint8Array(bytes), { clientId: 8150 });
  const { slideId, shapeId, storyId } = session.story;
  let ack: PresentationCommandAck = session.state, seq = 0;
  const send = async (kind: string, payload: object, basis = ack, afterSeq?: number) => {
    ack = await session.command(basis, ++seq, { kind, payload: { ...input, ...payload } }, afterSeq);
    return ack;
  };
  const bold = () => send('formatText', { at: { source: 'confirmed', selection: { slideId, shapeId, storyId, anchor: 0, focus: 3, affinity: 'downstream' } },
    patch: { bold: true } });
  if (change === 'undo') await bold();
  return { slide: () => own.snapshot().slides[0]!, slideId, shapeId, send, seq: () => seq, now: () => ack, frame: () => ack.frame ?? session.state.frame,
    async change() {
      if (change === 'key') return bold();
      if (change === 'undo') return send('undo', {});
      if (change === 'colleague') peer.insertText(storyId, 0, 'Z');
      else {
        const shape = peer.snapshot().slides[0]!.shapes[0]!;
        peer.removeShape(slideId, shapeId);
        peer.addShape(slideId, { name: 'Other', geometry: 'rect', fill: '#93C5FD', rect: { x: shape.x, y: shape.y, width: shape.width, height: shape.height } });
      }
      return send('applyRemoteUpdate', { bytes: peer.encodeStateAsUpdate().slice().buffer });
    },
    async dispose() { peer.dispose(); await session.dispose(); } };
}

test('a press into words behind a change by others or an undo lands between the letters the person saw', async () => {
  for (const change of ['colleague', 'undo'] as const) {
    const deck = await beside(change);
    try {
      const words = () => deck.slide().shapes[0]!.textStories[0]!.paragraphs[0]!.runs.map(({ text }) => text).join('');
      if (change === 'undo') await deck.send('insertText', { at: { source: 'afterSeq', seq: deck.seq() }, text: 'QQQQQQ' }, deck.now(), deck.seq());
      const frame = deck.frame();
      expect(words()).toBe(change === 'undo' ? 'QQQQQQha' : 'alpha');
      for (const [x, place] of change === 'colleague' ? [[400, 6], [400, 7]] : [[400, 5]]) {
        await deck.change();
        const pressed = await deck.send('selectAtPoint', { frame, x, y: 30, extend: false });
        expect(pressed.outcomes.find(({ seq }) => seq === deck.seq())).toMatchObject({ status: 'applied' });
        expect(pressed.selection).toMatchObject({ shapeId: deck.shapeId, anchor: place, focus: place });
      }
      expect(words()).toBe(change === 'undo' ? 'alpha' : 'ZZalpha');
    } finally { await deck.dispose(); }
  }
});

/** A slide with two text boxes and another slide, a colleague, and presses between the letters of a picture. */
async function pictures(first = 'alpha', second = 'second') {
  const source = await JSZip.loadAsync(await deck([first, 'other'])), part = 'ppt/slides/slide1.xml';
  const slide = await source.file(part)!.async('string'), box = slide.match(/<p:sp>.*<\/p:sp>/s)![0];
  source.file(part, slide.replace('</p:spTree>', `${box.replace('id="2"', 'id="3"').replace(/<a:off x="(\d+)" y="(\d+)"/,
    (_, x, y) => `<a:off x="${x}" y="${Number(y) + 3600000}"`).replace(xml(first), xml(second))}</p:spTree>`));
  const bytes = await source.generateAsync({ type: 'uint8array' });
  const session = await open(bytes), own = session.handle(), peer = wasm.openPresentation(new Uint8Array(bytes), { clientId: 8150 });
  const shapes = own.snapshot().slides[0]!.shapes, slideId = own.snapshot().slides[0]!.id, stories = shapes.map((shape) => shape.textStories[0]!.id);
  let ack: PresentationCommandAck = session.state, seq = 0;
  const on = async (basis: PresentationCommandAck, kind: string, payload: object, afterSeq?: number) => {
    ack = await session.command(basis, ++seq, { kind, payload: { ...input, ...payload } }, afterSeq);
    return ack.outcomes.find((outcome) => outcome.seq === seq)!;
  };
  const chosen = () => { const at = ack.selection; return at && at.kind === undefined ? [stories.indexOf(at.storyId), at.anchor, at.focus] : null; };
  const other = own.snapshot().slides[1]!.id;
  return { peer, slideId, other, shapes, stories, on, chosen, now: () => ack, seq: () => seq, text: (box: number) => own.story(stories[box]!).paragraphs[0]!.runs.map(({ text }) => text).join(''),
    others: async (change: () => void) => { peer.applyUpdate(own.encodeStateAsUpdate()); change(); return on(ack, 'applyRemoteUpdate', { bytes: peer.encodeStateAsUpdate().slice().buffer }); },
    /** Presses between two letters of the picture that came with `seen`. */
    press(seen: PresentationCommandAck, box: number, place: number, more: object = {}, basis = ack, afterSeq?: number) {
      const frame = seen.frame ?? session.state.frame!;
      const line = decodeCommandDisplayList(frame).primitives.flatMap((one) => one.kind === 'textBox' && one.storyId === stories[box] ? one.lines : [])[0]!;
      return on(basis, 'selectAtPoint', { frame, x: line.caretStops.find(({ position }) => position === place)!.x, y: line.y + line.height / 2, extend: false, ...more }, afterSeq);
    },
    async dispose() { peer.dispose(); await session.dispose(); } };
}
type Pictures = Awaited<ReturnType<typeof pictures>>;

for (const [name, change, place, at] of [
  ['both ends of the text', ({ peer, stories }) => { peer.insertText(stories[0]!, 5, 'Y'); peer.insertText(stories[0]!, 0, 'X'); }, 2, 3],
  ['the letter behind the press', ({ peer, stories }) => { peer.deleteText(stories[0]!, 2, 3); peer.insertText(stories[0]!, 2, 'XY'); }, 2, 2],
  ['the letter before the press', ({ peer, stories }) => { peer.deleteText(stories[0]!, 1, 2); peer.insertText(stories[0]!, 1, 'XY'); }, 2, 3],
  ['the letters right at the press', ({ peer, stories }) => { peer.insertText(stories[0]!, 2, 'XY'); }, 2, 4],
  ['the letters on both sides of the press', ({ peer, stories }) => { peer.deleteText(stories[0]!, 1, 3); }, 2, null],
  ['the whole box', ({ peer, slideId, shapes }) => { peer.removeShape(slideId, shapes[0]!.id); }, 2, null],
] as [string, (deck: Pictures) => void, number, number | null][]) test(`a press on an older picture goes by its letters when a colleague changes ${name}`, async () => {
  const deck = await pictures();
  try {
    const seen = deck.now();
    await deck.press(seen, 1, 3);
    await deck.others(() => change(deck));
    await deck.others(() => { deck.peer.insertText(deck.stories[1]!, 6, 'Z'); });
    const before = deck.chosen(), outcome = await deck.press(seen, 0, place);
    if (at === null) expect([outcome.status, outcome.reason, deck.chosen()]).toEqual(['refused', 'stale-basis', before]);
    else expect([outcome.status, deck.chosen()]).toEqual(['applied', [0, at, at]]);
  } finally { await deck.dispose(); }
});

test('a longer selection on an older picture starts where its other end stands now, or is refused', async () => {
  for (const [name, from, change, more, want] of [
    ['the same box', 0, ({ peer, stories }) => { peer.insertText(stories[0]!, 0, 'XY'); }, { extend: true }, [0, 6, 4]],
    ['a drag', 0, ({ peer, stories }) => { peer.insertText(stories[0]!, 0, 'XY'); }, { extend: true, drag: true }, [0, 6, 4]],
    ['a box that is gone', 1, ({ peer, slideId, shapes }) => { peer.removeShape(slideId, shapes[1]!.id); }, { extend: true, drag: true }, null],
    ['a box that is gone, on the newest picture', 1, ({ peer, slideId, shapes }) => { peer.removeShape(slideId, shapes[1]!.id); }, { extend: true, drag: true, newest: true }, null],
  ] as [string, number, (deck: Pictures) => void, object, number[] | null][]) {
    const deck = await pictures();
    try {
      const seen = deck.now();
      await deck.press(seen, from, 4);
      await deck.others(() => change(deck));
      const { newest, ...how } = more as { newest?: boolean }, picture = newest ? deck.now() : seen;
      const seq = deck.seq(), outcome = await deck.press(picture, 0, 2, { ...how, at: { source: 'afterSeq', seq } }, deck.now(), seq);
      expect([name, outcome.status, deck.chosen()]).toEqual([name, want ? 'applied' : 'refused', want]);
    } finally { await deck.dispose(); }
  }
  const deck = await pictures();
  try {
    const seen = deck.now();
    await deck.press(seen, 0, 4);
    const chosen = deck.now();
    await deck.others(() => { deck.peer.insertText(deck.stories[0]!, 0, 'XY'); });
    const outcome = await deck.press(seen, 0, 2, { extend: true, at: { source: 'confirmed', selection: chosen.selection } }, chosen);
    expect([outcome.status, outcome.reason, deck.chosen()]).toEqual(['refused', 'stale-basis', [0, 6, 6]]);
  } finally { await deck.dispose(); }
});

test('Shift and a press into words beside a chosen shape places the caret, on an older picture as well', async () => {
  for (const older of [false, true]) {
    const deck = await pictures();
    try {
      await deck.on(deck.now(), 'insertShape', { slideId: deck.slideId, draft: { name: 'Plain', geometry: 'rect', fill: '#93C5FD',
        rect: { x: 7000000, y: 3000000, width: 900000, height: 900000 } } });
      expect(deck.now().selection?.kind).toBe('object');
      const seen = deck.now();
      const seq = deck.seq();
      if (older) await deck.others(() => { deck.peer.insertText(deck.stories[0]!, 0, 'X'); });
      const outcome = await deck.press(seen, 0, 2, { extend: true, at: { source: 'afterSeq', seq } }, deck.now(), seq);
      expect([older, outcome.status, deck.chosen()]).toEqual([older, 'applied', older ? [0, 3, 3] : [0, 2, 2]]);
    } finally { await deck.dispose(); }
  }
});

test('a step that changes nothing leaves a press on the picture before it where it was', async () => {
  for (const step of ['redo', 'applyRemoteUpdate']) {
    const deck = await pictures();
    try {
      const seen = deck.now();
      await deck.press(seen, 0, 0);
      await deck.on(deck.now(), 'insertText', { text: 'X', at: { source: 'confirmed', selection: deck.now().selection } });
      const known = deck.now(), outcome = step === 'redo' ? await deck.on(known, step, {}) : await deck.others(() => {});
      expect([step, outcome.status, deck.text(0)]).toEqual([step, 'noop', 'Xalpha']);
      for (const basis of [seen, deck.now()]) {
        await deck.press(seen, 0, 2, {}, basis);
        expect([step, deck.chosen()]).toEqual([step, [0, 3, 3]]);
      }
    } finally { await deck.dispose(); }
  }
});

test('a press is refused on a picture whose letters were never read', async () => {
  const inserted = await pictures();
  try {
    await inserted.on(inserted.now(), 'redo', {});
    await inserted.press(inserted.now(), 0, 0);
    await inserted.on(inserted.now(), 'insertText', { text: 'X', at: { source: 'confirmed', selection: inserted.now().selection } });
    const seen = inserted.now();
    await inserted.on(inserted.now(), 'insertSlide', { index: 1 });
    await inserted.on(inserted.now(), 'activateSlide', { slideId: inserted.slideId });
    expect([inserted.text(0), await inserted.press(seen, 0, 4)]).toMatchObject(['Xalpha', { status: 'refused', reason: 'stale-basis' }]);
  } finally { await inserted.dispose(); }
  for (const steps of [0, 17]) {
    const away = await pictures();
    try {
      const seen = away.now();
      await away.on(away.now(), 'activateSlide', { slideId: away.other });
      await away.others(() => { away.peer.insertText(away.stories[0]!, 0, 'X'); });
      await away.on(away.now(), 'activateSlide', { slideId: away.slideId });
      for (let step = 0; step < steps; step += 1) await away.press(away.now(), 0, step % 5);
      await away.on(away.now(), 'applyEdits', { request: { expectVersion: away.now().version,
        steps: [{ op: 'setSlideHidden', target: { slideId: away.other }, hidden: true }] } });
      expect([steps, away.text(0), await away.press(seen, 0, 2)]).toMatchObject([steps, 'Xalpha', { status: 'refused', reason: 'stale-basis' }]);
    } finally { await away.dispose(); }
  }
});

test('Shift and a press behind an undo place the caret, on the newest picture and on the one before', async () => {
  for (const older of [false, true]) {
    const deck = await pictures();
    try {
      await deck.press(deck.now(), 0, 0);
      await deck.on(deck.now(), 'insertText', { text: 'X', at: { source: 'confirmed', selection: deck.now().selection } });
      const seen = deck.now();
      await deck.on(deck.now(), 'undo', {});
      const seq = deck.seq(), outcome = await deck.press(older ? seen : deck.now(), 0, older ? 5 : 4, { extend: true, at: { source: 'afterSeq', seq } }, deck.now(), seq);
      expect([older, deck.text(0), outcome.status, deck.chosen()]).toEqual([older, 'alpha', 'applied', [0, 4, 4]]);
    } finally { await deck.dispose(); }
  }
});

test('a press on a picture from before the person took a letter out and brought it back goes by the letter that stayed', async () => {
  for (const [place, at] of [[2, 2], [3, 3]] as const) {
    const deck = await pictures();
    try {
      const seen = deck.now();
      await deck.press(seen, 0, 3);
      await deck.on(deck.now(), 'deleteBackward', { unit: 'codePoint', at: { source: 'confirmed', selection: deck.now().selection } });
      expect(deck.text(0)).toBe('alha');
      await deck.on(deck.now(), 'undo', {});
      expect(deck.text(0)).toBe('alpha');
      expect([place, (await deck.press(seen, 0, place)).status, deck.chosen()]).toEqual([place, 'applied', [0, at, at]]);
    } finally { await deck.dispose(); }
  }
});

test('a press between two characters that a colleague joins is refused, and a double press takes the word that was pressed', async () => {
  const joined = await pictures('\u{1F469}\u{1F469}');
  try {
    const seen = joined.now();
    await joined.others(() => { joined.peer.insertText(joined.stories[0]!, 2, '\u200D'); });
    expect(await joined.press(seen, 0, 2)).toMatchObject({ status: 'refused', reason: 'stale-basis' });
  } finally { await joined.dispose(); }
  const words = await pictures('one two');
  try {
    const seen = words.now();
    await words.others(() => { words.peer.insertText(words.stories[0]!, 0, 'new '); });
    await words.press(seen, 0, 5, { granularity: 'word' });
    expect(words.chosen()).toEqual([0, 8, 11]);
    await words.others(() => { words.peer.insertText(words.stories[0]!, 11, ' end'); });
    for (const granularity of ['word', 'paragraph']) {
      expect(await words.press(seen, 0, 7, { granularity })).toMatchObject({ status: 'refused', reason: 'stale-basis' });
    }
    expect((await words.press(seen, 0, 7)).status).toBe('applied');
    expect(words.chosen()).toEqual([0, 15, 15]);
  } finally { await words.dispose(); }
});

/** "Seed" with "ee" selected, and a colleague; `press` does a key of the person, `text` is what the person's document says. */
async function seed(backward = false, [from, to] = [1, 3]) {
  const bytes = await bounded(deck(['Seed\nnext']));
  const session = await open(bytes), own = session.handle();
  const peer = wasm.openPresentation(new Uint8Array(bytes), { clientId: 8150 });
  const { slideId, shapeId, storyId } = session.story;
  let ack: PresentationCommandAck = session.state, seq = 0;
  const on = async (basis: PresentationCommandAck, kind: string, payload: object, afterSeq?: number) => {
    ack = await session.command(basis, ++seq, { kind, payload: { ...input, ...payload } }, afterSeq);
    expect(ack.outcomes.find((outcome) => outcome.seq === seq)?.status).not.toBe('refused');
  };
  const send = (kind: string, payload: object, afterSeq?: number) => on(ack, kind, payload, afterSeq);
  await send('setSelection', { selection: { slideId, shapeId, storyId, anchor: backward ? to : from, focus: backward ? from : to, affinity: 'downstream' } });
  const place = (anchor: number, focus = anchor) => send('setSelection', { selection: { slideId, shapeId, storyId, anchor, focus, affinity: 'downstream' } });
  return { on, send, ack: () => ack, place, seq: () => seq, version: () => ack.version, state: () => own.encodeStateAsUpdate(), slideId, shapeId, peer, storyId, text: () => (own.story(storyId).paragraphs.map(({ runs }) => runs.map(({ text }) => text).join('')).join('\n')),
    chosen: () => { const at = ack.selection!; return [at.anchor, at.focus]; },
    async others(change: () => void) { change(); await send('applyRemoteUpdate', { bytes: peer.encodeStateAsUpdate().slice().buffer }); },
    press: (kind: string, payload: object = {}) => send(kind, { ...payload, at: { source: 'afterSeq', seq } }, seq),
    async propose(start: number, end: number, text: string) {
      await send('invoke', { method: 'propose', args: ['agent', 'note', [{ type: 'replaceText', storyId, start, end, text }]] });
      await send('invoke', { method: 'acceptProposal', args: [(ack.mutationResult as { id: string }).id] });
    },
    bold: () => own.story(storyId).paragraphs.flatMap(({ runs }) => runs).filter(({ style }) => style.bold).map(({ text }) => text).join(''),
    async dispose() { peer.dispose(); await session.dispose(); } };
}
type Seed = Awaited<ReturnType<typeof seed>>;
const KEYS = { delete: ['deleteForward', { unit: 'codePoint' }], back: ['deleteBackward', { unit: 'codePoint' }], cut: ['replaceText', { text: '' }], letter: ['insertText', { text: 'N' }], paste: ['replaceText', { text: 'paste' }] } as const;

for (const [name, change, left, all] of [
  ['types right behind it', ({ peer, storyId }: Seed) => { peer.insertText(storyId, 3, 'X'); peer.insertText(storyId, 4, 'Y'); }, 'S|XYd', [1, 3]],
  ['types right in front of it', ({ peer, storyId }: Seed) => { peer.insertText(storyId, 1, 'XY'); }, 'SXY|d', [3, 5]],
  ['types inside it', ({ peer, storyId }: Seed) => { peer.insertText(storyId, 2, 'XY'); }, 'S|d', [1, 5]],
  ['presses Enter right behind it', ({ peer, storyId }: Seed) => { peer.insertText(storyId, 3, '\n'); }, 'S|\nd', [1, 3]],
  ['writes long texts on both sides', ({ peer, storyId }: Seed) => { peer.insertText(storyId, 3, 'x'.repeat(5000)); peer.deleteText(storyId, 40, 90); peer.insertText(storyId, 30, 'z'); peer.insertText(storyId, 1, 'y'.repeat(3000)); }, `S${'y'.repeat(3000)}|${'x'.repeat(27)}z${'x'.repeat(4923)}d`, [3001, 3003]],
  ['deletes its last letter', ({ peer, storyId }: Seed) => { peer.deleteText(storyId, 2, 3); }, 'S|d', [1, 2]],
  ['types over its last letter', ({ peer, storyId }: Seed) => { peer.deleteText(storyId, 2, 3); peer.insertText(storyId, 2, 'XY'); }, 'S|XYd', [1, 2]],
  ['types over its first letter', ({ peer, storyId }: Seed) => { peer.deleteText(storyId, 1, 2); peer.insertText(storyId, 1, 'XY'); }, 'SXY|d', [3, 4]],
] as const) test(`a selection keeps to its own letters when a colleague ${name}`, async () => {
  for (const backward of [false, true]) for (const [key, [kind, payload]] of Object.entries(KEYS)) {
    const one = await seed(backward);
    try {
      await one.others(() => change(one));
      expect([key, one.chosen()]).toEqual([key, backward ? [...all].reverse() : [...all]]);
      await one.press(kind, payload);
      expect([key, one.text()]).toEqual([key, `${left.replace('|', key === 'letter' ? 'N' : key === 'paste' ? 'paste' : '')}\nnext`]);
    } finally { await one.dispose(); }
  }
  const one = await seed();
  try {
    await one.others(() => change(one));
    await one.press('formatText', { patch: { bold: true } });
    expect(one.bold()).toBe(one.text().slice(...all).split('\n').join(''));
  } finally { await one.dispose(); }
});

test('a selection whose letters a colleague has all deleted is a caret, and the key that would delete them does nothing', async () => {
  for (const [kind, payload, second] of [['deleteForward', { unit: 'codePoint' }, 'S'], ['deleteBackward', { unit: 'codePoint' }, 'd']] as const) {
    const one = await seed();
    try {
      await one.others(() => { one.peer.deleteText(one.storyId, 1, 3); });
      expect(one.chosen()).toEqual([1, 1]);
      await one.press(kind, payload);
      expect(one.text()).toBe('Sd\nnext');
      await one.press(kind, payload);
      expect(one.text()).toBe(`${second}\nnext`);
    } finally { await one.dispose(); }
  }
  const held = await seed();
  try {
    await held.others(() => { held.peer.deleteText(held.storyId, 1, 3); });
    await held.press('deleteForward', { unit: 'codePoint', count: 2 });
    expect(held.text()).toBe('S\nnext');
  } finally { await held.dispose(); }
  const one = await seed();
  try {
    await one.others(() => { one.peer.deleteText(one.storyId, 1, 3); });
    await one.others(() => { one.peer.insertText(one.storyId, 0, 'Q'); });
    await one.press('formatText', { patch: { bold: true } });
    await one.press('compositionStart', { compositionId: 'c' });
    await one.send('compositionEnd', { compositionId: 'c' });
    await one.press('deleteBackward', { unit: 'codePoint' });
    expect(one.text()).toBe('QSd\nnext');
    await one.press('insertText', { text: 'N' });
    expect(one.text()).toBe('QSNd\nnext');
    await one.press('deleteBackward', { unit: 'codePoint' });
    expect(one.text()).toBe('QSd\nnext');
  } finally { await one.dispose(); }
});

test('the first key does nothing either when a colleague has written something else where the selected letters stood', async () => {
  for (const [kind, second] of [['deleteBackward', 'Sgood'.slice(0, -1) + 'd'], ['deleteForward', 'Sgood']] as const) {
    const one = await seed();
    try {
      await one.others(() => { one.peer.deleteText(one.storyId, 1, 3); });
      for (const [index, letter] of [...'good'].entries()) await one.others(() => { one.peer.insertText(one.storyId, 1 + index, letter); });
      await one.press(kind, { unit: 'codePoint' });
      expect([one.text(), one.chosen()]).toEqual(['Sgoodd\nnext', [5, 5]]);
      await one.press(kind, { unit: 'codePoint' });
      expect(one.text()).toBe(`${second}\nnext`);
    } finally { await one.dispose(); }
  }
});

test('what a program of the person puts in the place of a selection is selected, and its letters go with the next key', async () => {
  for (const [name, text, chosen, left] of [['replaces', 'good', [1, 5], 'Sd'], ['deletes', '', [1, 1], 'S']] as const) {
    const one = await seed();
    try {
      const target = { kind: 'range', slideId: one.slideId, shapeId: one.shapeId, storyId: one.storyId, start: 1, end: 3 };
      await one.send('applyEdits', { request: { expectVersion: one.version(), steps: [text ? { op: 'replaceText', target, text } : { op: 'deleteText', target }] } });
      expect([name, one.text(), one.chosen()]).toEqual([name, `S${text}d\nnext`, [...chosen]]);
      await one.press('deleteForward', { unit: 'codePoint' });
      expect([name, one.text()]).toEqual([name, `${left}\nnext`]);
    } finally { await one.dispose(); }
  }
  const one = await seed();
  try {
    await one.propose(1, 3, '');
    expect([one.text(), one.chosen()]).toEqual(['Sd\nnext', [1, 1]]);
    await one.press('deleteForward', { unit: 'codePoint' });
    expect(one.text()).toBe('S\nnext');
  } finally { await one.dispose(); }
  for (const place of [1, 0]) {
    const after = await seed();
    try {
      await after.others(() => { after.peer.deleteText(after.storyId, 1, 3); });
      const target = { kind: 'range', slideId: after.slideId, shapeId: after.shapeId, storyId: after.storyId, start: place, end: place };
      await after.send('applyEdits', { request: { expectVersion: after.version(), steps: [{ op: 'insertText', target, at: 'start', text: 'good' }] } });
      await after.others(() => { after.peer.insertText(after.storyId, 0, 'X'); });
      const [at, end] = after.chosen();
      expect([place, at]).toEqual([place, end]);
      await after.press('deleteForward', { unit: 'codePoint' });
      expect([place, after.text().split('\n')[0]]).toEqual([place, place ? 'XSgoodd' : 'XgoodSd']);
    } finally { await after.dispose(); }
  }
});

test('a selected shape is all its text, also what a colleague types at its end', async () => {
  const one = await seed();
  try {
    await one.send('setSelection', { selection: { slideId: one.slideId, shapeId: one.shapeId, storyId: one.storyId, anchor: 0, focus: 9, affinity: 'downstream', kind: 'shape' } });
    await one.others(() => { one.peer.insertText(one.storyId, 9, 'XY'); });
    expect(one.chosen()).toEqual([0, 11]);
  } finally { await one.dispose(); }
});

test('a selection keeps to its own letters between letters that were deleted before', async () => {
  const one = await seed();
  try {
    for (const at of [3, 1]) {
      await one.place(at);
      await one.press('insertText', { text: 'q' });
      await one.press('deleteBackward', { unit: 'codePoint' });
    }
    await one.others(() => { one.peer.applyUpdate(one.state()); });
    await one.place(1, 3);
    await one.others(() => { one.peer.insertText(one.storyId, 3, 'XY'); one.peer.insertText(one.storyId, 1, 'VW'); });
    expect([one.text(), one.chosen()]).toEqual(['SVWeeXYd\nnext', [3, 5]]);
    await one.press('deleteForward', { unit: 'codePoint' });
    expect(one.text()).toBe('SVWXYd\nnext');
  } finally { await one.dispose(); }
});

test('a key that names an earlier selection goes by what has become of that one', async () => {
  const start = async () => {
    const one = await seed(), delete_ = (kind: string, seq: number, count?: number) => one.send(kind, { unit: 'codePoint', ...(count === undefined ? {} : { count }), at: { source: 'afterSeq', seq } }, seq);
    const gone = () => one.others(() => { one.peer.deleteText(one.storyId, 1, 3); });
    return { one, delete_, gone };
  };
  const first = await start();
  try {
    await first.one.place(3);
    await first.gone();
    await first.delete_('deleteBackward', 1);
    expect([first.one.text(), first.one.chosen()]).toEqual(['Sd\nnext', [1, 1]]);
  } finally { await first.one.dispose(); }
  const own = await seed(false, [1, 2]);
  try {
    await own.press('insertText', { text: 'A' });
    await own.send('deleteForward', { unit: 'codePoint', count: 2, at: { source: 'afterSeq', seq: 1 } }, 1);
    expect(own.text()).toBe('Sed\nnext');
  } finally { await own.dispose(); }
  const second = await start();
  try {
    await second.one.place(1);
    await second.one.place(1, 3);
    await second.gone();
    await second.delete_('deleteForward', 2);
    expect(second.one.text()).toBe('S\nnext');
  } finally { await second.one.dispose(); }
  const third = await start();
  try {
    await third.gone();
    await expect(third.delete_('deleteForward', third.one.seq(), 0)).rejects.toThrow();
    await third.one.place(third.one.chosen()[0]!);
    await third.delete_('deleteForward', third.one.seq());
    expect(third.one.text()).toBe('S\nnext');
  } finally { await third.one.dispose(); }
});

test('a key behind a command about an older state goes by the letters that command was about', async () => {
  for (const kind of ['formatText', 'compositionStart', null] as const) {
    const one = await seed();
    try {
      const first = one.ack(), at = (anchor: number, focus: number) => ({ slideId: one.slideId, shapeId: one.shapeId, storyId: one.storyId, anchor, focus, affinity: 'downstream' as const });
      await one.on(first, 'insertText', { text: 'X', at: { source: 'confirmed', selection: at(0, 0) } });
      await one.on(first, 'setSelection', { selection: at(0, 1) });
      expect(one.chosen()).toEqual([1, 2]);
      if (kind === null) await one.on(first, 'deleteForward', { unit: 'codePoint', at: { source: 'confirmed', selection: at(1, 2) } });
      else {
        await one.on(first, kind, { ...(kind === 'formatText' ? { patch: { bold: true } } : { compositionId: 'c' }), at: { source: 'confirmed', selection: at(1, 2) } });
        expect(one.chosen()).toEqual([2, 3]);
        if (kind === 'compositionStart') await one.send('compositionEnd', { compositionId: 'c' });
        await one.press('deleteForward', { unit: 'codePoint' });
      }
      expect([kind, one.text()]).toEqual([kind, 'XSed\nnext']);
    } finally { await one.dispose(); }
  }
});

test('a selection that a colleague has emptied is a caret like any other for all that is written there', async () => {
  for (const [end, line] of [[3, 'Sgood|d'], [4, 'Sgood|']] as const) for (const then of ['program', 'colleague'] as const) {
    const one = await seed();
    try {
      await one.others(() => { one.peer.deleteText(one.storyId, 1, end); });
      if (then === 'program') await one.propose(1, 1, 'good'); else await one.others(() => { one.peer.insertText(one.storyId, 1, 'good'); });
      await one.others(() => { one.peer.insertText(one.storyId, one.peer.story(one.storyId).paragraphs[0]!.runs.map(({ text }) => text).join('').length + 1, 'Q'); });
      await one.press('insertText', { text: 'N' });
      expect([then, one.text()]).toEqual([then, `${line.replace('|', 'N')}\nQnext`]);
    } finally { await one.dispose(); }
  }
});

test('a letter goes to the same place in a selection that a colleague has emptied, sent before or after the change', async () => {
  for (const backward of [false, true]) for (const sentBefore of [false, true]) {
    const one = await seed(backward);
    try {
      await one.others(() => { one.peer.insertText(one.storyId, 3, 'X'); });
      await one.others(() => { one.peer.deleteText(one.storyId, 1, 3); });
      const seq = sentBefore ? 1 : one.seq();
      await one.send('insertText', { text: 'N', at: { source: 'afterSeq', seq } }, seq);
      expect([backward, sentBefore, one.text()]).toEqual([backward, sentBefore, `${backward ? 'SNXd' : 'SXNd'}\nnext`]);
    } finally { await one.dispose(); }
  }
});

/** `P` is a colleague's letter and `p` a colleague's letter elsewhere; the rest is what a program of the person writes: what stands then, and what a Delete leaves. */
const program = (start: number, end: number, text: string) => (one: Seed) => one.propose(start, end, text);
const colleague = (at: number, text = 'P') => (one: Seed) => one.others(() => { one.peer.applyUpdate(one.state()); one.peer.insertText(one.storyId, at, text); });
const BESIDE: [name: string, acts: ((one: Seed) => Promise<unknown>)[], between: string, left: string][] = [
  ['between a choice and the text behind it', [program(3, 3, 'XY'), colleague(3)], 'SeePXYd', 'SPXYd'],
  ['in the text behind a choice', [program(3, 3, 'XY'), colleague(4)], 'SeeXPYd', 'SPYd'],
  ['behind the text behind a choice', [program(3, 3, 'XY'), colleague(5)], 'SeeXYPd', 'SPd'],
  ['between a choice and the text in front of it', [program(1, 1, 'XY'), colleague(3)], 'SXYPeed', 'SXYPd'],
  ['in the text in front of a choice', [program(1, 1, 'XY'), colleague(2)], 'SXPYeed', 'SXPYd'],
  ['behind a choice before the program does', [colleague(3), program(3, 3, 'XY')], 'SeeXYPd', 'SPd'],
  ['in the text that took the place of a choice', [program(1, 3, 'GOOD'), colleague(3)], 'SGOPODd', 'Sd'],
  ['between the text that took the place of a choice and the one behind it', [program(1, 3, 'GOOD'), program(5, 5, 'XY'), colleague(5)], 'SGOODPXYd', 'SPXYd'],
  ['between, and the program writes beside the choice again', [program(3, 3, 'XY'), colleague(3), program(3, 3, 'Z')], 'SeeZPXYd', 'SPXYd'],
  ['between, and the program writes behind that', [program(3, 3, 'XY'), colleague(3), program(4, 4, 'Z')], 'SeePZXYd', 'SPZXYd'],
  ['between, after a letter elsewhere', [program(3, 3, 'XY'), colleague(0, 'p'), colleague(4)], 'pSeePXYd', 'pSPXYd'],
  ['elsewhere', [program(3, 3, 'XY'), colleague(0, 'p')], 'pSeeXYd', 'pSd'],
];
for (const [name, acts, between, left] of BESIDE) test(`a colleague writes ${name}: a key takes the choice, and a program's text only right beside it`, async () => {
  for (const backward of [false, true]) for (const [key, payload, letter] of [['deleteForward', { unit: 'codePoint' }, ''], ['deleteBackward', { unit: 'codePoint' }, ''], ['insertText', { text: 'N' }, 'N']] as const) {
    const one = await seed(backward);
    try {
      for (const act of acts) await act(one);
      expect([backward, key, one.text()]).toEqual([backward, key, `${between}\nnext`]);
      await one.press(key, payload);
      const at = [...left].findIndex((_, index) => between[index] !== left[index] || between.length - index === left.length - index);
      expect([backward, key, letter ? one.text().replace('N', '') : one.text(), at >= 0]).toEqual([backward, key, `${left}\nnext`, true]);
    } finally { await one.dispose(); }
  }
});

test('a program\'s text beside a choice that a colleague takes out stays', async () => {
  for (const backward of [false, true]) {
    const one = await seed(backward);
    try {
      await one.propose(3, 3, 'XY');
      await one.others(() => { one.peer.applyUpdate(one.state()); one.peer.deleteText(one.storyId, 1, 3); });
      await one.press('deleteForward', { unit: 'codePoint' });
      expect(one.text()).toBe('SXYd\nnext');
      await one.press('deleteForward', { unit: 'codePoint' });
      expect(one.text().length).toBe('SXYd\nnext'.length - 1);
    } finally { await one.dispose(); }
  }
});

test('a key for a selection that a colleague emptied finds nothing, whatever the person deletes elsewhere', async () => {
  for (const elsewhere of [true, false]) {
    const one = await seed();
    try {
      const shown = one.ack();
      await one.place(9);
      const caret = one.seq();
      await one.others(() => { one.peer.insertText(one.storyId, 3, 'X'); one.peer.deleteText(one.storyId, 1, 3); });
      if (elsewhere) await one.on(shown, 'deleteBackward', { unit: 'codePoint', at: { source: 'afterSeq', seq: caret } }, caret);
      await one.on(shown, 'deleteForward', { unit: 'codePoint', at: { source: 'afterSeq', seq: 1 } }, 1);
      expect(one.text()).toBe(elsewhere ? 'SXd\nnex' : 'SXd\nnext');
    } finally { await one.dispose(); }
  }
});

test('a selection that the person has emptied themselves is no longer there for a key that names it again', async () => {
  for (const between of [false, true]) {
    const one = await seed();
    try {
      await one.press('deleteForward', { unit: 'codePoint' });
      if (between) await one.send('formatText', { patch: { bold: true }, at: { source: 'afterSeq', seq: 1 } }, 1);
      const seq = between ? one.seq() : 1;
      await one.send('deleteForward', { unit: 'codePoint', at: { source: 'afterSeq', seq } }, seq);
      expect(one.text()).toBe('S\nnext');
    } finally { await one.dispose(); }
  }
});

test('a selection that a colleague has emptied stays so whatever a program writes there', async () => {
  const one = await seed();
  try {
    await one.others(() => { one.peer.deleteText(one.storyId, 1, 3); });
    await one.others(() => { one.peer.insertText(one.storyId, 1, 'XY'); });
    await one.propose(2, 2, 'Z');
    expect([one.text(), one.chosen()]).toEqual(['SXZYd\nnext', [4, 4]]);
    await one.press('deleteBackward', { unit: 'codePoint' });
    expect([one.text(), one.chosen()]).toEqual(['SXZYd\nnext', [4, 4]]);
    await one.press('deleteBackward', { unit: 'codePoint' });
    expect(one.text()).toBe('SXZd\nnext');
  } finally { await one.dispose(); }
});

test('a selection is what stands between the first and the last of its own letters, for a key sent before or after the change', async () => {
  const DELETE = ['deleteForward', { unit: 'codePoint' }] as const;
  for (const [name, range, first, second, all, [kind, payload], left] of [
    ['the line break alone', [2, 6], null, ({ peer, storyId }: Seed) => { peer.deleteText(storyId, 5, 6); peer.insertText(storyId, 5, 'UV'); peer.deleteText(storyId, 2, 4); peer.insertText(storyId, 2, 'XY'); }, [4, 5], DELETE, 'SeXYUVext'],
    ['letters brought back inside', [3, 6], ({ peer, storyId }: Seed) => { peer.deleteText(storyId, 5, 7); peer.addUndoBoundary(); }, ({ peer, storyId }: Seed) => { peer.undo(); peer.addUndoBoundary(); peer.deleteText(storyId, 3, 4); }, [3, 7], DELETE, 'Seet'],
    ['nothing, when only text typed inside is left', [1, 3], ({ peer, storyId }: Seed) => { peer.insertText(storyId, 2, 'X'); }, ({ peer, storyId }: Seed) => { peer.deleteText(storyId, 3, 4); peer.deleteText(storyId, 1, 2); }, [2, 2], DELETE, 'SXd\nnext'],
    ['its last letter, behind text typed inside', [1, 3], ({ peer, storyId }: Seed) => { peer.insertText(storyId, 2, 'X'); }, ({ peer, storyId }: Seed) => { peer.deleteText(storyId, 1, 2); }, [2, 3], ['insertText', { text: 'N' }], 'SXNd\nnext'],
    ['its first letter, before text typed inside', [1, 3], ({ peer, storyId }: Seed) => { peer.insertText(storyId, 2, 'X'); }, ({ peer, storyId }: Seed) => { peer.deleteText(storyId, 3, 4); }, [1, 2], ['paragraphBreak', {}], 'S\nXd\nnext'],
  ] as [string, [number, number], ((one: Seed) => void) | null, (one: Seed) => void, [number, number], readonly [string, object], string][]) {
    for (const sentBefore of [false, true]) {
      const one = await seed(false, range);
      try {
        if (name === 'letters brought back inside') { await one.others(() => first!(one)); await one.place(3, 6); } else if (first) await one.others(() => first(one));
        const before = name === 'letters brought back inside' ? one.seq() : 1;
        await one.others(() => second(one));
        expect([name, one.chosen()]).toEqual([name, all]);
        const seq = sentBefore ? before : one.seq();
        await one.send(kind, { ...payload, at: { source: 'afterSeq', seq } }, seq);
        expect([name, one.text()]).toEqual([name, left]);
      } finally { await one.dispose(); }
    }
  }
});

test('what the person writes right behind a selection is part of it, and in front of it is not', async () => {
  for (const [place, left] of [[3, 'Sd'], [1, 'SZd']] as const) for (const by of ['a program', 'keys'] as const) {
    const one = await seed();
    try {
      if (by === 'a program') {
        await one.propose(place, place, 'Z');
        expect(one.chosen()).toEqual(place === 3 ? [1, 4] : [2, 4]);
        await one.press('deleteForward', { unit: 'codePoint' });
      } else {
        await one.place(place);
        await one.press('insertText', { text: 'Z' });
        await one.send('deleteForward', { unit: 'codePoint', at: { source: 'afterSeq', seq: 1 } }, 1);
      }
      expect([place, by, one.text()]).toEqual([place, by, `${left}\nnext`]);
    } finally { await one.dispose(); }
  }
});

for (const [name, steps, left] of [
  ['a program writes right behind it', [(one) => one.propose(3, 3, 'XY')], 'Sd'],
  ['a program writes right in front of it', [(one) => one.propose(1, 1, 'XY')], 'SXYd'],
  ['a colleague, then a program write behind it', [(one) => one.others(() => { one.peer.insertText(one.storyId, 3, 'P'); }), (one) => one.propose(3, 3, 'XY')], 'SPd'],
  ['a program, then a colleague write behind it', [(one) => one.propose(3, 3, 'XY'), (one) => one.others(() => { one.peer.applyUpdate(one.state()); one.peer.insertText(one.storyId, 5, 'P'); })], 'SPd'],
  ['a colleague takes it out and writes there, then a program between', [(one) => one.others(() => { one.peer.deleteText(one.storyId, 1, 3); one.peer.insertText(one.storyId, 1, 'PQ'); }), (one) => one.propose(2, 2, 'Z')], 'SPZQd'],
  ['a colleague takes its last letter out and brings it back', [(one) => one.others(() => { one.peer.addUndoBoundary(); one.peer.deleteText(one.storyId, 2, 3); }), (one) => one.others(() => { one.peer.undo(); })], 'Sed'],
  ['a colleague takes its first letter out and brings it back', [(one) => one.others(() => { one.peer.addUndoBoundary(); one.peer.deleteText(one.storyId, 1, 2); }), (one) => one.others(() => { one.peer.undo(); })], 'Sed'],
  ['a colleague writes over its first letter, elsewhere and behind it', [(one) => one.others(() => { one.peer.deleteText(one.storyId, 1, 2); one.peer.insertText(one.storyId, 1, 'abc'); one.peer.insertText(one.storyId, 9, 'x'); one.peer.insertText(one.storyId, 5, 'e'); })], 'Sabced'],
] as [string, ((one: Seed) => Promise<unknown>)[], string][]) test(`the first Delete on a selection when ${name}`, async () => {
  const one = await seed();
  try {
    for (const step of steps) await step(one);
    await one.press('deleteForward', { unit: 'codePoint' });
    expect(one.text().split('\n')[0]).toBe(left);
  } finally { await one.dispose(); }
});

test('letters of a selection stand between what a colleague wrote over its first letter and behind it, however the two are numbered', async () => {
  for (let rest = 1; rest <= 14; rest += 1) {
    const one = await seed(false, [0, 9]), letters = 'abcdefghijklmn'.slice(0, rest);
    try {
      await one.press('insertText', { text: `S.${letters}d` });
      await one.place(1, 2 + rest);
      one.peer.applyUpdate(one.state());
      await one.others(() => {
        one.peer.deleteText(one.storyId, 1, 2);
        one.peer.insertText(one.storyId, 1, 'ABCDEFGHIJKLMNOPQ');
        one.peer.insertText(one.storyId, 18 + rest, 'VWXYZ');
      });
      expect([rest, one.chosen()]).toEqual([rest, [18, 18 + rest]]);
      await one.press('deleteForward', { unit: 'codePoint' });
      expect(one.text()).toBe('SABCDEFGHIJKLMNOPQVWXYZd');
    } finally { await one.dispose(); }
  }
});

test('a selection from the very start, to the very end and over two lines keeps to its own letters', async () => {
  for (const [range, change, left] of [
    [[0, 2], ({ peer, storyId }: Seed) => { peer.insertText(storyId, 0, 'XY'); }, 'XYed\nnext'],
    [[0, 9], ({ peer, storyId }: Seed) => { peer.insertText(storyId, 9, 'XY'); }, 'XY'],
    [[2, 6], ({ peer, storyId }: Seed) => { peer.insertText(storyId, 6, 'XY'); }, 'SeXYext'],
  ] as [[number, number], (one: Seed) => void, string][]) {
    const one = await seed(false, range);
    try {
      await one.others(() => change(one));
      await one.press('deleteForward', { unit: 'codePoint' });
      expect(one.text()).toBe(left);
    } finally { await one.dispose(); }
  }
});

test('shape rectangle previews refuse stale targets and never advance command sequencing', async () => {
  const session = await open();
  try {
    const selected = await session.command(session.state, 1, { kind: 'selectObject', payload: {
      ...input, frame: session.state.frame, shapeId: session.story.shapeId,
    } });
    const object = selected.selection;
    if (object?.kind !== 'object' || !selected.frame || !object.rect) throw new Error('Object selection required');
    const target = { slideId: object.slideId, shapeId: object.shapeId, token: object.token };
    const rect = { ...object.rect, width: Math.max(76_200, Math.floor(object.rect.width / 2)) };
    const first = await session.preview(selected, selected.frame, target, rect);
    const second = await session.preview(selected, selected.frame, target, rect);
    expect(new Uint8Array(second)).toEqual(new Uint8Array(first));
    await expect(session.preview(selected, selected.frame, { ...target, token: `${target.token}-stale` }, rect))
      .rejects.toThrow('bad-target');
    await expect(session.preview(selected, { ...selected.frame, incarnation: 'stale' }, target, rect))
      .rejects.toThrow('stale-basis');
    const after = await session.read(1);
    expect(after.throughSeq).toBe(1);
    expect(after.version).toBe(selected.version);
  } finally { await session.dispose(); }
});

test('picture aspect locks reach the worker selection and survive resize and save', async () => {
  for (const lock of ['1', 'true', '0', 'false', null]) {
    const zip = await JSZip.loadAsync(await deck(['alpha']));
    zip.file('ppt/slides/slide1.xml', `<p:sld ${ns}><p:cSld><p:spTree><p:pic><p:nvPicPr><p:cNvPr id="2" name="Picture"/><p:cNvPicPr>${lock === null ? '' : `<a:picLocks noChangeAspect="${lock}"/>`}</p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill/><p:spPr><a:xfrm><a:off x="100000" y="100000"/><a:ext cx="6000000" cy="3000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></p:spTree></p:cSld></p:sld>`);
    const session = await open(await zip.generateAsync({ type: 'uint8array' }));
    try {
      const slide = session.handle().snapshot().slides[0]!;
      const shape = slide.shapes[0]!;
      const locked = lock === '1' || lock === 'true';
      expect(shape).toMatchObject(locked ? { aspectRatioLocked: true } : {});
      const selected = await session.command(session.state, 1, { kind: 'selectObject', payload: {
        ...input, frame: session.state.frame, shapeId: shape.id,
      } });
      expect(selected.selection).toMatchObject({ kind: 'object', aspectRatioLocked: locked });
      const object = selected.selection;
      if (object?.kind !== 'object') throw new Error('Object selection required');
      const resized = await session.command(selected, 2, { kind: 'setShapeRect', payload: {
        ...input, frame: selected.frame,
        target: { slideId: slide.id, shapeId: shape.id, token: object.token },
        rect: { x: shape.x, y: shape.y, width: 8000000, height: 4000000 },
      } });
      expect(resized.outcomes[0]?.status).toBe('applied');
      const saved = await JSZip.loadAsync(session.handle().save());
      const xml = await saved.file('ppt/slides/slide1.xml')!.async('string');
      if (lock !== null) expect(xml).toContain(`noChangeAspect="${lock}"`);
      else expect(xml).not.toContain('noChangeAspect');
    } finally { await session.dispose(); }
  }
});

test('worker selects, moves, and resizes horizontal and vertical lines from addLine while refusing invalid or non-connector zero-axis rects', async () => {
  const font = await readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
  await wasm.initWasm(await readFile(new URL('../wasm/generated/pptx_wasm_bg.wasm', import.meta.url)));
  const seed = wasm.openPresentation(await deck(['alpha']), {
    clientId: 9501,
    fonts: [{ family: 'Liberation Sans', bytes: font }],
  });
  let bytes: Uint8Array;
  try {
    const slideId = seed.snapshot().slides[0]!.id;
    seed.addLine(slideId, {
      name: 'Horizontal Line',
      from: { x: 1_000_000, y: 2_500_000 },
      to: { x: 4_000_000, y: 2_500_000 },
      geometry: 'line',
      stroke: { color: '#2563EB', widthPt: 2 },
    });
    seed.addLine(slideId, {
      name: 'Reversed Horizontal Line',
      from: { x: 4_000_000, y: 3_500_000 },
      to: { x: 1_000_000, y: 3_500_000 },
      geometry: 'straightConnector1',
      stroke: { color: '#DC2626', widthPt: 2 },
    });
    seed.addLine(slideId, {
      name: 'Vertical Line',
      from: { x: 6_000_000, y: 1_500_000 },
      to: { x: 6_000_000, y: 4_500_000 },
      geometry: 'straightConnector1',
      stroke: { color: '#059669', widthPt: 2 },
    });
    bytes = seed.save();
  } finally { seed.dispose(); }

  const session = await open(bytes);
  try {
    const slideId = session.handle().snapshot().slides[0]!.id;
    const shapeByName = (name: string) =>
      session.handle().snapshot().slides[0]!.shapes.find((shape) => shape.name === name)!;
    const horizontal = shapeByName('Horizontal Line');
    const reversed = shapeByName('Reversed Horizontal Line');
    const vertical = shapeByName('Vertical Line');
    expect([horizontal.width, horizontal.height]).toEqual([3_000_000, 0]);
    expect([reversed.width, reversed.height, reversed.flipH]).toEqual([3_000_000, 0, true]);
    expect([vertical.width, vertical.height]).toEqual([0, 3_000_000]);

    let seq = 0;
    let current: PresentationCommandAck = session.state;

    // 1. Select horizontal line by clicking slightly off-center (within stroke tolerance) and move it
    const lineY = 2_500_000 / 9525;
    current = await session.command(current, ++seq, { kind: 'selectObject', payload: {
      ...input, frame: current.frame, x: 250, y: lineY + 1.5, scale: 1,
    } });
    expect(current.outcomes[0]).toMatchObject({ status: 'applied' });
    expect(current.selection).toMatchObject({
      kind: 'object',
      shapeId: horizontal.id,
      canMove: true,
      canResize: true,
      rect: { x: 1_000_000, y: 2_500_000, width: 3_000_000, height: 0 },
    });
    const hObj = current.selection!;
    if (hObj.kind !== 'object') throw new Error('Expected horizontal object selection');

    current = await session.command(current, ++seq, { kind: 'moveShape', payload: {
      ...input, frame: current.frame,
      target: { slideId, shapeId: hObj.shapeId, token: hObj.token },
      x: 1_400_000, y: 2_700_000,
    } });
    expect(current.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(shapeByName('Horizontal Line')).toMatchObject({ x: 1_400_000, y: 2_700_000, width: 3_000_000, height: 0 });

    // 2. Relative resize horizontal line along 'e' preserves height === 0 and clamps to MIN_SHAPE_SIZE_EMU
    current = await session.command(current, ++seq, { kind: 'setShapeRect', payload: {
      ...input, at: { source: 'afterSeq', seq: seq - 1 }, frame: current.frame,
      shapeId: hObj.shapeId, handle: 'e', delta: { x: 50, y: 0 },
    } }, seq - 1);
    expect(current.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(shapeByName('Horizontal Line')).toMatchObject({
      x: 1_400_000, y: 2_700_000, width: 3_000_000 + Math.round(50 * hObj.units.x), height: 0,
    });

    // Dragging 'e' past the west edge clamps width to MIN_SHAPE_SIZE_EMU instead of collapsing both axes
    current = await session.command(current, ++seq, { kind: 'setShapeRect', payload: {
      ...input, at: { source: 'afterSeq', seq: seq - 1 }, frame: current.frame,
      shapeId: hObj.shapeId, handle: 'e', delta: { x: -10_000, y: 0 },
    } }, seq - 1);
    expect(current.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(shapeByName('Horizontal Line')).toMatchObject({ width: 76_200, height: 0 });

    // Dragging 's' upward on a horizontal line stays horizontal (no-op), while downward opens a diagonal
    current = await session.command(current, ++seq, { kind: 'setShapeRect', payload: {
      ...input, at: { source: 'afterSeq', seq: seq - 1 }, frame: current.frame,
      shapeId: hObj.shapeId, handle: 's', delta: { x: 0, y: -50 },
    } }, seq - 1);
    expect(current.outcomes[0]).toMatchObject({ status: 'noop', committed: false });
    expect(shapeByName('Horizontal Line')).toMatchObject({ width: 76_200, height: 0 });

    current = await session.command(current, ++seq, { kind: 'setShapeRect', payload: {
      ...input, at: { source: 'afterSeq', seq: seq - 1 }, frame: current.frame,
      shapeId: hObj.shapeId, handle: 's', delta: { x: 0, y: 40 },
    } }, seq - 1);
    expect(current.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(shapeByName('Horizontal Line')).toMatchObject({
      width: 76_200, height: Math.round(40 * hObj.units.y),
    });

    // Explicit setShapeRect refuses collapsing both axes to 0 or negative dimensions, and allows flattening back to 0
    const hTarget = { slideId, shapeId: hObj.shapeId, token: hObj.token };
    current = await session.command(current, ++seq, { kind: 'setShapeRect', payload: {
      ...input, frame: current.frame, target: hTarget,
      rect: { x: 1_400_000, y: 2_700_000, width: 0, height: 0 },
    } });
    expect(current.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload', committed: false });

    current = await session.command(current, ++seq, { kind: 'setShapeRect', payload: {
      ...input, frame: current.frame, target: hTarget,
      rect: { x: 1_400_000, y: 2_700_000, width: -100_000, height: 200_000 },
    } });
    expect(current.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload', committed: false });

    current = await session.command(current, ++seq, { kind: 'setShapeRect', payload: {
      ...input, frame: current.frame, target: hTarget,
      rect: { x: 1_400_000, y: 2_700_000, width: 1_000, height: 0 },
    } });
    expect(current.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload', committed: false });

    current = await session.command(current, ++seq, { kind: 'setShapeRect', payload: {
      ...input, frame: current.frame, target: hTarget,
      rect: { x: 1_400_000, y: 2_700_000, width: 2_000_000, height: 0 },
    } });
    expect(current.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(shapeByName('Horizontal Line')).toMatchObject({ width: 2_000_000, height: 0 });

    // 3. Flipped (right-to-left) horizontal line can still be selected and moved
    current = await session.command(current, ++seq, { kind: 'selectObject', payload: {
      ...input, frame: current.frame, shapeId: reversed.id,
    } });
    expect(current.selection).toMatchObject({
      kind: 'object', shapeId: reversed.id, canMove: true, canResize: false,
      rect: { x: 1_000_000, y: 3_500_000, width: 3_000_000, height: 0 },
    });
    const revObj = current.selection!;
    if (revObj.kind !== 'object') throw new Error('Expected reversed object selection');
    current = await session.command(current, ++seq, { kind: 'moveShape', payload: {
      ...input, frame: current.frame,
      target: { slideId, shapeId: revObj.shapeId, token: revObj.token },
      x: 1_200_000, y: 3_800_000,
    } });
    expect(current.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(shapeByName('Reversed Horizontal Line')).toMatchObject({ x: 1_200_000, y: 3_800_000, width: 3_000_000, height: 0 });

    // 4. Vertical line can be selected, moved (relative delta), and resized along 's' (preserving width === 0) and 'e'
    current = await session.command(current, ++seq, { kind: 'selectObject', payload: {
      ...input, frame: current.frame, shapeId: vertical.id,
    } });
    expect(current.selection).toMatchObject({
      kind: 'object', shapeId: vertical.id, canMove: true, canResize: true,
      rect: { x: 6_000_000, y: 1_500_000, width: 0, height: 3_000_000 },
    });
    const vObj = current.selection!;
    if (vObj.kind !== 'object') throw new Error('Expected vertical object selection');

    current = await session.command(current, ++seq, { kind: 'moveShape', payload: {
      ...input, at: { source: 'afterSeq', seq: seq - 1 }, frame: current.frame,
      shapeId: vObj.shapeId, delta: { x: -20, y: 30 },
    } }, seq - 1);
    expect(current.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(shapeByName('Vertical Line')).toMatchObject({
      x: 6_000_000 - Math.round(20 * vObj.units.x),
      y: 1_500_000 + Math.round(30 * vObj.units.y),
      width: 0, height: 3_000_000,
    });

    current = await session.command(current, ++seq, { kind: 'setShapeRect', payload: {
      ...input, at: { source: 'afterSeq', seq: seq - 1 }, frame: current.frame,
      shapeId: vObj.shapeId, handle: 's', delta: { x: 0, y: 25 },
    } }, seq - 1);
    expect(current.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(shapeByName('Vertical Line')).toMatchObject({
      width: 0, height: 3_000_000 + Math.round(25 * vObj.units.y),
    });

    current = await session.command(current, ++seq, { kind: 'setShapeRect', payload: {
      ...input, at: { source: 'afterSeq', seq: seq - 1 }, frame: current.frame,
      shapeId: vObj.shapeId, handle: 'e', delta: { x: 40, y: 0 },
    } }, seq - 1);
    expect(current.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(shapeByName('Vertical Line')).toMatchObject({
      width: Math.round(40 * vObj.units.x), height: 3_000_000 + Math.round(25 * vObj.units.y),
    });

    // 5. Non-connector rect still rejects zero-axis setShapeRect
    current = await session.command(current, ++seq, { kind: 'selectObject', payload: {
      ...input, frame: current.frame, shapeId: session.story.shapeId,
    } });
    const rectObj = current.selection!;
    if (rectObj.kind !== 'object' || !rectObj.rect) throw new Error('Expected text box selection');
    current = await session.command(current, ++seq, { kind: 'setShapeRect', payload: {
      ...input, frame: current.frame,
      target: { slideId, shapeId: rectObj.shapeId, token: rectObj.token },
      rect: { ...rectObj.rect, height: 0 },
    } });
    expect(current.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload', committed: false });
  } finally { await session.dispose(); }
});

test('worker selects, moves, and resizes horizontal and vertical lines created via accepted addLine proposal, while refusing zero-axis non-connector shapes', async () => {
  const source = await JSZip.loadAsync(await deck(['alpha']));
  const part = 'ppt/slides/slide1.xml';
  const slideXml = await source.file(part)!.async('string');
  source.file(part, slideXml.replace('</p:spTree>', `<p:sp>
    <p:nvSpPr><p:cNvPr id="9" name="Zero Rect"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
    <p:spPr><a:xfrm><a:off x="500000" y="500000"/><a:ext cx="1000000" cy="0"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    <a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></p:spPr>
  </p:sp></p:spTree>`));
  const session = await open(await source.generateAsync({ type: 'uint8array' }));
  try {
    const slideId = session.handle().snapshot().slides[0]!.id;
    let seq = 0;
    let current: PresentationCommandAck = session.state;

    // Zero-axis non-connector rect cannot be moved or resized
    const zeroRect = session.handle().snapshot().slides[0]!.shapes.find((shape) => shape.name === 'Zero Rect')!;
    current = await session.command(current, ++seq, { kind: 'selectObject', payload: {
      ...input, frame: current.frame, shapeId: zeroRect.id,
    } });
    expect(current.selection).toMatchObject({
      kind: 'object', shapeId: zeroRect.id, rect: null, canMove: false, canResize: false,
    });
    const zeroRectObj = current.selection!;
    if (zeroRectObj.kind !== 'object') throw new Error('Expected zero rect selection');
    current = await session.command(current, ++seq, { kind: 'moveShape', payload: {
      ...input, frame: current.frame,
      target: { slideId, shapeId: zeroRectObj.shapeId, token: zeroRectObj.token },
      x: 600_000, y: 600_000,
    } });
    expect(current.outcomes[0]).toMatchObject({ status: 'refused', reason: 'unsupported', committed: false });

    // Propose and accept horizontal + vertical addLine edits through command host
    current = await session.command(current, ++seq, { kind: 'invoke', payload: {
      ...input, method: 'propose', args: ['agent', 'Add divider lines', [
        {
          type: 'addLine', ref: 'hline', slideId,
          draft: {
            name: 'Proposed Horizontal',
            from: { x: 1_000_000, y: 4_000_000 },
            to: { x: 5_000_000, y: 4_000_000 },
            stroke: { color: '#1D4ED8', widthPt: 2 },
          },
        },
        {
          type: 'addLine', ref: 'vline', slideId,
          draft: {
            name: 'Proposed Vertical',
            from: { x: 7_000_000, y: 1_000_000 },
            to: { x: 7_000_000, y: 4_500_000 },
            stroke: { color: '#047857', widthPt: 2 },
          },
        },
      ]],
    } });
    expect(current.outcomes[0]).toMatchObject({ status: 'applied' });
    const proposalId = (current.mutationResult as { id: string }).id;

    current = await session.command(current, ++seq, { kind: 'invoke', payload: {
      ...input, method: 'acceptProposal', args: [proposalId],
    } });
    expect(current.outcomes[0]).toMatchObject({ status: 'applied', committed: true });

    const findByName = (name: string) =>
      session.handle().snapshot().slides[0]!.shapes.find((shape) => shape.name === name)!;
    const hLine = findByName('Proposed Horizontal');
    const vLine = findByName('Proposed Vertical');
    expect([hLine.width, hLine.height]).toEqual([4_000_000, 0]);
    expect([vLine.width, vLine.height]).toEqual([0, 3_500_000]);

    // Select, move, and resize proposed horizontal line
    current = await session.command(current, ++seq, { kind: 'selectObject', payload: {
      ...input, frame: current.frame, shapeId: hLine.id,
    } });
    expect(current.selection).toMatchObject({
      kind: 'object', shapeId: hLine.id, canMove: true, canResize: true,
      rect: { x: 1_000_000, y: 4_000_000, width: 4_000_000, height: 0 },
    });
    const hObj = current.selection!;
    if (hObj.kind !== 'object') throw new Error('Expected proposed horizontal selection');
    current = await session.command(current, ++seq, { kind: 'moveShape', payload: {
      ...input, frame: current.frame,
      target: { slideId, shapeId: hObj.shapeId, token: hObj.token },
      x: 1_500_000, y: 4_200_000,
    } });
    expect(current.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(findByName('Proposed Horizontal')).toMatchObject({ x: 1_500_000, y: 4_200_000, width: 4_000_000, height: 0 });

    current = await session.command(current, ++seq, { kind: 'setShapeRect', payload: {
      ...input, frame: current.frame,
      target: { slideId, shapeId: hObj.shapeId, token: hObj.token },
      rect: { x: 1_500_000, y: 4_200_000, width: 5_000_000, height: 0 },
    } });
    expect(current.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(findByName('Proposed Horizontal')).toMatchObject({ x: 1_500_000, y: 4_200_000, width: 5_000_000, height: 0 });

    // Select, move, and resize proposed vertical line
    current = await session.command(current, ++seq, { kind: 'selectObject', payload: {
      ...input, frame: current.frame, shapeId: vLine.id,
    } });
    expect(current.selection).toMatchObject({
      kind: 'object', shapeId: vLine.id, canMove: true, canResize: true,
      rect: { x: 7_000_000, y: 1_000_000, width: 0, height: 3_500_000 },
    });
    const vObj = current.selection!;
    if (vObj.kind !== 'object') throw new Error('Expected proposed vertical selection');
    current = await session.command(current, ++seq, { kind: 'moveShape', payload: {
      ...input, frame: current.frame,
      target: { slideId, shapeId: vObj.shapeId, token: vObj.token },
      x: 7_250_000, y: 1_250_000,
    } });
    expect(current.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(findByName('Proposed Vertical')).toMatchObject({ x: 7_250_000, y: 1_250_000, width: 0, height: 3_500_000 });

    current = await session.command(current, ++seq, { kind: 'setShapeRect', payload: {
      ...input, frame: current.frame,
      target: { slideId, shapeId: vObj.shapeId, token: vObj.token },
      rect: { x: 7_250_000, y: 1_250_000, width: 0, height: 2_500_000 },
    } });
    expect(current.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(findByName('Proposed Vertical')).toMatchObject({ x: 7_250_000, y: 1_250_000, width: 0, height: 2_500_000 });
  } finally { await session.dispose(); }
});

test('undo and redo ask for the fonts of the slides they changed and of the slide in view', async () => {
  const session = await open(await deck(['alpha', 'beta', 'gamma', 'delta']));
  const asked = spyOn(fontRequests, 'presentationRequestedFontFaces');
  try {
    const { slideId, shapeId } = session.story;
    let ack: PresentationCommandAck = session.state;
    let seq = 0;
    const send = async (kind: string, payload: object = {}) => {
      asked.mockClear();
      ack = await session.command(ack, ++seq, { kind, payload: { ...input, ...payload } });
      expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
      return [...new Set(asked.mock.calls.map(([, slide]) => slide))];
    };
    await send('invoke', { method: 'removeShape', args: [slideId, shapeId] });
    for (const kind of ['undo', 'redo', 'undo']) expect(await send(kind)).toEqual([slideId]);
    const inView = session.handle().snapshot().slides[2]!.id;
    ack = await session.command(ack, ++seq, { kind: 'activateSlide', payload: { slideId: inView } });
    for (const kind of ['redo', 'undo']) expect(await send(kind)).toEqual([slideId, inView]);
  } finally { asked.mockRestore(); await session.dispose(); }
});

test('undo and redo ask for the fonts of the whole deck when slides came, went or moved, or all of them changed', async () => {
  const session = await open(await deck(['alpha', 'beta', 'gamma']));
  const asked = spyOn(fontRequests, 'presentationRequestedFontFaces');
  const handle = session.handle();
  const step = handle.historyStep;
  try {
    const { slideId, shapeId } = session.story;
    const slides = handle.snapshot().slides.map(({ id }) => id);
    let ack: PresentationCommandAck = session.state;
    let seq = 0;
    const send = async (kind: string, payload: object = {}) => {
      asked.mockClear();
      ack = await session.command(ack, ++seq, { kind, payload: { ...input, ...payload } });
      expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
      return asked.mock.calls.map(([, slide]) => slide);
    };
    for (const [method, args] of [['moveSlide', [slideId, 2]], ['deleteSlide', [slides[1]]]] as const) {
      await send('invoke', { method, args });
      for (const kind of ['undo', 'redo', 'undo']) expect(await send(kind)).toContain(undefined);
    }
    await send('invoke', { method: 'removeShape', args: [slideId, shapeId] });
    handle.historyStep = (direction) => ({ ...step.call(handle, direction), changedSlideIds: slides });
    for (const kind of ['undo', 'redo']) expect(await send(kind)).toEqual([undefined]);
  } finally { handle.historyStep = step; asked.mockRestore(); await session.dispose(); }
});

test('a recovery journal is applied in one step, one by one when that is refused, and not after a trap', async () => {
  await wasm.initWasm(await readFile(new URL('../wasm/generated/pptx_wasm_bg.wasm', import.meta.url)));
  const peer = wasm.openPresentation(await deck(['alpha']), { clientId: 4711 });
  const updates: Uint8Array[] = [];
  peer.onUpdate((update) => { updates.push(update.slice()); });
  const storyId = peer.snapshot().slides[0]!.shapes[0]!.textStories[0]!.id;
  for (const letter of 'xyz') peer.insertText(storyId, 0, letter);
  peer.dispose();
  const trap = new WebAssembly.RuntimeError('unreachable');
  for (const { journal, edited = false, error, steps, singles, text } of [
    { journal: true, error: null, steps: 1, singles: 0, text: 'zyxalpha' },
    { journal: true, error: new Error('refused'), steps: 1, singles: updates.length, text: 'zyxalpha' },
    { journal: true, error: trap, steps: 1, singles: 0, text: null },
    { journal: false, error: null, steps: 0, singles: updates.length, text: 'zyxalpha' },
    { journal: true, edited: true, error: null, steps: 0, singles: updates.length, text: 'zyxalpha' },
  ]) {
    const session = await open();
    const handle = session.handle();
    const step = spyOn(recoveryUpdates, 'presentationApplyUpdates');
    if (error) step.mockImplementation(() => { throw error; });
    const single = spyOn(handle, 'applyUpdate');
    try {
      let state: PresentationCommandAck = session.state;
      if (edited) state = await session.command(state, 1, { kind: 'invoke', payload: {
        ...input, method: 'setSlideNotes', args: [session.story.slideId, 'Edited before'] } });
      const applied = session.command(state, edited ? 2 : 1, { kind: 'applyRemoteUpdate', payload: {
        ...input, bytes: updates.map((update) => update.slice().buffer), ...(journal ? { journal } : {}) } });
      if (error === trap) await expect(applied).rejects.toThrow();
      else expect((await applied).outcomes[0]).toMatchObject({ status: 'applied', committed: true });
      expect(step).toHaveBeenCalledTimes(steps);
      expect(single).toHaveBeenCalledTimes(singles);
      if (text !== null) expect(handle.story(storyId).paragraphs[0]!.runs.map((run) => run.text).join('')).toBe(text);
    } finally { step.mockRestore(); single.mockRestore(); await session.dispose().catch(() => {}); }
  }
}, 60_000);
