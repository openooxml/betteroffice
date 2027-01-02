import { expect } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../../docx/rezip/parts';
import { preloadOpcWasm } from '../../wasm/opc';
import { createYrsSession, type YrsLoc, type YrsSession, type YrsStorySegment } from '../index';
import type { DocxCommandAck, DocxCommandCheckpoint, DocxCommandEnvelope } from '../residentCommandProtocol';
import type { ResidentEngineSession } from '../residentEngineSession';
import type { ResidentFrameGeometry } from '../residentObjectGeometry';
import { DocxSourceWorkerClient } from '../residentSourceWorkerClient';
import { preloadEditWasm } from '../wasm/index';
import { residentWorkerFactory } from './residentWorker';

const file = (path: string) => new Uint8Array(readFileSync(resolve(process.cwd(), path)));
let startWorker: Awaited<ReturnType<typeof residentWorkerFactory>>;
/** Before all tests that open a worker. */
export async function prepareTwoPeople(): Promise<void> {
  await preloadEditWasm(file('packages/docx/src/wasm/generated/edit/docx_edit_bg.wasm'));
  await preloadOpcWasm(file('packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm'));
  startWorker = await residentWorkerFactory();
}
export const IMAGE = { id: 'colleague', src: 'data:image/png;base64,', widthEmu: 381000, heightEmu: 190500 };
export const paragraph = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const LINES = paragraph('Seed') + paragraph('Next');
export const BODY = LINES + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${LINES}</w:tc></w:tr></w:tbl>` +
  `<w:sdt><w:sdtPr><w:id w:val="5"/><w:tag w:val="box"/></w:sdtPr><w:sdtContent>${LINES}</w:sdtContent></w:sdt>` + paragraph('Last');
export const PLACES = ['body', 'cell', 'control'] as const;

export type Place = [paragraph: number, offset: number];
export type Act = (colleague: YrsSession, story: string) => void;
export type Session = YrsSession | ResidentEngineSession;
export const spans = (session: Session, story: string) => 'paragraphSpans' in session ? session.paragraphSpans(story) : session.geometryReader.paragraphSpans(story);
export const loc = (session: Session, story: string, [index, offset]: Place): YrsLoc => ({ story, paraId: spans(session, story)[index]!.paraId, offset });
export const range = (session: Session, story: string, from: Place, to: Place) =>
  ({ story, start: loc(session, story, from), end: loc(session, story, to) });
export const types = (place: Place, text = 'XY'): Act => (colleague, story) => { colleague.insertText(loc(colleague, story, place), text); };
export const deletes = (from: Place, to: Place): Act => (colleague, story) => { colleague.deleteRange(range(colleague, story, from, to)); };
export const shown = (segments: YrsStorySegment[], mark = '\0') => segments.map((segment) => segment.kind === 'pilcrow' ? '/'
  : segment.kind !== 'text' ? '#' : JSON.stringify(segment.attributes).includes(mark) ? `[${segment.text}]` : segment.text).join('').replaceAll('][', '');

const SESSION = 'range-ends';
export const envelope = (seq: number, version: number, kind: string, payload: unknown, incarnation = 1): DocxCommandEnvelope =>
  ({ session: SESSION, incarnation, seq, basis: { epoch: 1, version }, kind, payload: payload as never });

/** The ways an update of somebody else comes to a worker. */
export type Way = 'command' | 'chunks' | 'request';
export const WAYS: Way[] = ['command', 'chunks', 'request'];

export async function openWorker(bodyXml: string, way: Way = 'command', lost?: DocxCommandCheckpoint, replayAppliedSeqs: number[] = []) {
  const worker = startWorker(8301);
  const client = new DocxSourceWorkerClient(worker);
  const bytes = new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
    ['_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
    ['word/document.xml', toBytes(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${bodyXml}<w:sectPr/></w:body></w:document>`)],
  ])));
  await client.openSource({ bytes, ...(lost ? { state: lost.state } : {}), ...(way === 'request' ? {} : { collaboration: { clientId: 8301 } }) });
  const engine = worker.sessions[0]!;
  await client.commandInit({
    session: SESSION, incarnation: 1, epoch: 1, readOnly: false, fonts: [file('crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf')],
    layoutInput: JSON.stringify({ bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
      measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' }, fontChains: { 'liberation sans|0|0': [0] } }, renderEnv: {} }),
    fontRegistrationSlots: true, layoutWithRegions: true, layoutRevision: 1, extras: JSON.stringify({ fontChains: { 'liberation sans|0|0': [0] } }),
    ...(lost ? { incarnation: 2, version: lost.version, throughSeq: lost.throughSeq, recoveryState: lost.recoveryState, replayAppliedSeqs } : {}),
  });
  return { client, engine };
}

/** Two people in one document: this one through the worker, the colleague through a session of their own. */
export async function pair(bodyXml = BODY, way: Way = 'command') {
  const opened = await openWorker(bodyXml, way);
  const { client, engine } = opened;
  const colleague = await createYrsSession({ clientId: 8401 });
  colleague.loadState(engine.encodeState());
  let seq = 0, version = 0;
  let objects: ResidentFrameGeometry | undefined;
  const take = (ack: DocxCommandAck) => { version = ack.version; objects = ack.frame?.payload.geometry ?? objects; };
  const ids = engine.geometryReader.storyIds();
  const cell = ids.find((id) => id.startsWith('body:t'))!;
  const control = ids.find((id) => id !== cell && id.startsWith('body:'))!;
  return {
    ...opened, colleague, stories: { body: 'body', cell, control },
    /** `afterSeq` names the command whose selection this one works on, `basis` the version of the page it was made on. */
    edit: async (kind: string, payload: unknown = {}, afterSeq?: number, inputTime?: number, basis = version) => {
      const own = ++seq;
      const ack = await client.edit({ ...envelope(own, basis, kind, payload), ...(afterSeq === undefined ? {} : { afterSeq }), ...(inputTime === undefined ? {} : { inputTime }) });
      take(ack);
      // Others are shown the two positions, so these say what this one has selected.
      for (const at of ack.selection ? [ack.selection.anchor, ack.selection.focus] : []) {
        if (at.sticky) expect({ kind, at: engine.resolveStickyPosition({ story: at.story, encoded: at.sticky }) }).toEqual({ kind, at: { story: at.story, paraId: at.paraId, offset: at.offset } });
      }
      return { ...ack.outcomes.find((outcome) => outcome.seq === own)!, selection: ack.selection! };
    },
    choose(story: string, [from, to]: [Place, Place], back = false) {
      const [anchor, focus] = [loc(engine, story, from), loc(engine, story, to)];
      return this.edit('select', { selection: back ? { anchor: focus, focus: anchor } : { anchor, focus } });
    },
    target: (story: string, from: Place, to: Place) => {
      const [start, end] = [loc(engine, story, from), loc(engine, story, to)];
      return { kind: 'range' as const, story, start: { paraId: start.paraId, offset: start.offset }, end: { paraId: end.paraId, offset: end.offset }, view: 'accepted' as const };
    },
    steps(steps: unknown[]) { return this.edit('applyEdits', { request: { expectVersion: engine.proposalEngine.version(), steps } }); },
    /** `seen`: whether the colleague had read what this one did before. */
    async meanwhile(act: Act, story: string, seen = true) {
      if (seen) colleague.applyUpdate(engine.encodeStateAsUpdate(colleague.encodeStateVector()));
      act(colleague, story);
      const update = colleague.encodeStateAsUpdate(engine.encodeStateVector());
      if (way === 'request') { await client.applyRemoteUpdate(update); return; }
      const merged = await client.edit(way === 'command' ? envelope(++seq, version, 'applyRemoteUpdate', { update: update.slice().buffer })
        : envelope(++seq, version, 'applyRemoteUpdateChunks', { updates: [update.slice().buffer] }));
      take(merged);
    },
    version: () => version,
    /** The objects of the last frame. */
    frame: () => objects!,
    /** The two lines of a story, without what the body holds behind them. */
    text: (story: string, mark?: string) => shown(engine.storySegments(story), mark).replace(/#+\/?Last\/$/, ''),
    destroy: () => { colleague.destroy(); client.destroy(); },
  };
}
