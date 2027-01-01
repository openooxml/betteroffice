import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import JSZip from 'jszip';
import { buildResidentRegionLayoutRequest } from '@betteroffice/docx/editor';
import { createDocxCommandConnection, DocxSourceWorkerClient, type DocxCommandCheckpoint, type DocxCommandFrame } from '@betteroffice/docx/worker';
import { residentWorkerFactory, type InProcessResidentWorker } from '@betteroffice/docx/yrs/__fixtures__/residentWorker';
import { preloadEditWasm } from '@betteroffice/docx/yrs/wasm/index';
import { preloadOpcWasm } from '@betteroffice/docx/wasm/opc';
import { usePeerlessEditSession, type UsePeerlessEditSessionOptions } from './usePeerlessEditSession';
import { beginComposition, endComposition, updateComposition } from '../peerless/composition';
import { admitDeferredPaste, admitInputIntents } from '../peerless/inputAdmission';
import type { PeerlessFrameGeometry, PeerlessViewIdentity } from '../peerless/viewStore';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, renderHook, waitFor } = await import('@testing-library/react');
let startWorker: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  const generated = resolve(import.meta.dir, '../../../../../docx/src/wasm/generated');
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(generated, 'edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(generated, 'opc/ooxml_opc_bg.wasm'))));
  startWorker = await residentWorkerFactory();
}, 30_000);
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PICTURE = '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="381000" cy="190500"/><wp:docPr id="1" name="Picture"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
  '<pic:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="381000" cy="190500"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const line = (id: number, content: string, properties = '') => `<w:p w14:paraId="0000000${id}">${properties}${content}</w:p>`;
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const hidden = (text: string) => `<w:r><w:rPr><w:vanish/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p>${run(text)}</w:p></w:tc>`;

async function sampleDocx(): Promise<Uint8Array> {
  const zip = new JSZip();
  const part = (name: string, type: string) => `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml"/>`;
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>' +
    `${part('document', 'document.main')}${part('comments', 'comments')}${part('header', 'header')}${part('footnotes', 'footnotes')}</Types>`);
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    [['rIdImage', 'image', 'media/p.png'], ['rIdComments', 'comments', 'comments.xml'], ['rIdHeader', 'header', 'header.xml'], ['rIdNotes', 'footnotes', 'footnotes.xml']]
      .map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('') + '</Relationships>');
  zip.file('word/media/p.png', new Uint8Array(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64')));
  const main = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  zip.file('word/comments.xml', `<w:comments ${main}><w:comment w:id="0" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:p><w:r><w:t>Note</w:t></w:r></w:p></w:comment></w:comments>`);
  zip.file('word/header.xml', `<w:hdr ${main}><w:p>${hidden('Hidden prefix ')}${run('Heading here')}</w:p></w:hdr>`);
  zip.file('word/footnotes.xml', `<w:footnotes ${main}><w:footnote w:id="1"><w:p>${run('Footnote')}</w:p></w:footnote></w:footnotes>`);
  zip.file('word/document.xml', `<w:document ${main} xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:r="${REL}" ` +
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>' +
    line(1, run('First line')) +
    line(2, run('Second line about cats')) +
    line(3, `<w:commentRangeStart w:id="0"/>${run('Noted')}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>`) +
    line(4, `${run('Kept ')}<w:ins w:id="5" w:author="Ada" w:date="2026-01-01T00:00:00Z">${run('added')}</w:ins>`) +
    line(5, `${run('Picture ')}${PICTURE}`) +
    line(6, `<w:sdt><w:sdtPr><w:id w:val="7"/><w:tag w:val="check"/><w14:checkbox><w14:checked w14:val="0"/></w14:checkbox></w:sdtPr><w:sdtContent>${run('☐')}</w:sdtContent></w:sdt>`) +
    '<w:sdt><w:sdtPr><w:id w:val="8"/><w15:repeatingSection/></w:sdtPr><w:sdtContent><w:sdt><w:sdtPr><w:id w:val="9"/><w:tag w:val="item"/><w15:repeatingSectionItem/></w:sdtPr>' +
    `<w:sdtContent>${line(7, run('Item'))}</w:sdtContent></w:sdt></w:sdtContent></w:sdt>` +
    `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell('One')}${cell('Two')}</w:tr></w:tbl>` +
    line(9, `${hidden('Hidden words in front ')}${run('Shown words')}`) +
    line(8, `${run('Last line')}<w:r><w:footnoteReference w:id="1"/></w:r>`, '<w:pPr><w:tabs><w:tab w:val="left" w:pos="1440"/></w:tabs></w:pPr>') +
    '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>');
  return zip.generateAsync({ type: 'uint8array' });
}

type Resume = Parameters<NonNullable<UsePeerlessEditSessionOptions['recovery']>['reopen']>[0];
let sample: Uint8Array;
beforeAll(async () => { sample = await sampleDocx(); });

interface Faults {
  /** Ends the worker at this command, given by its kind or its number, as often as given; `done` when only its answer is lost. */
  ends?: { at: string | number; times: number; done?: boolean };
  /** The new worker refuses this command. */
  refuses?: string;
  /** The new worker puts the caret elsewhere at this command. */
  strays?: string;
  /** No page is shown for now. */
  blank?: boolean;
  /** What a person does while a new worker plays the commands again, called with its number at each of them. */
  replaying?: (worker: number) => void;
}

/** What names everything an editor makes; two editors that share it make the same. */
interface Lineage { generation: string; clientId?: number }

async function openEditor(bytes: Uint8Array, faults: Faults = {}, lineage: Lineage = { generation: crypto.randomUUID() }) {
  const workers: InProcessResidentWorker[] = [];
  const phases: string[] = [];
  const failures: string[] = [];
  const leftOut: (readonly [typed: string, more: boolean])[] = [];
  let checkpoints = 0;
  /** How often a save was played again. */
  let savesReplayed = 0;
  /** How many commands a worker had done when it was lost with its answer. */
  let answersLost = 0;
  /** How the document is set to be shown: a new worker opens it like that. */
  let renderEnv: Record<string, unknown> = {};
  let client!: DocxSourceWorkerClient;
  let frame: DocxCommandFrame | undefined;
  let objects: NonNullable<DocxCommandFrame['payload']['geometry']>['objects'] = [];
  const font = new Uint8Array(readFileSync(resolve(import.meta.dir, '../../../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf')));
  const connect = async (resume?: Resume) => {
    const worker = startWorker();
    workers.push(worker);
    client = new DocxSourceWorkerClient(worker);
    const checkpoint = resume?.checkpoint as DocxCommandCheckpoint | undefined;
    const opened = await client.openSource({ bytes, ...lineage, state: checkpoint?.state });
    lineage.clientId = opened.clientId;
    const start = { story: 'body', paraId: worker.sessions[0]!.paragraphs('body')[0]!.paraId, offset: 0 };
    const connection = await createDocxCommandConnection(client, await client.commandInit({
      session: 'command-recovery', epoch: 1, incarnation: resume?.incarnation ?? 1,
      version: checkpoint?.version, throughSeq: checkpoint?.throughSeq, recoveryState: checkpoint?.recoveryState,
      replayAppliedSeqs: resume?.replayAppliedSeqs, replayNoopSeqs: resume?.replayNoopSeqs, refusedSeqs: resume?.refusedSeqs, lostVersion: resume?.lostVersion,
      selection: { anchor: start, focus: start }, readOnly: false, fonts: [font],
      layoutInput: JSON.stringify({ ...buildResidentRegionLayoutRequest(opened.document, 24, renderEnv),
        measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' }, fontChains: { 'liberation sans|0|0': [0] } } }),
      layoutWithRegions: true, layoutRevision: 1, extras: JSON.stringify({ fontChains: { 'liberation sans|0|0': [0], 'calibri|0|0': [0] } }),
    }));
    const { edit } = connection.client.call;
    connection.client.call.edit = command => {
      if (command.replay) faults.replaying?.(resume!.incarnation);
      if (command.replay && (command as { again?: { saved?: boolean } }).again?.saved) savesReplayed += 1;
      if (command.kind === 'setRenderEnvironment') renderEnv = command.payload as Record<string, unknown>;
      if (faults.ends && faults.ends.times > 0 && (command.kind === faults.ends.at || command.seq === faults.ends.at)) {
        faults.ends.times -= 1;
        const done = faults.ends.done ? edit(command).then(() => { answersLost += 1; }) : Promise.resolve();
        void done.then(() => worker.onerror?.({ message: 'Worker stopped' } as ErrorEvent));
        return new Promise(() => {});
      }
      if (resume && command.replay && command.kind === faults.refuses) return edit({ ...command, payload: { broken: true } as never });
      if (resume && command.replay && command.kind === faults.strays) return edit({ ...command, again: undefined } as typeof command);
      return edit(command);
    };
    return connection;
  };
  const paint = () => {};
  const canvas = { width: 1, height: 1, getContext: () => ({ save: paint, restore: paint, setTransform: paint, clearRect: paint, drawImage: paint }) } as unknown as HTMLCanvasElement;
  const hook = renderHook(() => usePeerlessEditSession({
    source: bytes, openConnection: () => connect(), canvasForPage: () => canvas,
    prepareGeometry: (received): PeerlessFrameGeometry | undefined => {
      frame = received;
      if (received.payload.geometry) objects = received.payload.geometry.objects;
      if (faults.blank) return undefined;
      const identity: PeerlessViewIdentity = hook.result.current.binding?.viewStore.getSnapshot().identity ?? { session: 'command-recovery', incarnation: 1, epoch: 1 };
      return { identity, coversThroughSeq: received.coversThroughSeq, frameEpoch: received.revision, layoutRevision: received.payload.layoutRevision,
        pages: (received.payload.stagedPresentation?.pages ?? []).map(({ page }) => ({ page, bounds: { x: 0, y: 0, width: 816, height: 1056 } })),
        caret: { x: 120, y: 110, width: 1, height: 16 }, selectionRects: [] } as unknown as PeerlessFrameGeometry;
    },
    onError: error => { failures.push(error.message); },
    onLeftOut: (typed, more) => { leftOut.push([typed, more]); },
    recovery: {
      reopen: connect, checkpoint: resident => { checkpoints += 1; return resident.client.call.checkpoint(); },
      onRecovery: event => { phases.push(event.phase); },
    },
  }));
  await waitFor(() => expect(hook.result.current.status).toBe('ready'), { timeout: 10_000 });
  const { session } = hook.result.current.binding!;
  const engine = () => workers.at(-1)!.sessions[0]!;
  const editor = {
    engine, session, workers, phases, failures, leftOut, lineage, faults, hook,
    /** The last command before each save. */
    savedBehind: [] as number[],
    client: () => client, checkpoints: () => checkpoints, savesReplayed: () => savesReplayed, answersLost: () => answersLost, frame: () => frame!, objects: () => objects,
    version: () => engine().proposalEngine.version(),
    async send(kind: string, payload: Record<string, unknown> = {}, inputTime?: number) {
      const outcome = await session.submit(kind as 'insertText', payload as never, { fence: true, inputTime }).ack;
      await session.flush();
      if (outcome.status !== 'applied' && outcome.status !== 'noop') throw new Error(`${kind} was ${outcome.status}: ${outcome.reason}`);
      return outcome;
    },
    binding: () => hook.result.current.binding!,
    /** What a person types or presses, as the editor takes it in. */
    press(kind: string, payload: Record<string, unknown> = {}, inputTime = 20_000) {
      const [result] = admitInputIntents(editor.binding().admission, [{ kind, payload } as never], { source: 'typing', inputTime });
      if (result?.status !== 'submitted') throw new Error(`${kind} was not taken in`);
      return result.ticket;
    },
    /** Loses the worker, presses keys while the next one starts, and waits until the restart is told of. */
    async killAnd(meanwhile: () => void) {
      const recovered = phases.length;
      act(() => { workers.at(-1)!.onerror?.({ message: 'Worker stopped' } as ErrorEvent); meanwhile(); });
      await waitFor(() => expect(phases.slice(recovered).at(-1)).toBe('recovered'), { timeout: 10_000 });
      await act(async () => { await new Promise(resolve => setTimeout(resolve, 50)); });
      await session.flush();
    },
    async save() { editor.savedBehind.push(session.state.throughSeq); return client.save({ comments: [] }); },
    async kill() {
      const recovered = phases.length;
      act(() => workers.at(-1)!.onerror?.({ message: 'Worker stopped' } as ErrorEvent));
      await waitFor(() => expect(phases.slice(recovered).at(-1)).toMatch(/^(recovered|failed)$/), { timeout: 10_000 });
      return phases.at(-1)!;
    },
    /** Types until the next checkpoint is made. */
    async typeToCheckpoint(inputTime?: number) {
      const made = checkpoints;
      let last: ReturnType<typeof session.submit> | undefined;
      for (let letter = 0; letter < 128; letter += 1) last = session.submit('insertText', { text: '.' }, { after: last, fence: true, inputTime });
      expect((await last!.ack).status).toBe('applied');
      await waitFor(() => expect(checkpoints).toBe(made + 1), { timeout: 5_000 });
    },
    text: () => engine().paragraphs('body').map(paragraph => paragraph.text).join('\n'),
    /** The tables of the body with their settings, rows and cells in order. */
    tables() {
      const found: unknown[] = [];
      for (let table = engine().tablePayload('body', 0); table; table = engine().tablePayload('body', found.length)) found.push(table);
      return found as { tblPr?: Record<string, unknown>; rows: { cells: { story: string }[] }[] }[];
    },
    /** The paragraph that holds `text`. */
    line(text: string, story = 'body') {
      const paragraphs = engine().paragraphs(story);
      const found = paragraphs.findIndex(paragraph => paragraph.text.includes(text));
      if (found < 0) throw new Error(`No paragraph holds ${text}`);
      const placed = engine().paragraphSegments(story, [found])[0]!.map(segment => segment.kind === 'text' ? segment.text : '\uFFFC').join('');
      return { story, paraId: paragraphs[found]!.paraId, start: placed.indexOf(text) };
    },
    range(text: string) {
      const { story, paraId, start } = editor.line(text);
      return { story, start: { paraId, offset: start }, end: { paraId, offset: start + text.length } };
    },
    async select(text: string, story = 'body') {
      const { paraId, start } = editor.line(text, story);
      await editor.send('select', { selection: { anchor: { story, paraId, offset: start }, focus: { story, paraId, offset: start + text.length } } });
    },
    async caret(text: string, story = 'body') {
      const { paraId, start } = editor.line(text, story);
      const at = { story, paraId, offset: start + text.length };
      await editor.send('select', { selection: { anchor: at, focus: at } });
    },
    /** The current selection as the editor holds it. */
    selection: () => session.state.selection!,
    async control(tag: string, last = false) {
      const read = await client.documentRead({ kind: 'contentControlHandles' });
      const found = read.value.controls.filter(control => control.control.tag === tag);
      return { handle: found.at(last ? -1 : 0)!.handle, expectVersion: read.version };
    },
    cells: () => objects.filter(object => object.kind === 'cell'),
    object(kind: 'image' | 'cell' | 'text', paraId?: string) {
      const found = objects.find(object => object.kind === kind && (!paraId || object.handle.includes(`"${paraId}"`)));
      if (!found) throw new Error(`No ${kind} in the last frame`);
      return found;
    },
  };
  return editor;
}

type Editor = Awaited<ReturnType<typeof openEditor>>;
const click = (editor: Editor, rect: { pageId: string; pageIndex: number; x: number; y: number; width: number; height: number }) => ({
  page: { pageId: rect.pageId, pageIndex: rect.pageIndex }, x: rect.x + 3, y: rect.y + rect.height / 2, layoutRevision: editor.frame().payload.layoutRevision,
  frameEpoch: editor.frame().revision, clickCount: 1, modifiers: { shift: false, alt: false, ctrl: false, meta: false },
});
const suggesting = { name: 'Ben', date: '2026-02-01T00:00:00Z' };
const edits = (editor: Editor, steps: unknown[]) => editor.send('applyEdits', { request: { expectVersion: editor.version(), steps } });
const span = (editor: Editor, text: string) => ({ kind: 'range', view: 'accepted', ...editor.range(text) });

/** What closing Find sends for the words it shows, read when they were found: the numbers alone where a unit is no letter. */
async function shownByFind(editor: Editor, query: string) {
  const version = editor.version();
  const [hit] = editor.engine().searchText(query, { caseSensitive: true });
  if (!hit) throw new Error(`${query} is not found`);
  const { story, paraId, start, text } = hit;
  const anchor = { story, paraId, offset: start }, focus = { story, paraId, offset: start + query.length };
  const read = await editor.client().documentReadAt({ kind: 'stickyAnchors', locs: [anchor], words: [text], version } as never, version);
  const [place] = (read as unknown as { value: ({ encoded: Uint8Array } | null)[] }).value;
  if (!place) return { selection: { anchor, focus } };
  return { selection: { anchor: { ...anchor, sticky: place.encoded }, focus }, found: { text, version } };
}

/** What a person or a program does between two typed words. The first group names what the file holds, the second what was made since it was opened. */
const COMMANDS: Record<string, (editor: Editor) => Promise<unknown>> = {
  'a program sets the page': editor => edits(editor, [{ op: 'setSectionProperties', section: 'final', properties: { pageWidth: 11000 } }]),
  'a program replaces a word': editor => edits(editor, [{ op: 'replaceText', target: span(editor, 'cats'), text: 'dogs' }]),
  'a program suggests a word': editor => edits(editor, [{ op: 'replaceText', target: span(editor, 'cats'), text: 'dogs', suggest: { author: 'Ben', date: '2026-02-01T00:00:00Z' } }]),
  'find and replace': editor => editor.send('replaceMatches', { targets: [span(editor, 'cats')], text: 'dogs', expectVersion: editor.version() }),
  'a link': editor => { const { story, start, end } = editor.range('cats');
    return editor.send('setHyperlink', { selection: { anchor: { story, ...start }, focus: { story, ...end } }, hyperlink: { href: 'https://example.com' }, expectVersion: editor.version() }); },
  'a comment': editor => editor.send('addComment', { ranges: [editor.range('cats')], author: 'Ben', date: '2026-02-01', body: 'Why?', expectVersion: editor.version() }),
  'a reply': editor => editor.send('addComment', { ranges: [editor.range('Noted')], author: 'Ben', date: '2026-02-01', body: 'Yes', parentId: editor.engine().listComments()[0]!.id, expectVersion: editor.version() }),
  'a comment done': editor => editor.send('updateComment', { id: editor.engine().listComments()[0]!.id, patch: { done: true }, expectVersion: editor.version() }),
  'a comment removed': editor => editor.send('removeComment', { id: editor.engine().listComments()[0]!.id, expectVersion: editor.version() }),
  'a change accepted': editor => editor.send('acceptRevision', { revisionId: editor.engine().geometryReader.listRevisions()[0]!.revisionId, expectVersion: editor.version() }),
  'a change rejected': editor => editor.send('rejectRevision', { revisionId: editor.engine().geometryReader.listRevisions()[0]!.revisionId, expectVersion: editor.version() }),
  'margins on the ruler': editor => editor.send('setSectionMargins', { section: 'final', margins: { marginLeft: 2880 }, expectVersion: editor.version() }),
  'page settings': editor => editor.send('setSectionProperties', { section: 'final', patch: { pageWidth: 11000 }, expectVersion: editor.version() }),
  'note settings': editor => editor.send('setNoteProperties', { section: 'final', footnotePr: { numFmt: 'lowerRoman' }, endnotePr: {}, expectVersion: editor.version() }),
  'a watermark': editor => editor.send('setWatermark', { watermark: { kind: 'text', text: 'Draft', font: 'Liberation Sans', color: '#cccccc', semitransparent: true, layout: 'diagonal' }, expectVersion: editor.version() }),
  'a tab stop': async editor => { await editor.caret('Last'); await editor.send('setTabStops', { tabs: [{ position: 720, alignment: 'left' }], expectVersion: editor.version() }); },
  'a tab stop removed': async editor => { await editor.caret('Last'); await editor.send('removeTabStop', { positionTwips: 1440, expectVersion: editor.version() }); },
  'table settings': async editor => { const { story } = cellStory(editor, 'One'); await editor.caret('One', story);
    await editor.send('setTableProperties', { op: 'patch', patch: { justification: 'center' }, expectVersion: editor.version() }); },
  'the indent, title and description of a table': async editor => { const { story } = cellStory(editor, 'One'); await editor.caret('One', story);
    await editor.send('setTableProperties', { op: 'patch', patch: { indent: 720, caption: 'Title', description: 'Text' } }); },
  'a table sorted': async editor => { await threeRows(editor); await editor.send('setTableProperties', SORT); },
  'a table fitted to its contents': async editor => { const { story } = cellStory(editor, 'One'); await editor.caret('One', story);
    await editor.send('insertText', { text: ' with a few more words', selection: editor.selection() }); await editor.send('autoFitTable'); },
  'the text of a cell turned and typed in': async editor => { const { story } = cellStory(editor, 'One'); await editor.caret('One', story);
    await editor.send('setTableProperties', { op: 'format', patch: { cells: { textDirection: 'btLr' } } });
    await editor.send('insertText', { text: ' turned', selection: editor.selection() }); },
  'a check box': async editor => editor.send('setContentControlValue', { ...await editor.control('check'), value: { kind: 'checkbox', checked: true } }),
  'one more item': async editor => editor.send('addRepeatingItem', await editor.control('item')),
  'a header opened and typed in': async editor => { await editor.send('ensurePart', { kind: 'header', section: 'final', page: 0, expectVersion: editor.version() }); await editor.send('insertText', { text: 'Top ' }); },
  'a header made and typed in': async editor => { await editor.send('ensurePart', { kind: 'footer', section: 'final', page: 0, expectVersion: editor.version() }); await editor.send('insertText', { text: 'Foot' }); },
  'a header removed': editor => editor.send('removePart', { kind: 'header', section: 'final', page: 0, expectVersion: editor.version() }),
  'a picture resized': editor => editor.send('resizeObject', { handle: editor.object('image').handle, widthEmu: 762000, heightEmu: 381000, expectVersion: editor.version() }),
  'a picture described': editor => editor.send('setObjectProperties', { handle: editor.object('image').handle, patch: { alt: 'A cat' }, expectVersion: editor.version() }),
  'a picture selected and removed': async editor => { await editor.send('select', { object: { handle: editor.object('image').handle, expectVersion: editor.version() } }); await editor.send('deleteBackward'); },
  'a picture dragged': editor => editor.send('moveEmbed', { handle: editor.object('image').handle, expectVersion: editor.version(), drop: click(editor, editor.object('cell').rects[0]!) }),
  'a column widened': editor => editor.send('resizeObject', { handle: editor.object('cell').handle, columnEdge: 1, deltaTwips: 200, expectVersion: editor.version() }),
  'a proposal accepted': async editor => {
    const ids = await editor.client().documentRead({ kind: 'paragraphIdentities' });
    const paragraph = ids.value.paragraphs.find(entry => entry.session?.paraId === editor.line('cats').paraId)!.session!;
    await editor.send('propose', { expectVersion: ids.version, proposals: [{ id: 'one', op: 'replaceText', paragraph, search: 'cats', replaceWith: 'dogs', suggest: { author: 'Ada', date: '2026-01-01' } }] });
    const review = await editor.client().documentRead({ kind: 'reviewSnapshot' });
    await editor.send('setProposalStates', { expectVersion: review.version, expectPreviewVersion: review.value!.proposals.previewVersion, changes: [{ id: 'one', state: 'accepted' }] });
  },
  'a proposal withdrawn': async editor => {
    const ids = await editor.client().documentRead({ kind: 'paragraphIdentities' });
    const paragraph = ids.value.paragraphs.find(entry => entry.session?.paraId === editor.line('cats').paraId)!.session!;
    await editor.send('propose', { expectVersion: ids.version, proposals: [{ id: 'one', op: 'replaceText', paragraph, search: 'cats', replaceWith: 'dogs', suggest: { author: 'Ada', date: '2026-01-01' } }] });
    await editor.send('withdrawProposals', { ids: ['one'], expectVersion: editor.version() });
  },
  'other theme colours': editor => editor.send('setRenderEnvironment', { themeColors: { accent1: 'FF0000' }, showHiddenText: true }),

  'a click': async editor => { await editor.send('selectPoint', click(editor, editor.object('cell').rects[0]!)); await editor.send('insertText', { text: 'X' }); },
  'a typed word in bold': async editor => { await editor.caret('First line'); await editor.send('insertText', { text: ' bold' }); await editor.select('bold');
    await editor.send('formatSelection', { selection: editor.selection(), delta: { bold: true } }); },
  'a new line, clicked again and typed in': async editor => { await editor.caret('First line'); await editor.send('paragraphBreak'); await editor.send('insertText', { text: 'Fresh' });
    await editor.caret('Second line'); await editor.caret('Fresh'); await editor.send('insertText', { text: ' paint' }); },
  'a program writes in a new line': async editor => { await editor.caret('First line'); await editor.send('paragraphBreak'); await editor.send('insertText', { text: 'Fresh' });
    await edits(editor, [{ op: 'replaceText', target: span(editor, 'Fresh'), text: 'Stale' }]); },
  'a comment on a new line': async editor => { await editor.caret('First line'); await editor.send('paragraphBreak'); await editor.send('insertText', { text: 'Fresh' });
    await editor.send('addComment', { ranges: [editor.range('Fresh')], author: 'Ben', date: '2026-02-01', body: 'New', expectVersion: editor.version() }); },
  'a new comment done': async editor => { await editor.send('addComment', { ranges: [editor.range('cats')], author: 'Ben', date: '2026-02-01', body: 'Why?', expectVersion: editor.version() });
    await editor.send('updateComment', { id: editor.engine().listComments().at(-1)!.id, patch: { done: true }, expectVersion: editor.version() }); },
  'a typed suggestion accepted': async editor => { await editor.caret('First line'); await editor.send('insertText', { text: ' typed', suggesting });
    const typed = editor.engine().geometryReader.listRevisions().find(revision => revision.author === 'Ben')!;
    await editor.send('acceptRevision', { revisionId: typed.revisionId, expectVersion: editor.version() }); },
  'a table deleted as a suggestion': async editor => { const { story } = cellStory(editor, 'One'); await editor.caret('One', story);
    await editor.send('deleteTable', { suggesting }); },
  'a new table typed in': async editor => { await editor.caret('Second line about cats'); await editor.send('insertTable', { rows: 2, columns: 2 });
    await editor.send('insertText', { text: 'New cell' }); await editor.send('navigateCell', { direction: 'forward', extend: false, createLastRow: false });
    await editor.send('insertText', { text: 'Next cell' }); },
  'one more item, then its box': async editor => { await editor.send('addRepeatingItem', await editor.control('item')); await editor.send('addRepeatingItem', await editor.control('item', true)); },
  'a footnote made and typed in': async editor => { await editor.caret('Second line about cats'); await editor.send('insertFootnote'); await editor.send('insertText', { text: 'New note' }); },
  'a header made, left and opened again': async editor => {
    const target = { kind: 'footer', section: 'final', page: 0 };
    await editor.send('ensurePart', { ...target, expectVersion: editor.version() }); await editor.send('insertText', { text: 'Foot' });
    await editor.caret('First line'); await editor.send('insertText', { text: ' x' });
    await editor.send('openPart', { ...target, expectVersion: editor.version() }); await editor.send('insertText', { text: 'er' }); },
  'a word deleted right behind a table': async editor => {
    const { paraId, start } = editor.line('Hidden words'); const at = { story: 'body', paraId, offset: start };
    await editor.send('select', { selection: { anchor: at, focus: at } });
    await editor.send('navigate', { unit: 'word', direction: 'backward', extend: true }, 5_000);
    await editor.send('deleteBackward', {}, 5_000); },
  'the next change typed over': async editor => {
    const { revisionId } = editor.engine().geometryReader.listRevisions()[0]!;
    const { value } = await editor.client().documentRead({ kind: 'reviewTarget', target: { kind: 'revision', revisionId } });
    const { story, start, end } = value!.ranges[0]!;
    const read = await editor.client().documentReadAt({ kind: 'stickyAnchors', locs: [{ story, ...start }, { story, ...end }], version: editor.version() } as never, editor.version());
    const [anchor, focus] = (read as unknown as { value: { encoded: Uint8Array }[] }).value;
    await editor.send('select', { selection: { anchor: { story, ...start, sticky: anchor!.encoded }, focus: { story, ...end, sticky: focus!.encoded } } });
    await editor.send('insertText', { text: 'typed over', selection: editor.selection() }); },
  'a click in the header': async editor => {
    await editor.send('ensurePart', { kind: 'header', section: 'final', page: 0, expectVersion: editor.version() });
    const part = editor.frame().payload.parts!.find(({ kind }) => kind === 'header')!;
    await editor.send('selectPoint', { ...click(editor, part), x: part.x + 20, y: part.y + 8, story: part.story });
    await editor.send('insertText', { text: 'Z', selection: editor.selection() }); },
  'a save behind a new line, then a letter cut out': async editor => {
    await editor.caret('First line'); await editor.send('paragraphBreak'); await editor.save();
    await editor.send('insertText', { text: 'Total 1500', selection: editor.selection() });
    for (let step = 0; step < 4; step += 1) await editor.send('navigate', { unit: 'character', direction: 'backward', extend: true }, 9_000 + step);
    await editor.send('deleteBackward', { selection: editor.selection() }, 9_010); },
  'a pause, then a style': async editor => {
    await new Promise(resolve => setTimeout(resolve, 520)); await editor.caret('Second line');
    await editor.send('applyParagraphStyle', { styleId: 'Heading1' }); },
  'cells picked with the pointer, then emptied': async editor => {
    const [first, second] = editor.cells();
    await editor.send('selectTableCells', { target: 'row', cells: { anchor: first!.handle, head: second!.handle } });
    await editor.send('deleteBackward'); },
  'the words Find showed typed over': async editor => {
    await editor.send('select', await shownByFind(editor, 'cats'));
    await editor.send('insertText', { text: 'dogs', selection: editor.selection() }); },
  'the words Find showed typed over, moved meanwhile': async editor => {
    const shown = await shownByFind(editor, 'cats');
    await editor.caret('Second'); await editor.send('insertText', { text: 'ly', selection: editor.selection() });
    await editor.send('select', shown); await editor.send('insertText', { text: 'dogs', selection: editor.selection() }); },
  'typing on where the words Find showed are no longer whole': async editor => {
    const shown = await shownByFind(editor, 'cats');
    await editor.caret('about ca'); await editor.send('insertText', { text: 'r', selection: editor.selection() });
    await editor.send('select', shown); await editor.send('insertText', { text: 'e', selection: editor.selection() }); },
  'typing on beside what was selected, where the words Find showed are gone': async editor => {
    await editor.select('First');
    const shown = await shownByFind(editor, 'cats');
    await edits(editor, [{ op: 'replaceText', target: span(editor, 'cats'), text: 'dogs' }]);
    await editor.send('select', shown); await editor.send('insertText', { text: 'X', selection: editor.selection() }); },
  'an undo': editor => editor.send('undo'),
  'undo and redo': async editor => { await editor.send('undo'); await editor.send('redo'); },
};

function cellStory(editor: Editor, text: string) {
  const story = editor.engine().geometryReader.storyIds().find(id => id.startsWith('body:') && editor.engine().paragraphs(id).some(paragraph => paragraph.text.includes(text)));
  if (!story) throw new Error(`No cell holds ${text}`);
  return { story };
}

const SORT = { op: 'sort', patch: { keys: [{ column: 0, direction: 'descending' }], header: false, rows: 'all', language: 'en' } };

/** Gives the table of the sample the rows One, Two and Three. */
async function threeRows(editor: Editor) {
  for (const [above, text] of [['One', 'Two rows'], ['Two rows', 'Three rows']] as const) {
    await editor.caret(above, cellStory(editor, above).story);
    await editor.send('insertTableRow', { side: 'below' });
    const story = editor.tables()[0]!.rows.at(-1)!.cells[0]!.story;
    const at = { story, paraId: editor.engine().paragraphs(story)[0]!.paraId, offset: 0 };
    await editor.send('select', { selection: { anchor: at, focus: at } });
    await editor.send('insertText', { text, selection: editor.selection() });
  }
}

/** Everything the document holds, with its ids, the caret and how much each client wrote. */
async function contents(editor: Editor): Promise<string> {
  const engine = editor.engine();
  const review = await editor.client().documentRead({ kind: 'reviewSnapshot' });
  return JSON.stringify([
    engine.geometryReader.storyIds().map(story => [story, engine.paragraphs(story), engine.geometryReader.storySegments(story)]), editor.tables(),
    engine.listComments(), engine.geometryReader.listRevisions(), engine.sectionProperties([]).sections, editor.session.state.selection, review.value?.proposals, engine.encodeStateVector(),
  ], (key, value: unknown) => value instanceof Uint8Array ? Array.from(value) : key === 'version' || key === 'previewVersion' ? undefined : value);
}

function sameAs(before: string, after: string): string {
  if (after === before) return 'same';
  let at = 0;
  while (before[at] === after[at]) at += 1;
  return `DIFFERENT ${before.slice(Math.max(0, at - 60), at + 50)} | ${after.slice(Math.max(0, at - 60), at + 50)}`;
}

/** Types 128 letters, the number that brings a checkpoint. */
async function reachCheckpoint(editor: Editor) {
  await editor.caret('Last line');
  await editor.typeToCheckpoint();
  await editor.caret('First line');
}

for (const checkpointed of [false, true]) {
  for (const [name, command] of Object.entries(COMMANDS)) {
    test(`a lost worker costs nothing: ${name}${checkpointed ? ', after a checkpoint' : ''}`, async () => {
      const editor = await openEditor(sample);
      if (checkpointed) await reachCheckpoint(editor);
      // What is undone began behind the checkpoint.
      if (checkpointed && name.includes('undo')) await new Promise(resolve => setTimeout(resolve, 600));
      await editor.send('insertText', { text: 'BEFORE ' });
      await command(editor);
      await editor.caret('Last line');
      await editor.send('insertText', { text: ' AFTER' });
      const before = await contents(editor);
      const phase = await editor.kill();
      expect([phase, phase === 'recovered' ? sameAs(before, await contents(editor)) : editor.failures]).toEqual(['recovered', 'same']);
      expect(editor.leftOut).toEqual([]);
    }, 30_000);
  }
}

/**
 * The document with a page reference in a link: 'See page 1 again'. With `hiddenWords` the line is a table of contents that still
 * shows 9, and what it names stands behind so many hidden words, on another page once they are shown.
 */
async function withPageReference(hiddenWords = 0): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(sample);
  const mark = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  const field = (code: string, shown: string) => `${mark('begin')}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>${mark('separate')}${shown}${mark('end')}`;
  const line = (shown: string) => `${run('See ')}<w:hyperlink w:anchor="top">${run('page ')}${field('PAGEREF top \\h', run(shown))}${run(' again')}</w:hyperlink>`;
  const body = (await zip.file('word/document.xml')!.async('string'))
    .replace(run('First line'), `${run('First line')}${hiddenWords ? hidden('words '.repeat(hiddenWords)) : ''}`)
    .replace(run('Second line about cats'), hiddenWords ? field('TOC \\h', line('9')) : line('1'))
    .replace(run('Kept '), `<w:bookmarkStart w:id="20" w:name="top"/>${run('Kept ')}<w:bookmarkEnd w:id="20"/>`);
  zip.file('word/document.xml', body);
  return zip.generateAsync({ type: 'uint8array' });
}

test('a page number in a link that Find showed is where it was for the new worker, and what was typed behind it stays', async () => {
  const editor = await openEditor(await withPageReference());
  await editor.send('insertText', { text: 'BEFORE ' });
  await editor.send('select', await shownByFind(editor, 'page 1'));
  expect([editor.selection().anchor.offset, editor.selection().focus.offset]).toEqual([4, 10]);
  await editor.send('formatSelection', { selection: editor.selection(), delta: { bold: true } });
  await editor.caret('Last line');
  await editor.send('insertText', { text: ' AFTER' });
  const before = await contents(editor);
  expect(await editor.kill()).toBe('recovered');
  expect([editor.leftOut, sameAs(before, await contents(editor))]).toEqual([[], 'same']);
}, 30_000);

test('what was typed over a page number in a link stays when the next worker shows another number there', async () => {
  const editor = await openEditor(await withPageReference(4_000));
  await editor.send('refreshPageNumbers');
  expect(editor.engine().searchText('page 1', { caseSensitive: true })).toHaveLength(1);
  await editor.send('select', await shownByFind(editor, 'page 1'));
  await editor.send('insertText', { text: 'X', selection: editor.selection() });
  await editor.send('setRenderEnvironment', { themeColors: {}, showHiddenText: true });
  const typed = editor.text();
  expect(typed).toContain('\nX again\n');
  expect(await editor.kill()).toBe('recovered');
  expect(editor.text() === typed).toBe(true);
  expect([editor.leftOut, editor.failures]).toEqual([[], []]);
}, 30_000);

/** Closes Find and types, and loses the worker before it answers either. */
async function closedUnanswered(editor: Editor, shown: Awaited<ReturnType<typeof shownByFind>>) {
  editor.faults.ends = { at: 'select', times: 1 };
  act(() => { editor.press('select', shown); editor.press('insertText', { text: 'X' }); });
  await waitFor(() => expect(editor.phases.at(-1)).toBe('recovered'), { timeout: 10_000 });
  await editor.session.flush();
}

test('a page number in a link that Find showed is typed over, and not what was selected before, when the worker is lost before it answers', async () => {
  const editor = await openEditor(await withPageReference());
  await editor.select('First');
  await closedUnanswered(editor, await shownByFind(editor, 'page 1'));
  expect(editor.text()).toContain('First line\nSee X again\n');
  expect([editor.leftOut, editor.failures]).toEqual([[], []]);
}, 30_000);

test('what was typed on words of Find that are gone when the worker is lost is told, and goes to no other place', async () => {
  const editor = await openEditor(sample);
  await editor.select('First');
  const shown = await shownByFind(editor, 'cats');
  await edits(editor, [{ op: 'replaceText', target: span(editor, 'cats'), text: 'dogs' }]);
  await closedUnanswered(editor, shown);
  await waitFor(() => expect(editor.leftOut).toEqual([['X', false]]), { timeout: 5_000 });
  expect(editor.text()).toContain('First line\nSecond line about dogs\n');
  expect(editor.failures).toEqual([]);
}, 30_000);

test('words of Find that are gone leave what was selected before untouched', async () => {
  const editor = await openEditor(sample);
  await COMMANDS['typing on beside what was selected, where the words Find showed are gone']!(editor);
  expect(editor.text()).toContain('FirstX line\nSecond line about dogs\n');
}, 30_000);

/** When the worker is lost: with the letter answered, before the letter is sent, and with Find's words on their way. */
const closings: Record<string, (editor: Editor, letter: () => unknown, close: () => unknown) => Promise<unknown>> = {
  'while the worker restarts': async (editor, letter, close) => { letter(); await editor.session.flush(); await editor.killAnd(close); },
  'behind a letter typed while the worker restarts': (editor, letter, close) => editor.killAnd(() => { letter(); close(); }),
  'right before the worker is lost': async (editor, letter, close) => {
    letter(); await editor.session.flush();
    editor.faults.ends = { at: 'select', times: 1 };
    act(() => { close(); });
    await waitFor(() => expect(editor.phases.at(-1)).toBe('recovered'), { timeout: 10_000 });
    await editor.session.flush(); },
};
for (const [name, course] of Object.entries(closings)) test(`the words Find showed are typed over when it is closed ${name}`, async () => {
  const editor = await openEditor(sample);
  const shown = await shownByFind(editor, 'cats');
  await editor.caret('Second');
  await course(editor, () => editor.press('insertText', { text: 's' }), () => { editor.press('select', shown); editor.press('insertText', { text: 'dogs' }); });
  expect(editor.text()).toContain('Seconds line about dogs\n');
  expect([editor.leftOut, editor.failures, editor.phases]).toEqual([[], [], ['recovering', 'recovered']]);
}, 30_000);

const firstCells = (editor: Editor) => editor.tables()[0]!.rows.map(({ cells }) => editor.engine().paragraphs(cells[0]!.story).map(({ text }) => text).join());
const indent = (editor: Editor) => {
  const { tblPr } = editor.tables()[0]!;
  return ((tblPr?._originalFormatting as Record<string, unknown> | undefined)?.indent as { value?: number } | undefined)?.value ?? null;
};
for (const done of [false, true]) test(`a sorted table and a new indent are made once when the worker is lost ${done ? 'with the answer' : 'before it does them'}`, async () => {
  for (const [payload, read, made] of [
    [SORT, firstCells, ['Two rows', 'Three rows', 'One']],
    [{ op: 'patch', patch: { indent: 720 } }, indent, 720],
  ] as [Record<string, unknown>, (editor: Editor) => unknown, unknown][]) {
    const editor = await openEditor(sample);
    await threeRows(editor);
    const before = read(editor);
    expect(before).not.toEqual(made);
    await new Promise(resolve => setTimeout(resolve, 600));
    editor.faults.ends = { at: 'setTableProperties', times: 1, done };
    await editor.send('setTableProperties', payload);
    expect([editor.phases.at(-1), editor.answersLost(), editor.leftOut]).toEqual(['recovered', Number(done), []]);
    expect(read(editor)).toEqual(made);
    // One step takes it back whole, and one brings it back.
    await editor.send('undo');
    expect(read(editor)).toEqual(before);
    await editor.send('redo');
    expect(read(editor)).toEqual(made);
  }
}, 60_000);

test('a click goes where it went, though the lines stand elsewhere when the new worker opens', async () => {
  const shown = { themeColors: {}, showHiddenText: true };
  const editor = await openEditor(sample);
  await editor.send('insertText', { text: 'BEFORE ' });
  const { rects: [line] } = editor.object('text', editor.line('Shown words').paraId);
  await editor.send('selectPoint', { ...click(editor, line!), x: line!.x + 20 });
  await editor.send('insertText', { text: 'X', selection: editor.selection() });
  await editor.send('navigate', { unit: 'line', direction: 'down', extend: false, goalX: line!.x + 20 });
  await editor.send('insertText', { text: 'Y', selection: editor.selection() });
  await editor.send('setRenderEnvironment', shown);
  const before = await contents(editor);
  expect(await editor.kill()).toBe('recovered');
  expect(sameAs(before, await contents(editor))).toBe('same');
  expect(editor.leftOut).toEqual([]);
}, 30_000);

test('a click in the header goes where it went, though hidden text is shown when the new worker opens', async () => {
  const editor = await openEditor(sample);
  await COMMANDS['a click in the header']!(editor);
  await editor.send('setRenderEnvironment', { themeColors: {}, showHiddenText: true });
  const before = await contents(editor);
  expect(await editor.kill()).toBe('recovered');
  expect(sameAs(before, await contents(editor))).toBe('same');
  expect(editor.leftOut).toEqual([]);
}, 30_000);

test('undo and redo after a recovery take back and bring back what the person did last', async () => {
  const editor = await openEditor(sample);
  await editor.send('insertText', { text: 'BEFORE ' });
  await COMMANDS['a link']!(editor);
  const linked = editor.engine().geometryReader.storySegments('body');
  expect(await editor.kill()).toBe('recovered');
  await editor.send('undo');
  expect(editor.engine().geometryReader.storySegments('body').some(segment => segment.attributes.hyperlink)).toBe(false);
  expect(editor.text()).toContain('BEFORE First line');
  await editor.send('undo');
  expect(editor.text()).not.toContain('BEFORE');
  await editor.send('redo');
  await editor.send('redo');
  expect(editor.engine().geometryReader.storySegments('body').map(({ attributes }) => attributes)).toEqual(linked.map(({ attributes }) => attributes));
}, 30_000);

test('an undo of what was typed across a checkpoint is told, as it takes back less now', async () => {
  const editor = await openEditor(sample);
  await editor.caret('Last line');
  await editor.typeToCheckpoint(7_000);
  await editor.send('insertText', { text: 'XYZ' }, 7_001);
  await editor.send('undo');
  expect(editor.text()).not.toContain('....');
  expect(await editor.kill()).toBe('recovered');
  expect(editor.text()).toContain('....XYZ');
  expect(editor.leftOut).toEqual([['', true]]);
}, 30_000);

// A letter that joins an undo step from before the checkpoint begins one of its own in the new worker; those behind it are the same.
const across: Record<string, [steps: readonly string[], told: boolean]> = {
  'the word behind it': [['undo'], false],
  'the word behind it, and brought back': [['undo', 'redo'], false],
  'the word behind it, then another typed and taken back': [['undo', 'C', 'undo'], false],
  'the word behind it, then another typed over it': [['undo', 'C'], false],
  'both': [['undo', 'undo'], true],
};
for (const [name, [steps, told]] of Object.entries(across)) test(`after typing across a checkpoint, an undo of ${name} is ${told ? 'told' : 'played again'}`, async () => {
  const editor = await openEditor(sample);
  await editor.caret('Last line');
  await editor.typeToCheckpoint(7_000);
  await editor.send('insertText', { text: 'A' }, 7_001);
  await editor.send('insertText', { text: 'B' }, 9_000);
  let time = 11_000;
  for (const step of steps) await (step === 'C' ? editor.send('insertText', { text: 'C' }, time += 2_000) : editor.send(step));
  const before = await contents(editor);
  expect(await editor.kill()).toBe('recovered');
  expect(editor.leftOut).toEqual(told ? [['', true]] : []);
  if (told) expect(editor.text()).toMatch(/\.A$/);
  else expect(sameAs(before, await contents(editor))).toBe('same');
}, 30_000);

test('a save in front of a refused command is played again with the next one, here a new table row', async () => {
  const editor = await openEditor(sample);
  await editor.caret('First line');
  await editor.send('paragraphBreak');
  await editor.caret('Two', cellStory(editor, 'Two').story);
  await editor.save();
  expect((await editor.session.submit('insertPageBreak', {}, { fence: true }).ack).status).toBe('refused');
  await editor.send('navigateCell', { direction: 'forward', extend: false, createLastRow: true });
  await editor.send('insertText', { text: 'New row', selection: editor.selection() });
  const before = await contents(editor);
  expect(await editor.kill()).toBe('recovered');
  expect([editor.leftOut, editor.savesReplayed()]).toEqual([[], 1]);
  expect(sameAs(before, await contents(editor))).toBe('same');
}, 30_000);

test('a save that the checkpoint holds is not played again', async () => {
  const editor = await openEditor(sample);
  await editor.caret('First line');
  await editor.send('paragraphBreak');
  await editor.save();
  await editor.typeToCheckpoint();
  await editor.send('insertText', { text: ' AFTER', selection: editor.selection() });
  const before = await contents(editor);
  expect(await editor.kill()).toBe('recovered');
  expect([editor.leftOut, editor.savesReplayed()]).toEqual([[], 0]);
  expect(sameAs(before, await contents(editor))).toBe('same');
}, 30_000);

test('undo steps are the same again for commands without a time of their own', async () => {
  const editor = await openEditor(sample);
  await editor.caret('First line');
  await editor.send('insertText', { text: ' one' }, 1_000);
  await new Promise(resolve => setTimeout(resolve, 700));
  await editor.select('one');
  await editor.send('formatSelection', { delta: { bold: true } });
  await editor.send('undo');
  expect(editor.text()).toContain('First line one');
  const before = await contents(editor);
  expect(await editor.kill()).toBe('recovered');
  expect(sameAs(before, await contents(editor))).toBe('same');
  expect(editor.leftOut).toEqual([]);
  await editor.send('undo');
  expect(editor.text()).not.toContain(' one');
}, 30_000);

for (const checkpointed of [false, true]) for (const undone of [0, 1, 2]) test(`Delete held over two line ends and ${undone} undone: the next worker has the same steps${checkpointed ? ', after a checkpoint' : ''}`, async () => {
  const editor = await openEditor(sample);
  if (checkpointed) {
    await reachCheckpoint(editor);
    await new Promise(resolve => setTimeout(resolve, 600));
  }
  await editor.caret('First line');
  const texts = [editor.text()];
  for (let press = 0; press < 'Second line about cats'.length + 2; press += 1) {
    await editor.send('deleteForward', {}, 300_000 + press * 33);
    if (press === 'Second line about cats'.length) texts.unshift(editor.text());
  }
  texts.unshift(editor.text());
  expect(texts.map(text => text.split('\n').slice(0, 2))).toEqual([['First lineNoted', 'Kept added'], ['First line', 'Noted'], ['First line', 'Second line about cats']]);
  const undo = async (step: number) => {
    await editor.send('undo');
    expect(editor.text()).toBe(texts[step]!);
  };
  for (let step = 1; step <= undone; step += 1) await undo(step);
  const before = await contents(editor);
  expect(await editor.kill()).toBe('recovered');
  expect(sameAs(before, await contents(editor))).toBe('same');
  expect(editor.leftOut).toEqual([]);
  for (let step = undone + 1; step <= 2; step += 1) await undo(step);
}, 30_000);

test('a click that lands elsewhere is put where it was, and one that cannot be is told', async () => {
  for (const strays of [undefined, 'selectPoint']) {
    const editor = await openEditor(sample, { strays });
    await editor.send('insertText', { text: 'BEFORE ' });
    await COMMANDS['a click in the header']!(editor);
    await editor.send('setRenderEnvironment', { themeColors: {}, showHiddenText: true });
    await editor.caret('Last line');
    await editor.send('insertText', { text: ' AFTER' });
    const before = await contents(editor);
    expect(await editor.kill()).toBe('recovered');
    expect(editor.text()).toContain('BEFORE First line');
    if (strays) expect([editor.text().includes('AFTER'), editor.leftOut]).toEqual([false, [['Z AFTER', false]]]);
    else expect([sameAs(before, await contents(editor)), editor.leftOut]).toEqual(['same', []]);
  }
}, 30_000);

test('an undo that can no longer be played is told', async () => {
  const editor = await openEditor(sample);
  await reachCheckpoint(editor);
  await editor.send('undo');
  expect(editor.text()).not.toContain('....');
  expect(await editor.kill()).toBe('recovered');
  expect(editor.text()).toContain('....');
  expect(editor.leftOut).toEqual([['', true]]);
}, 30_000);

test('a command that can no longer be played is left out with what was sent behind it, and the text of both is given back', async () => {
  const editor = await openEditor(sample, { refuses: 'paragraphBreak' });
  await editor.send('insertText', { text: 'BEFORE ' });
  await editor.caret('First line');
  await editor.send('paragraphBreak');
  await editor.send('insertText', { text: 'Fresh', selection: editor.selection() });
  await editor.send('addComment', { ranges: [editor.range('cats')], author: 'Ben', date: '2026-02-01', body: 'Why?', expectVersion: editor.version() });
  await editor.caret('Last line');
  await editor.send('insertText', { text: ' AFTER', selection: editor.selection() });
  expect(await editor.kill()).toBe('recovered');
  expect(editor.text()).toContain('BEFORE First line\nSecond');
  expect(editor.text().endsWith('Last line')).toBe(true);
  expect(editor.engine().listComments().map(comment => comment.body)).not.toContain('Why?');
  expect(editor.leftOut).toEqual([['\nFresh AFTER', true]]);
  await editor.caret('Last line');
  await editor.send('insertText', { text: '!', selection: editor.selection() });
  await editor.typeToCheckpoint();
  expect(await editor.kill()).toBe('recovered');
  expect(editor.text()).toContain('Last line!');
  expect(editor.leftOut).toHaveLength(1);
}, 30_000);

for (const [kind, payload, held] of [
  ['addComment', (editor: Editor) => ({ ranges: [editor.range('cats')], author: 'Ben', date: '2026-02-01', body: 'Why?', expectVersion: editor.version() }),
    (editor: Editor) => editor.engine().listComments().some(comment => comment.body === 'Why?')],
  ['applyEdits', (editor: Editor) => ({ request: { expectVersion: editor.version(), steps: [{ op: 'replaceText', target: span(editor, 'cats'), text: 'dogs' }] } }),
    (editor: Editor) => editor.text().includes('dogs')],
] as const) {
  for (const times of [1, 2]) {
    test(`${kind} that ends ${times} worker${times > 1 ? 's' : ''} is ${times > 1 ? 'left out' : 'played again'}`, async () => {
      const editor = await openEditor(sample, { ends: { at: kind, times } });
      await editor.send('insertText', { text: 'BEFORE ' });
      const ticket = editor.session.submit(kind as 'insertText', payload(editor) as never, { fence: true });
      const outcome = await ticket.ack;
      expect(outcome.status).toBe(times > 1 ? 'refused' : 'applied');
      await waitFor(() => expect(editor.phases.at(-1)).toBe('recovered'));
      expect(held(editor)).toBe(times === 1);
      expect(editor.text()).toContain('BEFORE First line');
      expect(editor.leftOut).toEqual(times > 1 ? [['', true]] : []);
      expect(editor.failures).toEqual([]);
    }, 30_000);
  }
}

/** Types across a checkpoint and takes all of it back, which cannot be played again, then types in another line. */
async function undoneAcross(editor: Editor, marked?: string) {
  await editor.caret('Last line');
  await editor.typeToCheckpoint(7_000);
  await editor.send('insertText', { text: 'XYZ' }, 7_001);
  if (marked) await editor.select(marked);
  await editor.send('undo');
  await editor.caret('First line');
  await editor.send('insertText', { text: ' bbb' }, 9_000);
}
const meanwhile: Record<string, [press: (editor: Editor) => void, typed: string, marked?: string]> = {
  'a word': [editor => { for (const text of 'ccc') editor.press('insertText', { text }); }, ' bbbccc'],
  'a word, with another one marked before': [editor => { editor.press('insertText', { text: 'ccc' }); }, ' bbbccc', 'cats'],
  'Backspace': [editor => { editor.press('deleteBackward'); }, ' bbb', 'cats'],
  'Delete': [editor => { editor.press('deleteForward'); }, ' bbb', 'cats'],
  'a new line and a word': [editor => { editor.press('paragraphBreak'); editor.press('insertText', { text: 'ccc' }); }, ' bbb\nccc'],
  'an arrow key and a word': [editor => { editor.press('navigate', { unit: 'line', direction: 'down', extend: false }); editor.press('insertText', { text: 'ccc' }); }, ' bbbccc'],
  'a word on its way, an arrow key and another': [editor => {
    editor.press('insertText', { text: 'c' }); editor.press('navigate', { unit: 'line', direction: 'up', extend: false }); editor.press('insertText', { text: 'dd' }); }, ' bbbcdd'],
};
for (const [name, [press, typed, marked]] of Object.entries(meanwhile)) test(`when something is left out, ${name} typed while the worker restarts is given back and goes nowhere`, async () => {
  const [untouched, editor] = [await openEditor(sample), await openEditor(sample)];
  for (const each of [untouched, editor]) await undoneAcross(each, marked);
  await untouched.killAnd(() => {});
  await editor.killAnd(() => press(editor));
  expect(editor.leftOut).toEqual([[typed, true]]);
  expect(editor.text()).toBe(untouched.text());
  // The restart is over: what is typed now stands where the caret is shown.
  await editor.caret('First line');
  await editor.press('insertText', { text: ' later' }).ack;
  expect(editor.text()).toContain('First line later');
  expect(editor.leftOut).toHaveLength(1);
}, 30_000);

test('a letter on its way when the worker is lost is given back with all that was typed behind it', async () => {
  const editor = await openEditor(sample);
  await undoneAcross(editor);
  editor.press('insertText', { text: 'a' });
  await editor.killAnd(() => {
    for (const text of 'bc') editor.press('insertText', { text });
    editor.press('navigate', { unit: 'line', direction: 'down', extend: false });
    for (const text of 'de') editor.press('insertText', { text });
  });
  expect(editor.leftOut).toEqual([[' bbbabcde', true]]);
}, 30_000);

test('what is typed before the page without it is shown is given back too', async () => {
  const editor = await openEditor(sample);
  await undoneAcross(editor);
  editor.faults.blank = true;
  await editor.killAnd(() => {});
  const before = editor.text();
  expect((await editor.press('insertText', { text: 'ccc' }).ack).status).toBe('cancelled');
  expect(editor.text()).toBe(before);
  editor.faults.blank = false;
  editor.binding().presentation.invalidate();
  await waitFor(() => expect(editor.leftOut).toEqual([[' bbbccc', true]]), { timeout: 3_000 });
  await editor.caret('First line');
  expect((await editor.press('insertText', { text: ' later' }).ack).status).toBe('applied');
}, 30_000);

test('a composition that a restart cut into gives its text back itself, and nothing of it stays', async () => {
  const editor = await openEditor(sample);
  await undoneAcross(editor);
  let ended: ReturnType<typeof endComposition> | undefined;
  await editor.killAnd(() => {
    const { admission } = editor.binding();
    ended = endComposition(admission, updateComposition(beginComposition(admission, 1, 20_000), 'ni', admission, 20_001), 'nihao', 20_002);
  });
  expect(ended?.status === 'committed' && (await ended.ticket.ack).status).toBe('cancelled');
  expect(ended?.state.recoverableText).toBe('nihao');
  expect([editor.text().includes('ni'), editor.leftOut]).toEqual([false, [[' bbb', true]]]);
}, 30_000);

test('a composition that ends after the restart, and what was typed behind it, stand nowhere either', async () => {
  const editor = await openEditor(sample);
  await undoneAcross(editor);
  const { admission } = editor.binding();
  let composing!: ReturnType<typeof beginComposition>;
  await editor.killAnd(() => {
    composing = beginComposition(admission, 1, 20_000);
    expect(admitInputIntents(admission, [{ kind: 'insertText', payload: { text: 'ccc' } }], { source: 'typing' })[0]?.status).toBe('held');
  });
  expect(editor.leftOut).toEqual([[' bbb', true]]);
  const before = editor.text();
  const ended = endComposition(admission, composing, 'nihao', 20_002);
  expect(ended.status === 'committed' && (await ended.ticket.ack).status).toBe('cancelled');
  await waitFor(() => expect(editor.leftOut).toEqual([[' bbb', true], ['ccc', false]]));
  expect(editor.text()).toBe(before);
}, 30_000);

test('an arrow key that waits for the new page takes the text behind it to no other place', async () => {
  const editor = await openEditor(sample);
  await undoneAcross(editor);
  editor.faults.blank = true;
  editor.faults.replaying = worker => {
    if (worker < 3) return;
    editor.faults.replaying = undefined;
    editor.press('navigate', { unit: 'line', direction: 'down', extend: false });
    editor.press('insertText', { text: 'ccc' });
  };
  await editor.killAnd(() => {});
  const before = editor.text();
  editor.faults.blank = false;
  editor.binding().presentation.invalidate();
  await waitFor(() => expect(editor.leftOut.map(([typed]) => typed).join('')).toBe(' bbbccc'), { timeout: 3_000 });
  expect(editor.text()).toBe(before);
}, 30_000);

/** Pastes what the clipboard holds once `read` is called, asking as the editor does whether the worker is still the same. */
function paste(editor: Editor, formatted = false) {
  const { admission, viewStore } = editor.binding();
  const { incarnation } = viewStore.getSnapshot().identity;
  let read!: () => void;
  const clipboard = new Promise<void>(resolve => { read = resolve; });
  admitDeferredPaste(admission, { isCurrent: () => !viewStore.getRecovering?.() && viewStore.getSnapshot().identity.incarnation === incarnation, async resolve(queued) {
    await clipboard;
    if (!queued.isCurrent()) return [];
    if (!formatted) return [{ kind: 'insertText', payload: { text: 'pasted' } }];
    queued.pasteFragment({ paragraphs: [{ text: 'pasted', runs: [{ text: 'pasted' }] }] } as unknown as Parameters<typeof queued.pasteFragment>[0], () => {});
    return [];
  } });
  return read;
}
for (const formatted of [false, true]) test(`a paste ${formatted ? 'with its formatting ' : ''}that waits for the clipboard until the new page is shown is not pasted, and what is typed on that page is`, async () => {
  const editor = await openEditor(sample);
  await undoneAcross(editor);
  editor.faults.blank = true;
  let read = () => {};
  editor.faults.replaying = worker => {
    if (worker < 3) return;
    editor.faults.replaying = undefined;
    read = paste(editor, formatted);
  };
  await editor.killAnd(() => {});
  editor.faults.blank = false;
  editor.binding().presentation.invalidate();
  await waitFor(() => expect(editor.leftOut).toEqual([[' bbb', true]]), { timeout: 3_000 });
  const typed = [editor.press('insertText', { text: 'ccc' }), editor.press('navigate', { unit: 'line', direction: 'up', extend: false }), editor.press('insertText', { text: 'ddd' })];
  read();
  expect(await Promise.all(typed.map(async ({ ack }) => (await ack).status))).toEqual(['applied', 'noop', 'applied']);
  await waitFor(() => expect(editor.leftOut).toEqual([[' bbb', true], ['', true]]));
  expect(['ccc', 'ddd', 'pasted'].map(text => editor.text().includes(text))).toEqual([true, true, false]);
}, 30_000);

test('no restart, no notice: text behind a refused command is dropped as ever', async () => {
  const editor = await openEditor(sample);
  await editor.caret('Two', cellStory(editor, 'Two').story);
  const refused = editor.press('insertPageBreak');
  editor.press('navigate', { unit: 'line', direction: 'down', extend: false });
  const behind = editor.press('insertText', { text: 'ccc' });
  expect([(await refused.ack).status, (await behind.ack).status]).toEqual(['refused', 'cancelled']);
  await new Promise(resolve => setTimeout(resolve, 50));
  expect(editor.leftOut).toEqual([]);
}, 30_000);

test('what one restart left out is told although the next one fails', async () => {
  const editor = await openEditor(sample);
  await undoneAcross(editor);
  editor.faults.blank = true;
  expect(await editor.kill()).toBe('recovered');
  expect(editor.leftOut).toEqual([]);
  expect(await editor.kill()).toBe('failed');
  expect(editor.leftOut).toEqual([[' bbb', true]]);
}, 30_000);

test('when nothing is left out, what is typed while the worker restarts stands where it was typed', async () => {
  const editor = await openEditor(sample);
  await editor.caret('Second line about cats');
  await editor.send('insertText', { text: ' and' }, 1_000);
  await editor.killAnd(() => { for (const text of ' dogs') editor.press('insertText', { text }); });
  expect(editor.text()).toContain('Second line about cats and dogs');
  expect(editor.leftOut).toEqual([]);
}, 30_000);

test('how the document is shown is still set while the worker restarts and something is left out', async () => {
  const editor = await openEditor(sample);
  await undoneAcross(editor);
  let set: Promise<{ status: string }> | undefined;
  await editor.killAnd(() => { set = editor.press('setRenderEnvironment', { themeColors: {}, showHiddenText: true }).ack; });
  expect((await set!).status).toBe('noop');
}, 30_000);

test('an accepted command that ends the new workers is left out with what was sent behind it', async () => {
  const editor = await openEditor(sample);
  await editor.send('insertText', { text: 'BEFORE ' });
  await COMMANDS['a link']!(editor);
  await editor.caret('Last line');
  await editor.send('insertText', { text: ' AFTER' });
  editor.faults.ends = { at: 'setHyperlink', times: 2 };
  expect(await editor.kill()).toBe('recovered');
  expect(editor.text()).toContain('BEFORE First line');
  expect(editor.text().endsWith('Last line')).toBe(true);
  expect(editor.leftOut).toEqual([[' AFTER', true]]);
}, 30_000);

test('what was sent for the last version behind a command that ends the workers is still played', async () => {
  const editor = await openEditor(sample, { ends: { at: 'addComment', times: 2 } });
  await editor.send('insertText', { text: 'BEFORE ' });
  const expectVersion = editor.version();
  const comment = editor.session.submit('addComment', { ranges: [editor.range('cats')], author: 'Ben', date: '2026-02-01', body: 'Why?', expectVersion }, { fence: true });
  const page = editor.session.submit('setSectionProperties', { section: 'final', patch: { pageWidth: 11000 }, expectVersion }, { fence: true });
  expect([(await comment.ack).status, (await page.ack).status]).toEqual(['refused', 'applied']);
  expect(editor.engine().sectionProperties([]).sections[0]!.properties).toMatchObject({ pageWidth: 11000 });
}, 30_000);

test('a step sent for an older version and never answered is refused as it would have been', async () => {
  const editor = await openEditor(sample, { ends: { at: 'applyEdits', times: 1 } });
  const read = editor.version();
  await editor.send('insertText', { text: 'BEFORE ' });
  const steps = [{ op: 'replaceText', target: span(editor, 'cats'), text: 'dogs' }];
  const outcome = await editor.session.submit('applyEdits', { request: { expectVersion: read, steps } } as never, { fence: true }).ack;
  expect(outcome).toMatchObject({ status: 'refused', reason: 'stale-version' });
  expect(editor.leftOut).toEqual([]);
  expect(editor.text()).toContain('BEFORE First line\nSecond line about cats');
}, 30_000);

test('a worker may be lost again after a checkpoint of its own, three times in ten minutes', async () => {
  const editor = await openEditor(sample);
  for (let lost = 1; lost <= 3; lost += 1) {
    await editor.caret('Last line');
    await editor.send('insertText', { text: `<${lost}>` });
    expect(await editor.kill()).toBe('recovered');
    expect(editor.text()).toContain(`<${lost}>`);
    await editor.typeToCheckpoint();
  }
  expect(await editor.kill()).toBe('failed');
  expect(editor.failures).toEqual(['Document worker failed: Worker stopped']);
}, 60_000);

/** A course of random commands, the same for the same seed. Every third one makes a checkpoint first. */
async function playCourse(editor: Editor, seed: number): Promise<string[]> {
  const checkpointed = seed % 3 === 0;
  if (checkpointed) await reachCheckpoint(editor);
  let state = seed;
  const next = (below: number) => { state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff; return Math.floor(state / 65536) % below; };
  // What an undo takes back from before a checkpoint is not there again: a row of its own.
  const names = Object.keys(COMMANDS).filter(name => !checkpointed || !name.includes('undo'));
  const played: string[] = [];
  for (let step = 0, steps = 4 + next(9); step < steps; step += 1) {
    const name = next(3) ? names[next(names.length)]! : 'typing';
    try {
      if (name === 'typing') {
        const lines = editor.engine().paragraphs('body').filter(paragraph => paragraph.text.trim());
        const { text } = lines[next(lines.length)]!;
        await editor.caret(text.slice(0, 1 + next(text.length)));
        for (const letter of ['a', 'bc', ' d'].slice(0, 1 + next(3))) await editor.send('insertText', { text: letter, selection: editor.selection() });
        if (!next(4)) await editor.send('paragraphBreak', { selection: editor.selection() });
        if (!next(4)) await editor.send('deleteBackward', { selection: editor.selection() });
      } else await COMMANDS[name]!(editor);
      played.push(name);
    } catch (error) { played.push(`${name}: ${(error as Error).message}`); }
  }
  return played;
}

/** `DOCX_RECOVERY_COURSES=1-500` plays more of them. */
const [from, to] = (process.env.DOCX_RECOVERY_COURSES ?? '1-12').split('-').map(Number) as [number, number];
for (let seed = from; seed <= to; seed += 1) {
  test(`random course ${seed}: a worker lost anywhere leaves the document of one that was not`, async () => {
    const whole = await openEditor(sample);
    const played = await playCourse(whole, seed);
    expect([played, whole.phases], 'the worker that is not to be lost').toEqual([played, []]);
    const last = whole.session.state.throughSeq;
    const first = seed % 3 === 0 ? 130 : 1;
    const at = first + (seed * 7919) % (last - first + 1);
    const lost = await openEditor(sample, { ends: { at, times: 1 } }, whole.lineage);
    expect([at, await playCourse(lost, seed)]).toEqual([at, played]);
    expect(lost.phases.filter(phase => phase !== 'diverged')).toEqual(['recovering', 'recovered']);
    // A command that ends the worker right behind a save has no answer that tells of it: the next save marks the paragraph ids, and what
    // is made until then bears a lower count.
    const uncounted = whole.savedBehind.includes(at - 1) ? (text: string) => text.replace(/(rIdPart\d+x)\d+/g, '$1').replace(/"sticky":\[[\d,]*\]/g, '""') : (text: string) => text;
    for (const editor of [whole, lost]) await editor.save();
    const [before, after] = [uncounted(await contents(whole)), uncounted(await contents(lost))];
    expect([at, played, sameAs(before, after)]).toEqual([at, played, 'same']);
    expect(lost.leftOut).toEqual([]);
  }, 60_000);
}
