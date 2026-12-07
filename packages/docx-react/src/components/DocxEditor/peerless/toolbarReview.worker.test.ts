import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '@betteroffice/docx/docx/rezip/parts';
import { preloadOpcWasm } from '@betteroffice/docx/wasm/opc';
import { residentWorkerFactory } from '@betteroffice/docx/yrs/__fixtures__/residentWorker';
import { preloadEditWasm } from '@betteroffice/docx/yrs/wasm/index';
import {
  createDocxCommandConnection, createDocxWorkerEditSession, discardCommandPresentation, DocxSourceWorkerClient,
  type DocxCommandAck, type DocxCommandEnvelope, type DocxCommandFrame,
} from '@betteroffice/docx/worker';
import { createPeerlessCommandBinding } from './commandBinding';
import { createEchoPainter, type PeerlessEchoIntent } from './echoPainter';
import { admitInputIntents, createInputAdmission } from './inputAdmission';
import { normalizeInputEvent } from './inputEvents';
import { createPeerlessShellController } from './shellController';
import { createPeerlessViewStore } from './viewStore';

const generated = resolve(import.meta.dir, '../../../../../docx/src/wasm/generated');
let startWorker: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(generated, 'edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(generated, 'opc/ooxml_opc_bg.wasm'))));
  startWorker = await residentWorkerFactory();
}, 30_000);

function documentBytes() {
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
    ['_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
    ['word/document.xml', toBytes('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
      '<w:p><w:r><w:t>Seed</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>Target:</w:t></w:r><w:ins w:id="1" w:author="Ada"><w:r><w:t>First</w:t></w:r></w:ins></w:p>' +
      '<w:p><w:ins w:id="2" w:author="Bea"><w:r><w:t>Second</w:t></w:r></w:ins></w:p>' +
      '<w:sectPr/></w:body></w:document>')],
  ])));
}

test.each([
  ['reviewAccept', 'acceptRevision', 'Target:First'],
  ['reviewReject', 'rejectRevision', 'Target:'],
] as const)('%s keeps typing that reaches the worker during the explicit revision lookup', async (command, kind, targetText) => {
  const worker = startWorker(9311);
  const client = new DocxSourceWorkerClient(worker);
  try {
    const source = documentBytes();
    await client.openSource({ bytes: source });
    const engine = worker.sessions[0]!;
    const at = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 4 };
    const connection = await createDocxCommandConnection(client, {
      session: 'explicit-review', incarnation: 1, epoch: 1, readOnly: false, selection: { anchor: at, focus: at },
      fonts: [new Uint8Array(readFileSync(resolve(import.meta.dir, '../../../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf')))],
      layoutInput: JSON.stringify({ bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
        measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' }, fontChains: { 'liberation sans|0|0': [0] } }, renderEnv: {} }),
      layoutWithRegions: true, layoutRevision: 1, extras: '{}',
    });
    const { initial } = connection;
    const sent: DocxCommandEnvelope[] = [];
    const typedInWorker = Promise.withResolvers<DocxCommandAck>();
    const releaseTypingAck = Promise.withResolvers<void>();
    const edit = connection.client.call.edit;
    connection.client.call.edit = async (envelope) => {
      sent.push(envelope);
      const ack = await edit(envelope);
      if (envelope.kind === 'insertText') {
        typedInWorker.resolve(ack);
        await releaseTypingAck.promise;
      }
      return ack;
    };
    const present = (frame: DocxCommandFrame) => { discardCommandPresentation(frame); return true; };
    const echo = { paint() {}, drop() {}, present };
    const session = createDocxWorkerEditSession<Uint8Array, PeerlessEchoIntent>({ source, connection, echo,
      maxRecoveryAttempts: 0, recovery: { reopen: async () => { throw new Error('Unexpected reopen'); } },
    });
    const identity = { session: initial.session, incarnation: initial.incarnation, epoch: initial.epoch };
    const viewStore = createPeerlessViewStore({ identity, ...session.state, workerSelection: session.state.selection,
      anchors: null, geometry: null });
    const unsubscribe = session.subscribe(state => viewStore.acceptWorkerState(identity, state));
    const echoPainter = createEchoPainter({ canvasForPage: () => null });
    const admission = createInputAdmission({ session, viewStore, echoPainter });
    const commands = createPeerlessCommandBinding(admission);
    const reviewAdmitted = Promise.withResolvers<void>();
    const submit = commands.submit;
    commands.submit = (intent, options) => {
      const result = submit(intent, options);
      if (intent.kind === kind && result.status === 'submitted') reviewAdmitted.resolve();
      return result;
    };
    const lookupStarted = Promise.withResolvers<void>();
    const releaseLookup = Promise.withResolvers<void>();
    const read = client.documentRead.bind(client);
    const controller = createPeerlessShellController({ read, focus() {}, zoom: 1 });
    try {
      controller.attach({ session, viewStore, admission, commands, echoPainter,
        presentation: { hooks: echo, present, invalidate() {}, dispose() {} } });
      const { revisions } = await controller.ref.readRevisions();
      expect(revisions.map(revision => revision.preview).sort()).toEqual(['First', 'Second']);
      const target = revisions.find(revision => revision.preview === 'First')!;
      const survivor = revisions.find(revision => revision.preview === 'Second')!;
      const args = { revisionId: target.id };
      expect(controller.ref.commands.getState(command, args)).toMatchObject({ enabled: false, disabledReason: { code: 'revision-not-found' } });
      controller.update({ focus() {}, zoom: 1, read: async request => {
        const reply = await read(request);
        if (request.kind === 'readRevisions') {
          lookupStarted.resolve();
          await releaseLookup.promise;
        }
        return reply;
      } });
      const decision = controller.ref.commands.execute(command, args);
      expect(await Promise.race([lookupStarted.promise.then(() => 'lookup'), decision])).toBe('lookup');

      const input = normalizeInputEvent({ source: 'beforeinput', eventId: 1, inputTime: 0,
        inputType: 'insertText', data: '!', isComposing: false }, {
        composing: false, compositionId: null, lastHandledEventId: null, trailingCompositionText: null,
      });
      admitInputIntents(admission, input.intents, { source: 'typing', inputTime: 0, fence: input.fence });
      const typing = admission.getSnapshot().tail;
      expect(typing).toBeDefined();
      const typed = await typedInWorker.promise;
      expect(typed.outcomes).toEqual([expect.objectContaining({ status: 'applied' })]);
      expect(engine.paragraphs('body')[0]?.text).toBe('Seed!');
      expect(viewStore.getSnapshot().version).toBe(initial.version);
      expect(sent).toHaveLength(1);
      const typedVersion = engine.proposalEngine.version();
      expect(typedVersion).not.toBe(initial.editState?.documentVersion);

      releaseLookup.resolve();
      expect(await Promise.race([reviewAdmitted.promise.then(() => 'admitted'), decision])).toBe('admitted');
      releaseTypingAck.resolve();
      expect(await typing!.ack).toMatchObject({ status: 'applied' });
      expect(await decision).toEqual({ ok: true, status: 'executed' });
      expect(sent).toEqual([
        expect.objectContaining({ kind: 'insertText', payload: { text: '!' } }),
        expect.objectContaining({ kind, payload: { revisionId: target.id, expectVersion: typedVersion } }),
      ]);
      expect((await controller.ref.readRevisions()).revisions).toEqual([survivor]);
      expect(engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['Seed!', targetText, 'Second']);
    } finally {
      releaseLookup.resolve();
      releaseTypingAck.resolve();
      controller.dispose();
      unsubscribe();
      admission.dispose();
      echoPainter.dispose();
      viewStore.dispose();
      await session.dispose();
    }
  } finally { client.destroy(); }
}, 20_000);
