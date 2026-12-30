import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '@betteroffice/docx/docx/rezip/parts';
import { preloadOpcWasm } from '@betteroffice/docx/wasm/opc';
import { residentWorkerFactory } from '@betteroffice/docx/yrs/__fixtures__/residentWorker';
import { preloadEditWasm } from '@betteroffice/docx/yrs/wasm/index';
import { createDocxCommandConnection, createDocxWorkerEditSession, discardCommandPresentation, DocxSourceWorkerClient, type DocxCommandFrame } from '@betteroffice/docx/worker';
import type { Comment } from '@betteroffice/docx/types/content';
import { getCommentText } from '@betteroffice/docx/utils/comments';
import { createPeerlessCommandBinding } from './commandBinding';
import { createEchoPainter, type PeerlessEchoIntent } from './echoPainter';
import { createInputAdmission } from './inputAdmission';
import { createPeerlessShellController } from './shellController';
import { createPeerlessViewStore } from './viewStore';

const generated = resolve(import.meta.dir, '../../../../../docx/src/wasm/generated');
let startWorker: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(generated, 'edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(generated, 'opc/ooxml_opc_bg.wasm'))));
  startWorker = await residentWorkerFactory();
}, 30_000);

const long = `Root ${'word '.repeat(2_000)}end`;
const picture = '<w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="95250" cy="95250"/><wp:docPr id="1" name="Dot"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="Dot"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="r2"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="95250" cy="95250"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>';
/** A comment with three paragraphs, bold text, a link and a picture, a reply, and a reply with a table that holds the picture. */
function threadBytes(done: boolean) {
  const main = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const types = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
  const texts = [`<w:p w14:paraId="30000001"><w:r><w:t>${long}</w:t></w:r></w:p><w:p w14:paraId="30000002"><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r></w:p><w:p w14:paraId="30000005"><w:hyperlink r:id="r1"><w:r><w:t>a link</w:t></w:r></w:hyperlink><w:r>${picture}</w:r></w:p>`,
    '<w:p w14:paraId="30000003"><w:r><w:t>First answer</w:t></w:r></w:p>', `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r>${picture}</w:r></w:p></w:tc></w:tr></w:tbl><w:p w14:paraId="30000004"><w:r><w:t>Second answer</w:t></w:r></w:p>`];
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${types}document.main+xml"/><Override PartName="/word/comments.xml" ContentType="${types}comments+xml"/><Override PartName="/word/commentsExtended.xml" ContentType="${types}commentsExtended+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${office}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${office}/comments" Target="comments.xml"/><Relationship Id="r2" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/></Relationships>`)],
    ['word/_rels/comments.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${office}/hyperlink" Target="https://example.com/" TargetMode="External"/><Relationship Id="r2" Type="${office}/image" Target="media/dot.png"/></Relationships>`)],
    ['word/media/dot.png', Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='), char => char.charCodeAt(0))],
    ['word/comments.xml', toBytes(`<w:comments xmlns:w="${main}" xmlns:r="${office}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">${texts.map((text, id) => `<w:comment w:id="${id}" w:author="A${id}" w:date="2026-01-01T00:0${id}:00Z">${text}</w:comment>`).join('')}</w:comments>`)],
    ['word/commentsExtended.xml', toBytes(`<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="30000005" w15:done="${Number(done)}"/><w15:commentEx w15:paraId="30000003" w15:paraIdParent="30000005" w15:done="0"/><w15:commentEx w15:paraId="30000004" w15:paraIdParent="30000005" w15:done="0"/></w15:commentsEx>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${main}"><w:body><w:p>${[0, 1, 2].map(id => `<w:commentRangeStart w:id="${id}"/>`).join('')}<w:r><w:t>Target</w:t></w:r>${[0, 1, 2].map(id => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`).join('')}</w:p><w:p><w:r><w:t>Elsewhere</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`)],
  ])));
}

type Meanwhile = (engine: { insertText: (...args: never[]) => unknown; updateComment(id: string, patch: { body?: unknown; done?: boolean; date?: string }): void; paragraphs(story: string): { paraId: string }[] }, command: number) => void;

/** The editor's own way to a real worker, with the comments of the opened file on the page; `meanwhile` runs in the engine right before each comment command, as an edit of somebody else the page has not heard of, and `listed` behind each list of comments the page reads, of which the first then fails. */
async function openThread(meanwhile: Meanwhile, done = false, listed?: Meanwhile) {
  const worker = startWorker(9412);
  const client = new DocxSourceWorkerClient(worker);
  const source = threadBytes(done);
  const opened = await client.openSource({ bytes: source });
  const engine = worker.sessions[0]!;
  const at = { story: 'body', paraId: engine.paragraphs('body')[1]!.paraId, offset: 0 };
  const connection = await createDocxCommandConnection(client, {
    session: 'thread', incarnation: 1, epoch: 1, readOnly: false, selection: { anchor: at, focus: at },
    fonts: [new Uint8Array(readFileSync(resolve(import.meta.dir, '../../../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf')))],
    layoutInput: JSON.stringify({ bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
      measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' }, fontChains: { 'liberation sans|0|0': [0] } }, renderEnv: {} }),
    layoutWithRegions: true, layoutRevision: 1, extras: '{}',
  });
  const { initial } = connection;
  const sent: string[] = [];
  const { edit } = connection.client.call;
  connection.client.call.edit = async envelope => {
    if (envelope.kind.endsWith('Comment')) {
      sent.push(envelope.kind);
      meanwhile(engine as never, sent.length);
    }
    return edit(envelope);
  };
  const present = (frame: DocxCommandFrame) => { discardCommandPresentation(frame); return true; };
  const echo = { paint() {}, drop() {}, present };
  const session = createDocxWorkerEditSession<Uint8Array, PeerlessEchoIntent>({ source, connection, echo,
    maxRecoveryAttempts: 0, recovery: { reopen: async () => { throw new Error('Unexpected reopen'); } } });
  const identity = { session: initial.session, incarnation: initial.incarnation, epoch: initial.epoch };
  const viewStore = createPeerlessViewStore({ identity, ...session.state, workerSelection: session.state.selection, anchors: null, geometry: null });
  const unsubscribe = session.subscribe(state => viewStore.acceptWorkerState(identity, state));
  const echoPainter = createEchoPainter({ canvasForPage: () => null });
  const admission = createInputAdmission({ session, viewStore, echoPainter });
  let lists = 0;
  const read = (async (request: Parameters<typeof client.documentRead>[0]) => {
    if (request.kind !== 'commentLiveness' || !listed) return client.documentRead(request);
    lists += 1;
    if (lists === 1) throw new Error('Worker read was superseded');
    const answer = await client.documentRead(request);
    listed(engine as never, lists - 1);
    return answer;
  }) as typeof client.documentRead;
  const comments = async () => (await client.documentRead({ kind: 'commentLiveness', includeComments: true })).value.comments!;
  const shown: Comment[] = opened.document.package.document.comments!;
  const controller = createPeerlessShellController({ read, readAt: client.documentReadAt.bind(client), focus() {}, zoom: 1, author: 'Me', comments: () => shown });
  controller.attach({ session, viewStore, admission, commands: createPeerlessCommandBinding(admission), echoPainter,
    presentation: { hooks: echo, present, invalidate() {}, dispose() {} } });
  return { controller, admission, shown, sent, engine, ids: async () => (await comments()).map(({ id }) => id), comments,
    async close() {
      controller.dispose(); unsubscribe(); admission.dispose(); echoPainter.dispose(); viewStore.dispose();
      await session.dispose(); client.destroy();
    } };
}
const typesElsewhere: Meanwhile = engine => { engine.insertText(...([{ story: 'body', paraId: engine.paragraphs('body')[1]!.paraId, offset: 0 }, 'x'] as never[])); };

test('a thread of the opened file is deleted, resolved, opened again and answered while somebody types elsewhere', async () => {
  for (const [action, done] of [[{ kind: 'delete', id: 0 }, false], [{ kind: 'delete', id: 0 }, true], [{ kind: 'resolve', id: 0 }, false],
    [{ kind: 'reopen', id: 0 }, true], [{ kind: 'reply', id: 0, text: 'Answer' }, false], [{ kind: 'reply', id: 0, text: 'Answer' }, true]] as const) {
    const thread = await openThread((engine, command) => { if (command % 2) typesElsewhere(engine, command); }, done);
    try {
      expect(JSON.stringify(thread.shown[0])).toContain('data:image/png');
      expect(JSON.stringify(thread.shown[0])).toContain('https://example.com/');
      expect(thread.shown[2]!.blockContent?.[0]?.type).toBe('table');
      expect(await thread.controller.comment(action)).toEqual({ ok: true, status: 'executed' });
      expect(thread.sent).toHaveLength(action.kind === 'delete' ? 6 : 2);
      expect(await thread.ids()).toHaveLength(action.kind === 'delete' ? 0 : action.kind === 'reply' ? 4 : 3);
      if (action.kind === 'delete') continue;
      expect(!!(await thread.comments())[0]!.done).toBe(action.kind === 'resolve' || action.kind === 'reply' && done);
      expect(await thread.controller.comment({ kind: 'delete', id: 0 })).toEqual({ ok: true, status: 'executed' });
      expect(await thread.ids()).toEqual([]);
    } finally { await thread.close(); }
  }
}, 20_000);

test('a thread in which somebody changes the last letter of a very long comment is not decided a second time', async () => {
  const body = [{ type: 'paragraph', formatting: {}, content: [{ type: 'run', formatting: {}, content: [{ type: 'text', text: `${long.slice(0, -1)}t` }] }] }];
  for (const kind of ['delete', 'resolve'] as const) {
    const thread = await openThread((engine, command) => { if (command === 1) engine.updateComment('0', { body }); });
    try {
      expect(await thread.controller.comment({ kind, id: 0 })).toMatchObject({ ok: false, failure: { code: 'target-changed' } });
      expect(thread.sent).toHaveLength(1);
      expect(await thread.ids()).toEqual([0, 1, 2]);
    } finally { await thread.close(); }
  }
}, 20_000);

const otherPicture = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const elsewise: Record<string, (body: string) => string> = {
  picture: body => body.replace(/"src":"[^"]*"/, `"src":"${otherPicture}"`),
  link: body => body.replaceAll('https://example.com/', 'https://example.org/'),
  look: body => body.replace('"bold":true', '"italic":true'),
};

test.each(Object.entries(elsewise))('a comment whose %s somebody changes is not decided a second time', async (_part, change) => {
  for (const kind of ['delete', 'resolve'] as const) for (const known of ['from the file', 'from the worker'] as const) {
    let body = '', armed = false;
    const thread = await openThread(engine => { if (armed) { armed = false; engine.updateComment('0', { body: JSON.parse(change(body)) }); } });
    try {
      if (known === 'from the worker') expect(await thread.controller.comment({ kind: 'resolve', id: 1 })).toMatchObject({ ok: true });
      const before = (await thread.comments())[0]!, sent = thread.sent.length;
      body = JSON.stringify(before.content);
      expect(change(body)).not.toBe(body);
      armed = true;
      expect({ known, kind, ...await thread.controller.comment({ kind, id: 0 }) }).toMatchObject({ known, kind, ok: false, failure: { code: 'target-changed' } });
      expect(thread.sent).toHaveLength(sent + 1);
      const after = (await thread.comments())[0]!;
      expect(await thread.ids()).toEqual([0, 1, 2]);
      expect(getCommentText(after.content)).toBe(getCommentText(before.content));
      expect(JSON.stringify(after.content)).not.toBe(body);
      expect({ known, kind, ...await thread.controller.comment({ kind, id: 0 }) }).toEqual({ known, kind, ok: true, status: 'executed' });
    } finally { await thread.close(); }
  }
}, 20_000);

test('a thread changed long before the press is refused once, however little others pause', async () => {
  for (const change of [elsewise.picture!, (body: string) => body.replace('a link', 'another link')]) {
    const thread = await openThread(typesElsewhere);
    try {
      const [first] = await thread.comments();
      const body = change(JSON.stringify(first!.content));
      expect(body).not.toBe(JSON.stringify(first!.content));
      thread.engine.updateComment('0', { body: JSON.parse(body) });
      const press = () => thread.controller.comment({ kind: 'resolve', id: 0 });
      typesElsewhere(thread.engine as never, 0);
      expect(await press()).toMatchObject({ ok: false, failure: { code: 'target-changed' } });
      expect(thread.controller.displayComments().find(({ id }) => id === 0)!.content).toEqual(JSON.parse(body));
    } finally { await thread.close(); }
  }
}, 20_000);

test('a thread whose first comment gets another picture while its replies go keeps that comment', async () => {
  let body = '';
  const thread = await openThread((engine, command) => { if (command === 2) engine.updateComment('0', { body: JSON.parse(elsewise.picture!(body)) }); });
  try {
    body = JSON.stringify((await thread.comments())[0]!.content);
    expect(elsewise.picture!(body)).not.toBe(body);
    expect(await thread.controller.comment({ kind: 'delete', id: 0 })).toMatchObject({ ok: false, failure: { code: 'target-changed' } });
    expect(await thread.ids()).toContain(0);
  } finally { await thread.close(); }
}, 20_000);

test('a comment that somebody changes right behind the first list the page reads is not decided', async () => {
  for (const kind of ['delete', 'resolve'] as const) for (const change of [(body: string) => body.replace('Root', 'Boot'), elsewise.picture!]) {
    let body = '';
    const thread = await openThread(() => {}, false, (engine, list) => { if (list === 1) engine.updateComment('0', { body: JSON.parse(change(body)) }); });
    try {
      body = JSON.stringify((await thread.comments())[0]!.content);
      expect(change(body)).not.toBe(body);
      await new Promise<void>(done => setImmediate(done));
      expect(await thread.controller.comment({ kind, id: 0 })).toMatchObject({ ok: false, failure: { code: 'target-changed' } });
      expect((await thread.comments())[0]).toMatchObject({ id: 0, content: JSON.parse(change(body)) });
      expect((await thread.comments())[0]!.done).toBeFalsy();
    } finally { await thread.close(); }
  }
}, 20_000);

test('a comment of which somebody changes only the date is deleted', async () => {
  const thread = await openThread((engine, command) => { if (command === 1) engine.updateComment('0', { date: '2026-02-02T00:00:00Z' }); });
  try {
    expect(await thread.controller.comment({ kind: 'delete', id: 0 })).toEqual({ ok: true, status: 'executed' });
    expect(await thread.ids()).toEqual([]);
    expect(thread.sent.length).toBeGreaterThan(3);
  } finally { await thread.close(); }
}, 20_000);

test('a thread that somebody resolves, dates or anchors anew while it is deleted goes whole', async () => {
  const thread = await openThread((engine, command) => {
    if (command === 2) engine.updateComment('0', { done: true, date: '2026-02-02T00:00:00Z' });
    if (command === 3) engine.insertText(...([{ story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 3 }, 'x'] as never[]));
  });
  try {
    expect(await thread.controller.comment({ kind: 'delete', id: 0 })).toEqual({ ok: true, status: 'executed' });
    expect(await thread.ids()).toEqual([]);
    expect(thread.sent.length).toBeGreaterThan(3);
  } finally { await thread.close(); }
}, 20_000);

test('an editor that turns read-only between two tries changes nothing more', async () => {
  for (const action of [{ kind: 'delete', id: 0 }, { kind: 'resolve', id: 0 }, { kind: 'reply', id: 0, text: 'Answer' }] as const) {
    const thread: Awaited<ReturnType<typeof openThread>> = await openThread((engine, command) => {
      typesElsewhere(engine, command);
      if (command === 1) thread.admission.setReadOnly(true);
    });
    try {
      const before = await thread.comments();
      expect(await thread.controller.comment(action)).toMatchObject({ ok: false });
      expect(thread.sent).toHaveLength(1);
      expect(await thread.comments()).toEqual(before);
    } finally { await thread.close(); }
  }
  const half: Awaited<ReturnType<typeof openThread>> = await openThread((_engine, command) => { if (command === 1) half.admission.setReadOnly(true); });
  try {
    expect(await half.controller.comment({ kind: 'delete', id: 0 })).toMatchObject({ ok: false });
    expect(half.sent).toHaveLength(1);
  } finally { await half.close(); }
}, 20_000);

test('an answer refused because somebody typed elsewhere is added once', async () => {
  const thread = await openThread((engine, command) => { if (command === 1) typesElsewhere(engine, command); });
  try {
    expect(await thread.controller.comment({ kind: 'reply', id: 0, text: 'Answer' })).toEqual({ ok: true, status: 'executed' });
    expect((await thread.comments()).filter(({ parentId }) => parentId === 0)).toHaveLength(3);
    expect(thread.sent).toEqual(['addComment', 'addComment']);
  } finally { await thread.close(); }
}, 20_000);
