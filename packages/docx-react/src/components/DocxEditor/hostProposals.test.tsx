import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { LEGACY_SYNC_API_PROP } from './peerless/contracts';
import { afterAll, afterEach, beforeAll, expect, mock, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { createRef, useEffect } from 'react';
import * as comments from './hooks/useCommentLifecycle';
import { SidebarRevisionReads } from './internals/sidebarRevisionReads';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();

import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import { rezipPartsToArrayBuffer, toBytes } from '@betteroffice/docx/docx/rezip/parts';
import * as sidebarProjection from '@betteroffice/docx/layout/render';
import {
  createYrsSession,
  type DocxProposalRequest,
  type YrsRevisionInfo,
  type YrsSession,
} from '@betteroffice/docx/yrs';
import {
  DocxEditor,
  defineDocxPlugin,
  type DocxEditorBaseProps,
  type DocxEditorRef,
  type DocxPluginContext,
} from '../../index';

const { act, cleanup, render } = await import('@testing-library/react');

const FIXTURE = resolve(import.meta.dir, 'hooks/__fixtures__/probe-linked-header.docx');
const quiet = { error: console.error, warn: console.warn };
const disposers: (() => void)[] = [];

beforeAll(async () => {
  if (!window.document.fonts) {
    Object.defineProperty(window.document, 'fonts', {
      value: {
        addEventListener: () => {},
        removeEventListener: () => {},
        ready: Promise.resolve(),
      },
      configurable: true,
    });
  }
  await preloadEditWasm(
    new Uint8Array(
      readFileSync(
        resolve(import.meta.dir, '../../../../docx/src/wasm/generated/edit/docx_edit_bg.wasm')
      )
    )
  );
  console.error = () => {};
  console.warn = () => {};
}, 30_000);
afterEach(() => {
  try {
    cleanup();
  } finally {
    for (const dispose of disposers.splice(0)) dispose();
  }
});
afterAll(async () => {
  console.error = quiet.error;
  console.warn = quiet.warn;
  if (ownsDom) await GlobalRegistrator.unregister();
});

function editorLoad() {
  let ready = Promise.withResolvers<DocxEditorRef>();
  const failed = Promise.withResolvers<never>();
  return {
    onReady: (api: DocxEditorRef) => ready.resolve(api),
    onError: (error: Error) => failed.reject(error),
    async wait() {
      disposers.push(() => failed.reject(new Error('Cancelled waiting for editor readiness')));
      const api = await Promise.race([failed.promise, ready.promise]);
      ready = Promise.withResolvers<DocxEditorRef>();
      expect(api.commands.getState('save').enabled).toBe(true);
      expect(api.getEditorRef()?.getYrsSession()).toBeTruthy();
    },
  };
}

function observeSidebar() {
  type Delivery = Parameters<SidebarRevisionReads['deliver']>;
  let published: Delivery | undefined;
  let committed: sidebarProjection.TrackedChangesResult['entries'] | undefined;
  let check: (() => void) | undefined;
  let held: ((result: Delivery[1]) => void) | undefined;
  const pending: (() => void)[] = [];
  const { deliver } = SidebarRevisionReads.prototype;
  const reads = spyOn(SidebarRevisionReads.prototype, 'deliver').mockImplementation(function (
    this: SidebarRevisionReads,
    ...args: Delivery
  ) {
    const publish = () => {
      deliver.apply(this, args);
      published = args;
      check?.();
    };
    if (held) {
      pending.push(publish);
      held(args[1]);
    } else publish();
  });
  disposers.push(() => reads.mockRestore());

  const { useCommentLifecycle } = comments;
  const lifecycle = spyOn(comments, 'useCommentLifecycle').mockImplementation(
    function useObservedComments(props) {
      useCommentLifecycle(props);
      useEffect(() => {
        committed = props.trackedChanges;
        check?.();
      }, [props.trackedChanges]);
    }
  );
  disposers.push(() => lifecycle.mockRestore());

  const sidebarCommitted = (session: YrsSession) => {
    const version = session.version();
    return new Promise<void>((resolve, reject) => {
      disposers.push(() => {
        check = undefined;
        reject(new Error(`Cancelled waiting for sidebar revisions at version ${version}`));
      });
      check = () => {
        if (!published) return;
        const [to, result, source, deliveredVersion] = published;
        if (!to || source !== session || deliveredVersion !== version) return;
        if (result.entries !== committed) return;
        check = undefined;
        resolve();
      };
      check();
    });
  };
  sidebarCommitted.hold = (onHeld: (result: Delivery[1]) => void = () => {}) => {
    held = onHeld;
    return () => {
      held = undefined;
      for (const publish of pending.splice(0)) act(publish);
    };
  };
  return sidebarCommitted;
}

async function until(done: () => boolean) {
  for (let attempt = 0; attempt < 300 && !done(); attempt += 1) {
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 10));
    });
  }
  expect(done()).toBe(true);
}

function documentWithBody(body: string, header?: string): ArrayBuffer {
  const wordprocessing = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const section = header === undefined
    ? '<w:sectPr/>'
    : '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr>';
  const parts = new Map<string, Uint8Array>();
  parts.set(
    '[Content_Types].xml',
    toBytes(
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        (header === undefined ? '' : '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>') +
        '</Types>'
    )
  );
  parts.set(
    '_rels/.rels',
    toBytes(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rId1" Type="${relationships}/officeDocument" Target="word/document.xml"/>` +
        '</Relationships>'
    )
  );
  parts.set(
    'word/document.xml',
    toBytes(
      `<w:document xmlns:w="${wordprocessing}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${relationships}">` +
        `<w:body>${body}${section}</w:body></w:document>`
    )
  );
  if (header !== undefined) {
    parts.set('word/header1.xml', toBytes(`<w:hdr xmlns:w="${wordprocessing}">${header}</w:hdr>`));
    parts.set(
      'word/_rels/document.xml.rels',
      toBytes(
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          `<Relationship Id="rIdHeader" Type="${relationships}/header" Target="header1.xml"/>` +
          '</Relationships>'
      )
    );
  }
  return rezipPartsToArrayBuffer(parts);
}

function fixture(text: string, tracked: boolean | 'replacement' = false): ArrayBuffer {
  const insertion =
    tracked === 'replacement'
      ? '<w:del w:id="1" w:author="Reviewer" w:date="2026-09-29T00:00:00Z"><w:r><w:delText>Original</w:delText></w:r></w:del>' +
        '<w:ins w:id="2" w:author="Reviewer" w:date="2026-09-29T00:00:00Z"><w:r><w:t>Reviewed</w:t></w:r></w:ins>'
      : tracked
        ? '<w:ins w:id="1" w:author="Reviewer" w:date="2026-09-29T00:00:00Z"><w:r><w:t>Reviewed</w:t></w:r></w:ins>'
        : '';
  return documentWithBody(
    `<w:p w14:paraId="00000001"><w:r><w:t>${text}</w:t></w:r>${insertion}</w:p>`
  );
}

function loneTable(...rows: string[]): ArrayBuffer {
  return documentWithBody(
    '<w:p><w:r><w:t>Before</w:t></w:r></w:p><w:sdt><w:sdtPr><w:id w:val="9"/></w:sdtPr><w:sdtContent>' +
    `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${rows.join('')}` +
    '</w:tbl></w:sdtContent></w:sdt><w:p><w:r><w:t>After</w:t></w:r></w:p>'
  );
}

const tableRow = (content: string, mark?: 'ins' | 'del') =>
  `<w:tr>${mark ? `<w:trPr>${reviewed(mark, 7)}</w:trPr>` : ''}<w:tc><w:tcPr/><w:p>${content}</w:p></w:tc></w:tr>`;
const reviewed = (mark: 'ins' | 'del', id: number, content = '') =>
  `<w:${mark} w:id="${id}" w:author="Reviewer" w:date="2026-09-29T00:00:00Z">${content}</w:${mark}>`;
const textRun = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

function reviewParagraph(index: number, label = `Paragraph ${index + 1}`): string {
  return (
    `<w:p><w:r><w:t>${label}</w:t></w:r>` +
    `<w:ins w:id="${2 * index + 1}" w:author="Reviewer"><w:r><w:t xml:space="preserve"> added</w:t></w:r></w:ins>` +
    '<w:r><w:t xml:space="preserve"> and kept</w:t></w:r>' +
    `<w:del w:id="${2 * index + 2}" w:author="Reviewer"><w:r><w:delText xml:space="preserve"> removed</w:delText></w:r></w:del></w:p>`
  );
}

function reviewDocument(paragraphCount: number): ArrayBuffer {
  return documentWithBody(
    Array.from({ length: paragraphCount }, (_, index) => reviewParagraph(index)).join('')
  );
}

async function acceptBodyById(session: YrsSession) {
  const reference = await createYrsSession();
  try {
    reference.loadState(session.encodeState());
    for (const revisionId of new Set(reference.listRevisions().map(({ revisionId }) => revisionId))) {
      reference.acceptChange({ revisionId });
    }
    return {
      segments: reference.storySegments('body'),
      revisions: reference.listRevisions(),
    };
  } finally {
    reference.destroy();
  }
}

async function selectRevisionText(
  ref: React.RefObject<DocxEditorRef | null>,
  revision: YrsRevisionInfo,
  select = false
) {
  const editor = ref.current!.getEditorRef()!;
  const start = {
    story: revision.range.story,
    ...revision.range.start,
    offset: revision.range.start.offset + 1,
  };
  await act(async () => {
    editor.getYrsSession()!.setSelection(
      start,
      select ? { ...start, offset: start.offset + 1 } : start
    );
    editor.syncYrsInputState(false);
  });
}

for (const controlled of [false, true]) {
  for (const showHostProposalsInSidebar of [false, true]) {
    const mode = controlled ? 'controlled' : 'uncontrolled';
    const visibility = showHostProposalsInSidebar ? 'enabled' : 'hidden';
    test(`host proposal selections do not open the ${mode} sidebar with cards ${visibility}`, async () => {
      const sidebar = mock((open: boolean) => open);
      const ref = createRef<DocxEditorRef>();
      const buffer = fixture('Hello world');
      const element = (open = false) => (
        <DocxEditor
          experimentalWorkerOpen={false}
          ref={ref}
          documentBuffer={buffer}
          readOnly
          allowHostProposals
          showHostProposalsInSidebar={showHostProposalsInSidebar}
          commentsSidebarOpen={controlled ? open : undefined}
          onCommentsSidebarOpenChange={sidebar}
        />
      );
      const view = render(element());
      await until(() => ref.current?.commands.getState('save').enabled === true);
      const session = ref.current!.getEditorRef()!.getYrsSession()!;
      const paragraph = session.paragraphs('body')[0]!;
      const proposed = await act(() =>
        ref.current!.proposeChanges({
          expectVersion: session.version(),
          proposals: [
            {
              id: 'p1',
              paragraph: {
                kind: 'session',
                sessionId: session.paragraphIdentities().sessionId,
                story: 'body',
                paraId: paragraph.paraId,
              },
              suggest: { author: 'Host', date: '2026-09-29T00:00:00Z' },
              op: 'replaceText',
              search: 'Hello',
              replaceWith: 'XYZ',
            },
          ],
        })
      );
      if (!proposed.ok) throw new Error(proposed.failure.message);
      await act(async () => {
        await new Promise((resolve) => setTimeout(resolve, 250));
      });
      const revisions = session.listRevisions().filter((revision) => revision.author === 'Host');
      expect(revisions.some((revision) => revision.kind === 'insertion')).toBe(true);
      expect(revisions.some((revision) => revision.kind === 'deletion')).toBe(true);
      for (const revision of revisions) {
        await selectRevisionText(ref, revision);
        await selectRevisionText(ref, revision, true);
      }
      expect(sidebar).not.toHaveBeenCalledWith(true);
      expect(view.container.querySelector('aside.docx-unified-sidebar')).toBeNull();
      expect(ref.current!.commands.getState('commentsSidebar').active).toBe(false);

      await act(async () => {
        await ref.current!.commands.execute('commentsSidebar', null);
      });
      expect(sidebar).toHaveBeenCalledWith(true);
      if (controlled) view.rerender(element(true));
      expect(ref.current!.commands.getState('commentsSidebar').active).toBe(true);
      if (showHostProposalsInSidebar) {
        await until(() => view.container.querySelector('.docx-tracked-change-card') != null);
        const cards = view.container.querySelectorAll('.docx-tracked-change-card');
        expect(cards).toHaveLength(1);
        expect(cards[0]!.textContent).toContain('Host');
        expect(cards[0]!.getAttribute('data-active')).toBe('false');
        const toggles = sidebar.mock.calls.length;
        for (const revision of revisions) {
          await selectRevisionText(ref, revision);
          expect(sidebar.mock.calls.length).toBe(toggles);
          expect(ref.current!.commands.getState('commentsSidebar').active).toBe(true);
          expect(view.container.querySelectorAll('.docx-tracked-change-card')).toHaveLength(1);
          expect(view.container.querySelector('.docx-tracked-change-card')!.getAttribute('data-active')).toBe('false');
        }
      } else {
        expect(view.container.querySelector('.docx-tracked-change-card')).toBeNull();
        expect(view.container.querySelector('aside.docx-unified-sidebar')).toBeNull();
      }
    });
  }
}

test('native revisions still open the sidebar with host proposals enabled', async () => {
  const sidebar = mock((open: boolean) => open);
  const ref = createRef<DocxEditorRef>();
  const view = render(
    <DocxEditor
      experimentalWorkerOpen={false}
      ref={ref}
      documentBuffer={fixture('Hello world', 'replacement')}
      allowHostProposals
      onCommentsSidebarOpenChange={sidebar}
    />
  );
  await until(
    () =>
      ref.current?.commands.getState('save').enabled === true &&
      view.container.querySelector('.docx-tracked-change-card') != null
  );
  expect(sidebar).toHaveBeenCalledWith(true);
  await act(async () => {
    await ref.current!.commands.execute('commentsSidebar', null);
  });
  sidebar.mockClear();
  const session = ref.current!.getEditorRef()!.getYrsSession()!;
  const paragraph = session.paragraphs('body')[0]!;
  const proposed = await act(() =>
    ref.current!.proposeChanges({
      expectVersion: session.version(),
      proposals: [
        {
          id: 'p1',
          paragraph: {
            kind: 'session',
            sessionId: session.paragraphIdentities().sessionId,
            story: 'body',
            paraId: paragraph.paraId,
          },
          suggest: { author: 'Host', date: '2026-09-29T00:00:00Z' },
          op: 'replaceText',
          search: 'Hello',
          replaceWith: 'XYZ',
        },
      ],
    })
  );
  expect(proposed).toMatchObject({ ok: true });
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, 250));
  });
  expect(sidebar).not.toHaveBeenCalledWith(true);
  const revision = session
    .listRevisions()
    .find((candidate) => candidate.author === 'Reviewer' && candidate.kind === 'insertion')!;
  await selectRevisionText(ref, revision);
  expect(sidebar).toHaveBeenCalledWith(true);
  await until(() => view.container.querySelector('.docx-tracked-change-card') != null);
  expect(view.container.querySelector('.docx-tracked-change-card')!.textContent).toContain('Reviewer');
  expect(view.container.querySelector('aside.docx-unified-sidebar')).not.toBeNull();
  expect(view.container.querySelectorAll('.docx-tracked-change-card')).toHaveLength(1);
  expect(
    view.container.querySelector('.docx-tracked-change-card button[title="Accept change"]')
  ).not.toBeNull();

  await act(async () => {
    await ref.current!.commands.execute('commentsSidebar', null);
  });
  sidebar.mockClear();
  const nativeDeletion = session
    .listRevisions()
    .find((candidate) => candidate.author === 'Reviewer' && candidate.kind === 'deletion')!;
  await act(async () => {
    session.setSelection({ story: nativeDeletion.range.story, ...nativeDeletion.range.start });
    ref.current!.getEditorRef()!.syncYrsInputState(false);
  });
  expect(sidebar).toHaveBeenCalledWith(true);
  expect(view.container.querySelectorAll('.docx-tracked-change-card')).toHaveLength(1);
});

test('Accept All resolves the body once with the same story work at both document sizes', async () => {
  const storyReads: number[] = [];
  for (const paragraphCount of [3, 8]) {
    const ref = createRef<DocxEditorRef>();
    const view = render(
      <DocxEditor
        experimentalWorkerOpen={false}
        ref={ref}
        documentBuffer={reviewDocument(paragraphCount)}
        commentsSidebarOpen
        showToolbar={false}
      />
    );
    const acceptAll = () => view.queryByRole('button', { name: 'Accept all' });
    const cards = () => view.container.querySelectorAll('.docx-tracked-change-card');
    await until(() => acceptAll() !== null && cards().length === paragraphCount * 2);
    const editor = ref.current!.getEditorRef()!;
    const session = editor.getYrsSession()!;
    const listRevisions = spyOn(session, 'listRevisions');
    const acceptChange = session.acceptChange.bind(session);
    const listsBeforeAccept: number[] = [];
    const accept = spyOn(session, 'acceptChange').mockImplementation((target) => {
      listsBeforeAccept.push(listRevisions.mock.calls.length);
      return acceptChange(target);
    });
    const refreshSidebar = spyOn(sidebarProjection, 'extractTrackedChangesFromYrs');
    const wholeStoryReads = [
      listRevisions,
      spyOn(session, 'storySegments'),
      spyOn(session, 'paragraphSpans'),
      spyOn(session, 'storySegmentUnitDigests'),
      spyOn(session, 'selectionContext'),
    ];
    const reads = () => wholeStoryReads.reduce((total, read) => total + read.mock.calls.length, 0);
    try {
      await act(async () => {
        const before = reads() + accept.mock.calls.length;
        acceptAll()!.click();
        expect(accept).not.toHaveBeenCalled();
        await editor.flushPendingInput();
        storyReads.push(reads() + accept.mock.calls.length - before);
      });
      await until(() => cards().length === 0 && acceptAll() === null);
      expect(accept.mock.calls).toEqual([[expect.objectContaining({ story: 'body' })]]);
      expect(listsBeforeAccept).toEqual([1]);
      expect(refreshSidebar.mock.calls.map(([revisions]) => revisions.length)).toEqual([0]);
      expect(session.listRevisions()).toEqual([]);
      expect(session.paragraphs('body').map(({ text }) => text)).toEqual(
        Array.from({ length: paragraphCount }, (_, index) => `Paragraph ${index + 1} added and kept`)
      );
    } finally {
      refreshSidebar.mockRestore();
      accept.mockRestore();
      for (const read of wholeStoryReads) read.mockRestore();
      view.unmount();
    }
  }
  expect(storyReads[1]).toBe(storyReads[0]);
});

test('Accept All takes the insertion of a table alone in a content control and the text inserted in its cell', async () => {
  const ref = createRef<DocxEditorRef>();
  const view = render(
    <DocxEditor experimentalWorkerOpen={false} ref={ref} documentBuffer={loneTable(tableRow(textRun('Cell') + reviewed('ins', 8, textRun(' and more')), 'ins'))} commentsSidebarOpen showToolbar={false} />
  );
  const acceptAll = () => view.queryByRole('button', { name: 'Accept all' });
  await until(() => acceptAll() !== null);
  const editor = ref.current!.getEditorRef()!;
  const session = editor.getYrsSession()!;
  expect(session.listRevisions().map(({ revisionId, story }) => [revisionId, story]).sort()).toEqual([
    ['7', 'body:sdt0'], ['8', 'body:sdt0:t0:r0c0'],
  ]);
  await act(async () => { expect(editor.scrollToChangeId(7)).toBe(true); });
  await act(async () => {
    acceptAll()!.click();
    await editor.flushPendingInput();
  });
  await until(() => acceptAll() === null);
  expect(session.listRevisions()).toEqual([]);
  expect(session.paragraphs('body:sdt0:t0:r0c0').map(({ text }) => text)).toEqual(['Cell and more']);
});

test('Accept at the caret takes the change in the cell, never the one of a row around it', async () => {
  const ref = createRef<DocxEditorRef>();
  const rows = [
    tableRow(reviewed('ins', 8, textRun('New ')) + textRun('one')),
    tableRow(reviewed('ins', 9, textRun('New ')) + textRun('two'), 'del'),
  ];
  render(<DocxEditor experimentalWorkerOpen={false} ref={ref} documentBuffer={loneTable(...rows)} commentsSidebarOpen />);
  await until(() => (ref.current?.getEditorRef()?.getYrsSession()?.listRevisions().length ?? 0) === 3);
  const session = ref.current!.getEditorRef()!.getYrsSession()!;
  const [first, second] = ['body:sdt0:t0:r0c0', 'body:sdt0:t0:r1c0'] as const;
  const places = () => session.listRevisions().map(({ revisionId, range }) => [revisionId, range.story]).sort();
  const acceptAt = (story: string, ok: boolean) => act(async () => {
    session.setSelection({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 });
    expect(await ref.current!.commands.execute('reviewAccept', null)).toMatchObject({ ok });
  });
  expect(places()).toEqual([['7', second], ['8', first], ['9', second]]);
  await acceptAt(first, true);
  expect(places()).toEqual([['7', second], ['9', second]]);
  await acceptAt(second, true);
  expect(places()).toEqual([['7', second]]);
  expect(session.paragraphs(second)[0]!.text).toBe('New two');
  await acceptAt(second, false);
  expect(places()).toEqual([['7', second]]);
  await act(async () => { expect(await ref.current!.commands.execute('reviewNext', null)).toMatchObject({ ok: true }); });
  await act(async () => { expect(await ref.current!.commands.execute('reviewAccept', null)).toMatchObject({ ok: true }); });
  expect(places()).toEqual([]);
  expect((session.tablePayload('body:sdt0', 0) as { rows: unknown[] }).rows).toHaveLength(1);
});

test('Accept All uses the revision ID when a story also has a hidden proposal', async () => {
  const ref = createRef<DocxEditorRef>();
  const view = render(
    <DocxEditor
      experimentalWorkerOpen={false}
      ref={ref}
      documentBuffer={fixture('Hello world', true)}
      allowHostProposals
      commentsSidebarOpen
      showToolbar={false}
    />
  );
  const acceptAll = () => view.queryByRole('button', { name: 'Accept all' });
  await until(() => acceptAll() !== null);
  const editor = ref.current!.getEditorRef()!;
  const session = editor.getYrsSession()!;
  const proposed = await act(() =>
    ref.current!.proposeChanges({
      expectVersion: session.version(),
      proposals: [
        {
          id: 'hidden',
          paragraph: {
            kind: 'session',
            sessionId: session.paragraphIdentities().sessionId,
            story: 'body',
            paraId: session.paragraphs('body')[0]!.paraId,
          },
          suggest: { author: 'Host', date: '2026-09-29T00:00:00Z' },
          op: 'insertText',
          at: 'start',
          text: 'Host ',
        },
      ],
    })
  );
  if (!proposed.ok) throw new Error(proposed.failure.message);
  const hidden = session.listRevisions().filter(({ author }) => author === 'Host');
  expect(hidden).toHaveLength(1);
  expect(view.container.querySelectorAll('.docx-tracked-change-card')).toHaveLength(1);
  const accept = spyOn(session, 'acceptChange');
  try {
    await act(async () => {
      acceptAll()!.click();
      await editor.flushPendingInput();
    });
    await until(() => acceptAll() === null);
    expect(accept.mock.calls).toEqual([[{ revisionId: '1' }]]);
    expect(session.listRevisions().map(({ revisionId }) => revisionId)).toEqual([hidden[0]!.revisionId]);
    expect(session.paragraphs('body').map(({ text }) => text)).toEqual(['Host Hello worldReviewed']);
  } finally {
    accept.mockRestore();
  }
});

test('Accept All resolves the body and header in one range each and undoes both together', async () => {
  const ref = createRef<DocxEditorRef>();
  const view = render(
    <DocxEditor
      experimentalWorkerOpen={false}
      ref={ref}
      documentBuffer={documentWithBody(reviewParagraph(0), reviewParagraph(1, 'Header'))}
      commentsSidebarOpen
      showToolbar={false}
    />
  );
  const acceptAll = () => view.queryByRole('button', { name: 'Accept all' });
  const cards = () => view.container.querySelectorAll('.docx-tracked-change-card');
  await until(() => acceptAll() !== null && cards().length === 4);
  const editor = ref.current!.getEditorRef()!;
  const session = editor.getYrsSession()!;
  const revisions = session.listRevisions();
  const header = revisions.find(({ story }) => story !== 'body')!.story;
  const segments = [session.storySegments('body'), session.storySegments(header)];
  const accept = spyOn(session, 'acceptChange');
  const sync = spyOn(editor, 'syncYrsInputState');
  try {
    await act(async () => {
      acceptAll()!.click();
      await editor.flushPendingInput();
    });
    await until(() => cards().length === 0 && acceptAll() === null);
    expect(accept.mock.calls).toEqual([
      [expect.objectContaining({ story: 'body' })],
      [expect.objectContaining({ story: header })],
    ]);
    expect(sync).toHaveBeenCalledTimes(1);
    expect(session.listRevisions()).toEqual([]);
    expect(session.paragraphs('body').map(({ text }) => text)).toEqual(['Paragraph 1 added and kept']);
    expect(session.paragraphs(header).map(({ text }) => text)).toEqual(['Header added and kept']);
    await act(async () => {
      expect(editor.undo()).toBe(true);
    });
    expect(session.listRevisions()).toEqual(revisions);
    expect([session.storySegments('body'), session.storySegments(header)]).toEqual(segments);
  } finally {
    sync.mockRestore();
    accept.mockRestore();
  }
});

test('Accept All uses revision IDs when a revision touches the final paragraph mark', async () => {
  const ref = createRef<DocxEditorRef>();
  const view = render(
    <DocxEditor
      experimentalWorkerOpen={false}
      ref={ref}
      documentBuffer={documentWithBody(
        '<w:p><w:pPr><w:rPr><w:ins w:id="2" w:author="Reviewer"/></w:rPr></w:pPr>' +
        '<w:ins w:id="1" w:author="Reviewer"><w:r><w:t>Added</w:t></w:r></w:ins></w:p>'
      )}
      commentsSidebarOpen
      showToolbar={false}
    />
  );
  const acceptAll = () => view.queryByRole('button', { name: 'Accept all' });
  await until(() => acceptAll() !== null);
  const editor = ref.current!.getEditorRef()!;
  const session = editor.getYrsSession()!;
  const accept = spyOn(session, 'acceptChange');
  try {
    await act(async () => {
      acceptAll()!.click();
      await editor.flushPendingInput();
    });
    await until(() => acceptAll() === null);
    expect(accept.mock.calls).toEqual([[{ revisionId: '1' }], [{ revisionId: '2' }]]);
    expect(session.listRevisions()).toEqual([]);
    expect(session.paragraphs('body').map(({ text }) => text)).toEqual(['Added']);
  } finally {
    accept.mockRestore();
  }
});

test.each([
  ['an unlisted paragraph mark deletion', { index: 5, stamp: { id: '99', author: 'Reviewer' } }],
  ['an ID-less text deletion', { index: 0, stamp: { author: 'Reviewer' } }],
] as const)('Accept All preserves %s', async (_name, { index, stamp }) => {
  const ref = createRef<DocxEditorRef>();
  const view = render(
    <DocxEditor
      experimentalWorkerOpen={false}
      ref={ref}
      documentBuffer={documentWithBody(
        '<w:p><w:r><w:t>First</w:t></w:r></w:p>' + reviewParagraph(0, 'Second')
      )}
      commentsSidebarOpen
      showToolbar={false}
    />
  );
  const acceptAll = () => view.queryByRole('button', { name: 'Accept all' });
  await until(() => acceptAll() !== null);
  const editor = ref.current!.getEditorRef()!;
  const session = editor.getYrsSession()!;
  const revisions = session.listRevisions();
  await act(async () => {
    session.applyRawOps('body', [{ op: 'format', index, len: 1, attrs: { del: stamp } }]);
  });
  expect(session.listRevisions()).toEqual(revisions);
  const expected = await acceptBodyById(session);
  expect(expected.segments.map(({ attributes }) => attributes.del)).toContainEqual(stamp);
  expect(expected.revisions).toEqual([]);

  await act(async () => {
    acceptAll()!.click();
    await editor.flushPendingInput();
  });
  expect(session.storySegments('body')).toEqual(expected.segments);
  expect(session.listRevisions()).toEqual(expected.revisions);
});

test('Accept All matches per-ID accepts when deleting a paragraph mark', async () => {
  const ref = createRef<DocxEditorRef>();
  const view = render(
    <DocxEditor
      experimentalWorkerOpen={false}
      ref={ref}
      documentBuffer={documentWithBody(
        '<w:p><w:pPr><w:rPr><w:del w:id="3" w:author="Reviewer"/></w:rPr></w:pPr>' +
        '<w:r><w:t>First</w:t></w:r></w:p>' + reviewParagraph(0, 'Second')
      )}
      commentsSidebarOpen
      showToolbar={false}
    />
  );
  const acceptAll = () => view.queryByRole('button', { name: 'Accept all' });
  await until(() => acceptAll() !== null);
  const editor = ref.current!.getEditorRef()!;
  const session = editor.getYrsSession()!;
  expect(session.listRevisions().map(({ kind }) => kind)).toContain('pPrDel');
  const expected = await acceptBodyById(session);

  await act(async () => {
    acceptAll()!.click();
    await editor.flushPendingInput();
  });
  expect(session.paragraphs('body').map(({ text }) => text)).toEqual(['FirstSecond added and kept']);
  expect(session.storySegments('body')).toEqual(expected.segments);
  expect(session.listRevisions()).toEqual(expected.revisions);
});

test.each([
  ['read-only', { readOnly: true }],
  ['viewing', { mode: 'viewing' }],
] as const)('Accept All changes nothing when the editor becomes %s', async (_name, modeProps) => {
  const ref = createRef<DocxEditorRef>();
  const documentBuffer = reviewDocument(1);
  const onDocumentChange = mock(() => {});
  const element = (props: Pick<DocxEditorBaseProps, 'readOnly' | 'mode'> = {}) => (
    <DocxEditor
      experimentalWorkerOpen={false}
      ref={ref}
      documentBuffer={documentBuffer}
      commentsSidebarOpen
      showToolbar={false}
      onDocumentChange={onDocumentChange}
      {...props}
    />
  );
  const view = render(element());
  const acceptAll = () => view.queryByRole('button', { name: 'Accept all' });
  await until(() => acceptAll() !== null);
  const editor = ref.current!.getEditorRef()!;
  const session = editor.getYrsSession()!;
  const segments = session.storySegments('body');
  const revisions = session.listRevisions();
  onDocumentChange.mockClear();

  act(() => acceptAll()!.click());
  view.rerender(element(modeProps));
  await act(() => editor.flushPendingInput());

  expect(acceptAll()).toBeNull();
  expect(session.storySegments('body')).toEqual(segments);
  expect(session.listRevisions()).toEqual(revisions);
  expect(onDocumentChange).not.toHaveBeenCalled();
});

test('Accept All does not sync input when every accept fails', async () => {
  const ref = createRef<DocxEditorRef>();
  const view = render(
    <DocxEditor
      experimentalWorkerOpen={false}
      ref={ref}
      documentBuffer={reviewDocument(1)}
      commentsSidebarOpen
      showToolbar={false}
    />
  );
  const acceptAll = () => view.queryByRole('button', { name: 'Accept all' });
  await until(() => acceptAll() !== null);
  const editor = ref.current!.getEditorRef()!;
  const session = editor.getYrsSession()!;
  const revisions = session.listRevisions();
  const accept = spyOn(session, 'acceptChange').mockImplementation(() => {
    throw new Error('Accept failed');
  });
  const sync = spyOn(editor, 'syncYrsInputState');
  try {
    await act(async () => {
      acceptAll()!.click();
      await editor.flushPendingInput();
    });
    expect(accept).toHaveBeenCalled();
    expect(sync).not.toHaveBeenCalled();
    expect(session.listRevisions()).toEqual(revisions);
  } finally {
    sync.mockRestore();
    accept.mockRestore();
  }
});

test('accepting a single sidebar card refreshes the remaining revisions', async () => {
  const ref = createRef<DocxEditorRef>();
  const view = render(
    <DocxEditor
      experimentalWorkerOpen={false}
      ref={ref}
      documentBuffer={reviewDocument(1)}
      commentsSidebarOpen
      showToolbar={false}
    />
  );
  const insertion = () => view.container.querySelector<HTMLButtonElement>(
    '.docx-tracked-change-card[data-revision-id="1"] button[title="Accept change"]'
  );
  await until(() => insertion() !== null);
  const editor = ref.current!.getEditorRef()!;
  const refreshSidebar = spyOn(sidebarProjection, 'extractTrackedChangesFromYrs');
  try {
    await act(async () => {
      insertion()!.click();
      await editor.flushPendingInput();
      expect(refreshSidebar.mock.calls.map(([revisions]) => revisions.map(({ revisionId }) => revisionId)))
        .toEqual([['2']]);
    });
  } finally {
    refreshSidebar.mockRestore();
  }
  await until(() => insertion() === null);
  const cards = view.container.querySelectorAll('.docx-tracked-change-card');
  expect([...cards].map((card) => card.getAttribute('data-revision-id'))).toEqual(['2']);
  expect(editor.getYrsSession()!.listRevisions().map(({ revisionId }) => revisionId)).toEqual(['2']);
});

test('allowHostProposals admits only the proposal methods in a read-only editor', async () => {
  const contexts: DocxPluginContext<null>[] = [];
  const initialized = Promise.withResolvers<void>();
  const plugin = defineDocxPlugin<null>({
    id: 'acme.review',
    createState: () => null,
    initialize(context) {
      contexts.push(context);
      initialized.resolve();
    },
  });
  const sidebar: boolean[] = [];
  const ref = createRef<DocxEditorRef>();
  const load = editorLoad();
  const sidebarCommitted = observeSidebar();
  const buffer = fixture('Hello world');
  const element = (props: Partial<DocxEditorBaseProps>) => (
    <DocxEditor {...{ [LEGACY_SYNC_API_PROP]: true }}
      experimentalWorkerOpen={false}
      ref={ref}
      onReady={load.onReady}
      onError={load.onError}
      showToolbar={false}
      documentBuffer={buffer}
      readOnly
      plugins={[plugin]}
      pluginGrants={{ 'acme.review': { document: 'write', editBatches: true } }}
      onCommentsSidebarOpenChange={(open) => sidebar.push(open)}
      {...props}
    />
  );
  const view = render(element({}));
  await Promise.all([load.wait(), initialized.promise]);

  const session = ref.current!.getEditorRef()!.getYrsSession()!;
  const paragraph = session.paragraphs('body').find((candidate) => candidate.text.length >= 3)!;
  const word = paragraph.text.slice(0, 3);
  const proposal = (id = 'p1', search = word): DocxProposalRequest => ({
    expectVersion: session.version(),
    proposals: [
      {
        id,
        paragraph: {
          kind: 'session',
          sessionId: session.paragraphIdentities().sessionId,
          story: 'body',
          paraId: paragraph.paraId,
        },
        suggest: { author: 'Assistant', date: '2026-09-29T00:00:00Z' },
        op: 'replaceText',
        search,
        replaceWith: 'XYZ',
      },
    ],
  });
  expect(await ref.current!.proposeChanges(proposal())).toMatchObject({
    ok: false,
    failure: { code: 'read-only' },
  });

  view.rerender(element({ allowHostProposals: true, showHostProposalsInSidebar: true }));
  const proposed = await act(() => ref.current!.proposeChanges(proposal()));
  expect(proposed).toMatchObject({
    ok: true,
    snapshot: { proposals: [{ id: 'p1', changed: true }] },
  });
  await sidebarCommitted(session);
  expect(
    session.paragraphs('body').find((candidate) => candidate.paraId === paragraph.paraId)!.text
  ).toContain('XYZ');

  const append = {
    expectVersion: session.version(),
    steps: [
      {
        op: 'insertText' as const,
        target: { kind: 'paragraph' as const, story: 'body', paraId: paragraph.paraId },
        at: 'end' as const,
        text: '!',
      },
    ],
  };
  expect(await ref.current!.applyEdits(append)).toMatchObject({
    ok: false,
    failure: { code: 'read-only' },
  });
  expect(await contexts.at(-1)!.edits!.applyEdits(append)).toMatchObject({
    ok: false,
    failure: { code: 'read-only' },
  });
  expect(ref.current!.commands.getState('bold').enabled).toBe(false);

  const decided = await act(() =>
    ref.current!.setProposalStates({
      expectVersion: session.version(),
      expectPreviewVersion: 0,
      changes: [{ id: 'p1', state: 'accepted' }],
    })
  );
  expect(decided).toMatchObject({ ok: true, snapshot: { previewVersion: 1 } });
  expect(await ref.current!.getProposals()).toMatchObject({
    version: session.version(),
    previewVersion: 1,
    proposals: [{ id: 'p1', state: 'accepted' }],
  });
  const withdrawn = await act(() =>
    ref.current!.withdrawProposals({ expectVersion: session.version(), ids: ['p1'] })
  );
  expect(withdrawn).toMatchObject({ ok: true, snapshot: { previewVersion: 2, proposals: [] } });
  expect(session.listRevisions().filter((revision) => revision.author === 'Assistant')).toEqual([]);
  expect(
    session.paragraphs('body').find((candidate) => candidate.paraId === paragraph.paraId)!.text
  ).toStartWith('XYZ');
  await sidebarCommitted(session);
  expect(sidebar).not.toContain(true);

  view.rerender(element({ allowHostProposals: true }));
  const captured = Promise.withResolvers<void>();
  const release = sidebarCommitted.hold(({ entries }) => {
    if (entries.length) captured.resolve();
  });
  const pending = await act(() => ref.current!.proposeChanges(proposal('p2', 'world')));
  expect(pending).toMatchObject({ ok: true, snapshot: { proposals: [{ id: 'p2', changed: true }] } });
  await captured.promise;
  const removed = await act(() =>
    ref.current!.withdrawProposals({ expectVersion: session.version(), ids: ['p2'] })
  );
  expect(removed).toMatchObject({ ok: true, snapshot: { proposals: [] } });
  expect(sidebar).not.toContain(true);
  release();
  await sidebarCommitted(session);
  expect(sidebar).not.toContain(true);
});

test('showHostProposalsInSidebar keeps a replacement with a proposal-owned anchor closed', async () => {
  const sidebar: boolean[] = [];
  const ref = createRef<DocxEditorRef>();
  const load = editorLoad();
  const sidebarCommitted = observeSidebar();
  const view = render(
    <DocxEditor
      experimentalWorkerOpen={false}
      ref={ref}
      onReady={load.onReady}
      onError={load.onError}
      showToolbar={false}
      documentBuffer={fixture('Hello world')}
      allowHostProposals
      showHostProposalsInSidebar
      onCommentsSidebarOpenChange={(open) => sidebar.push(open)}
    />
  );
  await load.wait();
  const session = ref.current!.getEditorRef()!.getYrsSession()!;
  const { paraId } = session.paragraphs('body')[0]!;
  const suggest = { author: 'Host', date: '2026-09-29T00:00:00Z' };
  const proposed = await act(() =>
    ref.current!.proposeChanges({
      expectVersion: session.version(),
      proposals: [
        {
          id: 'delete',
          paragraph: {
            kind: 'session',
            sessionId: session.paragraphIdentities().sessionId,
            story: 'body',
            paraId,
          },
          suggest,
          op: 'replaceText',
          search: 'world',
          replaceWith: '',
        },
      ],
    })
  );
  expect(proposed).toMatchObject({ ok: true });
  const deletion = session.listRevisions()[0]!;
  expect(deletion.kind).toBe('deletion');
  await act(async () => {
    session.insertText({ story: 'body', ...deletion.range.end }, 'earth', {
      name: suggest.author,
      date: suggest.date,
    });
    ref.current!.getEditorRef()!.syncYrsInputState(true, ['body']);
  });
  await sidebarCommitted(session);
  expect(session.listRevisions().map(({ kind }) => kind)).toEqual(['deletion', 'insertion']);
  expect(session.getProposals().proposals[0]!.revisionIds).toEqual([deletion.revisionId]);
  expect(sidebar).toEqual([]);
  expect(ref.current!.commands.getState('commentsSidebar').active).toBe(false);

  await act(() => ref.current!.commands.execute('commentsSidebar', null));
  const cards = view.container.querySelectorAll('.docx-tracked-change-card');
  expect(cards).toHaveLength(1);
  expect(cards[0]!.getAttribute('data-revision-id')).toBe(
    String(sidebarProjection.yrsIdToNumericId(deletion.revisionId))
  );
});

async function projectedProposalEditor(readOnly: boolean, controlled = false, showHostProposalsInSidebar = false) {
  const sidebar: boolean[] = [];
  const opened = Promise.withResolvers<void>();
  const ref = createRef<DocxEditorRef>();
  const load = editorLoad();
  const sidebarCommitted = observeSidebar();
  const buffer = fixture('Hello world');
  const element = (open: boolean) => (
    <DocxEditor
      experimentalWorkerOpen={false}
      ref={ref}
      onReady={load.onReady}
      onError={load.onError}
      showToolbar={false}
      documentBuffer={buffer}
      commentsSidebarOpen={controlled ? open : undefined}
      readOnly={readOnly}
      allowHostProposals
      showHostProposalsInSidebar={showHostProposalsInSidebar}
      onCommentsSidebarOpenChange={(open) => {
        sidebar.push(open);
        if (open) opened.resolve();
      }}
    />
  );
  const view = render(element(false));
  const setOpen = (open: boolean) => view.rerender(element(open));
  await load.wait();
  const session = ref.current!.getEditorRef()!.getYrsSession()!;
  const propose = async (id: string) => {
    const result = await act(() =>
      ref.current!.proposeChanges({
        expectVersion: session.version(),
        proposals: [
          {
            id,
            paragraph: {
              kind: 'session',
              sessionId: session.paragraphIdentities().sessionId,
              story: 'body',
              paraId: session.paragraphs('body')[0]!.paraId,
            },
            suggest: { author: 'Host', date: '2026-09-29T00:00:00Z' },
            op: 'replaceText',
            search: 'Hello',
            replaceWith: 'XYZ',
          },
        ],
      })
    );
    expect(result).toMatchObject({ ok: true, snapshot: { proposals: [{ id, changed: true }] } });
    await sidebarCommitted(session);
  };
  const withdraw = async (id: string, waitForDelivery = true) => {
    const withdrawn = await act(() =>
      ref.current!.withdrawProposals({ expectVersion: session.version(), ids: [id] })
    );
    expect(withdrawn).toMatchObject({ ok: true, snapshot: { proposals: [] } });
    expect(session.listRevisions()).toEqual([]);
    if (waitForDelivery) await sidebarCommitted(session);
  };
  const edit = async () => {
    const { paraId } = session.paragraphs('body')[0]!;
    const edited = await act(() =>
      ref.current!.applyEdits({
        expectVersion: session.version(),
        steps: [{
          op: 'insertText',
          target: { kind: 'paragraph', story: 'body', paraId },
          at: 'end',
          text: ' added',
          suggest: { author: 'User', date: '2026-09-29T00:00:00Z' },
        }],
      })
    );
    expect(edited).toMatchObject({ ok: true, applied: true });
  };
  return { ref, session, sidebar, opened: opened.promise, propose, withdraw, sidebarCommitted, edit, setOpen };
}

test('withdrawing a projected proposal leaves the sidebar closed', async () => {
  const { ref, sidebar, propose, withdraw } = await projectedProposalEditor(true);
  await propose('withdrawn');
  expect(sidebar).toEqual([]);
  await withdraw('withdrawn');
  expect(sidebar).toEqual([]);
  expect(ref.current!.commands.getState('commentsSidebar').active).toBe(false);
});

test('withdrawing an accepted proposal opens for its projected cards before another delivery', async () => {
  const { ref, session, sidebar, propose, withdraw, sidebarCommitted } = await projectedProposalEditor(false);
  await propose('accepted');
  const release = sidebarCommitted.hold();
  const decided = await act(() => ref.current!.setProposalStates({
    expectVersion: session.version(),
    expectPreviewVersion: 0,
    changes: [{ id: 'accepted', state: 'accepted' }],
  }));
  expect(decided.ok).toBe(true);
  expect(sidebar).toEqual([]);
  await withdraw('accepted', false);
  expect(sidebar).toEqual([true]);
  release();
});

test('keepRevisions opens for the released cards before another delivery', async () => {
  const { ref, session, sidebar, propose, sidebarCommitted } = await projectedProposalEditor(true);
  await propose('kept');
  expect(sidebar).toEqual([]);
  const release = sidebarCommitted.hold();
  const kept = await act(() =>
    ref.current!.withdrawProposals({
      expectVersion: session.version(),
      ids: ['kept'],
      keepRevisions: true,
    })
  );
  expect(kept).toMatchObject({ ok: true, snapshot: { proposals: [] } });
  expect(session.listRevisions().length).toBeGreaterThan(0);
  expect(sidebar).toEqual([true]);
  release();
});

test.each(['accepted', 'kept'])('withdrawing a visible %s proposal leaves unchanged cards closed', async (id) => {
  const { ref, session, sidebar, propose, sidebarCommitted } = await projectedProposalEditor(true, false, true);
  await propose(id);
  const release = sidebarCommitted.hold();
  if (id === 'accepted') {
    const decided = await act(() => ref.current!.setProposalStates({
      expectVersion: session.version(),
      expectPreviewVersion: 0,
      changes: [{ id, state: 'accepted' }],
    }));
    expect(decided.ok).toBe(true);
  }
  const withdrawn = await act(() => ref.current!.withdrawProposals({
    expectVersion: session.version(), ids: [id], keepRevisions: id === 'kept',
  }));
  expect(withdrawn).toMatchObject({ ok: true, snapshot: { proposals: [] } });
  expect(sidebar).toEqual([]);
  release();
  await sidebarCommitted(session);
  expect(sidebar).toEqual([]);
});

test('a synchronous review refresh after withdrawal opens for the remaining user revision', async () => {
  const { ref, session, sidebar, propose, sidebarCommitted } = await projectedProposalEditor(false);
  await propose('hidden');
  const release = sidebarCommitted.hold();
  await act(async () => {
    expect(session.withdrawProposals({ expectVersion: session.version(), ids: ['hidden'] }).ok).toBe(true);
    const { paraId, text } = session.paragraphs('body')[0]!;
    const date = '2026-09-29T00:00:00Z';
    session.insertText({ story: 'body', paraId, offset: text.length }, ' added', { name: 'User', date });
    const { revisionId } = session.insertText({ story: 'body', paraId, offset: 0 }, 'Start ', { name: 'Other', date });
    expect(await ref.current!.commands.execute('reviewAccept', { revisionId: revisionId! })).toMatchObject({ ok: true });
  });
  expect(session.listRevisions().map(revision => revision.author)).toEqual(['User']);
  expect(sidebar).toEqual([true]);
  release();
});

test('withdrawing unchanged visible cards while open leaves the next user revision able to open', async () => {
  const { ref, session, sidebar, propose, withdraw, sidebarCommitted, edit } =
    await projectedProposalEditor(false, false, true);
  const { commands } = ref.current!;
  await act(() => commands.execute('commentsSidebar', null));
  await propose('visible');
  await withdraw('visible');
  await act(() => commands.execute('commentsSidebar', null));
  expect(sidebar).toEqual([true, false]);
  await edit();
  await sidebarCommitted(session);
  expect(sidebar).toEqual([true, false, true]);
});

test('withdrawing a hidden proposal while open respects a later manual close', async () => {
  const { ref, session, sidebar, propose, withdraw, sidebarCommitted, edit } =
    await projectedProposalEditor(false);
  const { commands } = ref.current!;
  await act(() => commands.execute('commentsSidebar', null));
  await propose('hidden');
  expect(commands.getState('commentsSidebar').active).toBe(true);
  await withdraw('hidden');
  await act(() => commands.execute('commentsSidebar', null));
  expect(commands.getState('commentsSidebar').active).toBe(false);

  await edit();
  await sidebarCommitted(session);
  expect(sidebar).toEqual([true, false]);
  expect(commands.getState('commentsSidebar').active).toBe(false);
});

test('undo and redo before delivery still open the sidebar for a user revision', async () => {
  const { ref, session, sidebar, sidebarCommitted, edit, opened } = await projectedProposalEditor(false);
  const release = sidebarCommitted.hold();
  await edit();
  const editor = ref.current!.getEditorRef()!;
  act(() => {
    expect(editor.undo()).toBe(true);
    expect(session.listRevisions()).toHaveLength(0);
    expect(editor.redo()).toBe(true);
    expect(session.listRevisions()).toHaveLength(1);
  });
  expect(sidebar).toEqual([]);
  release();
  await sidebarCommitted(session);
  await opened;
  expect(sidebar).toEqual([true]);
});

test('a controlled open and close after withdrawal wins before delivery', async () => {
  const { ref, session, sidebar, propose, withdraw, sidebarCommitted, setOpen, edit } =
    await projectedProposalEditor(false, true);
  await propose('hidden');
  const release = sidebarCommitted.hold();
  await withdraw('hidden', false);
  expect(sidebar).toEqual([]);
  setOpen(true);
  expect(ref.current!.commands.getState('commentsSidebar').active).toBe(true);
  await edit();
  setOpen(false);
  release();
  await sidebarCommitted(session);
  expect(sidebar).toEqual([]);
  expect(ref.current!.commands.getState('commentsSidebar').active).toBe(false);
});

for (const controlled of [false, true]) {
  const name = controlled
    ? 'the host controls opening and closing the sidebar across live revisions'
    : 'live revisions open the sidebar once and respect a user close';
  test(name, async () => {
    const sidebar: boolean[] = [];
    const ref = createRef<DocxEditorRef>();
    const load = editorLoad();
    const sidebarCommitted = observeSidebar();
    const buffer = documentWithBody(
      ['One', 'Two', 'Three'].map((text) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`).join('')
    );
    const element = (open: boolean) => (
      <DocxEditor
        experimentalWorkerOpen={false}
        ref={ref}
        onReady={load.onReady}
        onError={load.onError}
        showToolbar={false}
        documentBuffer={buffer}
        commentsSidebarOpen={controlled ? open : undefined}
        onCommentsSidebarOpenChange={(value) => sidebar.push(value)}
      />
    );
    const view = render(element(false));
    await load.wait();
    const session = ref.current!.getEditorRef()!.getYrsSession()!;
    const { commands } = ref.current!;
    const active = () => commands.getState('commentsSidebar').active;
    const insert = async (index: number) => {
      const { paraId } = session.paragraphs('body')[index]!;
      const result = await act(() =>
        ref.current!.applyEdits({
          expectVersion: session.version(),
          steps: [
            {
              op: 'insertText',
              target: { kind: 'paragraph', story: 'body', paraId },
              at: 'end',
              text: ' added',
              suggest: { author: 'User', date: '2026-09-29T00:00:00Z' },
            },
          ],
        })
      );
      expect(result).toMatchObject({ ok: true, applied: true });
      await sidebarCommitted(session);
    };

    expect(active()).toBe(false);
    const opened = Promise.withResolvers<void>();
    disposers.push(commands.subscribe(() => {
      if (active()) opened.resolve();
    }));
    await insert(0);
    expect(sidebar).toEqual([true]);
    if (controlled) {
      expect(active()).toBe(false);
      view.rerender(element(true));
    }
    await opened.promise;
    expect(view.container.querySelectorAll('.docx-tracked-change-card')).toHaveLength(1);
    await insert(1);
    expect(active()).toBe(true);
    expect(sidebar).toEqual([true]);
    expect(view.container.querySelectorAll('.docx-tracked-change-card')).toHaveLength(2);

    if (controlled) view.rerender(element(false));
    else await act(() => commands.execute('commentsSidebar', null));
    expect(active()).toBe(false);
    await insert(2);
    expect(active()).toBe(false);
    expect(sidebar).toEqual(controlled ? [true] : [true, false]);
  });
}

test("proposals' tracked changes do not open the comments sidebar; the user's still do", async () => {
  const sidebar: boolean[] = [];
  const ref = createRef<DocxEditorRef>();
  const bytes = readFileSync(FIXTURE);
  const buffer = bytes.buffer.slice(
    bytes.byteOffset,
    bytes.byteOffset + bytes.byteLength
  ) as ArrayBuffer;
  render(
    <DocxEditor
      experimentalWorkerOpen={false}
      ref={ref}
      documentBuffer={buffer}
      onCommentsSidebarOpenChange={(open) => sidebar.push(open)}
    />
  );
  await until(() => ref.current?.commands.getState('save').enabled === true);
  const session = ref.current!.getEditorRef()!.getYrsSession()!;
  const paragraphs = session.paragraphs('body').filter((candidate) => candidate.text.length >= 3);
  const [first, second] = paragraphs;
  const suggest = { author: 'Assistant', date: '2026-09-29T00:00:00Z' };
  const sessionId = session.paragraphIdentities().sessionId;
  const proposed = await act(() =>
    ref.current!.proposeChanges({
      expectVersion: session.version(),
      proposals: [first!, second!].map((paragraph, index) => ({
        id: `p${index}`,
        paragraph: { kind: 'session', sessionId, story: 'body', paraId: paragraph.paraId },
        suggest,
        op: 'insertText',
        at: 'end',
        text: ` proposal ${index}`,
      })),
    })
  );
  if (!proposed.ok) throw new Error(proposed.failure.message);
  const [kept, accepted] = proposed.snapshot.proposals;
  await act(async () => {
    await ref.current!.commands.execute('reviewAccept', { revisionId: accepted!.revisionIds[0]! });
  });
  expect(sidebar).not.toContain(true);

  const typed = await act(() =>
    ref.current!.applyEdits({
      expectVersion: session.version(),
      steps: [
        {
          op: 'insertText',
          target: { kind: 'paragraph', story: 'body', paraId: first!.paraId },
          at: 'start',
          text: 'User ',
          suggest: { author: 'User', date: '2026-09-29T00:00:00Z' },
        },
      ],
    })
  );
  expect(typed).toMatchObject({ ok: true, applied: true });
  await act(async () => {
    await ref.current!.commands.execute('reviewAccept', { revisionId: kept!.revisionIds[0]! });
  });
  expect(sidebar).toContain(true);
});

test('host proposals stay hidden after swapping documentBuffer on the same editor', async () => {
  const sidebar: boolean[] = [];
  const ref = createRef<DocxEditorRef>();
  const element = (documentBuffer: ArrayBuffer) => (
    <DocxEditor
      experimentalWorkerOpen={false}
      ref={ref}
      documentBuffer={documentBuffer}
      readOnly
      allowHostProposals
      onCommentsSidebarOpenChange={(open) => sidebar.push(open)}
    />
  );
  const view = render(element(fixture('Document A')));
  await until(() => ref.current?.commands.getState('save').enabled === true);
  const firstSession = ref.current!.getEditorRef()!.getYrsSession()!;
  const propose = async (author: string) => {
    const session = ref.current!.getEditorRef()!.getYrsSession()!;
    const paragraph = session.paragraphs('body')[0]!;
    const result = await act(() =>
      ref.current!.proposeChanges({
        expectVersion: session.version(),
        proposals: [
          {
            id: 'p1',
            paragraph: {
              kind: 'session',
              sessionId: session.paragraphIdentities().sessionId,
              story: 'body',
              paraId: paragraph.paraId,
            },
            suggest: { author, date: '2026-09-29T00:00:00Z' },
            op: 'insertText',
            at: 'end',
            text: ' proposal',
          },
        ],
      })
    );
    expect(result).toMatchObject({ ok: true, snapshot: { proposals: [{ id: 'p1', changed: true }] } });
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 250));
    });
  };

  await propose('Host A');
  expect(firstSession.listRevisions().some((revision) => revision.author === 'Host A')).toBe(true);
  expect(sidebar).not.toContain(true);
  expect(ref.current!.commands.getState('commentsSidebar').active).toBe(false);
  expect(view.container.querySelector('.docx-tracked-change-card')).toBeNull();
  await act(async () => {
    await ref.current!.commands.execute('commentsSidebar', null);
  });
  expect(ref.current!.commands.getState('commentsSidebar').active).toBe(true);
  expect(view.container.querySelector('.docx-tracked-change-card')).toBeNull();
  expect(view.container.querySelector('aside.docx-unified-sidebar')).toBeNull();
  await act(async () => {
    await ref.current!.commands.execute('commentsSidebar', null);
  });
  sidebar.length = 0;

  view.rerender(element(fixture('Document B')));
  await until(
    () =>
      ref.current?.commands.getState('save').enabled === true &&
      ref.current.getEditorRef()?.getYrsSession() != null &&
      ref.current.getEditorRef()?.getYrsSession() !== firstSession
  );
  expect(ref.current!.getEditorRef()!.getYrsSession()!.listRevisions()).toEqual([]);
  expect(ref.current!.commands.getState('commentsSidebar').active).toBe(false);
  expect(view.container.querySelector('.docx-tracked-change-card')).toBeNull();

  await propose('Host B');
  expect(sidebar).not.toContain(true);
  expect(ref.current!.commands.getState('commentsSidebar').active).toBe(false);
  expect(view.container.querySelector('.docx-tracked-change-card')).toBeNull();

  await act(async () => {
    await ref.current!.commands.execute('commentsSidebar', null);
  });
  expect(ref.current!.commands.getState('commentsSidebar').active).toBe(true);
  expect(view.container.querySelector('.docx-tracked-change-card')).toBeNull();
  expect(view.container.querySelector('aside.docx-unified-sidebar')).toBeNull();
}, 15_000);

test('swapping to a document with its own revisions auto-opens the sidebar once', async () => {
  const sidebar: boolean[] = [];
  const ref = createRef<DocxEditorRef>();
  const element = (documentBuffer: ArrayBuffer) => (
    <DocxEditor
      experimentalWorkerOpen={false}
      ref={ref}
      documentBuffer={documentBuffer}
      onCommentsSidebarOpenChange={(open) => sidebar.push(open)}
    />
  );
  const view = render(element(fixture('Document A', true)));
  await until(
    () =>
      ref.current?.commands.getState('save').enabled === true &&
      view.container.querySelector('.docx-tracked-change-card') != null
  );
  const firstSession = ref.current!.getEditorRef()!.getYrsSession()!;
  expect(sidebar.filter(Boolean)).toHaveLength(1);
  await act(async () => {
    await ref.current!.commands.execute('commentsSidebar', null);
  });

  view.rerender(element(fixture('Document B', true)));
  await until(
    () =>
      ref.current?.commands.getState('save').enabled === true &&
      ref.current.getEditorRef()?.getYrsSession() != null &&
      ref.current.getEditorRef()?.getYrsSession() !== firstSession &&
      ref.current.commands.getState('commentsSidebar').active === true &&
      view.container.querySelector('.docx-tracked-change-card') != null
  );
  expect(sidebar.filter(Boolean)).toHaveLength(2);
  expect(view.container.querySelector('.docx-tracked-change-card')!.textContent).toContain('Reviewer');
  await act(async () => {
    await ref.current!.commands.execute('commentsSidebar', null);
  });

  const session = ref.current!.getEditorRef()!.getYrsSession()!;
  const paragraph = session.paragraphs('body')[0]!;
  const typed = await act(() =>
    ref.current!.applyEdits({
      expectVersion: session.version(),
      steps: [
        {
          op: 'insertText',
          target: { kind: 'paragraph', story: 'body', paraId: paragraph.paraId },
          at: 'start',
          text: 'another revision ',
          suggest: { author: 'User', date: '2026-09-29T00:00:00Z' },
        },
      ],
    })
  );
  expect(typed).toMatchObject({ ok: true, applied: true });
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, 50));
  });
  expect(sidebar.filter(Boolean)).toHaveLength(2);
  expect(ref.current!.commands.getState('commentsSidebar').active).toBe(false);
  expect(view.container.querySelector('.docx-tracked-change-card')).toBeNull();
}, 15_000);

test('closing the controlled sidebar on document replacement preserves the next auto-open', async () => {
  const sidebar: boolean[] = [];
  const ref = createRef<DocxEditorRef>();
  const load = editorLoad();
  const sidebarCommitted = observeSidebar();
  const element = (documentBuffer: ArrayBuffer, open: boolean) => (
    <DocxEditor
      experimentalWorkerOpen={false}
      ref={ref}
      onReady={load.onReady}
      onError={load.onError}
      showToolbar={false}
      documentBuffer={documentBuffer}
      commentsSidebarOpen={open}
      onCommentsSidebarOpenChange={value => sidebar.push(value)}
    />
  );
  const view = render(element(fixture('Document A', true), true));
  await load.wait();
  const first = ref.current!.getEditorRef()!.getYrsSession()!;
  await sidebarCommitted(first);
  expect(view.container.querySelector('.docx-tracked-change-card')).not.toBeNull();
  sidebar.length = 0;

  view.rerender(element(fixture('Document B'), false));
  await load.wait();
  const editor = ref.current!.getEditorRef()!;
  const session = editor.getYrsSession()!;
  expect(session).not.toBe(first);
  await sidebarCommitted(session);
  expect(sidebar).toEqual([]);
  const { paraId, text } = session.paragraphs('body')[0]!;
  act(() => {
    session.insertText({ story: 'body', paraId, offset: text.length }, ' added', {
      name: 'User', date: '2026-09-29T00:00:00Z',
    });
    editor.syncYrsInputState(true, ['body']);
  });
  await sidebarCommitted(session);
  expect(sidebar).toEqual([true]);
});

test('a user revision after a swap can auto-open the sidebar again', async () => {
  const sidebar: boolean[] = [];
  const ref = createRef<DocxEditorRef>();
  const element = (documentBuffer: ArrayBuffer) => (
    <DocxEditor
      experimentalWorkerOpen={false}
      ref={ref}
      documentBuffer={documentBuffer}
      onCommentsSidebarOpenChange={(open) => sidebar.push(open)}
    />
  );
  const view = render(element(fixture('Document A', true)));
  await until(
    () =>
      ref.current?.commands.getState('save').enabled === true &&
      view.container.querySelector('.docx-tracked-change-card') != null
  );
  const firstSession = ref.current!.getEditorRef()!.getYrsSession()!;
  view.rerender(element(fixture('Document B')));
  await until(
    () =>
      ref.current?.commands.getState('save').enabled === true &&
      ref.current.getEditorRef()?.getYrsSession() != null &&
      ref.current.getEditorRef()?.getYrsSession() !== firstSession
  );
  expect(ref.current!.commands.getState('commentsSidebar').active).toBe(false);
  expect(view.container.querySelector('.docx-tracked-change-card')).toBeNull();
  expect(sidebar.filter(Boolean)).toHaveLength(1);

  const session = ref.current!.getEditorRef()!.getYrsSession()!;
  const paragraph = session.paragraphs('body')[0]!;
  const typed = await act(() =>
    ref.current!.applyEdits({
      expectVersion: session.version(),
      steps: [
        {
          op: 'insertText',
          target: { kind: 'paragraph', story: 'body', paraId: paragraph.paraId },
          at: 'end',
          text: ' user revision',
          suggest: { author: 'User', date: '2026-09-29T00:00:00Z' },
        },
      ],
    })
  );
  expect(typed).toMatchObject({ ok: true, applied: true });
  await until(() => view.container.querySelector('.docx-tracked-change-card') != null);
  expect(sidebar.filter(Boolean)).toHaveLength(2);
  expect(ref.current!.commands.getState('commentsSidebar').active).toBe(true);
}, 15_000);
