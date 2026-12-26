import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, expect, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { createRef, useLayoutEffect } from 'react';
import { toBytes } from '@betteroffice/docx/docx/rezip/parts';
import { unzipContainer } from '@betteroffice/docx/docx/wasm';
import { preloadOpcWasm } from '@betteroffice/docx/wasm/opc';
import { preloadParseWasm } from '@betteroffice/docx/wasm/parse';
import {
  buildDocxFromParts,
  preloadSeedParityWasm,
} from '@betteroffice/docx/yrs/projectionParity.support';
import { DocxEditor, type DocxEditorRef } from '../../DocxEditor';
import type { DocxCommandArgs, DocxCommandId } from '../../../commands/types';
import { setupWorkerEngine } from '../__fixtures__/workerEngine';
import {
  usePeerlessEditSession,
  type PeerlessEditSessionBinding,
} from '../hooks/usePeerlessEditSession';
import {
  resetEngineChoiceForTests,
  setMissingWorkerCapabilitiesForTests,
} from '../internals/engineChoice';
import * as paged from './PeerlessPagedEditor';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, render, waitFor } = await import('@testing-library/react');
setupWorkerEngine();

beforeAll(async () => {
  const generated = new URL('../../../../../docx/src/wasm/generated/', import.meta.url);
  await preloadSeedParityWasm();
  await preloadOpcWasm(new Uint8Array(readFileSync(new URL('opc/ooxml_opc_bg.wasm', generated))));
  await preloadParseWasm(new Uint8Array(readFileSync(new URL('parse/docx_parse_bg.wasm', generated))));
}, 30_000);
afterEach(resetEngineChoiceForTests);
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

const WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function onePage() {
  return buildDocxFromParts(
    new Map([
      [
        'word/document.xml',
        toBytes(
          `<w:document xmlns:w="${WORD}"><w:body><w:p><w:r><w:t>One</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`
        ),
      ],
    ])
  );
}

async function mountEditor() {
  const ref = createRef<DocxEditorRef>();
  let binding: PeerlessEditSessionBinding | undefined;
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
    drawImage() {},
    save() {},
    restore() {},
    setTransform() {},
    clearRect() {},
  } as unknown as CanvasRenderingContext2D);
  const canvases = new Map<number, HTMLCanvasElement>();
  const canvasForPage = ({ pageIndex }: { pageIndex: number }) => {
    if (!canvases.has(pageIndex)) canvases.set(pageIndex, document.createElement('canvas'));
    return canvases.get(pageIndex)!;
  };
  const surface = spyOn(paged, 'PeerlessPagedEditor').mockImplementation(function Surface({
    sessionOptions,
    onReady,
  }) {
    const session = usePeerlessEditSession({ ...sessionOptions, canvasForPage });
    useLayoutEffect(() => {
      if (session.status === 'ready') {
        binding = session.binding;
        onReady?.(binding);
      }
    }, [session, onReady]);
    return null;
  });
  const { unmount } = render(
    <DocxEditor ref={ref} documentBuffer={onePage()} fontSource="backstop" showToolbar={false} />
  );
  await waitFor(
    () => {
      const geometry = binding?.viewStore.getSnapshot().geometry;
      if (!geometry || geometry.layoutProvisional) throw new Error('Waiting for the complete layout');
    },
    { timeout: 10_000 }
  );
  const run = async <K extends DocxCommandId>(id: K, args: DocxCommandArgs[K]) => {
    let result: Awaited<ReturnType<DocxEditorRef['commands']['execute']>> | undefined;
    await act(async () => {
      result = await ref.current!.commands.execute(id, args);
    });
    return result;
  };
  const saved = async () => {
    let bytes: ArrayBuffer | null = null;
    await act(async () => {
      bytes = await ref.current!.save();
    });
    const files = unzipContainer(new Uint8Array(bytes!));
    const text = (path: string) => (files[path] ? new TextDecoder().decode(files[path]) : '');
    return { document: text('word/document.xml'), notes: text('word/footnotes.xml') };
  };
  return {
    run,
    saved,
    part: () => binding!.viewStore.getSnapshot().editState?.activePart ?? null,
    close: () => {
      unmount();
      surface.mockRestore();
      context.mockRestore();
    },
  };
}

test('the mounted editor adds a footnote, opens it and removes it from inside the note', async () => {
  setMissingWorkerCapabilitiesForTests([]);
  const editor = await mountEditor();
  try {
    expect(await editor.run('removeFootnote', null)).toMatchObject({ ok: false });
    expect(await editor.run('insertFootnote', null)).toMatchObject({ ok: true });
    expect(editor.part()).toMatchObject({ kind: 'footnote', noteId: 1 });
    expect(await editor.run('insertFootnote', null)).toMatchObject({ ok: false, failure: { code: 'unsupported-story' } });

    const added = await editor.saved();
    expect(added.document).toContain('<w:footnoteReference w:id="1"/>');
    expect(added.notes).toContain('<w:footnote w:id="1">');

    expect(await editor.run('removeFootnote', null)).toMatchObject({ ok: true });
    expect(editor.part()).toBeNull();
    const removed = await editor.saved();
    expect(removed.document).not.toContain('footnoteReference');
    expect(removed.notes).not.toContain('<w:footnote w:id="1">');

    expect(await editor.run('undo', null)).toMatchObject({ ok: true });
    expect((await editor.saved()).notes).toContain('<w:footnote w:id="1">');
  } finally {
    editor.close();
  }
}, 60_000);
