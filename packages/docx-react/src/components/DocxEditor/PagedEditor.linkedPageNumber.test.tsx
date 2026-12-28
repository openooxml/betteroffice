import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();

import { useState } from 'react';
import type { Document } from '@betteroffice/docx/types/document';
import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import { saveYrsDocx } from '@betteroffice/docx/yrs';
import { unzipContainer } from '../../../../docx/src/wasm/opc';
import { makeDocx } from '../../../../docx/src/yrs/__fixtures__/structureKeptDocx';
import { PagedEditor } from './PagedEditor';
import type { PagedEditorCommandBridge } from './hooks/usePagedEditorRefApi';
import { useYrsCoreSession, type YrsCoreSession } from './hooks/useYrsCoreSession';

const { act, cleanup, render } = await import('@testing-library/react');
const FONT = resolve(import.meta.dir, '../../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf');

beforeAll(async () => {
  if (!window.document.fonts) {
    Object.defineProperty(window.document, 'fonts', {
      value: { addEventListener: () => {}, removeEventListener: () => {} },
      configurable: true,
    });
  }
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(
    import.meta.dir, '../../../../docx/src/wasm/generated/edit/docx_edit_bg.wasm'
  ))));
}, 30_000);
afterEach(cleanup);
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

function Harness({ bytes, bridge, core }: {
  bytes: Uint8Array;
  bridge: { current: PagedEditorCommandBridge | null };
  core: { current: YrsCoreSession | null };
}) {
  const [host, setHost] = useState<Document | null>(null);
  const value = useYrsCoreSession(true, host, null, bytes, 0, undefined, { onHostDocument: (next) => setHost(next.document) });
  core.current = host ? value : null;
  return (
    <PagedEditor document={host} yrsCore={value} commandBridgeRef={bridge}
      measurementFontProvider={{ resolve: () => () => Promise.resolve(readFileSync(FONT).buffer as ArrayBuffer) }} />
  );
}

const run = (inner: string) => `<w:r>${inner}</w:r>`;
const mark = (type: string) => run(`<w:fldChar w:fldCharType="${type}"/>`);
const page = `${mark('begin')}${run('<w:instrText xml:space="preserve"> PAGEREF One \\h </w:instrText>')}${mark('separate')}${run('<w:t>42</w:t>')}${mark('end')}`;
const title = `${run('<w:t>Intro</w:t>')}${run('<w:tab/>')}`;

test.each([
  ['only a page number', page, '42', true],
  ['a title and its page number', `${title}${page}`, 'Intro\t42', true],
  ['a page number that gets another text', page, '43', false],
] as const)('without a worker, a new address for a link with %s', async (_, content, displayText, kept) => {
  const bytes = makeDocx(`<w:p><w:hyperlink w:anchor="One">${content}</w:hyperlink></w:p>`);
  const bridge: { current: PagedEditorCommandBridge | null } = { current: null };
  const core: { current: YrsCoreSession | null } = { current: null };
  render(<Harness bytes={bytes} bridge={bridge} core={core} />);
  const deadline = Date.now() + 5000;
  while (!(core.current?.session && bridge.current?.session()) && Date.now() < deadline) {
    await act(async () => { await new Promise((next) => setTimeout(next, 10)); });
  }
  const session = core.current!.session!;
  act(() => {
    session.setSelection({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 1 });
    expect(bridge.current!.command({ type: 'setHyperlink', href: '#Two', displayText, editExisting: true })).toBe(true);
  });
  const saved = await saveYrsDocx(session, { updateModifiedDate: false });
  const xml = new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
  expect(xml).toMatch(/<w:hyperlink[^>]* w:anchor="Two"/);
  expect(xml.includes('PAGEREF One')).toBe(kept);
  const shown = [...xml.matchAll(/<w:t[ >][^<]*|<w:tab\/>/g)].map(([text]) => text === '<w:tab/>' ? '\t' : text.replace(/^<[^>]*>/, ''));
  expect(shown.join('')).toBe(displayText);
});
