import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, beforeEach, expect, spyOn, test } from 'bun:test';
import { createRef, useLayoutEffect } from 'react';
import { toBytes } from '@betteroffice/docx/docx/rezip/parts';
import type { DisplayList } from '@betteroffice/docx/layout/render';
import type { DocxEngineWorkerRequest } from '@betteroffice/docx/yrs/residentEngineWorkerProtocol';
import {
  buildDocxFromParts,
  preloadSeedParityWasm,
} from '@betteroffice/docx/yrs/projectionParity.support';
import type { DocxEditorProps, DocxEditorRef } from '../DocxEditor';
import { setupWorkerEngine } from './__fixtures__/workerEngine';
import { usePeerlessEditSession } from './hooks/usePeerlessEditSession';
import { resetEngineChoiceForTests, setMissingWorkerCapabilitiesForTests } from './internals/engineChoice';
import { onPresented } from './internals/layoutProvenance';
import { LEGACY_SYNC_API_PROP } from './peerless/contracts';
import * as paged from './peerless/PeerlessPagedEditor';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { render, waitFor } = await import('@testing-library/react');
const { DocxEditor } = await import('../DocxEditor');

const opens: Array<{ type: string; preview: boolean; name?: string }> = [];
setupWorkerEngine((worker) => {
  const post = worker.postMessage.bind(worker);
  worker.postMessage = (message, transfer) => {
    const request = message as DocxEngineWorkerRequest;
    if (request.type === 'open') {
      opens.push({ type: 'open', preview: request.previewBlocks !== undefined, name: request.localizedNormalName });
    } else if (request.type === 'openSource') {
      const { cut, localizedNormalName: name } = request.source;
      opens.push({ type: 'openSource', preview: cut !== undefined, name });
    }
    post(message, transfer);
  };
});

beforeAll(async () => {
  if (!document.fonts) {
    Object.defineProperty(document, 'fonts', {
      configurable: true,
      value: { addEventListener() {}, removeEventListener() {}, ready: Promise.resolve() },
    });
  }
  await preloadSeedParityWasm();
}, 30_000);
beforeEach(() => {
  setMissingWorkerCapabilitiesForTests([]);
});
afterEach(() => {
  opens.length = 0;
  resetEngineChoiceForTests();
});
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

/** Normal is 20 pt, the localized style 10 pt. */
function localizedDocx(): Uint8Array {
  const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const style = (id: string, name: string, size: number, attrs = '') =>
    `<w:style w:type="paragraph"${attrs} w:styleId="${id}"><w:name w:val="${name}"/><w:rPr><w:sz w:val="${size}"/></w:rPr></w:style>`;
  return buildDocxFromParts(new Map([
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/></Relationships>`)],
    ['word/styles.xml', toBytes(`<w:styles xmlns:w="${word}">${style('Base', 'Normal', 40, ' w:default="1"')}${style('Local', 'Normalny', 20)}</w:styles>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${word}"><w:body><w:p><w:r><w:t>Sized</w:t></w:r></w:p>
      <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`)],
  ]));
}

function textSizes(pages: DisplayList['pages']): number[] {
  return pages.flatMap((page) => page.primitives.flatMap((primitive) => {
    if (primitive.kind === 'glyphRun') return [Math.round(primitive.size * 0.75)];
    if (primitive.kind !== 'text') return [];
    return [Math.round(Number(/([\d.]+)px/.exec(primitive.font)?.[1]) * 0.75)];
  }));
}

/** The point sizes the async worker editor lays the text out with. */
async function workerEditorSizes(props: DocxEditorProps): Promise<number[]> {
  const canvases = new Map<number, HTMLCanvasElement>();
  const canvasForPage = ({ pageIndex }: { pageIndex: number }) => {
    if (!canvases.has(pageIndex)) canvases.set(pageIndex, document.createElement('canvas'));
    return canvases.get(pageIndex)!;
  };
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
    drawImage() {}, save() {}, restore() {}, setTransform() {}, clearRect() {},
  } as unknown as CanvasRenderingContext2D);
  let sizes: number[] = [];
  const surface = spyOn(paged, 'PeerlessPagedEditor').mockImplementation(function Surface({ sessionOptions, onReady }) {
    const session = usePeerlessEditSession({ ...sessionOptions, canvasForPage });
    useLayoutEffect(() => {
      if (session.status !== 'ready') return;
      onReady?.(session.binding);
      const pages = session.binding.viewStore.getSnapshot().geometry?.pages ?? [];
      sizes = textSizes(pages.flatMap(({ displayPage }) => (displayPage ? [displayPage] : [])));
    }, [session, onReady]);
    return null;
  });
  try {
    render(<DocxEditor {...props} showToolbar={false} fontSource="backstop" />);
    await waitFor(() => expect(sizes).not.toEqual([]), { timeout: 10_000 });
    return sizes;
  } finally {
    surface.mockRestore();
    context.mockRestore();
  }
}

/** The point sizes of every display list the legacy editor paints, a preview's too. */
async function legacyEditorSizes(props: DocxEditorProps): Promise<number[]> {
  const sizes: number[] = [];
  const errors: Error[] = [];
  const ref = createRef<DocxEditorRef>();
  const off = onPresented((list) => sizes.push(...textSizes((list as DisplayList).pages)));
  try {
    render(<DocxEditor {...props} ref={ref} showToolbar={false} onError={(error) => errors.push(error)} />);
    await waitFor(() => {
      expect(errors).toEqual([]);
      expect(sizes).not.toEqual([]);
    }, { timeout: 10_000 });
    expect(await ref.current!.whenLayoutComplete({ timeoutMs: 10_000 })).toBe(1);
    return [...new Set(sizes)];
  } finally {
    off();
  }
}

for (const [localizedNormalName, size] of [['Normalny', 10], [undefined, 20], ['Standard', 20]] as const) {
  test(`the worker editor opens with localizedNormalName=${localizedNormalName}`, async () => {
    const sizes = await workerEditorSizes({ documentBuffer: localizedDocx(), localizedNormalName, previewFirstPage: true });
    expect(new Set(sizes)).toEqual(new Set([size]));
    expect(opens).toEqual([
      { type: 'openSource', preview: true, name: localizedNormalName },
      { type: 'openSource', preview: false, name: localizedNormalName },
    ]);
  }, 30_000);

  test(`the synchronous editor's worker opens with localizedNormalName=${localizedNormalName}`, async () => {
    const props: DocxEditorProps = { [LEGACY_SYNC_API_PROP]: true, documentBuffer: localizedDocx(), localizedNormalName, previewFirstPage: true };
    expect(await legacyEditorSizes(props)).toEqual([size]);
    expect(opens).toEqual([
      { type: 'open', preview: true, name: localizedNormalName },
      { type: 'open', preview: false, name: localizedNormalName },
    ]);
  }, 30_000);

  for (const previewFirstPage of [false, true]) {
    test(`the main thread opens with localizedNormalName=${localizedNormalName}, previewFirstPage=${previewFirstPage}`, async () => {
      const props = { experimentalWorkerOpen: false, documentBuffer: localizedDocx(), localizedNormalName, previewFirstPage };
      expect(await legacyEditorSizes(props)).toEqual([size]);
      expect(opens).toEqual([]);
    }, 30_000);
  }
}
