import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, expect, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { useLayoutEffect } from 'react';
import { parseDocx } from '@betteroffice/docx/docx';
import { toBytes } from '@betteroffice/docx/docx/rezip/parts';
import { twipsToPixels } from '@betteroffice/docx/utils/units';
import { preloadOpcWasm } from '@betteroffice/docx/wasm/opc';
import { preloadParseWasm } from '@betteroffice/docx/wasm/parse';
import {
  buildDocxFromParts,
  preloadSeedParityWasm,
} from '@betteroffice/docx/yrs/projectionParity.support';
import { DocxEditor, type DocxEditorProps } from '../../DocxEditor';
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
const { render, waitFor } = await import('@testing-library/react');
const openedSources: string[] = [];
setupWorkerEngine((worker) => {
  const post = worker.postMessage.bind(worker);
  worker.postMessage = (message, transfer) => {
    if (message.type === 'openSource') {
      openedSources.push(message.source.document ? 'document' : 'bytes');
    }
    post(message, transfer);
  };
});

beforeAll(async () => {
  const generated = new URL('../../../../../docx/src/wasm/generated/', import.meta.url);
  await preloadSeedParityWasm();
  await preloadOpcWasm(new Uint8Array(readFileSync(new URL('opc/ooxml_opc_bg.wasm', generated))));
  await preloadParseWasm(new Uint8Array(readFileSync(new URL('parse/docx_parse_bg.wasm', generated))));
}, 30_000);

afterEach(() => {
  openedSources.length = 0;
  resetEngineChoiceForTests();
});
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

const rowCount = 16;
const spacing = 720;

function contextualTable() {
  const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const row = `<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:p>
    <w:pPr><w:pStyle w:val="Normal"/><w:spacing w:after="${spacing}"/><w:contextualSpacing/></w:pPr>
    <w:r><w:t>X</w:t></w:r></w:p></w:tc></w:tr>`;
  const relationships = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    <Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/>
    <Relationship Id="settings" Type="${rel}/settings" Target="settings.xml"/>
  </Relationships>`;
  const styles = `<w:styles xmlns:w="${word}">
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  </w:styles>`;
  const settings = `<w:settings xmlns:w="${word}"><w:compat>
    <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
  </w:compat></w:settings>`;
  const document = `<w:document xmlns:w="${word}"><w:body>
    <w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${row.repeat(rowCount)}</w:tbl>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
    </w:sectPr>
  </w:body></w:document>`;
  return buildDocxFromParts(
    new Map([
      ['word/_rels/document.xml.rels', toBytes(relationships)],
      ['word/styles.xml', toBytes(styles)],
      ['word/settings.xml', toBytes(settings)],
      ['word/document.xml', toBytes(document)],
    ])
  );
}

async function editorGeometry(
  source: Pick<DocxEditorProps, 'document' | 'documentBuffer'>,
  readOnly: boolean
) {
  const canvases = new Map<number, HTMLCanvasElement>();
  const canvasForPage = ({ pageIndex }: { pageIndex: number }) => {
    if (!canvases.has(pageIndex)) canvases.set(pageIndex, document.createElement('canvas'));
    return canvases.get(pageIndex)!;
  };
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
    drawImage() {},
    save() {},
    restore() {},
    setTransform() {},
    clearRect() {},
  } as unknown as CanvasRenderingContext2D);
  let binding: PeerlessEditSessionBinding | undefined;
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
  let unmount: (() => void) | undefined;
  try {
    unmount = render(
      <DocxEditor {...source} readOnly={readOnly} fontSource="backstop" showToolbar={false} />
    ).unmount;
    const geometry = await waitFor(
      () => {
        const state = binding?.viewStore.getSnapshot();
        if (!state?.geometry || state.geometry.layoutProvisional) {
          throw new Error('Waiting for the complete layout');
        }
        expect(state.editState?.readOnly).toBe(readOnly);
        return state.geometry;
      },
      { timeout: 10_000 }
    );
    return geometry.pages.map(({ bounds, displayPage }) => {
      if (!displayPage || displayPage.unbuilt) throw new Error('Expected a rendered table page');
      const rows = displayPage.primitives.flatMap((primitive) => {
        if (primitive.kind !== 'text' && primitive.kind !== 'glyphRun') return [];
        if (primitive.text !== 'X') return [];
        const box = primitive.clipGroup?.clip;
        if (!primitive.cell || !box?.h) throw new Error('Missing cell box for an unsplit row');
        return [{ row: primitive.cell.row, x: box.x, y: box.y, width: box.w, height: box.h }];
      });
      const { width, height, contentBounds } = displayPage;
      return { bounds, width, height, contentBounds, rows };
    });
  } finally {
    unmount?.();
    surface.mockRestore();
    context.mockRestore();
  }
}

for (const readOnly of [false, true]) {
  test(`default editor keeps contextual cell spacing on both opens (readOnly=${readOnly})`, async () => {
    setMissingWorkerCapabilitiesForTests([]);
    const bytes = contextualTable();
    const document = await parseDocx(bytes.slice().buffer, { preloadFonts: false });
    const parsed = await editorGeometry({ document }, readOnly);
    const buffered = await editorGeometry({ documentBuffer: bytes }, readOnly);
    expect(openedSources).toEqual(['document', 'bytes']);
    expect(buffered).toEqual(parsed);
    expect(parsed).toHaveLength(2);
    const rows = parsed.flatMap((page) => page.rows);
    expect(rows.map((row) => row.row)).toEqual(Array.from({ length: rowCount }, (_, index) => index));
    for (const row of rows) expect(row.height).toBeGreaterThanOrEqual(twipsToPixels(spacing));
  }, 30_000);
}
