import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { parseDocx } from '../docx';
import { toBytes } from '../docx/rezip/parts';
import { buildResidentRegionLayoutRequest } from '../editor/computeLayout';
import { applyFrameDelta, decodeFrameDelta, type RetainedFrame } from '../layout/render/frameDelta';
import type { Document } from '../types/document';
import { twipsToPixels } from '../utils/units';
import { preloadOpcWasm } from '../wasm/opc';
import { preloadParseWasm } from '../wasm/parse';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { createYrsSession, decodeDocxHostJson, type YrsSession } from './index';
import { buildDocxFromParts, preloadSeedParityWasm } from './projectionParity.support';
import { createResidentEngineSession, type ResidentEngineSession } from './residentEngineSession';
import { ResidentEngineWorkerClient } from './residentEngineWorkerClient';

beforeAll(async () => {
  const wasm = (file: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated', file)));
  await preloadSeedParityWasm();
  await preloadOpcWasm(wasm('opc/ooxml_opc_bg.wasm'));
  await preloadParseWasm(wasm('parse/docx_parse_bg.wasm'));
}, 30_000);

function row(content: string, header = false): string {
  const flag = header ? '<w:tblHeader/>' : '';
  return `<w:tr><w:trPr><w:cantSplit/>${flag}</w:trPr><w:tc>${content}</w:tc></w:tr>`;
}

function table(rows: string): string {
  return `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`;
}

function contextualTable(rows: string): Uint8Array {
  const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  return buildDocxFromParts(new Map([
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rIdStyles" Type="${rel}/styles" Target="styles.xml"/>
      <Relationship Id="rIdSettings" Type="${rel}/settings" Target="settings.xml"/>
    </Relationships>`)],
    ['word/styles.xml', toBytes(`<w:styles xmlns:w="${word}">
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
    </w:styles>`)],
    ['word/settings.xml', toBytes(`<w:settings xmlns:w="${word}"><w:compat>
      <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
    </w:compat></w:settings>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${word}" xmlns:x="${word}"><w:body>
      ${table(rows)}
      <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
    </w:body></w:document>`)],
  ]));
}

function layoutInputs(
  session: Pick<YrsSession, 'layoutFontRequirementsJson' | 'registerFont'>,
  document: Document
) {
  const request = buildResidentRegionLayoutRequest(document, 24, {});
  const requirements = JSON.parse(session.layoutFontRequirementsJson(JSON.stringify(request))) as Array<{ key: string }>;
  const font = session.registerFont(new Uint8Array(readFileSync(
    resolve(import.meta.dir, '../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf')
  )));
  const fontChains = Object.fromEntries(requirements.map(({ key }) => [key, [font]]));
  request.measurement = {
    fontChains,
    defaults: { fontSize: 11, fontFamily: 'Liberation Sans' },
    compat: { noLeading: false, doNotExpandShiftReturn: false },
    authoritativeShaping: true,
  };
  return { input: JSON.stringify(request), extras: JSON.stringify({ fontChains }) };
}

function frameGeometry(frame: RetainedFrame, expectedRows: readonly number[]) {
  const pages = frame.displayList.pages.map(({ width, height, contentBounds, primitives }) => ({
    width, height, contentBounds,
    rows: primitives.flatMap(primitive => {
      if (primitive.kind !== 'text' && primitive.kind !== 'glyphRun') return [];
      if (primitive.text !== 'X' && primitive.text !== 'Y') return [];
      const box = primitive.clipGroup?.clip;
      if (!primitive.cell || !box?.h) throw new Error('Expected a full cell box for each unsplit row');
      const baseline = primitive.kind === 'text' ? primitive.baselineY : primitive.glyphs[0]?.y;
      return [{
        row: primitive.cell.row,
        text: primitive.text,
        x: box.x,
        y: box.y,
        width: box.w,
        height: box.h,
        baseline,
      }];
    }),
  }));
  expect(pages.flatMap(page => page.rows.map(row => row.row))).toEqual([...expectedRows]);
  return pages;
}

function geometry(session: ResidentEngineSession, document: Document, expectedRows: readonly number[]) {
  const { input, extras } = layoutInputs(session, document);
  session.layoutDocumentWithRegionsRetained(input);
  const frame = applyFrameDelta(null, decodeFrameDelta(session.buildDisplayListFrame(extras, 0)));
  return frameGeometry(frame, expectedRows);
}

async function compareOpens(rows: string, expectedRows: readonly number[]) {
  const bytes = contextualTable(rows);
  const document = await parseDocx(bytes.slice().buffer, { preloadFonts: false });
  const fromBytes = await createResidentEngineSession();
  const fromDocument = await createResidentEngineSession();
  try {
    const host = decodeDocxHostJson(fromBytes.openSourceDocx(bytes.slice(), {}), bytes);
    fromDocument.openDocument(document, {});
    expect(geometry(fromDocument, document, expectedRows)).toEqual(geometry(fromBytes, host.document, expectedRows));
  } finally {
    fromDocument.destroy();
    fromBytes.destroy();
  }
}

test('parsed and byte opens agree on contextual cell row heights and page geometry', async () => {
  const cell = '<w:p><w:pPr><w:spacing w:after="720"/><w:contextualSpacing/></w:pPr><w:r><w:t>X</w:t></w:r></w:p>';
  await compareOpens(row(cell).repeat(16), Array.from({ length: 16 }, (_, index) => index));
}, 30_000);

const on = '<w:contextualSpacing/>';
const after = 'w:after="720"';
const both = 'w:before="240" w:after="720"';
const paragraph = (spacing: string, contextual: string) =>
  `<w:p><w:pPr><w:pStyle w:val="Normal"/><w:spacing ${spacing}/>${contextual}</w:pPr><w:r><w:t>X</w:t></w:r></w:p>`;
const spaced = paragraph(both, on);
const plain = paragraph(both, '');

test('layout worker matches the byte-opened table before and after a contextual cell edit', async () => {
  const startWorker = await residentWorkerFactory();
  const client = new ResidentEngineWorkerClient(startWorker());
  const main = await createYrsSession();
  try {
    const rows = Array.from({ length: 16 }, (_, index) => index);
    const { document } = main.openDocx(contextualTable(row(spaced).repeat(rows.length)), true);
    const { input, extras } = layoutInputs(main, document);
    const compare = async (previous: RetainedFrame | null, firstCell: string) => {
      main.adoptResidentWorkerLayout!(input);
      const snapshot = main.residentWorkerSnapshot({
        knownStateVector: client.remoteStateVector(),
        knownFontsRevision: client.syncedFontsRevision(),
      })!;
      const options = { layoutExtras: extras, stateVector: main.encodeStateVector() };
      const reply = previous
        ? await client.sync(snapshot, '', previous.frameEpoch, false, options)
        : await client.bootstrap(snapshot, '', options);
      const remote = applyFrameDelta(previous, decodeFrameDelta(reply.frame));
      main.layoutDocumentWithRegionsRetainedJson(input);
      const local = applyFrameDelta(null, decodeFrameDelta(main.buildDisplayListFrame(extras, 0)));
      const pages = frameGeometry(local, rows);
      expect(frameGeometry(remote, rows)).toEqual(pages);
      expect(pages).toHaveLength(2);
      expect(pages[0]!.rows[0]!.text).toBe(firstCell);
      for (const cell of pages.flatMap(page => page.rows)) {
        expect(cell.height).toBeGreaterThanOrEqual(twipsToPixels(240 + 720));
      }
      return remote;
    };

    const initial = await compare(null, 'X');
    const story = 'body:t0:r0c0';
    const { paraId } = main.paragraphs(story)[0]!;
    main.replaceRange({ story, start: { paraId, offset: 0 }, end: { paraId, offset: 1 } }, 'Y');
    await compare(initial, 'Y');
  } finally {
    client.destroy();
    main.destroy();
  }
}, 30_000);

for (const [name, rows, expectedRows] of [
  ['before only and after only', row(paragraph('w:before="240"', on)) + row(paragraph(after, on)), [0, 1]],
  ['absent', row(paragraph(after, '')), [0]],
  ['off', row(paragraph(after, '<w:contextualSpacing w:val="0"/>')), [0]],
  ['explicit off', row(paragraph(after, '<w:contextualSpacing w:val="off"/>')), [0]],
  ['explicit on', row(paragraph(both, '<w:contextualSpacing w:val="on"/>')), [0]],
  ['alias off', row(paragraph(after, '<w:contextualSpacing x:val="0"/>')), [0]],
  ['alias on', row(paragraph(both, '<w:contextualSpacing x:val="1"/>')), [0]],
  ['lines', row(paragraph('w:beforeLines="100" w:afterLines="50"', on)), [0]],
  ['first', row(spaced + plain), [0, 0]],
  ['last', row(plain + spaced), [0, 0]],
  ['same style', row(spaced + spaced), [0, 0]],
  ['nested', row(table(row(spaced)) + spaced), [0, 0]],
  ['header', row(spaced, true) + row(plain), [0, 1]],
] as const) {
  test(`parsed and byte opens agree on cell geometry: ${name}`, async () => {
    await compareOpens(rows, expectedRows);
  }, 30_000);
}
