import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { toBytes } from '../docx/rezip/parts';
import type { TableBlock } from '../layout/pagination/types';
import { preloadOpcWasm } from '../wasm/opc';
import { preloadParseWasm } from '../wasm/parse';
import { createYrsSession, type YrsSession } from './index';
import { buildDocxFromParts, preloadSeedParityWasm } from './projectionParity.support';
import {
  closeCommandEngines, command, execute, openCommandEngine, selection,
} from './residentCommandTestSupport';
import type { ResidentSaveRecord } from './residentSave';
import { saveYrsDocx } from './saveYrsDocx';

const story = 'body:t0:r0c0';
const paraId = '00000A01';
const range = { story, start: { paraId, offset: 0 }, end: { paraId, offset: 1 } };

beforeAll(async () => {
  const wasm = (file: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated', file)));
  await preloadSeedParityWasm();
  await preloadOpcWasm(wasm('opc/ooxml_opc_bg.wasm'));
  await preloadParseWasm(wasm('parse/docx_parse_bg.wasm'));
}, 30_000);

afterEach(closeCommandEngines);

function source() {
  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const spacing = '<w:spacing w:before="240" w:after="240"/><w:contextualSpacing/>';
  const paragraph = (id: string, text: string) =>
    `<w:p w14:paraId="${id}"><w:pPr><w:pStyle w:val="Normal"/>${spacing}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
  return buildDocxFromParts(new Map([
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/>
      <Relationship Id="settings" Type="${rel}/settings" Target="settings.xml"/>
    </Relationships>`)],
    ['word/settings.xml', toBytes(`<w:settings ${ns}><w:compat>
      <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
    </w:compat></w:settings>`)],
    ['word/styles.xml', toBytes(`<w:styles ${ns}>
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr>${spacing}</w:pPr></w:style>
      <w:style w:type="paragraph" w:styleId="Other"><w:name w:val="Other"/><w:pPr>${spacing}</w:pPr></w:style>
    </w:styles>`)],
    ['word/document.xml', toBytes(`<w:document ${ns} xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>
      <w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>
        ${paragraph(paraId, 'A')}${paragraph('00000A02', 'B')}
      </w:tc></w:tr></w:tbl><w:p w14:paraId="00000A03"/><w:sectPr/>
    </w:body></w:document>`)],
  ]));
}

async function roundTrip(
  editor: Pick<YrsSession, 'yrsBlocksForStory'>,
  route: string,
  change: (style: string) => void,
  save: () => Promise<Uint8Array>
) {
  const table = () => editor.yrsBlocksForStory('body')[0] as TableBlock;
  const first = (block: TableBlock) => block.rows[0]!.cells[0]!.blocks[0];
  expect(first(table())).toMatchObject({ attrs: { styleId: 'Normal', spacing: { before: 0 } } });
  for (const styleId of ['Other', 'Normal']) {
    change(styleId);
    const live = table();
    expect(first(live)).toMatchObject({ attrs: { styleId } });
    const before = styleId === 'Other' || route === 'setParagraphStyle' ? 16 : 0;
    expect(first(live)).toMatchObject({ attrs: { spacing: { before } } });
    const reopened = await createYrsSession({ clientId: 8112 });
    try {
      reopened.openDocx(await save(), true);
      expect(live).toEqual(reopened.yrsBlocksForStory('body')[0] as TableBlock);
    } finally {
      reopened.destroy();
    }
  }
}

for (const route of ['applyParagraphStyle', 'setParagraphStyle', 'pStyle'] as const) {
  test(`restyle_editor_${route}_matches_reopen`, async () => {
    const bytes = source();
    const arm = await openCommandEngine([], { bytes });
    const record: ResidentSaveRecord = { full: false };
    const selected = selection(paraId, 0, 1, story);
    await roundTrip(arm.resident, route, styleId => {
      const intent = route === 'applyParagraphStyle'
        ? command(arm, 'applyParagraphStyle', { selection: selected, styleId })
        : route === 'setParagraphStyle'
          ? command(arm, 'applyEdits', { request: {
              expectVersion: arm.engine.proposalEngine.version(),
              steps: [{ op: 'setParagraphStyle', target: { story, paraId }, styleId }],
            } })
          : command(arm, 'setParagraphAttrs', { selection: selected, attrs: { other: { pStyle: styleId } } });
      expect(execute(arm, intent)).toMatchObject({ status: 'applied' });
    }, async () => new Uint8Array(await arm.resident.save(bytes, arm.hostJson!, undefined, [], record)));
  });
}

const hostRoutes: Record<string, (editor: YrsSession, style: string) => void> = {
  applyParagraphStyle: (editor, style) => editor.applyParagraphStyle(range, style),
  legacy: (editor, style) => editor.applyParagraphStyle({ ...range, end: range.start }, style),
  setParagraphStyle: (editor, styleId) => {
    expect(editor.applyEdits({
      expectVersion: editor.version(),
      steps: [{ op: 'setParagraphStyle', target: { story, paraId }, styleId }],
    })).toMatchObject({ ok: true, applied: true });
  },
  delta_pStyle: (editor, style) => editor.setParagraphAttrs(range, { other: { pStyle: style } }),
  attr_pStyle: (editor, style) => editor.setParagraphAttr(paraId, 'pStyle', style),
  raw_pStyle: (editor, style) =>
    editor.applyRawOps(story, [{ op: 'setEmbedAttr', index: 1, key: 'pStyle', value: style }]),
};

for (const [route, change] of Object.entries(hostRoutes)) {
  test(`restyle_host_${route}_matches_reopen`, async () => {
    const editor = await createYrsSession({ clientId: 8111 });
    try {
      editor.openDocx(source(), true);
      await roundTrip(editor, route, style => change(editor, style), async () => (await saveYrsDocx(editor)).bytes);
    } finally {
      editor.destroy();
    }
  });
}
