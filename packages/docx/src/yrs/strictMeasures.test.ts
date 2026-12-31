import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);

const PACKAGE = 'http://schemas.openxmlformats.org/package/2006', KINDS = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
const TRANSITIONAL = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', STRICT = 'http://purl.oclc.org/ooxml/wordprocessingml/main';

/** The same document with its measures in units, as Strict files have them, or as bare numbers. */
function body(units: boolean): string {
  const m = (unit: string, bare: number) => units ? unit : String(bare);
  const line = (id: number, text: string, paragraph = '', run = '') => `<w:p w14:paraId="1000000${id}"><w:pPr>${paragraph}</w:pPr><w:r><w:rPr>${run}</w:rPr><w:t>${text}</w:t></w:r></w:p>`;
  return line(1, 'First line') +
    line(2, 'Spacing', `<w:spacing w:before="${m('12pt', 240)}" w:after="${m('8pt', 160)}" w:line="${m('12.95pt', 259)}" w:lineRule="auto"/><w:ind w:start="${m('36pt', 720)}" w:end="${m('1cm', 567)}" w:hanging="${m('0.25in', 360)}"/>`) +
    line(3, 'Tabs', `<w:tabs><w:tab w:val="right" w:pos="${m('467.50pt', 9350)}"/></w:tabs><w:ind w:firstLine="${m('18pt', 360)}"/>`) +
    line(4, 'Frame', `<w:framePr w:w="${m('100pt', 2000)}" w:h="${m('50pt', 1000)}" w:x="${m('20pt', 400)}" w:y="${m('10mm', 567)}"/>`) +
    line(5, 'Letters', '', `<w:spacing w:val="${m('-1pt', -20)}"/><w:w w:val="${units ? '90%' : '90'}"/><w:kern w:val="${m('16pt', 32)}"/><w:position w:val="${m('3pt', 6)}"/><w:sz w:val="${m('10.5pt', 21)}"/><w:szCs w:val="${m('11pt', 22)}"/>`) +
    `<w:tbl><w:tblPr><w:tblpPr w:leftFromText="${m('9pt', 180)}" w:rightFromText="${m('9pt', 180)}" w:tblpX="${m('1in', 1440)}" w:tblpY="${m('5pt', 100)}"/><w:tblW w:w="${units ? '50%' : '2500'}" w:type="pct"/><w:tblCellSpacing w:w="${m('1pt', 20)}" w:type="dxa"/><w:tblInd w:w="${m('5pt', 100)}" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="${m('155.85pt', 3117)}"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="${m('30pt', 600)}"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="${m('155.85pt', 3117)}" w:type="dxa"/></w:tcPr>${line(6, 'Cell')}</w:tc></w:tr></w:tbl>` +
    line(7, 'Last line');
}

const file = (units: boolean, w = STRICT) => new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries({
  '[Content_Types].xml': `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  '_rels/.rels': `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${KINDS}/officeDocument" Target="word/document.xml"/></Relationships>`,
  'word/document.xml': `<w:document xmlns:w="${w}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>${body(units)}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`,
}).map(([path, xml]) => [path, toBytes(xml)]))));

async function saved(bytes: Uint8Array, joined: boolean, edit: (session: YrsSession) => void): Promise<string> {
  const opener = await createYrsSession({ clientId: 7 }), peer = joined ? await createYrsSession({ clientId: 9 }) : null;
  try {
    opener.openDocx(bytes.slice(), true);
    if (peer) {
      const host = peer.openDocx(bytes.slice(), false), state = opener.encodeState();
      peer.bootstrapPeerWithProvenance(state, opener.encodePeerMetadata(), bytes.slice(), host, opener.encodeEditProvenanceForTransfer(state));
    }
    const session = peer ?? opener;
    edit(session);
    const { bytes: out } = await saveYrsDocx(session, { updateModifiedDate: false });
    return new TextDecoder().decode(unzipContainer(new Uint8Array(out))['word/document.xml']);
  } finally { peer?.destroy(); opener.destroy(); }
}

const type = (session: YrsSession, paraId = '10000001') => { session.insertText({ story: 'body', paraId, offset: 1 }, 'q'); };
const EDITS: Array<[string, (session: YrsSession) => void]> = [
  ['a letter', (session) => type(session)],
  ['a letter in a line with measures', (session) => type(session, '10000002')],
  ['a letter and new margins', (session) => { type(session); session.setSectionProperties(session.listSections().length, { margins: { left: 2880 } }); }],
  ['a letter taken back and another', (session) => { type(session, '10000003'); session.undo(); type(session); }],
];

for (const joined of [false, true]) for (const [name, edit] of EDITS) {
  test(`measures with units are saved as the bare numbers of other files after ${name}${joined ? ', joined' : ''}`, async () => {
    const withUnits = await saved(file(true), joined, edit);
    expect(withUnits).toContain('w:w="3117"');
    expect(withUnits).toBe(await saved(file(false), joined, edit));
  });
}

test('lines nobody touched keep their units in a file with the usual names', async () => {
  const text = await saved(file(true, TRANSITIONAL), false, (session) => type(session));
  expect(text).toContain('w:line="12.95pt"');
  expect(text).toContain('<w:tcW w:w="155.85pt" w:type="dxa"/>');
});
