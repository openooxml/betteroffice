import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import * as engine from './engineEdit';
import { preloadEditWasm } from './edit';

const font = new Uint8Array(readFileSync(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
const encoder = new TextEncoder();
let docx: Uint8Array;

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(new URL('./generated/edit/docx_edit_bg.wasm', import.meta.url))));
  docx = engine.rezip_docx({
    '[Content_Types].xml': encoder.encode('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'),
    '_rels/.rels': encoder.encode('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'),
    'word/document.xml': encoder.encode('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hello PDF</w:t></w:r></w:p><w:sectPr/></w:body></w:document>'),
  });
}, 30_000);

function displayList(session: engine.EditSession): string {
  const face = session.register_measure_font(font);
  const fontChains = { 'calibri|0|0': [face], 'calibri|1|0': [face] };
  const materialized = JSON.parse(session.materialize_docx()) as { document: { package: { theme: { colorScheme: Record<string, string> } } } };
  const layout = session.layout_document_with_regions_json(JSON.stringify({
    bodyStory: 'body',
    regions: { sections: [{ sectionId: 'main', properties: {
      pageWidth: 4320, pageHeight: 2880, marginTop: 300, marginRight: 300, marginBottom: 300, marginLeft: 300,
    } }] },
    measurement: { fontChains, defaults: { fontSize: 11, fontFamily: 'Calibri' }, authoritativeShaping: true },
    renderEnv: {},
    theme: materialized.document.package.theme.colorScheme,
  }));
  return session.build_display_list_json(JSON.stringify({ ...JSON.parse(layout), fontChains }));
}

test('wasm sessions export pages as vector PDF', () => {
  const session = new engine.EditSession(71);
  try {
    session.open_docx(docx, true, 'opening');
    const list = displayList(session);
    const pdf = session.exportPdf(list, JSON.stringify({ title: 'Wasm smoke' }));
    expect(String.fromCharCode(...pdf.bytes.slice(0, 5))).toBe('%PDF-');
    expect(pdf.bytes.length).toBeGreaterThan(1000);
    expect(pdf.warnings).toEqual([]);
    let refusal = '';
    try {
      session.exportPdf(list, '{"pages":[]}');
    } catch (error) {
      refusal = String(error);
    }
    expect(refusal).toContain('pdf-invalid');
  } finally {
    session.free();
  }
});
