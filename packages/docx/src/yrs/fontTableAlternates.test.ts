import { expect, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { toBytes } from '../docx/rezip/parts';
import { buildResidentRegionLayoutRequest, computeLayout, getLayoutKernelInputs } from '../editor/computeLayout';
import { createRustMeasureSource, type ResidentFontRequirement } from '../layout/measure';
import { preloadEditWasm } from '../wasm/edit';
import { engineKind } from '../wasm/engineEdit';
import { rezipContainer } from '../wasm/opc';
import { createYrsSession } from './index';

const condensed = '<w:panose1 w:val="020F0506020204030204"/><w:family w:val="swiss"/>';
const liberation = new Uint8Array(readFileSync(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));

function documentIn(family: string, hints: string): Uint8Array {
  const w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const rels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const kind = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  return rezipContainer({
    '[Content_Types].xml': toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Override PartName="/word/document.xml" ContentType="${kind}.document.main+xml"/>
      <Override PartName="/word/fontTable.xml" ContentType="${kind}.fontTable+xml"/>
    </Types>`),
    '_rels/.rels': toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="${rels}/officeDocument" Target="word/document.xml"/></Relationships>`),
    'word/_rels/document.xml.rels': toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="${rels}/fontTable" Target="fontTable.xml"/></Relationships>`),
    'word/fontTable.xml': toBytes(`<w:fonts ${w}><w:font w:name="${family}">${hints}</w:font></w:fonts>`),
    'word/document.xml': toBytes(`<w:document ${w}><w:body><w:p><w:r><w:rPr><w:rFonts w:ascii="${family}" w:hAnsi="${family}"/></w:rPr>
      <w:t>Silver lanterns in the courtyard</w:t></w:r></w:p></w:body></w:document>`),
  });
}

/** The width of the document's line as the editor lays it out with the default fonts and the app's `supplied` family. */
async function lineWidth(family: string, hints = '', supplied?: string): Promise<number> {
  const session = await createYrsSession({ clientId: 3430 });
  const source = createRustMeasureSource({ engine: session });
  if (supplied) source.setEmbeddedFaces([], [{ family: supplied, weight: 'normal', style: 'normal', data: liberation.slice().buffer, subsetted: false }]);
  try {
    const { document } = session.openDocx(documentIn(family, hints), true);
    const request = buildResidentRegionLayoutRequest(document, 24, {});
    const requirements = JSON.parse(session.layoutFontRequirementsJson(JSON.stringify(request))) as ResidentFontRequirement[];
    await source.prepareFontRequirements(requirements);
    const measurement = source.measurementConfigForRequirements(requirements)!;
    const { layout } = computeLayout({ document, pageGap: 24, session, renderEnv: {}, measurement });
    const { measure } = getLayoutKernelInputs(layout)!.measured[0]!;
    if (measure.kind !== 'paragraph') throw new Error('Expected a paragraph');
    return measure.lines[0]!.width;
  } finally {
    source.clear();
    session.destroy();
  }
}

test.skipIf(engineKind !== 'wasm')('font table hints lay a missing family out as native rendering does', async () => {
  const wasm = new URL('../wasm/generated/edit/docx_edit_bg.wasm', import.meta.url);
  await preloadEditWasm(new Uint8Array(readFileSync(wasm)));
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const calibri = await lineWidth('Calibri');
    const arial = await lineWidth('Arial', '', 'Arial');
    expect(Math.abs(calibri - arial)).toBeGreaterThan(1);
    expect(await lineWidth('Garden')).toBeCloseTo(arial, 3);
    expect(await lineWidth('Garden', condensed)).toBe(calibri);
    expect(await lineWidth('Garden', `<w:altName w:val="Willow, Calibri"/>`)).toBe(calibri);
    expect(await lineWidth('Garden', condensed, 'Garden')).toBeCloseTo(arial, 3);
    expect(await lineWidth('Calibri', '<w:altName w:val="Arial"/>', 'Arial')).toBe(calibri);
    const narrow = await lineWidth('Aptos Narrow');
    expect(await lineWidth('Aptos Narrow', '<w:altName w:val="Calibri"/>')).toBe(narrow);
    expect(await lineWidth('Aptos Narrow', '', 'Calibri')).toBeCloseTo(arial, 3);
  } finally { warn.mockRestore(); }
});
