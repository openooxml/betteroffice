import JSZip from 'jszip';

export async function hostProposalWorkbook(
  sheets: readonly { name: string; visibility?: 'hidden' | 'veryHidden'; protected?: boolean }[] = [
    { name: 'Review' }, { name: 'Other' },
  ],
): Promise<Uint8Array> {
  const zip = new JSZip();
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const overrides = sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('');
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${overrides}</Types>`);
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rels}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  const tabs = sheets.map(({ name, visibility }, i) =>
    `<sheet name="${name}" sheetId="${i + 1}" r:id="rId${i + 1}"${visibility ? ` state="${visibility}"` : ''}/>`).join('');
  zip.file('xl/workbook.xml', `<workbook xmlns="${main}" xmlns:r="${rels}"><sheets>${tabs}</sheets></workbook>`);
  const links = sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${rels}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('');
  zip.file('xl/_rels/workbook.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${links}</Relationships>`);
  for (const [i, sheet] of sheets.entries()) {
    const data = i === 0 ? '<row r="3"><c r="B3"><v>100</v></c></row><row r="100"><c r="A100"><v>1</v></c></row>' : '';
    const protection = sheet.protected ? '<sheetProtection sheet="1"/>' : '';
    zip.file(`xl/worksheets/sheet${i + 1}.xml`, `<worksheet xmlns="${main}"><sheetData>${data}</sheetData>${protection}</worksheet>`);
  }
  return zip.generateAsync({ type: 'uint8array' });
}
