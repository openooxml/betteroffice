import JSZip from 'jszip';

const WRONG = '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Wrong" sheetId="1" r:id="rId1"/></sheets></workbook>';

/** `bytes` with its workbook in xl/workbook2.xml, and in xl/workbook.xml one that nothing links. */
export async function linkedElsewhere(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const text = (name: string) => zip.file(name)!.async('string');
  const [workbook, links, types, packageLinks] = await Promise.all(
    ['xl/workbook.xml', 'xl/_rels/workbook.xml.rels', '[Content_Types].xml', '_rels/.rels'].map(text));
  const own = types!.match(/<Override[^>]*PartName="\/xl\/workbook\.xml"[^>]*\/>/)![0];
  zip.file('xl/workbook2.xml', workbook!).file('xl/_rels/workbook2.xml.rels', links!).file('xl/workbook.xml', WRONG);
  zip.file('[Content_Types].xml', types!.replace(own, own.replace('workbook.xml', 'workbook2.xml') + own));
  zip.file('_rels/.rels', packageLinks!.replace('xl/workbook.xml', 'xl/workbook2.xml'));
  return zip.generateAsync({ type: 'uint8array' });
}
