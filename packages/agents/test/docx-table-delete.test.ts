import { expect, test } from 'bun:test';
import JSZip from 'jszip';
import { openDocx } from '../src/document';

const title = '<w:p><w:r><w:rPr><w:noProof/></w:rPr><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing/></mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>Title</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>';
const end = '<w:p><w:r><w:rPr><w:b/></w:rPr><w:lastRenderedPageBreak/><w:t>End</w:t></w:r></w:p>';
const notes = '<w:p><w:r><w:t>Notes</w:t></w:r></w:p>';

async function fixture(cell: boolean, safe: boolean) {
  const zip = new JSZip();
  const first = cell && !safe ? '<w:p/>' : '<w:p><w:r><w:t>Cell</w:t></w:r></w:p>';
  const table = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${first}${cell && safe ? notes : ''}</w:tc></w:tr></w:tbl>`;
  const spacer = '<w:p><w:r><w:t>Spacer</w:t></w:r></w:p>';
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"><w:body>${title}${table}${cell || safe ? spacer : ''}${cell ? '' : notes}${end}</w:body></w:document>`);
  return zip.generateAsync({ type: 'uint8array' });
}

for (const cell of [false, true]) {
  for (const safe of [false, true]) {
    test(`${safe ? 'splices' : 'atomically refuses'} deletion ${cell ? 'inside' : 'after'} a table`, async () => {
      const doc = await openDocx(await fixture(cell, safe));
      try {
        const before = doc.list();
        const target = before.items.find(i => cell && !safe ? !!i.table : i.text.endsWith('Notes'))!.ref;
        const batch = doc.edit({ version: before.version, edits: [
          ...(cell && !safe ? [{ op: 'insert_paragraphs' as const, before: target, paragraphs: [{ text: 'Answer' }] }] : []),
          { op: 'delete_paragraph', paragraph: target },
        ] });
        if (safe) await batch;
        else {
          await expect(batch).rejects.toMatchObject({ code: 'UNSUPPORTED_TARGET', details: { failedIndex: cell ? 1 : 0 } });
          expect(doc.list()).toEqual(before);
        }
        const bytes = await doc.export();
        const saved = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
        expect(saved).toContain(title);
        expect(saved).toContain(end);
        expect(saved.includes(notes)).toBe(!cell && !safe);
        expect(saved).not.toContain('Answer');
        const reopened = await openDocx(bytes);
        try {
          expect(reopened.list().items.map(i => i.text)).toEqual(doc.list().items.map(i => i.text));
        } finally { reopened.close(); }
      } finally { doc.close(); }
    }, 30000);
  }
}
