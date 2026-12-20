import { expect, setSystemTime, test } from 'bun:test';
import JSZip from 'jszip';
import { parseDocx, repackDocx, setDocumentWatermark } from '../docx';
import { updateFinalSectionProperties } from '../editor/finalSection';
import type { Document } from '../types/document';
import { createYrsSession, saveYrsDocx, yrsToDocument } from './index';
import { sectionPackage } from './sectionTestPackage';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

async function source() {
  const zip = await JSZip.loadAsync(await sectionPackage(true));
  const xml = await zip.file('word/document.xml')!.async('string');
  const types = await zip.file('[Content_Types].xml')!.async('string');
  zip.file('[Content_Types].xml', types.replace('</Types>',
    '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>'));
  zip.file('word/_rels/document.xml.rels',
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="live" Type="${R}/header" Target="header1.xml"/></Relationships>`);
  zip.file('word/header1.xml', `<w:hdr xmlns:w="${W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:p w14:paraId="20000001"><w:r><w:t>Cover</w:t></w:r></w:p></w:hdr>`);
  zip.file('word/document.xml', xml
    .replace('<w:document ', `<w:document xmlns:r="${R}" `)
    .replace('<w:sectPr>', '<w:sectPr><w:headerReference w:type="default" r:id="missingA"/>')
    .replace('</w:p><w:sectPr>', '</w:p><w:sectPr><w:headerReference w:type="default" r:id="missingB"/>' +
      '<w:headerReference w:type="first" r:id="live"/><w:footerReference w:type="even" r:id="missingF"/>'));
  return zip.generateAsync({ type: 'uint8array' });
}

async function missingHeaderSaveScenarios() {
  const results: Record<string, { modelJson: string; savedBytes: Uint8Array }> = {};
  const options = { updateModifiedDate: false };
  const model = (doc: Document) => JSON.stringify(doc.package, (_, value) =>
    value instanceof Map ? [...value] : value);
  setSystemTime(new Date('2030-01-02T03:04:06Z'));
  try {
    const bytes = await source();
    for (const name of ['unedited', 'text', 'final', 'non-final']) {
      const session = await createYrsSession({ clientId: 1215 });
      try {
        const { document } = session.seedFromDocx(bytes, { generation: 'missing-header' });
        if (name === 'text') {
          session.insertText({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 0 }, 'Edited ');
        } else if (name !== 'unedited') {
          const section = name === 'final' ? 'final' : session.listSections()[0]!.closingParagraphId;
          session.setSectionProperties(section, { margins: { left: 1800 } });
        }
        const modelJson = model(yrsToDocument(session, document));
        results[name] = { modelJson, savedBytes: (await saveYrsDocx(session, options)).bytes };
      } finally {
        session.destroy();
      }
    }
    for (const name of ['remove-header', 'watermark']) {
      let doc = await parseDocx(bytes, { preloadFonts: false });
      if (name === 'remove-header') {
        doc.package.headers!.delete('live');
        doc.package.relationships!.delete('live');
        doc.package.document = updateFinalSectionProperties(doc.package.document, props => ({
          ...props, headerReferences: props.headerReferences?.filter(ref => ref.rId !== 'live'),
        }));
      } else {
        doc = setDocumentWatermark(doc, {
          kind: 'text', text: 'DRAFT', font: 'Calibri', color: '#aaaaaa', semitransparent: true, layout: 'diagonal',
        });
      }
      results[name] = { modelJson: model(doc), savedBytes: new Uint8Array(await repackDocx(doc, options)) };
    }
    return results;
  } finally {
    setSystemTime();
  }
}

test('missing header and footer references survive saves and unrelated edits', async () => {
  const scenarios = await missingHeaderSaveScenarios();
  if (process.env.DOCX_COMPARE_SAVES) console.log(JSON.stringify(scenarios));
  for (const [name, { modelJson, savedBytes }] of Object.entries(scenarios)) {
    const zip = await JSZip.loadAsync(savedBytes);
    const xml = await zip.file('word/document.xml')!.async('string');
    const sections = xml.match(/<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/g)!;
    expect(sections, name).toHaveLength(2);
    expect(sections[0], name).toMatch(/<w:headerReference\b[^>]*r:id="missingA"/);
    expect(sections[1], name).toMatch(/<w:headerReference\b[^>]*r:id="missingB"/);
    expect(sections[1], name).toMatch(/<w:footerReference\b[^>]*r:id="missingF"/);
    expect(xml.includes('r:id="live"'), name).toBe(name !== 'remove-header');
    for (const id of ['missingA', 'missingB', 'missingF']) expect(modelJson, name).toContain(id);
    if (name === 'text') expect(xml).toContain('Edited');
    if (name === 'final' || name === 'non-final') {
      expect(sections[name === 'final' ? 1 : 0]).toContain('w:left="1800"');
    }
    if (name === 'watermark') expect(await zip.file('word/header1.xml')!.async('string')).toContain('DRAFT');
  }
}, 30_000);
