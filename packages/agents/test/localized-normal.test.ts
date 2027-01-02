import { expect, test } from 'bun:test';
import { engines } from '#agents-engines';
import JSZip from 'jszip';
import { attachDocx } from '../src';
import { renderDocxPage } from '../src/render';
import { fixture } from './fixture';

/** Twenty-five lines that fill two pages at the built-in Normal's 20 pt and one page at the localized 10 pt. */
async function open(localizedNormalName?: string) {
  const zip = await JSZip.loadAsync(await fixture());
  const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const style = (id: string, name: string, size: number, attrs = '') =>
    `<w:style w:type="paragraph"${attrs} w:styleId="${id}"><w:name w:val="${name}"/><w:rPr><w:sz w:val="${size}"/></w:rPr></w:style>`;
  zip.file('word/styles.xml', `<w:styles xmlns:w="${word}">${style('Base', 'Normal', 40, ' w:default="1"')}${style('Local', 'Normalny', 20)}</w:styles>`);
  const xml = await zip.file('word/document.xml')!.async('string');
  const lines = Array.from({ length: 25 }, (_, index) => `<w:p><w:r><w:t>Line ${index + 1}</w:t></w:r></w:p>`).join('');
  zip.file('word/document.xml', xml.replace(/<w:body>[\s\S]*?(?=<w:sectPr>)/, `<w:body>${lines}`));
  const { module } = await engines.load('docx');
  const session = await module.yrs.createYrsSession({ localizedNormalName });
  session.openDocx(await zip.generateAsync({ type: 'uint8array' }), true);
  return session;
}

for (const [name, pages] of [['Normalny', 1], [undefined, 2]] as const) {
  test(`unsized text previews on ${pages} page(s) with the localized Normal name ${name}`, async () => {
    const session = await open(name);
    const lines = session.paragraphs('body');
    session.formatRange({ story: 'body', start: { paraId: lines[0].paraId, offset: 0 }, end: { paraId: lines[24].paraId, offset: 7 } }, { fontSize: null });
    const doc = attachDocx(session, { renderer: renderDocxPage });
    try {
      expect((await renderDocxPage(session, 1)).pageCount).toBe(pages);
      expect((await doc.render(1)).pageCount).toBe(pages);
    } finally { doc.close(); session.destroy(); }
  });
}

test('an attached edit exports a size the localized style overrides', async () => {
  const session = await open('Normalny');
  const doc = attachDocx(session);
  try {
    const { version, matches } = doc.grep({ query: 'Line 25' });
    await doc.edit({ version, edits: [{ op: 'format_text', match: matches[0].match, fontSizePt: 20 }] });
    const zip = await JSZip.loadAsync(await doc.export());
    expect(await zip.file('word/document.xml')!.async('string')).toContain('<w:sz w:val="40"/>');
  } finally { doc.close(); session.destroy(); }
});
