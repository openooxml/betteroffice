import { createRoot } from 'react-dom/client';
import JSZip from 'jszip';
import { configureFontCdn, configureFonts, type FontDefinition } from '@betteroffice/fonts';
import '@betteroffice/docx-react/styles.css';

const query = new URLSearchParams(location.search);
const format = query.get('format');
const setting = query.get('setting') ?? 'switch';
const route = query.get('route');
const inPage = route === 'page' ? { experimentalWorkerOpen: false as const } : {};
const missingPacks = setting === 'app-preload' ? { fontSource: { bundled: { baseUrl: '/__font_network_missing_packs/' } }, fontLoading: 'preload' as const } : {};
const family = 'Tahoma';
const sample = `${family} sample`;
const office = 'application/vnd.openxmlformats-officedocument';
const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rel = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${r}/${type}" Target="${target}"/>`;
const rels = (...entries: string[]) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries.join('')}</Relationships>`;

function officePackage(main: string, parts: Record<string, string>) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    ${Object.entries(parts).map(([path, type]) => `<Override PartName="/${path}" ContentType="${type}+xml"/>`).join('')}
  </Types>`);
  zip.file('_rels/.rels', rels(rel('main', 'officeDocument', main)));
  return zip;
}

function wordDocument() {
  const main = 'word/document.xml';
  return officePackage(main, { [main]: `${office}.wordprocessingml.document.main` })
    .file(main, `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
      <w:p><w:r><w:rPr><w:rFonts w:ascii="${family}" w:hAnsi="${family}"/></w:rPr><w:t>${sample}</w:t></w:r></w:p>
      <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440"/></w:sectPr>
    </w:body></w:document>`);
}

function presentation() {
  const main = 'ppt/presentation.xml';
  const p = 'http://schemas.openxmlformats.org/presentationml/2006/main';
  const a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  return officePackage(main, { [main]: `${office}.presentationml.presentation.main`, 'ppt/slides/slide1.xml': `${office}.presentationml.slide` })
    .file(main, `<p:presentation xmlns:p="${p}" xmlns:r="${r}"><p:sldIdLst><p:sldId id="256" r:id="slide"/></p:sldIdLst>
      <p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`)
    .file('ppt/_rels/presentation.xml.rels', rels(rel('slide', 'slide', 'slides/slide1.xml')))
    .file('ppt/slides/slide1.xml', `<p:sld xmlns:p="${p}" xmlns:a="${a}"><p:cSld><p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
      <p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="7315200" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2400"><a:latin typeface="${family}"/></a:rPr><a:t>${sample}</a:t></a:r></a:p></p:txBody>
      </p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
}

function workbook() {
  const family = 'Franklin Gothic';
  const sample = `${family} sample${route === 'legacy' ? ' \u3042' : ''}`;
  const cell = setting === 'app-preload'
    ? `<c r="A1" s="0" t="inlineStr"><is><r><t xml:space="preserve">Franklin </t></r><r><rPr><b/><sz val="16"/><rFont val="${family}"/></rPr><t>Gothic sample</t></r></is></c>`
    : `<c r="A1" s="1" t="inlineStr"><is><t>${sample}</t></is></c>`;
  const main = 'xl/workbook.xml';
  const sheet = 'xl/worksheets/sheet1.xml';
  const s = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  return officePackage(main, { [main]: `${office}.spreadsheetml.sheet.main`, [sheet]: `${office}.spreadsheetml.worksheet`, 'xl/styles.xml': `${office}.spreadsheetml.styles` })
    .file(main, `<workbook xmlns="${s}" xmlns:r="${r}"><sheets><sheet name="Sheet" sheetId="1" r:id="sheet"/></sheets></workbook>`)
    .file('xl/_rels/workbook.xml.rels', rels(rel('sheet', 'worksheet', 'worksheets/sheet1.xml'), rel('styles', 'styles', 'styles.xml')))
    .file('xl/styles.xml', `<styleSheet xmlns="${s}">
      <fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font>${setting === 'app-bold' ? '<b/>' : ''}<sz val="16"/><name val="${family}"/></font></fonts>
      <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
      <borders count="1"><border/></borders>
      <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
      <cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>
    </styleSheet>`)
    .file(sheet, `<worksheet xmlns="${s}"><dimension ref="A1:A2"/><cols><col min="1" max="1" width="25" customWidth="1"/></cols>
      <sheetData><row r="1">${cell}</row>
        <row r="2"><c r="A2" s="0" t="inlineStr"><is><t>Calibri sample</t></is></c></row></sheetData></worksheet>`);
}

if (setting === 'switch') configureFontCdn({ baseUrl: false, remote: 'off' });
if (setting === 'configured-backstop') configureFonts({ fontSource: 'backstop' });
const fontSource = setting === 'backstop' ? { fontSource: 'backstop' as const }
  : setting === 'damaged-backstop' ? { fontSource: 'backstop' as const, fontLoading: 'preload' as const } : {};
const container = document.getElementById('root')!;
const root = createRoot(container);
const onReady = (api: unknown) => {
  Object.assign(window, { fontNetworkApi: api });
  container.dataset.opened = 'true';
};
const onFontsLoaded = () => { container.dataset.fontsSettled = 'true'; };
const zip = { docx: wordDocument, pptx: presentation, xlsx: workbook };

if (format === 'docx' || format === 'pptx' || format === 'xlsx') {
  const file = await zip[format]().generateAsync({ type: 'uint8array' });
  switch (format) {
    case 'docx': {
      const { DocxEditor } = await import('@betteroffice/docx-react');
      root.render(<DocxEditor file={file} showToolbar={false} {...inPage} {...fontSource} onReady={onReady} onFontsLoaded={onFontsLoaded} />);
      break;
    }
    case 'pptx': {
      const { PptxEditor } = await import('@betteroffice/pptx-react');
      root.render(<PptxEditor file={file} fonts={[]} showToolbar={false} {...inPage} {...fontSource} onReady={onReady} />);
      break;
    }
    case 'xlsx': {
      const [{ XlsxEditor }, { xlsxDefaultFontManager }, { createFontRuntime }] = await Promise.all([
        import('@betteroffice/xlsx-react'),
        import('../../../packages/xlsx-react/src/defaultFonts'),
        import('../../../packages/fonts/src/fontRuntime'),
      ]);
      const fonts = await xlsxDefaultFontManager.load();
      const { createFontProvider } = createFontRuntime(async (pack) => {
        const assets = pack === 'latin' ? undefined : await fonts.fontAssetUrls(pack);
        const urls = assets && Object.fromEntries(Object.entries(assets).map(([file, url]) => [file, () => new URL(url)]));
        return { urls, cdn: fonts.fontCdnConfiguration() };
      });
      if (setting === 'switch') xlsxDefaultFontManager.load = async () => ({ ...fonts, createFontProvider });
      const appFonts: FontDefinition[] | undefined = /^app|^damaged/.test(setting)
        ? [{ family: 'Franklin Gothic', data: setting.includes('damaged') ? new TextEncoder().encode('not a font')
          : await (await fetch('/__font_network_app_face.ttf')).arrayBuffer() }] : undefined;
      const legacy = (route === 'legacy' ? { legacySyncApi: true } : {}) as Record<never, never>;
      root.render(<XlsxEditor file={file} showToolbar={false} {...inPage} {...fontSource} {...missingPacks} {...legacy} fonts={appFonts} onReady={onReady} />);
      break;
    }
  }
}
