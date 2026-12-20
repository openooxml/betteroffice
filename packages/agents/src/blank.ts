import JSZip from 'jszip';
import type { OfficeFormat } from './tool-filter';
import { DocumentToolError } from './types';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const ML = 'application/vnd.openxmlformats-officedocument';

function contentTypes(overrides: Array<[string, string]>) {
  return `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides.map(([part, type]) => `<Override PartName="/${part}" ContentType="${ML}.${type}"/>`).join('')}</Types>`;
}

function rels(entries: Array<[string, string]>) {
  return `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries.map(([type, target], index) => `<Relationship Id="rId${index + 1}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
}

function paragraphStyle(id: string, name: string, pPr: string, rPr: string, priority: number) {
  return `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="${priority}"/><w:qFormat/><w:pPr>${pPr}</w:pPr><w:rPr>${rPr}</w:rPr></w:style>`;
}

function heading(level: number, size: number, color: string) {
  return paragraphStyle(`Heading${level}`, `heading ${level}`, `<w:keepNext/><w:keepLines/><w:spacing w:before="${level === 1 ? 360 : 160}" w:after="80"/><w:outlineLvl w:val="${level - 1}"/>`, `<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:cstheme="majorBidi"/><w:color w:val="${color}"/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/>`, 9);
}

const DOCX_STYLES = `${XML}<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>`
  + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
  + paragraphStyle('Title', 'Title', '<w:spacing w:after="80" w:line="240" w:lineRule="auto"/><w:contextualSpacing/>', '<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:cstheme="majorBidi"/><w:spacing w:val="-10"/><w:kern w:val="28"/><w:sz w:val="56"/><w:szCs w:val="56"/>', 10)
  + paragraphStyle('Subtitle', 'Subtitle', '', '<w:color w:val="595959"/><w:spacing w:val="15"/><w:sz w:val="28"/><w:szCs w:val="28"/>', 11)
  + heading(1, 32, '2F5496') + heading(2, 26, '2F5496') + heading(3, 24, '1F3763')
  + paragraphStyle('ListParagraph', 'List Paragraph', '<w:ind w:left="720"/><w:contextualSpacing/>', '', 34)
  + paragraphStyle('Quote', 'Quote', '<w:spacing w:before="200"/><w:ind w:left="864" w:right="864"/><w:jc w:val="center"/>', '<w:i/><w:iCs/><w:color w:val="404040"/>', 29)
  + paragraphStyle('Caption', 'caption', '<w:spacing w:after="200" w:line="240" w:lineRule="auto"/>', '<w:i/><w:iCs/><w:color w:val="44546A"/><w:sz w:val="18"/><w:szCs w:val="18"/>', 35)
  + '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style>'
  + '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>'
  + '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'
  + `<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:uiPriority w:val="39"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:tblPr><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(side => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join('')}</w:tblBorders></w:tblPr></w:style>`
  + '<w:style w:type="numbering" w:default="1" w:styleId="NoList"><w:name w:val="No List"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/></w:style>'
  + '</w:styles>';

const THEME = `${XML}<a:theme xmlns:a="${A}" name="Office Theme"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>`
  + '<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>'
  + `<a:fmtScheme name="Office"><a:fillStyleLst>${'<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${[6350, 12700, 19050].map(width => `<a:ln w="${width}" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>`).join('')}</a:lnStyleLst><a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${'<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;

function docx(): Record<string, string> {
  return {
    '[Content_Types].xml': contentTypes([
      ['word/document.xml', 'wordprocessingml.document.main+xml'],
      ['word/styles.xml', 'wordprocessingml.styles+xml'],
      ['word/settings.xml', 'wordprocessingml.settings+xml'],
      ['word/theme/theme1.xml', 'theme+xml'],
    ]),
    '_rels/.rels': rels([['officeDocument', 'word/document.xml']]),
    'word/_rels/document.xml.rels': rels([['styles', 'styles.xml'], ['settings', 'settings.xml'], ['theme', 'theme/theme1.xml']]),
    'word/document.xml': `${XML}<w:document xmlns:w="${W}" xmlns:r="${REL}"><w:body><w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:space="720"/></w:sectPr></w:body></w:document>`,
    'word/styles.xml': DOCX_STYLES,
    'word/settings.xml': `${XML}<w:settings xmlns:w="${W}"><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`,
    'word/theme/theme1.xml': THEME,
  };
}

function xlsx(): Record<string, string> {
  return {
    '[Content_Types].xml': contentTypes([
      ['xl/workbook.xml', 'spreadsheetml.sheet.main+xml'],
      ['xl/worksheets/sheet1.xml', 'spreadsheetml.worksheet+xml'],
      ['xl/styles.xml', 'spreadsheetml.styles+xml'],
      ['xl/theme/theme1.xml', 'theme+xml'],
    ]),
    '_rels/.rels': rels([['officeDocument', 'xl/workbook.xml']]),
    'xl/_rels/workbook.xml.rels': rels([['worksheet', 'worksheets/sheet1.xml'], ['styles', 'styles.xml'], ['theme', 'theme/theme1.xml']]),
    'xl/workbook.xml': `${XML}<workbook xmlns="${S}" xmlns:r="${REL}"><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/worksheets/sheet1.xml': `${XML}<worksheet xmlns="${S}" xmlns:r="${REL}"><sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`,
    'xl/styles.xml': `${XML}<styleSheet xmlns="${S}"><fonts count="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="0"/><tableStyles count="0"/></styleSheet>`,
    'xl/theme/theme1.xml': THEME,
  };
}

const GROUP = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';
const MAPPING = '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>';

function placeholder(id: number, name: string, ph: string, frame?: [number, number, number, number], body = '<a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p>') {
  const xfrm = frame ? `<a:xfrm><a:off x="${frame[0]}" y="${frame[1]}"/><a:ext cx="${frame[2]}" cy="${frame[3]}"/></a:xfrm>` : '';
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${ph}/></p:nvPr></p:nvSpPr><p:spPr>${xfrm}</p:spPr><p:txBody>${body}</p:txBody></p:sp>`;
}

function textLevels(size: number[], bullets: boolean) {
  return size.map((sz, index) => `<a:lvl${index + 1}pPr marL="${bullets ? 228600 + index * 457200 : 0}" indent="${bullets ? -228600 : 0}" algn="l" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="${bullets ? (index ? 500 : 1000) : 0}"/></a:spcBef>${bullets ? '<a:buFont typeface="Arial"/><a:buChar char="&#8226;"/>' : '<a:buNone/>'}<a:defRPr sz="${sz}" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="${bullets ? '+mn-lt' : '+mj-lt'}"/><a:ea typeface="${bullets ? '+mn-ea' : '+mj-ea'}"/><a:cs typeface="${bullets ? '+mn-cs' : '+mj-cs'}"/></a:defRPr></a:lvl${index + 1}pPr>`).join('');
}

const TITLE_FRAME: [number, number, number, number] = [838200, 365125, 10515600, 1325563];
const BODY_FRAME: [number, number, number, number] = [838200, 1825625, 10515600, 4351338];
const LAYOUTS: Array<{ type: string; name: string; shapes: string }> = [
  {
    type: 'title', name: 'Title Slide',
    shapes: placeholder(2, 'Title 1', 'type="ctrTitle"', [1524000, 1122363, 9144000, 2387600], '<a:bodyPr anchor="b"/><a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="6000"/></a:lvl1pPr></a:lstStyle><a:p><a:r><a:rPr lang="en-US"/><a:t>Click to edit Master title style</a:t></a:r></a:p>')
      + placeholder(3, 'Subtitle 2', 'type="subTitle" idx="1"', [1524000, 3602038, 9144000, 1655762], '<a:bodyPr/><a:lstStyle><a:lvl1pPr marL="0" indent="0" algn="ctr"><a:buNone/><a:defRPr sz="2400"/></a:lvl1pPr></a:lstStyle><a:p><a:r><a:rPr lang="en-US"/><a:t>Click to edit Master subtitle style</a:t></a:r></a:p>'),
  },
  {
    type: 'obj', name: 'Title and Content',
    shapes: placeholder(2, 'Title 1', 'type="title"', undefined, '<a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Click to edit Master title style</a:t></a:r></a:p>')
      + placeholder(3, 'Content Placeholder 2', 'idx="1"', undefined, '<a:bodyPr/><a:lstStyle/><a:p><a:pPr lvl="0"/><a:r><a:rPr lang="en-US"/><a:t>Click to edit Master text styles</a:t></a:r></a:p>'),
  },
  { type: 'titleOnly', name: 'Title Only', shapes: placeholder(2, 'Title 1', 'type="title"', undefined, '<a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Click to edit Master title style</a:t></a:r></a:p>') },
  { type: 'blank', name: 'Blank', shapes: '' },
];

function pptx(): Record<string, string> {
  const pml = `xmlns:a="${A}" xmlns:r="${REL}" xmlns:p="${P}"`;
  const parts: Record<string, string> = {
    '[Content_Types].xml': contentTypes([
      ['ppt/presentation.xml', 'presentationml.presentation.main+xml'],
      ['ppt/presProps.xml', 'presentationml.presProps+xml'],
      ['ppt/slideMasters/slideMaster1.xml', 'presentationml.slideMaster+xml'],
      ...LAYOUTS.map((_, index): [string, string] => [`ppt/slideLayouts/slideLayout${index + 1}.xml`, 'presentationml.slideLayout+xml']),
      ['ppt/slides/slide1.xml', 'presentationml.slide+xml'],
      ['ppt/theme/theme1.xml', 'theme+xml'],
    ]),
    '_rels/.rels': rels([['officeDocument', 'ppt/presentation.xml']]),
    'ppt/_rels/presentation.xml.rels': rels([['slideMaster', 'slideMasters/slideMaster1.xml'], ['slide', 'slides/slide1.xml'], ['theme', 'theme/theme1.xml'], ['presProps', 'presProps.xml']]),
    'ppt/presentation.xml': `${XML}<p:presentation ${pml} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/><p:defaultTextStyle>${textLevels([1800], false)}</p:defaultTextStyle></p:presentation>`,
    'ppt/presProps.xml': `${XML}<p:presentationPr ${pml}/>`,
    'ppt/slideMasters/slideMaster1.xml': `${XML}<p:sldMaster ${pml}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${GROUP}`
      + placeholder(2, 'Title Placeholder 1', 'type="title"', TITLE_FRAME, '<a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0" anchor="ctr"><a:normAutofit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Click to edit Master title style</a:t></a:r></a:p>')
      + placeholder(3, 'Text Placeholder 2', 'type="body" idx="1"', BODY_FRAME, '<a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"><a:normAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr lvl="0"/><a:r><a:rPr lang="en-US"/><a:t>Click to edit Master text styles</a:t></a:r></a:p>')
      + `</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst>${LAYOUTS.map((_, index) => `<p:sldLayoutId id="${2147483649 + index}" r:id="rId${index + 1}"/>`).join('')}</p:sldLayoutIdLst><p:txStyles><p:titleStyle>${textLevels([4400], false)}</p:titleStyle><p:bodyStyle>${textLevels([2800, 2400, 2000, 1800, 1800], true)}</p:bodyStyle><p:otherStyle>${textLevels([1800], false)}</p:otherStyle></p:txStyles></p:sldMaster>`,
    'ppt/slideMasters/_rels/slideMaster1.xml.rels': rels([...LAYOUTS.map((_, index): [string, string] => ['slideLayout', `../slideLayouts/slideLayout${index + 1}.xml`]), ['theme', '../theme/theme1.xml']]),
    'ppt/slides/slide1.xml': `${XML}<p:sld ${pml}><p:cSld><p:spTree>${GROUP}${placeholder(2, 'Title 1', 'type="ctrTitle"')}${placeholder(3, 'Subtitle 2', 'type="subTitle" idx="1"')}</p:spTree></p:cSld>${MAPPING}</p:sld>`,
    'ppt/slides/_rels/slide1.xml.rels': rels([['slideLayout', '../slideLayouts/slideLayout1.xml']]),
    'ppt/theme/theme1.xml': THEME,
  };
  LAYOUTS.forEach((layout, index) => {
    parts[`ppt/slideLayouts/slideLayout${index + 1}.xml`] = `${XML}<p:sldLayout ${pml} type="${layout.type}" preserve="1"><p:cSld name="${layout.name}"><p:spTree>${GROUP}${layout.shapes}</p:spTree></p:cSld>${MAPPING}</p:sldLayout>`;
    parts[`ppt/slideLayouts/_rels/slideLayout${index + 1}.xml.rels`] = rels([['slideMaster', '../slideMasters/slideMaster1.xml']]);
  });
  return parts;
}

/** Blank DOCX, XLSX or PPTX package with built-in styles, a sheet, or title and content layouts. */
export async function blankDocument(format: OfficeFormat): Promise<Uint8Array> {
  const builders = { docx, xlsx, pptx };
  if (!Object.hasOwn(builders, format)) throw new DocumentToolError('UNSUPPORTED_FORMAT', 'Format must be docx, xlsx, or pptx.');
  const zip = new JSZip();
  const parts = builders[format]();
  const date = new Date(Date.UTC(1980, 0, 1));
  for (const [name, xml] of Object.entries(parts)) zip.file(name, xml, { date, createFolders: false });
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } });
}
