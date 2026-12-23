/** Generate the save-fidelity fixture: bun scripts/create-docx-fidelity-fixture.ts [output.docx]. */

import JSZip from 'jszip';
import * as fs from 'node:fs';
import * as path from 'node:path';
import { fileURLToPath } from 'node:url';
import { deflateSync } from 'node:zlib';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const OUT = process.argv[2]
  ? path.resolve(process.argv[2])
  : path.join(ROOT, 'crates/betteroffice-docx/tests/fixtures/fidelity.docx');
const ZIP_DATE = new Date('2026-01-01T00:00:00Z');

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WML_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const STORE_ITEM = '{6F2C8B5D-3E1A-4C7B-9D2E-1A2B3C4D5E6F}';
const DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

const NS_MAIN = [
  `xmlns:w="${W}"`,
  `xmlns:r="${REL}"`,
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'xmlns:o="urn:schemas-microsoft-com:office:office"',
  'xmlns:v="urn:schemas-microsoft-com:vml"',
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
  'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"',
  'xmlns:bofx="urn:betteroffice-fixture-x"',
  'mc:Ignorable="w14 w15 bofx"',
].join(' ');
const NS_PART = [
  `xmlns:w="${W}"`,
  `xmlns:r="${REL}"`,
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
  'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"',
  'mc:Ignorable="w14 w15"',
].join(' ');

const CRC_TABLE = Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});

function crc32(bytes: Buffer): number {
  let c = 0xffffffff;
  for (const byte of bytes) c = CRC_TABLE[(c ^ byte) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function chunk(type: string, data: Buffer): Buffer {
  const head = Buffer.alloc(8);
  head.writeUInt32BE(data.length, 0);
  head.write(type, 4, 'ascii');
  const tail = Buffer.alloc(4);
  tail.writeUInt32BE(crc32(Buffer.concat([head.subarray(4), data])), 0);
  return Buffer.concat([head, data, tail]);
}

/** A valid 2x2 RGBA PNG filled with one colour. */
function png(red: number, green: number, blue: number): Buffer {
  const header = Buffer.alloc(13);
  header.writeUInt32BE(2, 0);
  header.writeUInt32BE(2, 4);
  header.set([8, 6, 0, 0, 0], 8);
  const row = Buffer.from([0, red, green, blue, 255, red, green, blue, 255]);
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', header),
    chunk('IDAT', deflateSync(Buffer.concat([row, row]), { level: 9 })),
    chunk('IEND', Buffer.alloc(0)),
  ]);
}

const run = (text: string, properties = '') =>
  `<w:r>${properties ? `<w:rPr>${properties}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (id: string, content = '', properties = '') =>
  `<w:p w14:paraId="${id}" w14:textId="77777777">${properties ? `<w:pPr>${properties}</w:pPr>` : ''}${content}</w:p>`;
const field = (instruction: string, result: string) =>
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  `<w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>` +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  result +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>';

const COMMENT_ONE = '20000001';
const COMMENT_TWO = '20000002';

const TOC =
  paragraph(
    '10000002',
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-2" \\h \\z \\u </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      '<w:hyperlink w:anchor="_Toc100000001" w:history="1">' +
      run('Overview', '<w:rStyle w:val="Hyperlink"/>') +
      '</w:hyperlink>',
    '<w:pStyle w:val="TOC1"/>'
  ) + paragraph('10000003', '<w:r><w:fldChar w:fldCharType="end"/></w:r>');

const MIXED = paragraph(
  '10000010',
  run('Read the ') +
    run('draft', '<w:b/>') +
    run(' at ') +
    '<w:hyperlink r:id="rIdLink" w:history="1">' +
    run('the site', '<w:rStyle w:val="Hyperlink"/>') +
    '</w:hyperlink>' +
    '<w:bookmarkStart w:id="2" w:name="b1"/><w:bookmarkEnd w:id="2"/>' +
    run(' before Friday.')
);

const TEXT_FILL = paragraph(
  '10000011',
  run('Plain text, then ') +
    run(
      'glowing text',
      '<w14:textFill><w14:solidFill><w14:srgbClr w14:val="C0392B"/></w14:solidFill></w14:textFill>'
    ) +
    run(' after.')
);

const FIELDS = paragraph(
  '10000012',
  run('Page ') +
    '<w:fldSimple w:instr=" PAGE \\* MERGEFORMAT ">' +
    run('1') +
    '</w:fldSimple>' +
    run(', link field: ') +
    field(
      'HYPERLINK "https://example.com/field"',
      run('example.com/field', '<w:rStyle w:val="Hyperlink"/>')
    )
);

const TRACKED = paragraph(
  '10000013',
  run('Terms ') +
    '<w:ins w:id="101" w:author="Reviewer B" w:date="2026-01-02T09:00:00Z">' +
    run('now include ') +
    '</w:ins>' +
    '<w:del w:id="102" w:author="Reviewer B" w:date="2026-01-02T09:05:00Z">' +
    '<w:r><w:delText xml:space="preserve">once included </w:delText></w:r>' +
    '</w:del>' +
    run('a renewal clause.')
);

const COMMENTED = paragraph(
  '10000014',
  run('This paragraph has ') +
    '<w:commentRangeStart w:id="0"/><w:commentRangeStart w:id="1"/>' +
    run('a commented phrase') +
    '<w:commentRangeEnd w:id="0"/><w:commentRangeEnd w:id="1"/>' +
    '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r>' +
    '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="1"/></w:r>' +
    run('.')
);

const PLAIN_CONTROL = paragraph(
  '10000015',
  run('Customer: ') +
    '<w:sdt><w:sdtPr><w:alias w:val="Customer name"/><w:tag w:val="customer.name"/><w:id w:val="201"/>' +
    `<w:dataBinding w:prefixMappings="xmlns:ns0='urn:betteroffice-fixture-data'" w:xpath="/ns0:data[1]/ns0:customer[1]" w:storeItemID="${STORE_ITEM}"/>` +
    '<w:text/></w:sdtPr>' +
    `<w:sdtContent>${run('Acme Ltd')}</w:sdtContent></w:sdt>` +
    run('.')
);

const DATE_CONTROL = paragraph(
  '10000016',
  run('Signed on ') +
    '<w:sdt><w:sdtPr><w:alias w:val="Signing date"/><w:tag w:val="signing.date"/><w:id w:val="202"/>' +
    '<w:date w:fullDate="2026-01-15T00:00:00Z"><w:dateFormat w:val="yyyy-MM-dd"/><w:lid w:val="en-US"/>' +
    '<w:storeMappingType w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date></w:sdtPr>' +
    `<w:sdtContent>${run('2026-01-15')}</w:sdtContent></w:sdt>` +
    run('.')
);

const cell = (width: number, content: string, properties = '') =>
  `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${properties}</w:tcPr>${content}</w:tc>`;
const TABLE =
  '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
  '<w:tr>' +
  cell(6000, paragraph('10000030', run('Merged across two columns')), '<w:gridSpan w:val="2"/>') +
  cell(3000, paragraph('10000031', run('Right'))) +
  '</w:tr><w:tr>' +
  cell(3000, paragraph('10000032', run('Tall cell')), '<w:vMerge w:val="restart"/>') +
  cell(3000, paragraph('10000033', run('B2'))) +
  cell(3000, paragraph('10000034', run('C2'))) +
  '</w:tr><w:tr>' +
  cell(3000, paragraph('10000035'), '<w:vMerge/>') +
  cell(3000, paragraph('10000036', run('B3'))) +
  cell(3000, paragraph('10000037', run('C3'))) +
  '</w:tr></w:tbl>';

const SHAPE_TEXT = '<w:txbxContent><w:p><w:r><w:t>Shape text</w:t></w:r></w:p></w:txbxContent>';
const ALTERNATE = paragraph(
  '10000040',
  run('Shape: ') +
    '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>' +
    '<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/>' +
    '<wp:docPr id="3" name="Shape 3"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="DDEEFF"/></a:solidFill></wps:spPr>' +
    `<wps:txbx>${SHAPE_TEXT}</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice>` +
    '<mc:Fallback><w:pict><v:shape id="_x0000_i1026" type="#_x0000_t75" style="width:72pt;height:36pt">' +
    '<v:imagedata r:id="rIdImage2" o:title=""/></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>' +
    run(' after the shape.')
);

const IMAGE = paragraph(
  '10000041',
  run('Image: ') +
    '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="457200" cy="457200"/>' +
    '<wp:docPr id="1" name="Picture 1" descr="A tiny red square"/><a:graphic>' +
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>' +
    '<pic:nvPicPr><pic:cNvPr id="1" name="image1.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip r:embed="rIdImage1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
);

const OLE = paragraph(
  '10000042',
  run('Object: ') +
    '<w:r><w:object w:dxaOrig="960" w:dyaOrig="960"><v:shape id="_x0000_i1025" type="#_x0000_t75" style="width:48pt;height:48pt">' +
    '<v:imagedata r:id="rIdOlePreview" o:title=""/></v:shape>' +
    '<o:OLEObject Type="Embed" ProgID="Package" ShapeID="_x0000_i1025" DrawAspect="Icon" ObjectID="_1000000001" r:id="rIdOle"/>' +
    '</w:object></w:r>'
);

const UNKNOWN =
  paragraph(
    '10000050',
    run('Foreign inline element: ') + '<bofx:marker bofx:kind="inline"/>' + run(' kept.')
  ).replace('<w:p ', '<w:p bofx:origin="fixture" ') +
  paragraph('10000051', run('Plain paragraph for a text edit.'));

const SECTION =
  '<w:sectPr><w:footerReference w:type="default" r:id="rIdFooter"/>' +
  '<w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

const DOCUMENT_XML = `${DECLARATION}<w:document ${NS_MAIN}><w:body>${[
  paragraph('10000001', run('Fidelity fixture'), '<w:pStyle w:val="Title"/>'),
  TOC,
  paragraph(
    '10000004',
    '<w:bookmarkStart w:id="1" w:name="_Toc100000001"/>' +
      run('Overview') +
      '<w:bookmarkEnd w:id="1"/>',
    '<w:pStyle w:val="Heading1"/>'
  ),
  MIXED,
  TEXT_FILL,
  FIELDS,
  TRACKED,
  COMMENTED,
  PLAIN_CONTROL,
  DATE_CONTROL,
  TABLE,
  ALTERNATE,
  IMAGE,
  OLE,
  UNKNOWN,
].join('')}${SECTION}</w:body></w:document>`;

const comment = (id: number, paraId: string, author: string, initials: string, date: string, text: string) =>
  `<w:comment w:id="${id}" w:author="${author}" w:date="${date}" w:initials="${initials}">` +
  `<w:p w14:paraId="${paraId}" w14:textId="77777777"><w:pPr><w:pStyle w:val="CommentText"/></w:pPr>` +
  '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r>' +
  `${run(text)}</w:p></w:comment>`;

const COMMENTS_XML = `${DECLARATION}<w:comments ${NS_PART}>${
  comment(0, COMMENT_ONE, 'Reviewer A', 'RA', '2026-01-02T08:00:00Z', 'Please confirm this phrase.') +
  comment(1, COMMENT_TWO, 'Reviewer B', 'RB', '2026-01-02T08:30:00Z', 'Confirmed.')
}</w:comments>`;

const COMMENTS_EXTENDED_XML = `${DECLARATION}<w15:commentsEx ${NS_PART}>` +
  `<w15:commentEx w15:paraId="${COMMENT_ONE}" w15:done="0"/>` +
  `<w15:commentEx w15:paraId="${COMMENT_TWO}" w15:paraIdParent="${COMMENT_ONE}" w15:done="1"/>` +
  '</w15:commentsEx>';

const PEOPLE_XML = `${DECLARATION}<w15:people ${NS_PART}>` +
  '<w15:person w15:author="Reviewer A"><w15:presenceInfo w15:providerId="None" w15:userId="Reviewer A"/></w15:person>' +
  '<w15:person w15:author="Reviewer B"><w15:presenceInfo w15:providerId="None" w15:userId="Reviewer B"/></w15:person>' +
  '</w15:people>';

const FOOTER_XML = `${DECLARATION}<w:ftr ${NS_PART}>${paragraph(
  '10000060',
  run('Page ') + field('PAGE', run('1')),
  '<w:pStyle w:val="Footer"/><w:jc w:val="center"/>'
)}</w:ftr>`;

const STYLES_XML = `${DECLARATION}<w:styles ${NS_PART}><w:docDefaults><w:rPrDefault><w:rPr>` +
  '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/>' +
  '<w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>' +
  '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
  '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style>' +
  '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/>' +
  '<w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:qFormat/><w:rPr><w:sz w:val="52"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="39"/><w:pPr><w:spacing w:after="100"/></w:pPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="0"/></w:pPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="CommentText"><w:name w:val="annotation text"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style>' +
  '<w:style w:type="character" w:styleId="CommentReference"><w:name w:val="annotation reference"/><w:rPr><w:sz w:val="16"/></w:rPr></w:style>' +
  '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>' +
  '<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders>' +
  ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`)
    .join('') +
  '</w:tblBorders></w:tblPr></w:style></w:styles>';

const SETTINGS_XML = `${DECLARATION}<w:settings ${NS_PART}><w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/>` +
  '<w:characterSpacingControl w:val="doNotCompress"/>' +
  '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>';

const CORE_XML = `${DECLARATION}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
  '<dc:title>Fidelity fixture</dc:title><dc:creator>BetterOffice fixture</dc:creator>' +
  '<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:created>' +
  '<dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:modified></cp:coreProperties>';

const APP_XML = `${DECLARATION}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>BetterOffice fixture</Application></Properties>`;

const CUSTOM_ITEM_XML = `${DECLARATION}<data xmlns="urn:betteroffice-fixture-data"><customer>Acme Ltd</customer></data>`;

const CUSTOM_PROPS_XML = `${DECLARATION}<ds:datastoreItem ds:itemID="${STORE_ITEM}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="urn:betteroffice-fixture-data"/></ds:schemaRefs></ds:datastoreItem>`;

const UNKNOWN_PART_XML = `${DECLARATION}<bofx:payload xmlns:bofx="urn:betteroffice-fixture-x" bofx:version="1"><bofx:entry>kept verbatim</bofx:entry></bofx:payload>`;

const relationship = (id: string, type: string, target: string, mode = '') =>
  `<Relationship Id="${id}" Type="${type}" Target="${target}"${mode ? ` TargetMode="${mode}"` : ''}/>`;
const relationships = (...entries: string[]) =>
  `${DECLARATION}<Relationships xmlns="${PKG_REL}">${entries.join('')}</Relationships>`;
const override = (part: string, type: string) => `<Override PartName="/${part}" ContentType="${type}"/>`;

const CONTENT_TYPES_XML = `${DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${[
  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
  '<Default Extension="xml" ContentType="application/xml"/>',
  '<Default Extension="png" ContentType="image/png"/>',
  '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>',
  override('word/document.xml', `${WML_CT}.document.main+xml`),
  override('word/styles.xml', `${WML_CT}.styles+xml`),
  override('word/settings.xml', `${WML_CT}.settings+xml`),
  override('word/footer1.xml', `${WML_CT}.footer+xml`),
  override('word/comments.xml', `${WML_CT}.comments+xml`),
  override('word/commentsExtended.xml', `${WML_CT}.commentsExtended+xml`),
  override('word/people.xml', `${WML_CT}.people+xml`),
  override('word/bofx/payload.xml', 'application/vnd.betteroffice.fixture-payload+xml'),
  override('customXml/itemProps1.xml', 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml'),
  override('docProps/core.xml', 'application/vnd.openxmlformats-package.core-properties+xml'),
  override('docProps/app.xml', 'application/vnd.openxmlformats-officedocument.extended-properties+xml'),
].join('')}</Types>`;

const ROOT_RELS_XML = relationships(
  relationship('rId1', `${REL}/officeDocument`, 'word/document.xml'),
  relationship('rId2', `${PKG_REL}/metadata/core-properties`, 'docProps/core.xml'),
  relationship('rId3', `${REL}/extended-properties`, 'docProps/app.xml')
);

const DOCUMENT_RELS_XML = relationships(
  relationship('rIdStyles', `${REL}/styles`, 'styles.xml'),
  relationship('rIdSettings', `${REL}/settings`, 'settings.xml'),
  relationship('rIdFooter', `${REL}/footer`, 'footer1.xml'),
  relationship('rIdComments', `${REL}/comments`, 'comments.xml'),
  relationship('rIdCommentsEx', 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended', 'commentsExtended.xml'),
  relationship('rIdPeople', 'http://schemas.microsoft.com/office/2011/relationships/people', 'people.xml'),
  relationship('rIdLink', `${REL}/hyperlink`, 'https://example.com/site', 'External'),
  relationship('rIdImage1', `${REL}/image`, 'media/image1.png'),
  relationship('rIdImage2', `${REL}/image`, 'media/image2.png'),
  relationship('rIdOlePreview', `${REL}/image`, 'media/image3.png'),
  relationship('rIdOle', `${REL}/oleObject`, 'embeddings/oleObject1.bin'),
  relationship('rIdCustomXml', `${REL}/customXml`, '../customXml/item1.xml'),
  relationship('rIdFixturePayload', 'urn:betteroffice-fixture:payload', 'bofx/payload.xml')
);

const CUSTOM_ITEM_RELS_XML = relationships(
  relationship('rId1', `${REL}/customXmlProps`, 'itemProps1.xml')
);

const OLE_PLACEHOLDER = Buffer.from('BETTEROFFICE-FIXTURE-OLE-PLACEHOLDER', 'ascii');

const zip = new JSZip();
const options = { date: ZIP_DATE, createFolders: false };
const parts: [string, string | Buffer][] = [
  ['[Content_Types].xml', CONTENT_TYPES_XML],
  ['_rels/.rels', ROOT_RELS_XML],
  ['docProps/core.xml', CORE_XML],
  ['docProps/app.xml', APP_XML],
  ['word/document.xml', DOCUMENT_XML],
  ['word/_rels/document.xml.rels', DOCUMENT_RELS_XML],
  ['word/styles.xml', STYLES_XML],
  ['word/settings.xml', SETTINGS_XML],
  ['word/footer1.xml', FOOTER_XML],
  ['word/comments.xml', COMMENTS_XML],
  ['word/commentsExtended.xml', COMMENTS_EXTENDED_XML],
  ['word/people.xml', PEOPLE_XML],
  ['word/bofx/payload.xml', UNKNOWN_PART_XML],
  ['word/media/image1.png', png(192, 57, 43)],
  ['word/media/image2.png', png(41, 128, 185)],
  ['word/media/image3.png', png(39, 174, 96)],
  ['word/embeddings/oleObject1.bin', OLE_PLACEHOLDER],
  ['customXml/item1.xml', CUSTOM_ITEM_XML],
  ['customXml/itemProps1.xml', CUSTOM_PROPS_XML],
  ['customXml/_rels/item1.xml.rels', CUSTOM_ITEM_RELS_XML],
];
for (const [name, contents] of parts) zip.file(name, contents, options);

const buffer = await zip.generateAsync({
  type: 'nodebuffer',
  compression: 'DEFLATE',
  compressionOptions: { level: 9 },
  platform: 'DOS',
});

fs.mkdirSync(path.dirname(OUT), { recursive: true });
fs.writeFileSync(OUT, buffer);
console.log(`Created ${OUT} (${buffer.length} bytes)`);
