import { mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { crc32, deflateRawSync } from 'node:zlib';

const [outDir, ...extra] = process.argv.slice(2);
if (!outDir || extra.length) throw new Error('Usage: generate.mjs <outDir>');

const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const office = 'http://schemas.openxmlformats.org/officeDocument/2006';
const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const opc = 'http://schemas.openxmlformats.org/package/2006';
const contentType = 'application/vnd.openxmlformats-officedocument';
const font = 'Liberation Sans';

function relationships(entries) {
  return `<Relationships xmlns="${opc}/relationships">${entries.map(([type, target], index) =>
    `<Relationship Id="rId${index + 1}" Type="${office}/relationships/${type}" Target="${target}"/>`
  ).join('')}</Relationships>`;
}

function packageBytes(main, parts) {
  const overrides = parts.map(([path, , type]) => type
    ? `<Override PartName="/${path}" ContentType="${contentType}.${type}+xml"/>`
    : '').join('');
  return zip([
    ['[Content_Types].xml', `<Types xmlns="${opc}/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>${overrides}</Types>`],
    ['_rels/.rels', relationships([['officeDocument', main]])],
    ...parts,
  ]);
}

function zip(parts) {
  const chunks = [];
  const directory = [];
  let offset = 0;
  let directorySize = 0;
  for (const [path, contents] of parts) {
    const name = Buffer.from(path);
    const raw = Buffer.from(xml + contents);
    const compressed = deflateRawSync(raw, { level: 6 });
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(8, 8);
    local.writeUInt16LE(0x21, 12);
    local.writeUInt32LE(crc32(raw), 14);
    local.writeUInt32LE(compressed.length, 18);
    local.writeUInt32LE(raw.length, 22);
    local.writeUInt16LE(name.length, 26);

    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    local.copy(central, 6, 4);
    central.writeUInt32LE(offset, 42);

    chunks.push(local, name, compressed);
    directory.push(central, name);
    offset += local.length + name.length + compressed.length;
    directorySize += central.length + name.length;
  }
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(parts.length, 8);
  end.writeUInt16LE(parts.length, 10);
  end.writeUInt32LE(directorySize, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...chunks, ...directory, end]);
}

function workbook() {
  const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rows = Array.from({ length: 50_000 }, (_, index) => {
    const row = index + 1;
    const units = 1 + row % 97;
    const price = 10 + row % 29;
    return `<row r="${row}"><c r="A${row}"><v>${units}</v></c><c r="B${row}"><v>${price}</v></c><c r="C${row}"><f>A${row}*B${row}</f><v>${units * price}</v></c></row>`;
  }).join('');

  return packageBytes('xl/workbook.xml', [
    ['xl/workbook.xml', `<workbook xmlns="${ns}" xmlns:r="${office}/relationships"><sheets><sheet name="Orders" sheetId="1" r:id="rId1"/></sheets></workbook>`, 'spreadsheetml.sheet.main'],
    ['xl/_rels/workbook.xml.rels', relationships([['worksheet', 'worksheets/sheet1.xml']])],
    ['xl/worksheets/sheet1.xml', `<worksheet xmlns="${ns}"><dimension ref="A1:C50000"/><sheetData>${rows}</sheetData></worksheet>`, 'spreadsheetml.worksheet'],
  ]);
}

function document() {
  const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const topics = ['shipments', 'inventory', 'staffing', 'equipment'];
  const paragraphs = Array.from({ length: 3_000 }, (_, index) => {
    const text = `Entry ${index + 1}. The operations team reviewed ${topics[index % topics.length]} for region ${index % 12 + 1}. `
      + `The next review will compare planned and actual volumes for ${index % 27 + 3} sites.`;
    return `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  }).join('');
  return packageBytes('word/document.xml', [
    ['word/document.xml', `<w:document xmlns:w="${ns}"><w:body>${paragraphs}<w:sectPr>
      <w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
      </w:sectPr></w:body></w:document>`, 'wordprocessingml.document.main'],
    ['word/_rels/document.xml.rels', relationships([['styles', 'styles.xml']])],
    ['word/styles.xml', `<w:styles xmlns:w="${ns}"><w:docDefaults><w:rPrDefault><w:rPr>
      <w:rFonts w:ascii="${font}" w:hAnsi="${font}"/><w:sz w:val="22"/>
      </w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160"/></w:pPr></w:pPrDefault></w:docDefaults>
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`, 'wordprocessingml.styles'],
  ]);
}

function slideText(id, label, y, text, size) {
  const paragraphs = text.map(line => `<a:p><a:r><a:rPr lang="en-US" sz="${size}"><a:latin typeface="${font}"/></a:rPr><a:t>${line}</a:t></a:r></a:p>`).join('');
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${label}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
    <p:spPr><a:xfrm><a:off x="762000" y="${y}"/><a:ext cx="10287000" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
    <p:txBody><a:bodyPr/><a:lstStyle/>${paragraphs}</p:txBody></p:sp>`;
}

function theme() {
  const colors = {
    dk1: '172036', lt1: 'FFFFFF', dk2: '344054', lt2: 'F2F4F7', accent1: '315EFB', accent2: '16825D',
    accent3: 'D94F35', accent4: 'C8F56A', accent5: '8AB4FF', accent6: '667085', hlink: '315EFB', folHlink: '5D6DCB',
  };
  const colorScheme = Object.entries(colors).map(([key, value]) => `<a:${key}><a:srgbClr val="${value}"/></a:${key}>`).join('');
  const face = `<a:latin typeface="${font}"/><a:ea typeface=""/><a:cs typeface=""/>`;
  const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  return `<a:theme xmlns:a="${drawing}" name="Operations"><a:themeElements>
    <a:clrScheme name="Operations">${colorScheme}</a:clrScheme>
    <a:fontScheme name="Operations"><a:majorFont>${face}</a:majorFont><a:minorFont>${face}</a:minorFont></a:fontScheme>
    <a:fmtScheme name="Operations"><a:fillStyleLst>${fill.repeat(3)}</a:fillStyleLst>
    <a:lnStyleLst>${[19050, 25400, 38100].map(width => `<a:ln w="${width}">${fill}</a:ln>`).join('')}</a:lnStyleLst>
    <a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst>
    <a:bgFillStyleLst>${fill.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;
}

function presentation() {
  const ns = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="${drawing}" xmlns:r="${office}/relationships"`;
  const colorMap = '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';
  const inheritColors = '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>';
  const slideTree = (shapes = '') => `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes}</p:spTree></p:cSld>`;
  const slideNumbers = Array.from({ length: 150 }, (_, index) => index + 1);
  const slideIds = slideNumbers.map(n => `<p:sldId id="${n + 255}" r:id="rId${n + 1}"/>`).join('');
  const slideRels = relationships([['slideLayout', '../slideLayouts/slideLayout1.xml']]);
  const slides = slideNumbers.flatMap(n => {
    const shapes = [
      slideText(2, 'Title', 533400, [`Operations review ${n}`], 3000),
      slideText(3, 'Volume', 1676400, ['Volume and capacity', `Region ${n % 12 + 1} shipped ${700 + n * 3} orders this period.`], 2000),
      slideText(4, 'Inventory', 3048000, ['Inventory and replenishment', `The next delivery covers ${n % 24 + 4} sites.`], 2000),
      slideText(5, 'Actions', 4419600, ['Next actions', 'Review exceptions and confirm the updated schedule.'], 2000),
    ].join('');
    return [
      [`ppt/slides/slide${n}.xml`, `<p:sld ${ns}>${slideTree(shapes)}${inheritColors}</p:sld>`, 'presentationml.slide'],
      [`ppt/slides/_rels/slide${n}.xml.rels`, slideRels],
    ];
  });
  return packageBytes('ppt/presentation.xml', [
    ['ppt/presentation.xml', `<p:presentation ${ns}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
      <p:sldIdLst>${slideIds}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`, 'presentationml.presentation.main'],
    ['ppt/_rels/presentation.xml.rels', relationships([
      ['slideMaster', 'slideMasters/slideMaster1.xml'], ...slideNumbers.map(n => ['slide', `slides/slide${n}.xml`]),
    ])],
    ['ppt/slideMasters/slideMaster1.xml', `<p:sldMaster ${ns}>${slideTree()}${colorMap}
      <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`, 'presentationml.slideMaster'],
    ['ppt/slideMasters/_rels/slideMaster1.xml.rels', relationships([['slideLayout', '../slideLayouts/slideLayout1.xml'], ['theme', '../theme/theme1.xml']])],
    ['ppt/slideLayouts/slideLayout1.xml', `<p:sldLayout ${ns} type="blank">${slideTree()}${inheritColors}</p:sldLayout>`, 'presentationml.slideLayout'],
    ['ppt/slideLayouts/_rels/slideLayout1.xml.rels', relationships([['slideMaster', '../slideMasters/slideMaster1.xml']])],
    ['ppt/theme/theme1.xml', theme(), 'theme'],
    ...slides,
  ]);
}

await mkdir(outDir, { recursive: true });
await writeFile(join(outDir, 'synthetic-50000.xlsx'), workbook());
await writeFile(join(outDir, 'synthetic-3000.docx'), document());
await writeFile(join(outDir, 'synthetic-150.pptx'), presentation());
