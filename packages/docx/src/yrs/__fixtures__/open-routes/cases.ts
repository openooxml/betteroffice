import { rezipPartsToArrayBuffer, toBytes } from '../../../docx/rezip/parts';

const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const opc = 'http://schemas.openxmlformats.org/package/2006';
const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const shape = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const ns = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${office}"`;
const mime = 'application/vnd.openxmlformats-officedocument';
const arial = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>';
const defaults = arial + '<w:sz w:val="22"/>';

function p(content = '', props = '') {
  return `<w:p>${props ? `<w:pPr>${props}</w:pPr>` : ''}${content}</w:p>`;
}

const run = (content: string) => `<w:r>${content}</w:r>`;
const text = (value: string) => `<w:t>${value}</w:t>`;
const line = (value: string, props = '') => p(run(text(value)), props);
const rPr = (props: string) => `<w:rPr>${props}</w:rPr>`;
const mark = (props: string) => p('', rPr(props));
const styleRef = (id: string) => `<w:pStyle w:val="${id}"/>`;
const size = (pt: number) => rPr(`<w:sz w:val="${2 * pt}"/>`);

function style(id: string, props: string, type = 'paragraph') {
  const flag = id === 'Normal' ? ' w:default="1"' : '';
  return `<w:style w:type="${type}" w:styleId="${id}"${flag}><w:name w:val="${id}"/>${props}</w:style>`;
}

function table(content: string, tblProps = '', cellProps = '', rowProps = '') {
  return `<w:tbl><w:tblPr>${tblProps}<w:tblW w:w="7200" w:type="dxa"/></w:tblPr>
    <w:tblGrid><w:gridCol w:w="7200"/></w:tblGrid><w:tr>${rowProps}
    <w:tc><w:tcPr><w:tcW w:w="7200" w:type="dxa"/>${cellProps}</w:tcPr>
    ${content}</w:tc></w:tr></w:tbl>`;
}

function section(props = '', columns = '') {
  return `<w:sectPr>${props}<w:pgSz w:w="12240" w:h="11520"/>
    <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"
      w:header="720" w:footer="720" w:gutter="0"/>${columns}</w:sectPr>`;
}

function numRef(level = 0) {
  return `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="1"/></w:numPr>`;
}

const entries = (levels: number[]) => levels.map((n, i) => line(`Entry ${i + 1}`, numRef(n))).join('');

function level(
  index: number, label: string,
  { start = 1, restart, picture }: { start?: number; restart?: number; picture?: boolean } = {}
) {
  const format = picture ? 'bullet' : 'decimal';
  return `<w:lvl w:ilvl="${index}"><w:start w:val="${start}"/>
    <w:numFmt w:val="${format}"/>
    ${restart === undefined ? '' : `<w:lvlRestart w:val="${restart}"/>`}
    <w:lvlText w:val="${label}"/>${picture ? '<w:lvlPicBulletId w:val="1"/>' : ''}
    <w:pPr><w:ind w:left="${720 * (index + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;
}

const pictureBullet = `<w:numPicBullet w:numPicBulletId="1"><w:pict xmlns:v="urn:schemas-microsoft-com:vml">
  <v:shape id="Bullet" style="width:16pt;height:16pt" coordsize="1,1" path="m0,0l1,0,1,1,0,1xe" stroked="f">
    <v:imagedata r:id="rImage"/></v:shape></w:pict></w:numPicBullet>`;

function numbering(levels: string, picture = '') {
  return `<w:numbering ${ns}>${picture}<w:abstractNum w:abstractNumId="0">
    <w:multiLevelType w:val="multilevel"/>${levels}</w:abstractNum>
    <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
}

const footnotes = `<w:footnotes ${ns}>
  <w:footnote w:type="separator" w:id="-1">${p(run('<w:separator/>'))}${line('Notes')}</w:footnote>
  <w:footnote w:type="continuationSeparator" w:id="0">${p(run('<w:continuationSeparator/>'))}</w:footnote>
  <w:footnote w:id="1">${p(run('<w:footnoteRef/>') + run(text('Reference note.')))}</w:footnote>
</w:footnotes>`;

const inlineBox = `<w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    xmlns:a="${drawing}" xmlns:wps="${shape}">
  <wp:inline><wp:extent cx="2743200" cy="685800"/><wp:docPr id="1" name="Box"/>
  <a:graphic><a:graphicData uri="${shape}"><wps:wsp><wps:cNvSpPr txBox="1"/>
    <wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>
    <wps:txbx><w:txbxContent>${line('Sample', styleRef('BoxText'))}</w:txbxContent></wps:txbx>
    <wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>`;

function anchoredBox(content: string) {
  return `<w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
      xmlns:a="${drawing}" xmlns:wps="${shape}">
    <wp:anchor simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
      <wp:simplePos x="0" y="0"/>
      <wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>
      <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
      <wp:extent cx="2743200" cy="1371600"/><wp:wrapNone/><wp:docPr id="1" name="Box"/>
      <a:graphic><a:graphicData uri="${shape}"><wps:wsp><wps:cNvSpPr txBox="1"/>
        <wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>
        <wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx>
        <wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>`;
}

function theme() {
  const colors = {
    dk1: '000000', lt1: 'FFFFFF', dk2: '333333', lt2: 'EEEEEE',
    accent1: '335577', accent2: '773355', accent3: '557733', accent4: '337755',
    accent5: '775533', accent6: '553377', hlink: '0000FF', folHlink: '800080',
  };
  const palette = Object.entries(colors).map(([key, rgb]) =>
    `<a:${key}><a:srgbClr val="${rgb}"/></a:${key}>`).join('');
  const fonts = (name: string) => `<a:latin typeface="${name}"/><a:ea typeface=""/><a:cs typeface=""/>`;
  const fills = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'.repeat(3);
  return `<a:theme xmlns:a="${drawing}" name="Sample"><a:themeElements>
    <a:clrScheme name="Sample">${palette}</a:clrScheme>
    <a:fontScheme name="Sample"><a:majorFont>${fonts('Arial')}</a:majorFont>
      <a:minorFont>${fonts('Times New Roman')}</a:minorFont></a:fontScheme>
    <a:fmtScheme name="Sample"><a:fillStyleLst>${fills}</a:fillStyleLst>
      <a:lnStyleLst>${'<a:ln><a:noFill/></a:ln>'.repeat(3)}</a:lnStyleLst>
      <a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst>
      <a:bgFillStyleLst>${fills}</a:bgFillStyleLst></a:fmtScheme>
  </a:themeElements></a:theme>`;
}

type Fixture = {
  name: string;
  body: string;
  section?: string;
  defaults?: string;
  paragraphDefaults?: string;
  styles?: string | false;
  numbering?: string;
  settings?: string;
  footnotes?: string;
  header?: string;
  theme?: string;
};

const page = '<w:br w:type="page"/>';
const onlyBreak = p(run(page));
const hanging = style('Hanging', '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>');
const firstLine = '<w:ind w:firstLine="0"/>';
const sample = 'The sample includes several rows of plain text. '.repeat(3).trim();
const contextual = styleRef('CellText') + '<w:spacing w:before="480" w:after="480"/><w:contextualSpacing/>';

const layoutCases: Fixture[] = [
  { name: 'control', body: '' },
  { name: 'page-break-alone', body: onlyBreak + p() },
  { name: 'page-break-before-text', body: onlyBreak + line('Second line.') },
  { name: 'page-break-at-end', body: p(run(text('First part.') + page)) },
  { name: 'page-break-in-run', body: p(run(text('First part.') + page + text('Second part.'))) },
  { name: 'two-page-breaks', body: p(run(page + page)) },
  { name: 'page-break-before-section', body: onlyBreak + p('', section()) },
  {
    name: 'column-break',
    body: p(run('<w:br w:type="column"/>')),
    section: section('', '<w:cols w:num="2" w:space="720"/>'),
  },
  { name: 'last-rendered-page-break', body: p(run('<w:lastRenderedPageBreak/>' + text('First') + text('Second'))) },
  { name: 'page-break-before', body: line('Second line.', '<w:pageBreakBefore/>') },
  { name: 'first-line-zero', styles: hanging, body: line(sample, styleRef('Hanging') + firstLine) },
  {
    name: 'list-first-line-zero',
    styles: hanging,
    numbering: numbering(level(0, '%1.')),
    body: line(sample, styleRef('Hanging') + numRef() + firstLine),
  },
  {
    name: 'long-marker-start-five',
    numbering: numbering(level(0, 'Reference number %1.', { start: 5 })),
    body: line(sample, numRef()),
  },
  {
    name: 'numbering-restart',
    numbering: numbering(level(0, '%1.') + level(1, '%1.%2.') + level(2, '%1.%2.%3.', { restart: 1 })),
    body: entries([0, 1, 2, 1, 2]),
  },
  {
    name: 'picture-bullet',
    numbering: numbering(level(0, '•', { picture: true }), pictureBullet),
    body: line('Item', numRef()),
  },
  {
    name: 'footnote-separator',
    body: p(run(text('Sample')) + run('<w:footnoteReference w:id="1"/>')),
    settings: '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>',
    footnotes,
  },
  { name: 'text-box-style', styles: style('BoxText', size(20)), body: p(run(inlineBox)) },
  { name: 'large-paragraph-marks', body: mark('<w:sz w:val="48"/>').repeat(3) },
  { name: 'empty-defaults-arial', defaults: arial + '<w:sz w:val="28"/>', body: p() },
  { name: 'defaults-no-size', defaults: arial, body: p() },
  { name: 'no-styles', styles: false, body: p() },
  {
    name: 'based-on-chain',
    styles: style('Base', size(22)) + style('Middle', '<w:basedOn w:val="Base"/>')
      + style('Leaf', '<w:basedOn w:val="Middle"/>'),
    body: line('Sample', styleRef('Leaf')),
  },
  {
    name: 'mark-character-style',
    styles: style('LargeMark', size(24), 'character'),
    body: mark('<w:rStyle w:val="LargeMark"/>'),
  },
  {
    name: 'theme-fonts',
    theme: theme(),
    defaults: '<w:rFonts w:ascii="Arial" w:asciiTheme="minorHAnsi"/><w:sz w:val="22"/>',
    body: line(sample),
  },
  { name: 'east-asia-language', defaults: defaults + '<w:lang w:eastAsia="ja-JP"/>', body: line('本文') },
  { name: 'hide-mark', body: table(p(), '', '<w:hideMark/>') },
  {
    name: 'table-style-spacing',
    styles: style('Spaced', '<w:pPr><w:spacing w:before="480" w:after="480"/></w:pPr>', 'table'),
    body: table(line('First') + line('Second'), '<w:tblStyle w:val="Spaced"/>'),
  },
  {
    name: 'suppress-space-after-page-break',
    settings: '<w:compat><w:suppressSpBfAfterPgBrk/></w:compat>',
    body: p(run(page + text('Second line.')), '<w:spacing w:before="720"/>'),
  },
  { name: 'hidden-empty', body: mark('<w:vanish/>') },
  { name: 'block-sdt-empty', body: `<w:sdt><w:sdtPr/><w:sdtContent>${p()}</w:sdtContent></w:sdt>` },
  {
    name: 'continuous-section',
    body: line('Section end.', section()),
    section: section('<w:type w:val="continuous"/>'),
  },
  {
    name: 'header-table',
    header: table(line('Heading'), '', '', '<w:trPr><w:trHeight w:val="1080"/></w:trPr>') + p(),
    section: section('<w:headerReference w:type="default" r:id="rheader"/>'),
    body: '',
  },
  {
    name: 'allow-same-style-table-spacing',
    settings: '<w:compat><w:allowSpaceOfSameStyleInTable/></w:compat>',
    styles: style('CellText', ''),
    body: table(line('First', contextual) + line('Second', contextual)),
  },
];

const languages = '<w:lang w:val="en-US" w:eastAsia="ja-JP"/>';
const mixedText = 'Sample 本文';
const courier = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>';
const styleLanguages = '<w:lang w:val="fr-FR" w:eastAsia="zh-CN"/>';
const normal = style('Normal', rPr(courier + styleLanguages));
const large = courier + '<w:sz w:val="32"/>' + styleLanguages;
const styles = style('Large', rPr(large));
const named = styleRef('Large');
const italic = rPr('<w:i/>');
const marked = named + italic;
const other = '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="40"/><w:lang w:val="de-DE" w:eastAsia="ko-KR"/>';
const pair = (props = '') => p('', props) + line(mixedText, props);

const languageCases: Fixture[] = [
  { name: 'normal-no-mark', styles: normal, body: pair() },
  { name: 'normal-latin-mark', styles: normal, body: pair(rPr('<w:lang w:val="de-DE"/>')) },
  { name: 'normal-east-asia-mark', styles: normal, body: pair(rPr('<w:lang w:eastAsia="ko-KR"/>')) },
  { name: 'style-no-mark', styles, body: pair(named) },
  { name: 'style-italic-mark', styles, body: pair(marked) },
  { name: 'mark-equals-style', styles, body: pair(named + rPr(large)) },
  { name: 'mark-overrides-style', styles, body: pair(named + rPr(other)) },
  { name: 'empty-mark', styles, body: pair(named + '<w:rPr/>') },
  {
    name: 'italic-mark-character-style',
    styles: styles + style('Emphasis', italic, 'character'),
    body: pair(named + rPr('<w:rStyle w:val="Emphasis"/>')),
  },
  {
    name: 'direct-run',
    styles,
    body: p(run(text(mixedText)) + run(rPr(other) + text(mixedText)), marked),
  },
  {
    name: 'themed-defaults',
    styles,
    theme: theme(),
    defaults: '<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/><w:sz w:val="22"/>' + languages,
    body: pair(marked),
  },
  { name: 'styled-defaults-no-size', styles, defaults: arial + languages, body: pair(marked) },
  { name: 'table-cell', styles, body: table(pair(marked)) },
  {
    name: 'styled-header',
    styles,
    header: pair(marked),
    section: section('<w:headerReference w:type="default" r:id="rheader"/>'),
    body: '',
  },
  { name: 'unstyled-text-box', styles: normal, body: p(run(anchoredBox(pair()))) },
  {
    name: 'hyperlink',
    styles,
    body: p(`<w:hyperlink w:anchor="_top">${run(text(mixedText))}</w:hyperlink>`, marked),
  },
  {
    name: 'field',
    styles,
    body: p(`<w:fldSimple w:instr=" PAGE ">${run(text('1'))}</w:fldSimple>`, marked),
  },
  {
    name: 'level-start-five',
    numbering: numbering(level(0, '%1.', { start: 5 })),
    body: entries([0, 0, 0]),
  },
  {
    name: 'never-restart',
    numbering: numbering(level(0, '%1.') + level(1, '%1.%2.', { restart: 0 })),
    body: entries([0, 1, 1, 0, 1, 1]),
  },
  {
    name: 'list-style-first-line-zero',
    paragraphDefaults: '<w:ind w:left="720" w:hanging="360"/>',
    styles: style('List', `<w:pPr>${numRef()}<w:ind w:firstLine="0"/></w:pPr>`),
    numbering: numbering(level(0, '%1.')),
    body: line('Control', numRef()) + line(mixedText, styleRef('List')),
  },
];

const filler = Array.from({ length: 80 }, (_, i) => line(`Line ${i + 1}`)).join('');
const relationship = (type: string, target: string, id = 'r' + type) =>
  `<Relationship Id="${id}" Type="${office}/${type}" Target="${target}"/>`;
const rels = (entries: string) => `<Relationships xmlns="${opc}/relationships">${entries}</Relationships>`;

function build(f: Fixture, language: string) {
  const parts = new Map<string, Uint8Array>();
  const add = (path: string, data: string | Uint8Array) => parts.set(path, toBytes(data));
  const links: string[] = [];
  const overrides: string[] = [];
  const types = ['<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'];
  function part(type: string, xml: string, path = type + '.xml') {
    const suffix = type === 'document' ? 'document.main' : type;
    const content = type === 'theme' ? 'theme' : 'wordprocessingml.' + suffix;
    overrides.push(`<Override PartName="/word/${path}" ContentType="${mime}.${content}+xml"/>`);
    if (type !== 'document') links.push(relationship(type, path));
    add('word/' + path, xml);
  }

  add('_rels/.rels', rels(relationship('officeDocument', 'word/document.xml')));
  part('document', `<w:document ${ns}><w:body>${line('Opening line.')}${f.body}${filler}${f.section ?? section()}</w:body></w:document>`);
  if (f.styles !== false) {
    const paragraphDefaults = f.paragraphDefaults
      ? `<w:pPrDefault><w:pPr>${f.paragraphDefaults}</w:pPr></w:pPrDefault>` : '';
    part('styles', `<w:styles ${ns}><w:docDefaults><w:rPrDefault><w:rPr>${f.defaults ?? defaults + language}</w:rPr>
      </w:rPrDefault>${paragraphDefaults}</w:docDefaults>${f.styles ?? ''}</w:styles>`);
  }
  if (f.settings) part('settings', `<w:settings ${ns}>${f.settings}</w:settings>`);
  if (f.header) part('header', `<w:hdr ${ns}>${f.header}</w:hdr>`, 'header1.xml');
  if (f.footnotes) part('footnotes', f.footnotes);
  if (f.theme) part('theme', f.theme, 'theme/theme1.xml');
  if (f.numbering) part('numbering', f.numbering);
  if (f.numbering?.includes(pictureBullet)) {
    types.push('<Default Extension="gif" ContentType="image/gif"/>');
    add('word/_rels/numbering.xml.rels', rels(relationship('image', 'media/bullet.gif', 'rImage')));
    add('word/media/bullet.gif', Buffer.from('47494638396101000100800000000000ffffff2c00000000010001000002024401003b', 'hex'));
  }
  if (links.length) add('word/_rels/document.xml.rels', rels(links.join('')));
  add('[Content_Types].xml', `<Types xmlns="${opc}/content-types">${types.join('')}${overrides.join('')}</Types>`);
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

function packages(fixtures: Fixture[], language = '') {
  return fixtures.map(f => {
    let bytes: Uint8Array | undefined;
    return { name: f.name, get bytes() { return bytes ??= build(f, language); } };
  });
}

export const cases = [...packages(layoutCases), ...packages(languageCases, languages)];
