import {
  DOC_PROP_TYPES,
  HEAD,
  OFFICE_RELS,
  contentTypes,
  docProps,
  esc,
  pack,
  rels,
  rootRels,
  type Parts,
} from './package.ts';

const NS = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${OFFICE_RELS}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`;
const PRESENTATION = 'application/vnd.openxmlformats-officedocument.presentationml';
const GROUP =
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';

export type Box = [x: number, y: number, width: number, height: number];
export type LayoutName = 'title' | 'content' | 'titleOnly';

export interface Slide {
  layout: LayoutName;
  shapes: string;
  notes?: string[];
  transition?: string;
  timing?: string;
  links?: [type: string, target: string][];
}

export interface Deck {
  title: string;
  footer: string;
  layouts: LayoutName[];
  slides: Slide[];
  parts?: Parts;
  defaults?: Record<string, string>;
  overrides?: Record<string, string>;
}

export const inch = (value: number): number => Math.round(value * 914400);

const xfrm = ([x, y, width, height]: Box, tag = 'a:xfrm', attributes = ''): string =>
  `<${tag}${attributes}><a:off x="${inch(x)}" y="${inch(y)}"/><a:ext cx="${inch(width)}" cy="${inch(height)}"/></${tag}>`;

export const fill = (color: string): string =>
  `<a:solidFill><a:schemeClr val="${color}"/></a:solidFill>`;

interface RunStyle {
  size?: number;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  heading?: boolean;
}

export function run(text: string, style: RunStyle = {}): string {
  const attributes = [
    style.size ? ` sz="${style.size * 100}"` : '',
    style.bold ? ' b="1"' : '',
    style.italic ? ' i="1"' : '',
  ].join('');
  const color = style.color ? fill(style.color) : '';
  const font = style.size ? `<a:latin typeface="${style.heading ? '+mj-lt' : '+mn-lt'}"/>` : '';
  return `<a:r><a:rPr lang="en-US"${attributes}>${color}${font}</a:rPr><a:t>${esc(text)}</a:t></a:r>`;
}

export function para(content: string, options: { align?: string; level?: number; after?: number } = {}): string {
  const attributes = [
    options.level ? ` lvl="${options.level}"` : '',
    options.align ? ` algn="${options.align}"` : '',
  ].join('');
  const spacing = options.after
    ? `<a:spcAft><a:spcPts val="${options.after * 100}"/></a:spcAft>`
    : '';
  return `<a:p><a:pPr${attributes}>${spacing}</a:pPr>${content}</a:p>`;
}

export function placeholder(id: number, type: string, name: string, paragraphs: string, index?: number): string {
  const ph = `<p:ph type="${type}"${index === undefined ? '' : ` idx="${index}"`}/>`;
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${paragraphs}</p:txBody></p:sp>`;
}

export const titleText = (text: string, type = 'title'): string =>
  placeholder(2, type, 'Title', para(run(text)));

export function shape(options: {
  id: number;
  name: string;
  box: Box;
  geometry?: string;
  fill?: string;
  line?: string;
  paragraphs?: string;
  anchor?: string;
  inset?: number;
}): string {
  const inset = inch(options.inset ?? 0.15);
  const line = options.line
    ? `<a:ln w="12700">${fill(options.line)}</a:ln>`
    : '<a:ln><a:noFill/></a:ln>';
  const body = `<p:txBody><a:bodyPr wrap="square" lIns="${inset}" tIns="${inset}" rIns="${inset}" bIns="${inset}" anchor="${options.anchor ?? 't'}"><a:normAutofit/></a:bodyPr><a:lstStyle/>${options.paragraphs ?? '<a:p><a:endParaRPr lang="en-US"/></a:p>'}</p:txBody>`;
  const adjust = options.geometry === 'roundRect' ? '<a:gd name="adj" fmla="val 7000"/>' : '';
  return `<p:sp><p:nvSpPr><p:cNvPr id="${options.id}" name="${esc(options.name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(options.box)}<a:prstGeom prst="${options.geometry ?? 'rect'}"><a:avLst>${adjust}</a:avLst></a:prstGeom>${options.fill ? fill(options.fill) : '<a:noFill/>'}${line}</p:spPr>${body}</p:sp>`;
}

export function arrow(id: number, name: string, from: [number, number], to: [number, number], start: number, end: number): string {
  const box: Box = [from[0], from[1], to[0] - from[0], to[1] - from[1]];
  return `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvCxnSpPr><a:stCxn id="${start}" idx="3"/><a:endCxn id="${end}" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm(box)}<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln w="19050">${fill('accent2')}<a:tailEnd type="triangle"/></a:ln></p:spPr></p:cxnSp>`;
}

export function picture(id: number, name: string, alt: string, link: string, box: Box, crop = ''): string {
  return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${name}" descr="${esc(alt)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${link}"/>${crop}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(box)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
}

export function graphicFrame(id: number, name: string, box: Box, uri: string, content: string): string {
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${name}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>${xfrm(box, 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/${uri}">${content}</a:graphicData></a:graphic></p:graphicFrame>`;
}

const theme = (name: string): string =>
  `${HEAD}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${name}"><a:themeElements><a:clrScheme name="Harbour">${Object.entries({
    dk1: '1F2A37',
    lt1: 'FFFFFF',
    dk2: '2F5D62',
    lt2: 'F6F3EC',
    accent1: '2F5D62',
    accent2: 'C9874B',
    accent3: '8AAAA5',
    accent4: 'E4DCCF',
    accent5: '5B6673',
    accent6: 'A94F3D',
    hlink: '2F5D62',
    folHlink: '5B6673',
  })
    .map(([slot, color]) => `<a:${slot}><a:srgbClr val="${color}"/></a:${slot}>`)
    .join('')}</a:clrScheme><a:fontScheme name="Harbour"><a:majorFont><a:latin typeface="Georgia"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Harbour"><a:fillStyleLst>${fill('phClr').repeat(3)}</a:fillStyleLst><a:lnStyleLst>${[9525, 19050, 28575].map((width) => `<a:ln w="${width}">${fill('phClr')}</a:ln>`).join('')}</a:lnStyleLst><a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${fill('phClr').repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;

function layoutBox(id: number, type: string, name: string, box: Box, options: { index?: number; prompt?: string; style?: string; anchor?: string; field?: string } = {}): string {
  const ph = `<p:ph type="${type}"${options.index === undefined ? '' : ` ${['dt', 'ftr', 'sldNum'].includes(type) ? 'sz="quarter" ' : ''}idx="${options.index}"`}/>`;
  const text = options.field
    ? `<a:p><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US"/><a:t>${options.field}</a:t></a:fld></a:p>`
    : para(run(options.prompt ?? ''));
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr>${xfrm(box)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr lIns="0" rIns="0" anchor="${options.anchor ?? 't'}"><a:normAutofit/></a:bodyPr><a:lstStyle>${options.style ?? ''}</a:lstStyle>${text}</p:txBody></p:sp>`;
}

const small = (align: string): string =>
  `<a:lvl1pPr algn="${align}"><a:defRPr sz="1100">${fill('accent5')}<a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr>`;

const footerBoxes = (footer: string): string =>
  layoutBox(5, 'ftr', 'Footer', [0.8, 6.85, 7, 0.35], { index: 11, prompt: footer, style: small('l'), anchor: 'ctr' }) +
  layoutBox(6, 'sldNum', 'Slide Number', [11.53, 6.85, 1, 0.35], { index: 12, field: '‹#›', style: small('r'), anchor: 'ctr' });

const footerShapes = (footer: string, number: number): string =>
  `${placeholder(90, 'ftr', 'Footer', para(run(footer)), 11)}<p:sp><p:nvSpPr><p:cNvPr id="91" name="Slide Number"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" sz="quarter" idx="12"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US"/><a:t>${number}</a:t></a:fld></a:p></p:txBody></p:sp>`;

const background = (color: string): string =>
  `<p:bg><p:bgPr>${fill(color)}<a:effectLst/></p:bgPr></p:bg>`;

const TITLE_BOX: Box = [0.8, 0.72, 11.73, 0.95];
const BODY_BOX: Box = [0.8, 1.95, 11.73, 4.6];

function master(layouts: number, footer: string): string {
  const levels = [
    [24, 0.3, '•'],
    [20, 0.65, '–'],
    [18, 1, '•'],
  ] as const;
  const body = levels
    .map(
      ([size, left, bullet], index) =>
        `<a:lvl${index + 1}pPr marL="${inch(left)}" indent="${inch(-0.25)}" algn="l"><a:lnSpc><a:spcPct val="105000"/></a:lnSpc><a:spcBef><a:spcPts val="1200"/></a:spcBef><a:buClr><a:schemeClr val="accent2"/></a:buClr><a:buFont typeface="Arial"/><a:buChar char="${bullet}"/><a:defRPr sz="${size * 100}">${fill('tx1')}<a:latin typeface="+mn-lt"/></a:defRPr></a:lvl${index + 1}pPr>`,
    )
    .join('');
  return `${HEAD}<p:sldMaster ${NS}><p:cSld>${background('bg1')}<p:spTree>${GROUP}${shape({ id: 7, name: 'Accent bar', box: [0.8, 0.55, 0.6, 0.06], fill: 'accent2' })}${layoutBox(2, 'title', 'Title', TITLE_BOX, { prompt: 'Click to edit the title', anchor: 'ctr' })}${layoutBox(3, 'body', 'Text', BODY_BOX, { index: 1, prompt: 'Click to edit the text' })}${footerBoxes(footer)}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst>${Array.from({ length: layouts }, (_, index) => `<p:sldLayoutId id="${2147483649 + index}" r:id="rId${index + 1}"/>`).join('')}</p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="3000">${fill('tx2')}<a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle><p:bodyStyle>${body}</p:bodyStyle><p:otherStyle><a:lvl1pPr><a:defRPr sz="1800">${fill('tx1')}<a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>`;
}

function layout(name: LayoutName, footer: string): string {
  const wrap = (type: string, label: string, tree: string, bg = '', extra = ''): string =>
    `${HEAD}<p:sldLayout ${NS} type="${type}" preserve="1"${extra}><p:cSld name="${label}">${bg}<p:spTree>${GROUP}${tree}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
  const title = placeholder(2, 'title', 'Title', para(run('Click to edit the title')));
  if (name === 'title') {
    return wrap(
      'title',
      'Title Slide',
      shape({ id: 7, name: 'Accent bar', box: [1, 2.3, 0.9, 0.08], fill: 'accent2' }) +
        layoutBox(2, 'ctrTitle', 'Title', [1, 2.55, 10.6, 1.5], {
          prompt: 'Click to edit the title',
          anchor: 'ctr',
          style: `<a:lvl1pPr algn="l"><a:defRPr sz="4400">${fill('bg1')}</a:defRPr></a:lvl1pPr>`,
        }) +
        layoutBox(3, 'subTitle', 'Subtitle', [1, 4.2, 10.6, 0.9], {
          index: 1,
          prompt: 'Click to edit the subtitle',
          style: `<a:lvl1pPr marL="0" indent="0" algn="l"><a:buNone/><a:defRPr sz="2000">${fill('accent4')}</a:defRPr></a:lvl1pPr>`,
        }),
      background('accent1'),
      ' showMasterSp="0"',
    );
  }
  if (name === 'content') {
    const body = placeholder(3, 'body', 'Content', para(run('Click to edit the text')), 1);
    return wrap('obj', 'Title and Content', title + body + footerBoxes(footer));
  }
  return wrap('titleOnly', 'Title Only', title + footerBoxes(footer));
}

const notesMaster = `${HEAD}<p:notesMaster ${NS}><p:cSld>${background('bg1')}<p:spTree>${GROUP}<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr>${xfrm([0.75, 1.25, 6, 3.375])}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700">${fill('tx1')}</a:ln></p:spPr></p:sp>${layoutBox(3, 'body', 'Notes', [0.75, 4.8, 6, 3.94], { index: 3, prompt: 'Click to edit the notes' })}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:notesStyle><a:lvl1pPr algn="l"><a:defRPr sz="1200">${fill('tx1')}<a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:notesStyle></p:notesMaster>`;

const notesSlide = (notes: string[]): string =>
  `${HEAD}<p:notes ${NS}><p:cSld><p:spTree>${GROUP}<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>${placeholder(3, 'body', 'Notes', notes.map((line) => para(run(line))).join(''), 1)}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`;

export function buildDeck(deck: Deck): Uint8Array {
  const withNotes = deck.slides.some((slide) => slide.notes);
  const parts: Parts = {};
  const overrides: Record<string, string> = { ...DOC_PROP_TYPES };
  const add = (path: string, type: string, content: string, links?: [string, string][]): void => {
    parts[path] = content;
    overrides[path] = `${type}+xml`;
    if (links) parts[path.replace(/([^/]+)$/, '_rels/$1.rels')] = rels(links);
  };
  const slideLinks: [string, string][] = deck.slides.map((_, index) => ['slide', `slides/slide${index + 1}.xml`]);
  const notesLink = slideLinks.length + 2;
  add(
    'ppt/presentation.xml',
    `${PRESENTATION}.presentation.main`,
    `${HEAD}<p:presentation ${NS} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>${withNotes ? `<p:notesMasterIdLst><p:notesMasterId r:id="rId${notesLink}"/></p:notesMasterIdLst>` : ''}<p:sldIdLst>${deck.slides.map((_, index) => `<p:sldId id="${256 + index}" r:id="rId${index + 2}"/>`).join('')}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
    [
      ['slideMaster', 'slideMasters/slideMaster1.xml'],
      ...slideLinks,
      ...(withNotes ? [['notesMaster', 'notesMasters/notesMaster1.xml'] as [string, string]] : []),
      ['theme', 'theme/theme1.xml'],
    ],
  );
  add('ppt/theme/theme1.xml', 'application/vnd.openxmlformats-officedocument.theme', theme('Harbour'));
  add('ppt/slideMasters/slideMaster1.xml', `${PRESENTATION}.slideMaster`, master(deck.layouts.length, deck.footer), [
    ...deck.layouts.map((_, index): [string, string] => ['slideLayout', `../slideLayouts/slideLayout${index + 1}.xml`]),
    ['theme', '../theme/theme1.xml'],
  ]);
  deck.layouts.forEach((name, index) =>
    add(`ppt/slideLayouts/slideLayout${index + 1}.xml`, `${PRESENTATION}.slideLayout`, layout(name, deck.footer), [
      ['slideMaster', '../slideMasters/slideMaster1.xml'],
    ]),
  );
  if (withNotes) {
    add('ppt/notesMasters/notesMaster1.xml', `${PRESENTATION}.notesMaster`, notesMaster, [['theme', '../theme/theme2.xml']]);
    add('ppt/theme/theme2.xml', 'application/vnd.openxmlformats-officedocument.theme', theme('Harbour notes'));
  }
  deck.slides.forEach((slide, index) => {
    const number = index + 1;
    const links: [string, string][] = [
      ['slideLayout', `../slideLayouts/slideLayout${deck.layouts.indexOf(slide.layout) + 1}.xml`],
      ...(slide.links ?? []),
    ];
    if (slide.notes) {
      links.push(['notesSlide', `../notesSlides/notesSlide${number}.xml`]);
      add(`ppt/notesSlides/notesSlide${number}.xml`, `${PRESENTATION}.notesSlide`, notesSlide(slide.notes), [
        ['notesMaster', '../notesMasters/notesMaster1.xml'],
        ['slide', `../slides/slide${number}.xml`],
      ]);
    }
    const footer = slide.layout === 'title' ? '' : footerShapes(deck.footer, number);
    add(
      `ppt/slides/slide${number}.xml`,
      `${PRESENTATION}.slide`,
      `${HEAD}<p:sld ${NS}><p:cSld><p:spTree>${GROUP}${slide.shapes}${footer}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${slide.transition ?? ''}${slide.timing ?? ''}</p:sld>`,
      links,
    );
  });
  return pack({
    '[Content_Types].xml': contentTypes(deck.defaults ?? {}, { ...overrides, ...deck.overrides }),
    '_rels/.rels': rootRels('ppt/presentation.xml'),
    ...docProps(deck.title, 'BetterOffice samples'),
    ...parts,
    ...deck.parts,
  });
}
