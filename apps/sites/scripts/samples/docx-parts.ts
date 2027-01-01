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

const NS = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${OFFICE_RELS}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14 w15"`;
const WORD = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

const INK = '1F2A37';
const DEEP = '2F5D62';
const MUTED = '5B6673';

export interface Mark {
  author: string;
  date: string;
}

export interface Comment {
  id: number;
  author: string;
  initials: string;
  date: string;
  text: string;
  parent?: number;
}

export interface WordDocument {
  title: string;
  body: (doc: Builder) => string;
  header?: string;
  footer?: string;
  comments?: Comment[];
}

export function run(text: string, props = ''): string {
  return `<w:r>${props ? `<w:rPr>${props}</w:rPr>` : ''}<w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
}

export const field = (code: string, shown: string, props = ''): string => {
  const wrap = (content: string): string =>
    `<w:r>${props ? `<w:rPr>${props}</w:rPr>` : ''}${content}</w:r>`;
  return [
    wrap('<w:fldChar w:fldCharType="begin"/>'),
    wrap(`<w:instrText xml:space="preserve"> ${code} </w:instrText>`),
    wrap('<w:fldChar w:fldCharType="separate"/>'),
    wrap(`<w:t>${shown}</w:t>`),
    wrap('<w:fldChar w:fldCharType="end"/>'),
  ].join('');
};

export class Builder {
  private paragraphs = 0;
  private revisions = 100;

  private stamp(mark: Mark): string {
    this.revisions += 1;
    return `w:id="${this.revisions}" w:author="${esc(mark.author)}" w:date="${mark.date}"`;
  }

  p(style: string, content: string, extra = '', markProps = ''): string {
    this.paragraphs += 1;
    const id = (0x1a000000 + this.paragraphs * 0x101).toString(16).toUpperCase();
    const props = `${style ? `<w:pStyle w:val="${style}"/>` : ''}${extra}${markProps ? `<w:rPr>${markProps}</w:rPr>` : ''}`;
    return `<w:p w14:paraId="${id}" w14:textId="77777777">${props ? `<w:pPr>${props}</w:pPr>` : ''}${content}</w:p>`;
  }

  ins(mark: Mark, text: string): string {
    return `<w:ins ${this.stamp(mark)}>${run(text)}</w:ins>`;
  }

  del(mark: Mark, text: string): string {
    return `<w:del ${this.stamp(mark)}><w:r><w:delText xml:space="preserve">${esc(text)}</w:delText></w:r></w:del>`;
  }

  reformatted(mark: Mark, text: string, now: string): string {
    return run(text, `${now}<w:rPrChange ${this.stamp(mark)}><w:rPr/></w:rPrChange>`);
  }

  insertedParagraph(mark: Mark, style: string, text: string): string {
    return this.p(style, this.ins(mark, text), '', `<w:ins ${this.stamp(mark)}/>`);
  }

  moved(mark: Mark, side: 'From' | 'To', style: string, name: string, text: string): string {
    const range = this.stamp(mark);
    const id = this.revisions;
    const content = `<w:move${side}RangeStart ${range} w:name="${name}"/><w:move${side} ${this.stamp(mark)}>${run(text)}</w:move${side}>`;
    return `${this.p(style, content, '', `<w:move${side} ${this.stamp(mark)}/>`)}<w:move${side}RangeEnd w:id="${id}"/>`;
  }

  commented(ids: number[], text: string): string {
    const starts = ids.map((id) => `<w:commentRangeStart w:id="${id}"/>`).join('');
    const ends = ids
      .map((id) => `<w:commentRangeEnd w:id="${id}"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`)
      .join('');
    return starts + run(text) + ends;
  }
}

const fonts = (name: string): string => `<w:rFonts w:ascii="${name}" w:hAnsi="${name}" w:cs="${name}"/>`;

function paragraphStyle(id: string, name: string, pPr: string, rPr: string, next = 'Normal'): string {
  return `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:next w:val="${next}"/><w:qFormat/><w:pPr>${pPr}</w:pPr><w:rPr>${rPr}</w:rPr></w:style>`;
}

const styles = `${HEAD}<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr>${fonts('Calibri')}<w:color w:val="${INK}"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style><w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style><w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>${[
  paragraphStyle('Title', 'Title', '<w:spacing w:after="60" w:line="240" w:lineRule="auto"/>', `${fonts('Georgia')}<w:color w:val="${DEEP}"/><w:sz w:val="48"/><w:szCs w:val="48"/>`),
  paragraphStyle('Subtitle', 'Subtitle', `<w:pBdr><w:bottom w:val="single" w:sz="12" w:space="8" w:color="C9874B"/></w:pBdr><w:spacing w:after="280"/>`, `<w:color w:val="${MUTED}"/><w:sz w:val="26"/><w:szCs w:val="26"/>`),
  paragraphStyle('Heading1', 'heading 1', '<w:keepNext/><w:numPr><w:numId w:val="1"/></w:numPr><w:spacing w:before="300" w:after="100"/><w:outlineLvl w:val="0"/>', `${fonts('Georgia')}<w:color w:val="${DEEP}"/><w:sz w:val="28"/><w:szCs w:val="28"/>`, 'Clause'),
  paragraphStyle('Heading2', 'heading 2', '<w:keepNext/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr><w:spacing w:before="200" w:after="80"/><w:outlineLvl w:val="1"/>', `<w:b/><w:color w:val="${INK}"/><w:sz w:val="24"/><w:szCs w:val="24"/>`),
  paragraphStyle('Clause', 'Clause', '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr>', '', 'Clause'),
  paragraphStyle('ListBullet', 'List Bullet', '<w:numPr><w:numId w:val="2"/></w:numPr><w:spacing w:after="60"/><w:contextualSpacing/>', '', 'ListBullet'),
  paragraphStyle('TableText', 'Table Text', '<w:spacing w:before="60" w:after="60" w:line="240" w:lineRule="auto"/>', '', 'TableText'),
  paragraphStyle('Header', 'header', '<w:tabs><w:tab w:val="right" w:pos="9026"/></w:tabs><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>', `<w:color w:val="${MUTED}"/><w:sz w:val="18"/><w:szCs w:val="18"/>`, 'Header'),
  paragraphStyle('Footer', 'footer', '<w:tabs><w:tab w:val="right" w:pos="9026"/></w:tabs><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>', `<w:color w:val="${MUTED}"/><w:sz w:val="18"/><w:szCs w:val="18"/>`, 'Footer'),
  paragraphStyle('CommentText', 'annotation text', '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>', '<w:sz w:val="20"/><w:szCs w:val="20"/>', 'CommentText'),
].join('')}<w:style w:type="character" w:styleId="CommentReference"><w:name w:val="annotation reference"/><w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr></w:style></w:styles>`;

const level = (index: number, format: string, text: string, left: number, hanging: number, style = '', props = ''): string =>
  `<w:lvl w:ilvl="${index}"><w:start w:val="1"/><w:numFmt w:val="${format}"/>${style ? `<w:pStyle w:val="${style}"/>` : ''}<w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="${hanging}"/></w:pPr>${props ? `<w:rPr>${props}</w:rPr>` : ''}</w:lvl>`;

const numbering = (second: string): string =>
  `${HEAD}<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>${level(0, 'decimal', '%1.', 567, 567, 'Heading1')}${level(1, 'decimal', '%1.%2', 567, 567, second)}${level(2, 'lowerLetter', '(%3)', 1134, 567)}</w:abstractNum><w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>${level(0, 'bullet', '•', 567, 283, 'ListBullet', '<w:color w:val="C9874B"/>')}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>`;

const settings = `${HEAD}<w:settings ${NS}><w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`;

const commentParaId = (id: number): string => (0x2b000000 + (id + 1) * 0x101).toString(16).toUpperCase();

function commentParts(comments: Comment[]): Parts {
  return {
    'word/comments.xml': `${HEAD}<w:comments ${NS}>${comments
      .map(
        (comment) =>
          `<w:comment w:id="${comment.id}" w:author="${esc(comment.author)}" w:date="${comment.date}" w:initials="${comment.initials}"><w:p w14:paraId="${commentParaId(comment.id)}" w14:textId="77777777"><w:pPr><w:pStyle w:val="CommentText"/></w:pPr><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r>${run(comment.text)}</w:p></w:comment>`,
      )
      .join('')}</w:comments>`,
    'word/commentsExtended.xml': `${HEAD}<w15:commentsEx ${NS}>${comments
      .map((comment) => {
        const parent = comment.parent === undefined ? '' : ` w15:paraIdParent="${commentParaId(comment.parent)}"`;
        return `<w15:commentEx w15:paraId="${commentParaId(comment.id)}"${parent} w15:done="0"/>`;
      })
      .join('')}</w15:commentsEx>`,
  };
}

export function buildDocument(document: WordDocument): Uint8Array {
  const parts: Parts = {};
  const overrides: Record<string, string> = { ...DOC_PROP_TYPES };
  const links: [string, string][] = [
    ['styles', 'styles.xml'],
    ['numbering', 'numbering.xml'],
    ['settings', 'settings.xml'],
  ];
  const body = document.body(new Builder());
  const add = (name: string, type: string, content: string): void => {
    parts[`word/${name}.xml`] = content;
    overrides[`word/${name}.xml`] = `${WORD}.${type}+xml`;
  };
  add('styles', 'styles', styles);
  add('numbering', 'numbering', numbering(body.includes('w:val="Heading2"') ? 'Heading2' : 'Clause'));
  add('settings', 'settings', settings);
  let references = '';
  for (const kind of ['header', 'footer'] as const) {
    const content = document[kind];
    if (!content) continue;
    const tag = kind === 'header' ? 'hdr' : 'ftr';
    const style = kind === 'header' ? 'Header' : 'Footer';
    add(`${kind}1`, kind, `${HEAD}<w:${tag} ${NS}><w:p w14:paraId="${kind === 'header' ? '3C000101' : '3C000202'}" w14:textId="77777777"><w:pPr><w:pStyle w:val="${style}"/></w:pPr>${content}</w:p></w:${tag}>`);
    links.push([kind, `${kind}1.xml`]);
    references += `<w:${kind}Reference w:type="default" r:id="rId${links.length}"/>`;
  }
  if (document.comments) {
    Object.assign(parts, commentParts(document.comments));
    overrides['word/comments.xml'] = `${WORD}.comments+xml`;
    overrides['word/commentsExtended.xml'] = `${WORD}.commentsExtended+xml`;
    links.push(['comments', 'comments.xml'], ['http://schemas.microsoft.com/office/2011/relationships/commentsExtended', 'commentsExtended.xml']);
  }
  add(
    'document',
    'document.main',
    `${HEAD}<w:document ${NS}><w:body>${body}<w:sectPr>${references}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1300" w:left="1440" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr></w:body></w:document>`,
  );
  return pack({
    '[Content_Types].xml': contentTypes({}, overrides),
    '_rels/.rels': rootRels('word/document.xml'),
    ...docProps(document.title, 'BetterOffice samples'),
    'word/_rels/document.xml.rels': rels(links),
    ...parts,
  });
}
