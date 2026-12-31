/** Shared inputs of the compareDocx tests and the native compare parity test. */

import type { DocxCompareDiagnosticCode, DocxCompareOptions } from './compare';
import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from './rezip/parts';

export const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const OFFICE = 'application/vnd.openxmlformats-officedocument';
const NS = `xmlns:w="${W}" xmlns:r="${REL}" xmlns:w14="${W14}"`;
export const AUTHOR = 'Reviewer <R&D> "QA"';
export const OPTIONS: DocxCompareOptions = { author: AUTHOR, date: '2024-05-06T07:08:09+02:00' };
export const UTC = '2024-05-06T05:08:09Z';
const THEME = `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"><a:themeElements><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme></a:themeElements></a:theme>`;

export const run = (text: string, props = '') =>
  `<w:r>${props ? `<w:rPr>${props}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
export const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`;
export const text = (value: string) => p(run(value));
export const table = (cell: string, revision = '') =>
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${revision}</w:tcPr>${text(cell)}</w:tc></w:tr></w:tbl>`;

export interface Fixture {
  body: string;
  header?: string;
  theme?: string;
  /** Document defaults and styles ahead of the fixture's own. */
  styles?: string;
}

function fixtureParts({ body, header = text('Header text'), theme = THEME, styles = '' }: Fixture): PartsMap {
  const parts: PartsMap = new Map();
  const set = (name: string, content: string | Uint8Array) => parts.set(name, toBytes(content));
  set(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="${OFFICE}.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${OFFICE}.wordprocessingml.styles+xml"/><Override PartName="/word/header1.xml" ContentType="${OFFICE}.wordprocessingml.header+xml"/><Override PartName="/word/theme/theme1.xml" ContentType="${OFFICE}.theme+xml"/></Types>`
  );
  set(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`
  );
  set(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdStyles" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="rIdHeader" Type="${REL}/header" Target="header1.xml"/><Relationship Id="rIdTheme" Type="${REL}/theme" Target="theme/theme1.xml"/><Relationship Id="rIdImage" Type="${REL}/image" Target="media/image1.png"/></Relationships>`
  );
  set(
    'word/styles.xml',
    `<w:styles ${NS}>${styles}<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="160"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:keepNext/></w:pPr><w:rPr><w:b/><w:bCs/></w:rPr></w:style></w:styles>`
  );
  set(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`
  );
  set('word/header1.xml', `<w:hdr ${NS}>${header}</w:hdr>`);
  set('word/theme/theme1.xml', theme);
  set('word/media/image1.png', new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10, 7]));
  return parts;
}

export function fixture(input: Fixture): Uint8Array {
  return new Uint8Array(rezipPartsToArrayBuffer(fixtureParts(input)));
}

/** A contract with one change of every kind. */
export function serviceAgreement(): { original: Uint8Array; revised: Uint8Array } {
  const original = fixture({
    body: [
      p('<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>', run('Service agreement')),
      text('The supplier delivers the goods within ten days.'),
      text('This paragraph stays exactly as it was.'),
      p(run('Payment is due '), run('soon', '<w:i/><w:iCs/>'), run(' on receipt.')),
      text('Remove the obsolete word here.'),
      text('Append'),
    ].join(''),
  });
  const revised = fixture({
    body: [
      p('<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>', run('Service agreement (draft)')),
      text('The supplier delivers the goods within five days.'),
      text('This paragraph stays exactly as it was.'),
      p(run('Payment is due '), run('at twelve', '<w:b/><w:bCs/>'), run(' on receipt.')),
      text('Remove the word here.'),
      text('Append more'),
    ].join(''),
  });
  return { original, revised };
}

export function paragraphCases(): Array<[Uint8Array, Uint8Array, DocxCompareDiagnosticCode]> {
  const base = fixture({ body: [text('One'), text('Two'), text('Three')].join('') });
  const many = fixture({ body: text('Start') + '<w:p/>' + text('One') + text('A') + text('B') + text('Two') + text('Three') });
  const gap = fixture({ body: Array.from({ length: 65 }, (_, i) => text(`Old ${i}`)).join('') + text('Three') });
  return [
    [base, many, 'paragraph-insertion'],
    [many, base, 'paragraph-deletion'],
    [gap, base, 'limit-exceeded'],
    [base, fixture({ body: [text('One'), text('Two'), text('Inserted'), text('Three')].join('') }), 'paragraph-insertion'],
    [base, fixture({ body: [text('One'), text('Three')].join('') }), 'paragraph-deletion'],
    [base, fixture({ body: [text('One'), '<w:p/>', text('Two'), text('Three')].join('') }), 'paragraph-insertion'],
    [base, fixture({ body: text('Two') + text('One') + text('Three') }), 'paragraph-move'],
    [base, fixture({ body: text('Red') + text('Blue') + text('Three') }), 'ambiguous-alignment'],
    [base, fixture({ body: p('<w:pPr><w:bidi/></w:pPr>', run('One')) + text('Two') + text('Three') }), 'formatting-change'],
    [base, fixture({ body: p(run('One'), '<w:r><w:br/></w:r>') + text('Two') + text('Three') }), 'unsupported-content'],
    [base, fixture({ body: p(run('One', '<w:bdr w:val="single"/>')) + text('Two') + text('Three') }), 'formatting-change'],
    [fixture({ body: text('A') + table('Cell') + text('B') + text('End') }),
      fixture({ body: text('New') + text('A') + table('Cell') + text('End') }), 'paragraph-insertion'],
  ];
}

/** Pairs every option must refuse with the diagnostic code they must report. */
export function refusalCases(): Array<[Uint8Array, Uint8Array, DocxCompareDiagnosticCode]> {
  const base = fixture({ body: [text('One'), text('Two'), text('Three')].join('') });
  return [
    [fixture({ body: table('Cell') + text('End') }), fixture({ body: text('New') + table('Cell') + text('End') }), 'paragraph-insertion'],
    [fixture({ body: text('Old') + table('Cell') + text('End') }), fixture({ body: table('Cell') + text('End') }), 'paragraph-deletion'],
    [base, fixture({ body: p('<w:pPr><w:sectPr/></w:pPr>') + text('One') + text('Two') + text('Three') }), 'formatting-change'],
    [
      fixture({ body: `<w:p><w:ins w:id="1" w:author="A" w:date="2024-01-01T00:00:00Z">${run('One')}</w:ins></w:p>` }),
      base,
      'existing-revisions',
    ],
    [
      fixture({ body: [text('One'), table('Cell', '<w:tcPrChange w:id="3" w:author="A"><w:tcPr/></w:tcPrChange>')].join('') }),
      fixture({ body: [text('One'), table('Cell')].join('') }),
      'existing-revisions',
    ],
    [base, fixture({ body: [text('One'), text('Two'), text('Three')].join(''), header: text('Changed header') }), 'out-of-scope-change'],
    [base, fixture({ body: [text('One'), text('Two'), text('Three')].join(''), theme: THEME.replace('Calibri"', 'Arial"') }), 'formatting-change'],
    [
      fixture({ body: [text('One'), table('Cell')].join('') }),
      fixture({ body: [text('One'), table('Cell edited')].join('') }),
      'table-change',
    ],
    [
      fixture({ body: `<w:sdt><w:sdtPr><w:tag w:val="clause"/></w:sdtPr><w:sdtContent>${text('Inside')}</w:sdtContent></w:sdt>` }),
      fixture({ body: `<w:sdt><w:sdtPr><w:tag w:val="clause"/></w:sdtPr><w:sdtContent>${text('Inside edited')}</w:sdtContent></w:sdt>` }),
      'content-control-change',
    ],
    [
      fixture({ body: p(run('Picture '), '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:docPr id="1" name="a"/></wp:inline></w:drawing></w:r>') }),
      fixture({ body: p(run('Picture '), '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:docPr id="1" name="b"/></wp:inline></w:drawing></w:r>') }),
      'object-change',
    ],
    [
      fixture({ body: p(run('Edited '), '<w:sdt><w:sdtContent><w:r><w:t>control</w:t></w:r></w:sdtContent></w:sdt>') }),
      fixture({ body: p(run('Changed '), '<w:sdt><w:sdtContent><w:r><w:t>control</w:t></w:r></w:sdtContent></w:sdt>') }),
      'unsupported-content',
    ],
    [
      fixture({ body: p(run('Keep '), run('old', '<w:shd w:val="pct20" w:color="auto" w:fill="FFFF00"/>')) }),
      fixture({ body: p(run('Keep '), run('new', '<w:shd w:val="pct20" w:color="auto" w:fill="FFFF00"/>')) }),
      'unsupported-formatting',
    ],
    [fixture({ body: text('One') }), fixture({ body: p('<w:pPr><w:keepNext/></w:pPr>', run('One')) }), 'formatting-change'],
  ];
}

export type ComparePair = [original: Uint8Array, revised: Uint8Array];

const COMPLEX_SCRIPT_DEFAULTS = {
  implicit:
    '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Carlito" w:hAnsi="Carlito"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>',
  explicit:
    '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Carlito" w:hAnsi="Carlito" w:cs="Carlito"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>',
};

export const BOLD_CHAIN_OPTIONS: DocxCompareOptions = { author: 'QA', date: '2026-10-14T00:00:00Z' };

/** Pairs that compare into a redline. */
export const redlines = {
  trailingParagraphs: (): ComparePair => [
    fixture({ body: text('Keep old') + table('Cell') + text('End😀') }),
    fixture({
      body: p('<w:pPr><w:bidi/></w:pPr>', run('Keep', '<w:b/><w:bCs/>'), run(' new')) +
        text('Extra') + table('Cell') + text('End😀') + '<w:p/>' + text('Last'),
    }),
  ],
  mixedParagraphs: (): ComparePair => [
    fixture({ body: text('Old') + text('Keep') + text('End') }),
    fixture({ body: text('New') + p(run('Keep', '<w:b/><w:bCs/>')) + text('Added') + text('End') }),
  ],
  sharedFormatting: (): ComparePair => [
    fixture({ body: text('the cat sat') }),
    fixture({ body: p(run('the '), run('car', '<w:b/><w:bCs/>'), run(' sat')) }),
  ],
  properties: (field = ''): ComparePair => {
    const input = (word: string, title: string, creator: string) => {
      const parts = fixtureParts({ body: field + text(`${word} words`) });
      const append = (path: string, end: string, child: string) =>
        parts.set(path, toBytes(new TextDecoder().decode(parts.get(path)).replace(end, child + end)));
      append('[Content_Types].xml', '</Types>', '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>');
      append('_rels/.rels', '</Relationships>', '<Relationship Id="rIdCore" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>');
      parts.set('docProps/core.xml', toBytes(
        `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>${title}</dc:title><dc:creator>${creator}</dc:creator></cp:coreProperties>`
      ));
      return new Uint8Array(rezipPartsToArrayBuffer(parts));
    };
    return [input('old', 'Draft', 'Alex'), input('new', 'Final', 'Sam')];
  },
  formatting: (): ComparePair => [
    fixture({ body: [p(run('Keep '), run('old', '<w:i/><w:iCs/>')), text('Gone text'), text('Stay')].join('') }),
    fixture({
      body: [
        p(
          run('Keep '),
          run('new', '<w:b/><w:bCs/>'),
          run(' hue', '<w:color w:val="FF0000"/><w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>')
        ),
        '<w:p/>',
        text('Stay'),
      ].join(''),
    }),
  ],
  complexScript: (defaults: keyof typeof COMPLEX_SCRIPT_DEFAULTS): ComparePair => {
    const styles = COMPLEX_SCRIPT_DEFAULTS[defaults];
    const body = (word: string) =>
      [
        p(run('Bold '), run(word, '<w:b/>')),
        p(run('Italic '), run(word, '<w:i/>')),
        p(run('Script '), run(word, '<w:bCs/><w:iCs/>')),
        p(run('Both '), run(word, '<w:b/><w:bCs/>')),
        p(run('Sized '), run(word, '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="28"/>')),
      ].join('');
    return [fixture({ body: body('old'), styles }), fixture({ body: body('new'), styles })];
  },
  styleToggle: (style: 'Off' | 'Toggled'): ComparePair => {
    const styles =
      '<w:style w:type="paragraph" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style>' +
      '<w:style w:type="paragraph" w:styleId="Off"><w:name w:val="Off"/><w:basedOn w:val="Strong"/><w:rPr><w:b w:val="0"/></w:rPr></w:style>' +
      '<w:style w:type="paragraph" w:styleId="Toggled"><w:name w:val="Toggled"/><w:basedOn w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style>';
    const styled = (word: string) =>
      fixture({ body: p(`<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`, run(`The ${word} clause`)), styles });
    return [styled('old'), styled('new')];
  },
  boldStyles: (): ComparePair => {
    const styles =
      '<w:style w:type="paragraph" w:styleId="BoldParagraph"><w:rPr><w:b/></w:rPr></w:style>' +
      '<w:style w:type="character" w:styleId="BoldCharacter"><w:rPr><w:b/></w:rPr></w:style>';
    const styled = (word: string) => fixture({
      body: p('<w:pPr><w:pStyle w:val="BoldParagraph"/></w:pPr>',
        run(`The ${word} clause`, '<w:rStyle w:val="BoldCharacter"/><w:b/>')),
      styles,
    });
    return [styled('old'), styled('new')];
  },
  boldChain: (type: 'paragraph' | 'character'): ComparePair => {
    const styles =
      `<w:style w:type="${type}" w:styleId="Base"><w:rPr><w:b/></w:rPr></w:style>` +
      `<w:style w:type="${type}" w:styleId="Derived"><w:basedOn w:val="Base"/><w:rPr><w:b/></w:rPr></w:style>`;
    const pair = (word: string) => fixture({
      body: p(
        type === 'paragraph' ? '<w:pPr><w:pStyle w:val="Derived"/></w:pPr>' : '',
        run(`The ${word} clause`, (type === 'character' ? '<w:rStyle w:val="Derived"/>' : '') + '<w:b/>')
      ),
      styles,
    });
    return [pair('old'), pair('new')];
  },
  unicode: (): ComparePair => {
    const special = (tail: string) =>
      p(
        run('co'),
        '<w:r><w:softHyphen/></w:r>',
        run('op'),
        '<w:r><w:tab/></w:r>',
        run('x'),
        '<w:r><w:noBreakHyphen/></w:r>',
        run(tail)
      );
    const before = fixture({
      body: [
        text('Hi \u{1F600} there'),
        text('café au lait'),
        text('你好世界'),
        text('שלום world'),
        special('y'),
      ].join(''),
    });
    const after = fixture({
      body: [
        text('Hi \u{1F468}‍\u{1F469}‍\u{1F467} there'),
        text('café au lait'),
        text('你好朋友'),
        text('שלום there'),
        special('z\tw­v‑u'),
      ].join(''),
    });
    return [before, after];
  },
  blocks: (): ComparePair => {
    const opaque = '<bofx:block xmlns:bofx="urn:fidelity" bofx:value="kept"/>';
    const noisy = (value: string) =>
      `<w:p w:rsidR="00AA11BB" w14:paraId="1A2B3C4D"><w:pPr><w:jc w:val="both"/></w:pPr><w:proofErr w:type="spellStart"/><w:r w:rsidR="00CC22DD"><w:t xml:space="preserve">${value}</w:t></w:r><w:proofErr w:type="spellEnd"/><w:r><w:lastRenderedPageBreak/><w:t xml:space="preserve"> tail</w:t></w:r></w:p>`;
    const body = (first: string, second: string) =>
      [text('Lead'), table('Cell'), noisy(first), opaque, text(second), table('Cell')].join('');
    return [
      fixture({ body: body('Justified clause', 'After the block') }),
      fixture({ body: body('Justified clauses', 'After the opaque block') }),
    ];
  },
  repeatedIds: (): ComparePair => {
    const withId = (value: string) => text(value).replace('<w:p>', '<w:p w14:paraId="0000ABCD">');
    return [
      fixture({ body: [withId('First'), withId('Second')].join('') }),
      fixture({ body: [withId('First'), withId('Second edit')].join('') }),
    ];
  },
};
