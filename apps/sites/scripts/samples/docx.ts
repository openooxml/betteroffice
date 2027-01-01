import { Builder, buildDocument, field, run, type Comment, type Mark, type WordDocument } from './docx-parts.ts';

const CLIENT = 'Client Reviewer';
const SUPPLIER = 'Supplier Reviewer';
const client = (time: string): Mark => ({ author: CLIENT, date: `2026-01-08T${time}:00Z` });
const supplier = (time: string): Mark => ({ author: SUPPLIER, date: `2026-01-09T${time}:00Z` });

const pageFooter = (label: string): string =>
  `${run(label)}<w:r><w:tab/></w:r>${run('Page ')}${field('PAGE', '1')}${run(' of ')}${field('NUMPAGES', '2')}`;

const noBorders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  .map((side) => `<w:${side} w:val="nil"/>`)
  .join('');

function signatures(doc: Builder): string {
  const cell = (name: string): string =>
    `<w:tc><w:tcPr><w:tcW w:w="4513" w:type="dxa"/></w:tcPr>${doc.p('TableText', run(`For ${name}`, '<w:b/>'), '<w:keepNext/>')}${doc.p('TableText', run('Name and date: ____________________'), '<w:keepNext/><w:spacing w:before="360"/>')}${doc.p('TableText', run('Signature: ________________________'), '<w:spacing w:before="240"/>')}</w:tc>`;
  return `<w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/><w:tblBorders>${noBorders}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="4513"/><w:gridCol w:w="4513"/></w:tblGrid><w:tr><w:trPr><w:cantSplit/></w:trPr>${cell('Alder Row Studios')}${cell('Brightwick Catering')}</w:tr></w:tbl>`;
}

function agreement(tracked: boolean): WordDocument {
  const menuCopy = 'The Supplier keeps a copy of every weekly menu for three months.';
  return {
    title: 'Services Agreement',
    header: `${run('Alder Row Studios and Brightwick Catering')}<w:r><w:tab/></w:r>${run('Services Agreement')}`,
    footer: pageFooter('Office lunch 2026'),
    body: (doc) => {
      const clause = (...content: string[]): string => doc.p('Clause', content.join(''));
      const heading = (text: string): string => doc.p('Heading1', run(text));
      const swap = (mark: Mark, was: string, now: string): string =>
        tracked ? doc.del(mark, was) + doc.ins(mark, now) : run(was);
      const added = (mark: Mark, text: string): string => (tracked ? doc.ins(mark, text) : '');
      const removed = (mark: Mark, text: string): string => (tracked ? doc.del(mark, text) : run(text));
      return [
        doc.p('Title', run('Services Agreement')),
        doc.p('Subtitle', run('Office lunch, 1 February 2026 to 31 January 2027')),
        doc.p('', run('This agreement is between Alder Row Studios (the “Client”) and Brightwick Catering (the “Supplier”). Both parties agree to the terms below.')),
        heading('Services'),
        clause(run('The Supplier prepares lunch and delivers it to the Client’s office on every working day'), added(client('10:05'), ' before 12:15'), run('.')),
        clause(run('The Supplier sends the menu for each week by noon on the Thursday before.')),
        tracked ? doc.moved(supplier('09:20'), 'From', 'Clause', 'move1', menuCopy) : clause(run(menuCopy)),
        clause(run('Every menu includes at least one vegetarian and one vegan dish.')),
        heading('Orders and changes'),
        clause(run('The Client confirms the number of meals by 16:00 on the working day before delivery.')),
        clause(run('After that time the Client may change the number of meals by up to '), swap(client('10:12'), 'five', 'ten'), run(' percent at no charge.')),
        clause(run('The Supplier may replace a dish if an ingredient is not available.'), removed(client('10:16'), ' No notice is needed.')),
        heading('Fees and payment'),
        clause(run('The fee is '), tracked ? doc.reformatted(supplier('09:31'), 'EUR 11.40 per meal', '<w:b/>') : run('EUR 11.40 per meal'), run(', including delivery and excluding value added tax.')),
        clause(run('The Supplier sends one invoice at the end of each month. The Client pays within '), swap(client('10:21'), '14', '30'), run(' days of the invoice date.')),
        tracked ? doc.insertedParagraph(supplier('09:38'), 'Clause', 'The Supplier may adjust the fee once a year, with three months’ written notice.') : '',
        heading('Quality and hygiene'),
        clause(run('The Supplier follows the food safety rules that apply at the place of preparation and at the place of delivery.')),
        clause(run('Each dish carries a label with its name, the date of preparation and all allergens.')),
        tracked ? doc.moved(supplier('09:20'), 'To', 'Clause', 'move1', menuCopy) : '',
        clause(run('If a delivery is late by more than 30 minutes, the Client may refuse it and pays nothing for that day.')),
        heading('Confidentiality'),
        clause(run('Each party keeps the other party’s business information confidential and uses it only for this agreement.')),
        clause(run('This duty continues for two years after the agreement ends.')),
        heading('Liability'),
        clause(run('Each party is liable for damage that it causes on purpose or through gross negligence.')),
        clause(run('In all other cases, the total liability of each party is limited to '), swap(supplier('09:44'), 'EUR 50,000', 'EUR 25,000'), run(' per year.')),
        heading('Term and termination'),
        clause(run('The agreement starts on 1 February 2026 and runs for twelve months.')),
        clause(run('Either party may end it earlier with two months’ written notice to the end of a month.')),
        clause(run('Either party may end it at once if the other party seriously breaks its duties and does not correct this within ten days of a written warning.')),
        heading('General terms'),
        clause(run('Changes to this agreement must be made in writing and signed by both parties.')),
        clause(run('If one clause is not valid, the other clauses stay in force.')),
        doc.p('', '', '<w:spacing w:before="240"/>'),
        signatures(doc),
        doc.p('', ''),
      ].join('');
    },
  };
}

const threadComments: Comment[] = [
  { id: 0, author: 'Editor', initials: 'E', date: '2026-01-12T09:10:00Z', text: 'Can we name the exact opening hours here?' },
  { id: 1, author: 'Writer', initials: 'W', date: '2026-01-12T09:42:00Z', text: 'Yes. It is 10:00 to 18:00, I will add it to the final version.', parent: 0 },
  { id: 2, author: 'Editor', initials: 'E', date: '2026-01-12T09:15:00Z', text: 'Please check this number with the workshop team.' },
];

const commentsDocument = (): WordDocument => ({
  title: 'Repair café announcement',
  comments: threadComments,
  body: (doc) =>
    [
      doc.p('Title', run('Repair café in March')),
      doc.p('Subtitle', run('Draft text for the neighbourhood newsletter')),
      doc.p('', `${run('The repair café opens again on Saturday, 14 March 2026. Our volunteers help you fix lamps, toasters, bikes and clothes. ')}${doc.commented([0, 1], 'The doors are open all day.')}`),
      doc.p('', `${run('Last year we repaired ')}${doc.commented([2], '212 items')}${run(' and kept most of them out of the bin. Coffee and cake are free; a small donation helps us buy spare parts.')}`),
      doc.p('', run('What to bring:', '<w:b/>'), '<w:keepNext/>'),
      ...['the broken item, clean and dry', 'its cable, charger or missing parts', 'a little patience'].map((text) => doc.p('ListBullet', run(text))),
      doc.p('', run('You do not need to register. If the queue is long, we hand out numbers at the entrance.'), '<w:spacing w:before="160"/>'),
    ].join(''),
});

const headersDocument = (): WordDocument => ({
  title: 'Office moving guide',
  header: `${run('Tidewell Moving Services')}<w:r><w:tab/></w:r>${run('Office moving guide')}`,
  footer: pageFooter('Version 3, January 2026'),
  body: (doc) => {
    const list = (items: string[]): string => items.map((text) => doc.p('ListBullet', run(text))).join('');
    const letters = (items: string[]): string =>
      items
        .map((text) => doc.p('', run(text), '<w:numPr><w:ilvl w:val="2"/><w:numId w:val="1"/></w:numPr><w:spacing w:after="60"/>'))
        .join('');
    const text = (value: string): string => doc.p('', run(value));
    const h1 = (value: string): string => doc.p('Heading1', run(value));
    const h2 = (value: string): string => doc.p('Heading2', run(value));
    return [
      doc.p('Title', run('Office moving guide')),
      doc.p('Subtitle', run('A checklist for the eight weeks around your move')),
      h1('Before the move'),
      text('Start early. Most delays come from missing decisions, not from missing boxes.'),
      h2('Eight weeks before'),
      list(['Choose one person who decides', 'Measure doors, lifts and stairs at both addresses', 'Tell your internet provider about the new address']),
      h2('Two weeks before'),
      text('Label everything with a room number and a floor. Pack in this order:'),
      letters(['archives and books', 'kitchen and shared rooms', 'desks, at the very end']),
      h1('Moving day'),
      h2('In the morning'),
      text('Our team arrives at 7:30. Please keep one lift free and one parking space close to the entrance.'),
      list(['Walk through all rooms with the team leader', 'Show which items stay behind', 'Hand over the keys for the new address']),
      h2('In the afternoon'),
      text('We place furniture by room number and connect the printers. Your own team only needs to unpack the kitchen.'),
      h1('After the move'),
      h2('The first two days'),
      text('Walk through the old office once more, take photos and read the meters.'),
      letters(['electricity', 'water', 'heating']),
      h2('The first month'),
      text('Send us the list of anything that was damaged within 14 days. We collect empty boxes for free when you call us.'),
    ].join('');
  },
});

const tableDocument = (): WordDocument => ({
  title: 'Course plan',
  body: (doc) => {
    const widths = [1700, 3626, 1900, 1800];
    const line = (color: string): string => `w:val="single" w:sz="4" w:space="0" w:color="${color}"`;
    const cell = (text: string, column: number, options: { fill?: string; span?: number; style?: string; align?: string } = {}): string => {
      const span = options.span ?? 1;
      const width = widths.slice(column, column + span).reduce((sum, value) => sum + value, 0);
      const props = `<w:tcW w:w="${width}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}${options.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${options.fill}"/>` : ''}<w:vAlign w:val="center"/>`;
      return `<w:tc><w:tcPr>${props}</w:tcPr>${doc.p('TableText', run(text, options.style), options.align ? `<w:jc w:val="${options.align}"/>` : '')}</w:tc>`;
    };
    const header = ['Week', 'Topic', 'Room', 'Price'];
    const rows = [
      ['3 March', 'Sharpening knives and scissors', 'Workshop 1', 'EUR 35'],
      ['10 March', 'Sourdough for beginners', 'Kitchen', 'EUR 48'],
      ['17 March', 'Repotting and plant care', 'Greenhouse', 'EUR 30'],
      ['24 March', 'Mending clothes by hand', 'Workshop 2', 'EUR 28'],
    ];
    const headerRow = `<w:tr><w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>${header.map((text, at) => cell(text, at, { fill: '2F5D62', style: '<w:b/><w:color w:val="FFFFFF"/>', align: at === 3 ? 'right' : undefined })).join('')}</w:tr>`;
    const bodyRows = rows.map(
      (row, index) =>
        `<w:tr><w:trPr><w:cantSplit/></w:trPr>${row.map((text, at) => cell(text, at, { fill: index % 2 ? 'F6F3EC' : undefined, style: at ? undefined : '<w:b/>', align: at === 3 ? 'right' : undefined })).join('')}</w:tr>`,
    );
    const total = `<w:tr><w:trPr><w:cantSplit/></w:trPr>${cell('All four evenings together', 0, { span: 3, fill: 'E4DCCF', style: '<w:b/>' })}${cell('EUR 125', 3, { fill: 'E4DCCF', style: '<w:b/>', align: 'right' })}</w:tr>`;
    return [
      doc.p('Title', run('Evening courses in March')),
      doc.p('Subtitle', run('Oakfen Community Workshop')),
      doc.p('', run('All courses start at 18:30 and last two hours. Tools and materials are included in the price.')),
      `<w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/><w:tblBorders><w:top ${line('2F5D62')}/><w:bottom ${line('2F5D62')}/><w:insideH ${line('D9D2C5')}/></w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${widths.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>${headerRow}${bodyRows.join('')}${total}</w:tbl>`,
      doc.p('', run('Please book by the Friday before. Each course needs at least five people.'), '<w:spacing w:before="200"/>'),
    ].join('');
  },
});

export type DocxEdit = { label: string } & (
  | { kind: 'text'; find: string; replace: string; within: string }
  | { kind: 'review'; accept: string; reject: string }
  | { kind: 'reply'; to: string; anchor: string; author: string; date: string; text: string }
);

export interface DocxSample {
  id: string;
  title: string;
  description: string;
  document: () => WordDocument;
  edit: DocxEdit;
}

const textEdit = (find: string, replace: string, within: string): DocxEdit => ({
  kind: 'text',
  find,
  replace,
  within,
  label: `Changed “${find}” to “${replace}” in “${within}”`,
});

export const docxSamples: DocxSample[] = [
  {
    id: 'tracked-changes',
    title: 'Tracked changes',
    description: 'A two-page services agreement with insertions, deletions, a formatting change and a moved paragraph from two reviewers.',
    document: () => agreement(true),
    edit: {
      kind: 'review',
      accept: ' before 12:15',
      reject: ' No notice is needed.',
      label: 'Accepted the insertion “before 12:15” and rejected the deletion of “No notice is needed.”',
    },
  },
  {
    id: 'comments',
    title: 'Comments',
    description: 'A one-page newsletter draft with a comment, a reply to it and a second comment.',
    document: commentsDocument,
    edit: {
      kind: 'reply',
      to: 'Please check this number with the workshop team.',
      anchor: '212 items',
      author: 'Writer',
      date: '2026-01-12T10:05:00Z',
      text: 'Checked: 212 is correct.',
      label: 'Added a reply to the second comment',
    },
  },
  {
    id: 'headers-and-numbering',
    title: 'Headers and numbering',
    description: 'A moving guide with a header, page numbers in the footer, numbered headings, lettered lists and bullets.',
    document: headersDocument,
    edit: textEdit('Moving day', 'The day of the move', 'Moving day'),
  },
  {
    id: 'table',
    title: 'Table',
    description: 'A course plan with a table: repeating header row, shaded rows and a merged total row.',
    document: tableDocument,
    edit: textEdit('EUR 48', 'EUR 52', 'EUR 48'),
  },
  {
    id: 'contract-clean',
    title: 'Contract without revisions',
    description: 'The same services agreement before review, without tracked changes.',
    document: () => agreement(false),
    edit: textEdit('two months’', 'three months’', 'Either party may end it earlier with two months’ written notice to the end of a month.'),
  },
];

export const buildDocx = (sample: DocxSample): Uint8Array => buildDocument(sample.document());
