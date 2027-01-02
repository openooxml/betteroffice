import { rels } from './package.ts';
import { floorPlan, hillsAtDawn } from './png.ts';
import {
  arrow,
  buildDeck,
  fill,
  graphicFrame,
  para,
  picture,
  placeholder,
  run,
  shape,
  titleText,
  type Deck,
} from './pptx-parts.ts';
import { barChart, buildWorkbook, tableCells } from './xlsx-parts.ts';

const cover = (title: string, subtitle: string): string =>
  titleText(title, 'ctrTitle') + placeholder(3, 'subTitle', 'Subtitle', para(run(subtitle)), 1);

const bullets = (items: (string | [string])[]): string =>
  placeholder(
    3,
    'body',
    'Content',
    items
      .map((item) => (typeof item === 'string' ? para(run(item)) : para(run(item[0]), { level: 1 })))
      .join(''),
    1,
  );

function textAndShapes(): Deck {
  const steps = [
    ['1', 'Harvest', 'Growers pick before nine and pack in returnable crates.'],
    ['2', 'Collect', 'Two vans follow a fixed loop past eleven farms.'],
    ['3', 'Sort', 'The packing room checks, weighs and labels each box.'],
    ['4', 'Deliver', 'Riders bring orders to the door between four and seven.'],
  ];
  const width = 2.55;
  const step = (width * 100 + 51) / 100;
  const flow = steps.map(([number, name, text], index) => {
    const x = 0.8 + index * step;
    return (
      shape({
        id: 10 + index,
        name: `Step ${name}`,
        box: [x, 2.35, width, 2.5],
        geometry: 'roundRect',
        fill: 'bg2',
        line: 'accent4',
        inset: 0.2,
        paragraphs:
          para(run(number, { size: 28, color: 'accent2', heading: true })) +
          para(run(name, { size: 20, color: 'tx2', bold: true }), { after: 4 }) +
          para(run(text, { size: 14 })),
      }) +
      (index
        ? arrow(20 + index, `Arrow ${index}`, [x - 0.51, 3.6], [x, 3.6], 9 + index, 10 + index)
        : '')
    );
  });
  const note = shape({
    id: 30,
    name: 'Promise',
    box: [0.8, 5.3, 11.73, 0.95],
    geometry: 'roundRect',
    fill: 'accent1',
    anchor: 'ctr',
    inset: 0.25,
    paragraphs: para(
      run('Our promise: ', { size: 18, color: 'accent4', bold: true }) +
        run('nothing on the van is older than one day.', { size: 18, color: 'bg1', italic: true }),
    ),
  });
  const people = [
    ['Growers', 'Eleven farms within forty kilometres. Prices are fixed each season, so nobody has to guess.', 'accent1'],
    ['Packing room', 'Six people on a morning shift. Every box carries the farm, the date and the weight.', 'accent2'],
    ['Customers', 'About 640 households. They choose a box size and may skip any week.', 'accent3'],
  ].map(([name, text, color], index) =>
    [
      shape({
        id: 10 + index * 2,
        name: `${name} marker`,
        box: [0.8 + index * 4.01, 2.4, 0.6, 0.6],
        geometry: 'ellipse',
        fill: color,
      }),
      shape({
        id: 11 + index * 2,
        name,
        box: [0.8 + index * 4.01, 3.25, 3.7, 2.7],
        inset: 0,
        paragraphs:
          para(run(name, { size: 24, color: 'tx2', heading: true }), { after: 6 }) +
          para(run(text, { size: 18 })),
      }),
    ].join(''),
  );
  return {
    title: 'From field to front door',
    footer: 'Larkmoor Farm Boxes',
    layouts: ['titleOnly'],
    slides: [
      { layout: 'titleOnly', shapes: titleText('From field to front door in one day') + flow.join('') + note },
      { layout: 'titleOnly', shapes: titleText('Who makes it work') + people.join('') },
    ],
  };
}

function tableDeck(): Deck {
  const header = ['Depot', 'Parcels', 'On time', 'Damaged', 'Change on Q3'];
  const rows = [
    ['Aldermoor', '18,420', '97.1%', '0.4%', '+1.2 pts'],
    ['Brackenfold', '15,905', '95.8%', '0.6%', '+0.3 pts'],
    ['Copperhythe', '12,360', '93.2%', '0.9%', '−0.8 pts'],
    ['Dunmarrow', '9,745', '96.4%', '0.5%', '+2.1 pts'],
    ['All depots', '56,430', '95.8%', '0.6%', '+0.7 pts'],
  ];
  const border = (color: string): string => `<a:lnB w="9525">${fill(color)}</a:lnB>`;
  const none = ['L', 'R', 'T'].map((side) => `<a:ln${side} w="0"><a:noFill/></a:ln${side}>`).join('');
  const row = (values: string[], kind: 'head' | 'body' | 'total'): string =>
    `<a:tr h="${kind === 'head' ? 548640 : 594360}">${values
      .map((value, index) => {
        const color = kind === 'head' ? 'bg1' : index ? 'tx1' : 'tx2';
        const bold = kind !== 'body' || index === 0;
        const back = { head: fill('accent1'), body: '<a:noFill/>', total: fill('bg2') }[kind];
        return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${para(run(value, { size: 16, color, bold }), { align: index ? 'r' : 'l' })}</a:txBody><a:tcPr marL="137160" marR="137160" anchor="ctr">${none}${border(kind === 'body' ? 'accent4' : 'accent1')}${back}</a:tcPr></a:tc>`;
      })
      .join('')}</a:tr>`;
  const widths = [3.73, 2, 2, 2, 2];
  const table = `<a:tbl><a:tblPr firstRow="1"/><a:tblGrid>${widths.map((width) => `<a:gridCol w="${width * 914400}"/>`).join('')}</a:tblGrid>${row(header, 'head')}${rows.map((values, index) => row(values, index === rows.length - 1 ? 'total' : 'body')).join('')}</a:tbl>`;
  const source = shape({
    id: 20,
    name: 'Source',
    box: [0.8, 6.1, 11.73, 0.5],
    inset: 0,
    paragraphs: para(
      run('On time means delivered inside the booked two-hour window. October to December 2025.', { size: 13, color: 'accent5' }),
    ),
  });
  return {
    title: 'Depot performance',
    footer: 'Quillhaven Parcels, quarterly review',
    layouts: ['titleOnly'],
    slides: [
      {
        layout: 'titleOnly',
        shapes:
          titleText('Three of four depots did better than in Q3') +
          graphicFrame(4, 'Depot table', [0.8, 2.05, 11.73, 3.85], 'table', table) +
          source,
      },
    ],
  };
}

function chartDeck(): Deck {
  const categories = ['Q1', 'Q2', 'Q3', 'Q4'];
  const before = [184, 201, 196, 238];
  const after = [212, 236, 241, 297];
  const theme = (slot: string): string => `<a:schemeClr val="${slot}"/>`;
  const chart = barChart({
    sheet: 'Sheet1',
    categories,
    series: [
      { name: '2024', color: theme('accent3'), values: before },
      { name: '2025', color: theme('accent1'), values: after },
    ],
    format: '#,##0',
    labels: true,
    external: 'rId1',
  });
  const workbook = buildWorkbook({
    title: 'Chart data',
    sheets: [
      {
        name: 'Sheet1',
        cells: tableCells([['Quarter', '2024', '2025'], ...categories.map((name, at) => [name, before[at], after[at]])]),
      },
    ],
  });
  const frame = `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId2"/>`;
  const side = shape({
    id: 5,
    name: 'Takeaway',
    box: [9.35, 2.15, 3.18, 3.9],
    geometry: 'roundRect',
    fill: 'bg2',
    line: 'accent4',
    anchor: 'ctr',
    inset: 0.25,
    paragraphs:
      para(run('+20%', { size: 40, color: 'accent2', heading: true }), { after: 4 }) +
      para(run('986 bikes repaired in 2025, up from 819 the year before.', { size: 16 }), { after: 8 }) +
      para(run('The winter service offer explains most of the fourth quarter.', { size: 14, color: 'accent5' })),
  });
  return {
    title: 'Workshop repairs',
    footer: 'Pedalwright Cycle Workshop',
    layouts: ['titleOnly'],
    defaults: { xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
    overrides: { 'ppt/charts/chart1.xml': 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml' },
    parts: {
      'ppt/charts/chart1.xml': chart,
      'ppt/charts/_rels/chart1.xml.rels': rels([['package', '../embeddings/Microsoft_Excel_Sheet1.xlsx']]),
      'ppt/embeddings/Microsoft_Excel_Sheet1.xlsx': workbook,
    },
    slides: [
      {
        layout: 'titleOnly',
        links: [['chart', '../charts/chart1.xml']],
        shapes:
          titleText('Every quarter was busier than the year before') +
          graphicFrame(4, 'Repairs per quarter', [0.8, 1.95, 8.25, 4.55], 'chart', frame) +
          side,
      },
    ],
  };
}

const layoutsAndTheme = (): Deck => ({
  title: 'New starter welcome',
  footer: 'Tolliver & Finch Joinery',
  layouts: ['title', 'content'],
  slides: [
    { layout: 'title', shapes: cover('Welcome to the workshop', 'What to expect in your first two weeks') },
    {
      layout: 'content',
      shapes:
        titleText('Your first week') +
        bullets([
          'Monday: safety walk and tool check',
          ['Bring closed shoes; everything else is provided'],
          'Tuesday to Thursday: work beside your mentor',
          ['One bench, one job, no deadlines'],
          'Friday: a short talk about how it went',
        ]),
    },
    {
      layout: 'content',
      shapes:
        titleText('Good to know') +
        bullets([
          'The day starts at 7:30 and ends at 16:00',
          'Lunch is shared on Wednesdays',
          'Ask before you cut: measuring twice is never wrong',
          'Holiday requests go in the blue folder by the door',
        ]),
    },
  ],
});

const speakerNotes = (): Deck => ({
  title: 'Evening opening trial',
  footer: 'Merriden Community Library',
  layouts: ['content'],
  slides: [
    {
      layout: 'content',
      shapes:
        titleText('Open until nine: what the trial showed') +
        bullets([
          'Eight weeks, two evenings a week',
          '1,140 visits after six o’clock',
          'One in three visitors came for the first time',
          'Two extra staff shifts per evening',
        ]),
      notes: [
        'Start with the visitors, not the cost.',
        'If someone asks: the count comes from the door sensor, minus staff.',
        'Pause here for questions, about two minutes.',
      ],
    },
    {
      layout: 'content',
      shapes:
        titleText('What we ask for today') +
        bullets(['Keep the Tuesday and Thursday evenings until June', 'Move one morning shift to the evening', 'Report back in July']),
      notes: ['Ask for a decision on the first point today.', 'The other two can wait for the next meeting.'],
    },
  ],
});

const pictures = (): Deck => ({
  title: 'Tea room at the viewpoint',
  footer: 'Hollin Ridge Tea Room',
  layouts: ['titleOnly'],
  defaults: { png: 'image/png' },
  parts: { 'ppt/media/image1.png': hillsAtDawn(), 'ppt/media/image2.png': floorPlan() },
  slides: [
    {
      layout: 'titleOnly',
      links: [
        ['image', '../media/image1.png'],
        ['image', '../media/image2.png'],
      ],
      shapes:
        titleText('A tea room with the best morning view') +
        picture(4, 'View', 'Hills in layers of green at dawn with a low sun', 'rId2', [0.8, 2.05, 5.7, 3.8]) +
        picture(5, 'Floor plan', 'Floor plan with kitchen, store, entrance and a room with three tables', 'rId3', [6.83, 2.05, 5.7, 3.8]) +
        shape({ id: 6, name: 'View caption', box: [0.8, 5.95, 5.7, 0.5], inset: 0.02, paragraphs: para(run('The view from the terrace, looking east', { size: 14, color: 'accent5' })) }) +
        shape({ id: 7, name: 'Plan caption', box: [6.83, 5.95, 5.7, 0.5], inset: 0.02, paragraphs: para(run('Kitchen top left, three tables by the window', { size: 14, color: 'accent5' })) }),
    },
  ],
});

function fadeInOnClick(shapes: number[]): string {
  let id = 2;
  const next = (): number => (id += 1);
  const start = (delay: string): string => `<p:stCondLst><p:cond delay="${delay}"/></p:stCondLst>`;
  const target = (shapeId: number): string => `<p:tgtEl><p:spTgt spid="${shapeId}"/></p:tgtEl>`;
  const effects = shapes
    .map((shapeId) => {
      const [click, group, effect, set, fade] = [next(), next(), next(), next(), next()];
      return `<p:par><p:cTn id="${click}" fill="hold">${start('indefinite')}<p:childTnLst><p:par><p:cTn id="${group}" fill="hold">${start('0')}<p:childTnLst><p:par><p:cTn id="${effect}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect">${start('0')}<p:childTnLst><p:set><p:cBhvr><p:cTn id="${set}" dur="1" fill="hold">${start('0')}</p:cTn>${target(shapeId)}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set><p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="${fade}" dur="500"/>${target(shapeId)}</p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`;
    })
    .join('');
  const step = (list: string, event: string): string =>
    `<p:${list}><p:cond evt="${event}" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:${list}>`;
  return `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${effects}</p:childTnLst></p:cTn>${step('prevCondLst', 'onPrev')}${step('nextCondLst', 'onNext')}</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst>${shapes.map((shapeId) => `<p:bldP spid="${shapeId}" grpId="0" animBg="1"/>`).join('')}</p:bldLst></p:timing>`;
}

function transitionsAndAnimation(): Deck {
  const goals = [
    ['Quieter', 'Rubber feet under every machine by March.'],
    ['Lighter', 'Skylights cleaned and two walls painted white.'],
    ['Safer', 'Marked walkways between the presses and the door.'],
  ];
  const cards = goals.map(([name, text], index) =>
    shape({
      id: 10 + index,
      name,
      box: [0.8 + index * 4.01, 2.35, 3.71, 2.9],
      geometry: 'roundRect',
      fill: ['accent1', 'accent2', 'accent5'][index],
      anchor: 'ctr',
      inset: 0.3,
      paragraphs:
        para(run(name, { size: 28, color: 'bg1', heading: true }), { after: 6 }) +
        para(run(text, { size: 17, color: 'bg1' })),
    }),
  );
  return {
    title: 'Print room refresh',
    footer: 'Copperleaf Print Studio',
    layouts: ['title', 'titleOnly'],
    slides: [
      {
        layout: 'title',
        shapes: cover('A better print room', 'Three changes for spring 2026'),
        transition: '<p:transition spd="med"><p:fade/></p:transition>',
      },
      {
        layout: 'titleOnly',
        shapes: titleText('Three goals, one at a time') + cards.join(''),
        transition: '<p:transition spd="med"><p:push dir="l"/></p:transition>',
        timing: fadeInOnClick([10, 11, 12]),
      },
    ],
  };
}

export interface Edit {
  kind: 'text' | 'notes';
  slide: number;
  find: string;
  replace: string;
  label: string;
}

export interface PptxSample {
  id: string;
  title: string;
  description: string;
  deck: () => Deck;
  edit: Edit;
}

const titleEdit = (slide: number, find: string, replace: string): Edit => ({
  kind: 'text',
  slide,
  find,
  replace,
  label: `Changed the title of slide ${slide} from “${find}” to “${replace}”`,
});

export const pptxSamples: PptxSample[] = [
  {
    id: 'text-and-shapes',
    title: 'Text and shapes',
    description: 'Two slides with rounded boxes, connected arrows, circles and formatted text about a farm box service.',
    deck: textAndShapes,
    edit: titleEdit(1, 'From field to front door in one day', 'From field to front door before seven'),
  },
  {
    id: 'table',
    title: 'Table',
    description: 'One slide with a native PowerPoint table that compares the delivery results of four depots.',
    deck: tableDeck,
    edit: {
      kind: 'text',
      slide: 1,
      find: '18,420',
      replace: '18,655',
      label: 'Changed one table cell on slide 1 from “18,420” to “18,655”',
    },
  },
  {
    id: 'chart',
    title: 'Chart',
    description: 'One slide with a native bar chart and its embedded Excel workbook, two years side by side.',
    deck: chartDeck,
    edit: titleEdit(1, 'Every quarter was busier than the year before', 'Repairs grew in every quarter of 2025'),
  },
  {
    id: 'layouts-and-theme',
    title: 'Layouts and theme',
    description: 'Three slides built on one slide master, two layouts, theme colours, theme fonts and placeholders.',
    deck: layoutsAndTheme,
    edit: titleEdit(2, 'Your first week', 'Your first five days'),
  },
  {
    id: 'speaker-notes',
    title: 'Speaker notes',
    description: 'Two slides with speaker notes and a notes master, for a talk about evening opening hours.',
    deck: speakerNotes,
    edit: {
      kind: 'notes',
      slide: 1,
      find: 'Start with the visitors, not the cost.',
      replace: 'Start with the visitors, then the cost.\nThe count comes from the door sensor, minus staff.',
      label: 'Replaced the speaker notes of slide 1',
    },
  },
  {
    id: 'pictures',
    title: 'Pictures',
    description: 'One slide with two PNG pictures, captions and alternative text.',
    deck: pictures,
    edit: titleEdit(1, 'A tea room with the best morning view', 'A tea room above the valley'),
  },
  {
    id: 'transitions-and-animation',
    title: 'Transitions and animation',
    description: 'Two slides with a fade and a push transition, and three boxes that fade in one click at a time.',
    deck: transitionsAndAnimation,
    edit: titleEdit(2, 'Three goals, one at a time', 'Three goals for the spring'),
  },
];

export const buildPptx = (sample: PptxSample): Uint8Array => buildDeck(sample.deck());
