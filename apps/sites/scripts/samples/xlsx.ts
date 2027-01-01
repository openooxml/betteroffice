import { HEAD, OFFICE_RELS } from './package.ts';
import { barChart, buildWorkbook, type Cell, type Style, type Value, type Workbook } from './xlsx-parts.ts';

const serial = (date: string): number => Date.parse(`${date}T00:00:00Z`) / 86_400_000 + 25_569;

const line = (side: string, style: string, color: string): string =>
  `<${side} style="${style}"><color rgb="FF${color}"/></${side}>`;
const under = (style: string, color: string): string => `<left/><right/><top/>${line('bottom', style, color)}`;
const topped = `<left/><right/>${line('top', 'thin', '2F5D62')}<bottom/>`;
const box = ['left', 'right', 'top', 'bottom'].map((side) => line(side, 'thin', 'D9D2C5')).join('');

const INK = '<sz val="11"/><color rgb="FF1F2A37"/>';
const BOLD = '<b/><sz val="11"/><color rgb="FF1F2A37"/>';
const INPUT = '<sz val="11"/><color rgb="FF2456A6"/>';
const EURO = '#,##0;-#,##0;0';

const base: Record<string, Style> = {
  title: { font: '<b/><sz val="18"/><color rgb="FF2F5D62"/>' },
  note: { font: '<i/><sz val="10"/><color rgb="FF5B6673"/>' },
  head: { font: '<b/><sz val="11"/><color rgb="FFFFFFFF"/>', fill: '2F5D62', align: 'vertical="center"' },
  headRight: { font: '<b/><sz val="11"/><color rgb="FFFFFFFF"/>', fill: '2F5D62', align: 'horizontal="right" vertical="center"' },
  headIndent: { font: '<b/><sz val="11"/><color rgb="FFFFFFFF"/>', fill: '2F5D62', align: 'horizontal="left" vertical="center" indent="1"' },
  text: { font: INK, border: under('thin', 'E4DCCF') },
  textIndent: { font: INK, border: under('thin', 'E4DCCF'), align: 'horizontal="left" indent="1"' },
};

const headers = (at: number, names: [name: string, style: string][], offset = 0): Record<string, Cell> =>
  row(at, names.map(([value, style], index) => [String.fromCharCode(65 + index + offset), { value, style }]));

const row = (at: number, values: [string, Cell | Value][]): Record<string, Cell> =>
  Object.fromEntries(values.map(([letter, cell]) => [`${letter}${at}`, typeof cell === 'object' ? cell : { value: cell }]));

const frozen = (rows: number, columns = 0): string => {
  const first = `${String.fromCharCode(65 + columns)}${rows + 1}`;
  const pane = columns ? 'bottomRight' : 'bottomLeft';
  return `<sheetView showGridLines="0" workbookViewId="0"><pane${columns ? ` xSplit="${columns}"` : ''} ySplit="${rows}" topLeftCell="${first}" activePane="${pane}" state="frozen"/><selection pane="${pane}" activeCell="${first}" sqref="${first}"/></sheetView>`;
};

function budget(): Workbook {
  const items: [string, string, number, number][] = [
    ['Course fees', 'Income', 84000, 86250],
    ['Summer camp', 'Income', 12500, 11800],
    ['Room hire to others', 'Income', 6000, 7150],
    ['Rent', 'Cost', 28800, 28800],
    ['Teachers', 'Cost', 46500, 47900],
    ['Insurance', 'Cost', 2400, 2310],
    ['Heating and power', 'Cost', 5200, 4870],
    ['Costumes', 'Cost', 3600, 3950],
    ['Advertising', 'Cost', 1800, 1240],
  ];
  const cells: Record<string, Cell> = {
    A1: { value: 'Budget 2026: Marrowby Dance School', style: 'title' },
    A2: { value: 'Blue numbers are inputs. All amounts in euros.', style: 'note' },
    ...headers(4, [['Item', 'head'], ['Type', 'head'], ['Plan', 'headRight'], ['Actual', 'headRight'], ['Difference', 'headRight'], ['Status', 'headIndent']]),
  };
  items.forEach(([name, type, plan, actual], index) => {
    const at = index + 5;
    Object.assign(
      cells,
      row(at, [
        ['A', { value: name, style: 'text' }],
        ['B', { value: type, style: 'text' }],
        ['C', { value: plan, style: 'input' }],
        ['D', { value: actual, style: 'input' }],
        ['E', { formula: `IF(B${at}="Income",D${at}-C${at},C${at}-D${at})`, style: 'signed' }],
        ['F', { formula: `IF(E${at}<0,"Check","On track")`, style: 'textIndent' }],
      ]),
    );
  });
  const summary = (at: number, name: string, formula: (column: string) => string, style = 'amount'): void => {
    Object.assign(cells, row(at, [['A', { value: name, style: style === 'result' ? 'totalText' : 'text' }], ['B', { style: style === 'result' ? 'totalText' : 'text' }], ['C', { formula: formula('C'), style }], ['D', { formula: formula('D'), style }]]));
  };
  Object.assign(cells, row(14, [['A', { value: 'All differences', style: 'totalText' }], ['B', { style: 'totalText' }], ['C', { style: 'totalText' }], ['D', { style: 'totalText' }], ['E', { formula: 'SUM(E5:E13)', style: 'signedTotal' }], ['F', { style: 'totalText' }]]));
  summary(16, 'Total income', (c) => `SUMIFS(${c}5:${c}13,$B$5:$B$13,"Income")`);
  summary(17, 'Total costs', (c) => `SUMIFS(${c}5:${c}13,$B$5:$B$13,"Cost")`);
  summary(18, 'Result', (c) => `${c}16-${c}17`, 'result');
  Object.assign(cells, row(20, [['A', { value: 'Share for the reserve', style: 'text' }], ['B', { style: 'text' }], ['C', { value: 0.25, style: 'percentInput' }], ['D', { formula: 'C20', style: 'percent' }]]));
  summary(21, 'Put aside', (c) => `IF(${c}18>0,${c}18*${c}20,0)`);
  return {
    title: 'Budget 2026',
    styles: {
      ...base,
      input: { font: INPUT, border: under('thin', 'E4DCCF'), format: EURO },
      amount: { font: INK, border: under('thin', 'E4DCCF'), format: EURO },
      signed: { font: INK, border: under('thin', 'E4DCCF'), format: '+#,##0;-#,##0;0' },
      signedTotal: { font: BOLD, border: topped, format: '+#,##0;-#,##0;0' },
      totalText: { font: BOLD, border: topped },
      result: { font: BOLD, border: topped, format: EURO },
      percentInput: { font: INPUT, border: under('thin', 'E4DCCF'), format: '0%' },
      percent: { font: INK, border: under('thin', 'E4DCCF'), format: '0%' },
    },
    differential: [
      '<dxf><font><b/><color rgb="FFA94F3D"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFF8E7E2"/><bgColor rgb="FFF8E7E2"/></patternFill></fill></dxf>',
    ],
    sheets: [
      {
        name: 'Budget',
        cells,
        columns: [26, 11, 13, 13, 13, 13],
        heights: { 1: 28, 4: 22 },
        view: frozen(4),
        tail: '<conditionalFormatting sqref="E5:F13"><cfRule type="expression" dxfId="0" priority="1"><formula>$E5&lt;0</formula></cfRule></conditionalFormatting>',
      },
    ],
  };
}

function lookupAndDates(): Workbook {
  const rentals: [string, string, number, string][] = [
    ['R-101', 'T-04', 2, '2026-01-12'],
    ['R-102', 'T-01', 1, '2026-02-02'],
    ['R-103', 'T-06', 3, '2026-02-16'],
    ['R-104', 'T-03', 1, '2026-03-09'],
    ['R-105', 'T-01', 1, '2026-03-31'],
    ['R-106', 'T-05', 1, '2026-12-28'],
  ];
  const tools: [string, string, number][] = [
    ['T-01', 'Floor sander', 145],
    ['T-02', 'Mini excavator', 890],
    ['T-03', 'Concrete mixer', 120],
    ['T-04', 'Scaffold tower', 210],
    ['T-05', 'Room dryer', 95],
    ['T-06', 'Trench compactor', 260],
  ];
  const holidays: [string, string][] = [
    ['2026-04-03', 'Good Friday'],
    ['2026-04-06', 'Easter Monday'],
    ['2026-05-01', 'May Day'],
    ['2026-12-25', 'Christmas Day'],
    ['2027-01-01', 'New Year’s Day'],
  ];
  const cells: Record<string, Cell> = {
    A1: { value: 'Tool rentals 2026: Quarrylane Tool Hire', style: 'title' },
    A2: { value: 'Change the code, the months or the start date; everything else is calculated.', style: 'note' },
    ...headers(4, [
      ...['Rental', 'Code', 'Tool'].map((name): [string, string] => [name, 'head']),
      ...['Price per month', 'Months', 'Total', 'Start', 'Return by', 'Working days', 'ISO week'].map((name): [string, string] => [name, 'headRight']),
      ['Reminder', 'headIndent'],
    ]),
  };
  rentals.forEach(([id, code, months, start], index) => {
    const at = index + 5;
    Object.assign(
      cells,
      row(at, [
        ['A', { value: id, style: 'text' }],
        ['B', { value: code, style: 'textInput' }],
        ['C', { formula: `_xlfn.XLOOKUP(B${at},Tools!$A$4:$A$9,Tools!$B$4:$B$9,"Unknown code")`, style: 'text' }],
        ['D', { formula: `INDEX(Tools!$C$4:$C$9,MATCH(B${at},Tools!$A$4:$A$9,0))`, style: 'money' }],
        ['E', { value: months, style: 'numberInput' }],
        ['F', { formula: `D${at}*E${at}`, style: 'money' }],
        ['G', { value: serial(start), style: 'dateInput' }],
        ['H', { formula: `EDATE(G${at},E${at})`, style: 'date' }],
        ['I', { formula: `NETWORKDAYS(G${at},H${at},Holidays)`, style: 'number' }],
        ['J', { formula: `_xlfn.ISOWEEKNUM(G${at})`, style: 'number' }],
        ['K', { formula: `"Return by "&TEXT(H${at},"d mmmm yyyy")`, style: 'textIndent' }],
      ]),
    );
  });
  const lists: Record<string, Cell> = {
    A1: { value: 'Tools and holidays', style: 'title' },
    ...headers(3, [['Code', 'head'], ['Tool', 'head'], ['Price per month', 'headRight']]),
    ...headers(3, [['Holiday', 'headRight'], ['Name', 'headIndent']], 4),
  };
  tools.forEach(([code, name, price], index) =>
    Object.assign(lists, row(index + 4, [['A', { value: code, style: 'text' }], ['B', { value: name, style: 'text' }], ['C', { value: price, style: 'money' }]])),
  );
  holidays.forEach(([date, name], index) =>
    Object.assign(lists, row(index + 4, [['E', { value: serial(date), style: 'date' }], ['F', { value: name, style: 'textIndent' }]])),
  );
  const border = under('thin', 'E4DCCF');
  return {
    title: 'Tool rentals 2026',
    styles: {
      ...base,
      textInput: { font: INPUT, border },
      numberInput: { font: INPUT, border, format: '0' },
      number: { font: INK, border, format: '0' },
      money: { font: INK, border, format: '"€" #,##0' },
      dateInput: { font: INPUT, border, format: 'dd mmm yyyy' },
      date: { font: INK, border, format: 'dd mmm yyyy' },
    },
    names: { Holidays: 'Tools!$E$4:$E$8' },
    sheets: [
      { name: 'Rentals', cells, columns: [10, 9, 19, 16, 9, 11, 14, 14, 14, 10, 28], heights: { 1: 28, 4: 22 }, view: frozen(4, 1) },
      { name: 'Tools', cells: lists, columns: [10, 20, 16, 4, 14, 18], heights: { 1: 28, 3: 22 }, view: '<sheetView showGridLines="0" workbookViewId="0"/>' },
    ],
  };
}

function formatting(): Workbook {
  const months: [string, number, number, number, number][] = [
    ['January', 1240, 5208.4, 325.5, 9920],
    ['February', 1315, 5588.8, 342, 10651.5],
    ['March', 1480, 6364, 384.5, 12136],
    ['April', 1425, 6070.5, 370.5, 11542.5],
    ['May', 1690, 7267, 439.5, 13858],
    ['June', 1755, 7634.3, 458, 14391],
  ];
  const cells: Record<string, Cell> = {
    A1: { value: 'Fernway Cycle Couriers: first half of 2026', style: 'banner' },
    ...Object.fromEntries(['B1', 'C1', 'D1', 'E1', 'F1'].map((address) => [address, { style: 'banner' }])),
    A2: { value: 'As of', style: 'note' },
    B2: { value: serial('2026-07-03'), style: 'asOf' },
    ...row(4, ['Month', 'Trips', 'Distance', 'Riding time', 'Revenue', 'Trips, change'].map((name, at) => [String.fromCharCode(65 + at), { value: name, style: at ? 'gridHeadRight' : 'gridHead' }])),
  };
  months.forEach(([month, trips, distance, hours, revenue], index) => {
    const at = index + 5;
    Object.assign(
      cells,
      row(at, [
        ['A', { value: month, style: 'cell' }],
        ['B', { value: trips, style: 'trips' }],
        ['C', { value: distance, style: 'distance' }],
        ['D', { value: hours / 24, style: 'duration' }],
        ['E', { value: revenue, style: 'money' }],
        ['F', index ? { formula: `B${at}/B${at - 1}-1`, style: 'change' } : { value: 'first month', style: 'muted' }],
      ]),
    );
  });
  Object.assign(
    cells,
    row(11, [
      ['A', { value: 'Total', style: 'totalText' }],
      ['B', { formula: 'SUM(B5:B10)', style: 'tripsTotal' }],
      ['C', { formula: 'SUM(C5:C10)', style: 'distanceTotal' }],
      ['D', { formula: 'SUM(D5:D10)', style: 'durationTotal' }],
      ['E', { formula: 'SUM(E5:E10)', style: 'moneyTotal' }],
      ['F', { formula: 'B10/B5-1', style: 'changeTotal' }],
    ]),
  );
  const chart = barChart({
    sheet: 'Couriers',
    title: 'Trips per month',
    categories: months.map(([month]) => month),
    series: [{ name: 'Trips', color: '<a:srgbClr val="2F5D62"/>', values: months.map(([, trips]) => trips) }],
    format: '#,##0',
    labels: true,
    firstRow: 4,
  });
  const frame = `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Trips per month"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame>`;
  const corner = (tag: string, column: number, at: number): string =>
    `<xdr:${tag}><xdr:col>${column}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${at}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
  const formats = {
    trips: '#,##0',
    distance: '#,##0.0" km"',
    duration: '[h]:mm" h"',
    money: '#,##0.00\\ "€"',
    change: '+0.0%;[Red]-0.0%;0.0%',
  };
  const styles: Record<string, Style> = {
    ...base,
    banner: { font: '<b/><sz val="16"/><color rgb="FFFFFFFF"/>', fill: '2F5D62', align: 'horizontal="center" vertical="center"' },
    asOf: { font: '<i/><sz val="10"/><color rgb="FF5B6673"/>', format: 'd mmmm yyyy', align: 'horizontal="left"' },
    gridHead: { font: BOLD, fill: 'E4DCCF', border: box, align: 'vertical="center"' },
    gridHeadRight: { font: BOLD, fill: 'E4DCCF', border: box, align: 'horizontal="right" vertical="center"' },
    cell: { font: INK, border: box },
    muted: { font: '<i/><sz val="10"/><color rgb="FF5B6673"/>', border: box, align: 'horizontal="right"' },
    totalText: { font: BOLD, fill: 'F6F3EC', border: box },
  };
  for (const [name, format] of Object.entries(formats)) {
    styles[name] = { font: INK, border: box, format };
    styles[`${name}Total`] = { font: BOLD, fill: 'F6F3EC', border: box, format };
  }
  return {
    title: 'Courier report',
    styles,
    parts: { 'xl/charts/chart1.xml': chart },
    overrides: { 'xl/charts/chart1.xml': 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml' },
    sheets: [
      {
        name: 'Couriers',
        cells,
        columns: [14, 12, 14, 14, 16, 16],
        heights: { 1: 34, 4: 22, 11: 20 },
        merges: ['A1:F1'],
        view: '<sheetView showGridLines="0" workbookViewId="0"/>',
        drawing: `${HEAD}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${OFFICE_RELS}"><xdr:twoCellAnchor>${corner('from', 0, 12)}${corner('to', 6, 29)}${frame}<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
        drawingLinks: [['chart', '../charts/chart1.xml']],
      },
    ],
  };
}

export interface XlsxEdit {
  sheet: number;
  cell: string;
  input: string;
  recalculated: Record<string, Value>;
  label: string;
}

export interface XlsxSample {
  id: string;
  title: string;
  description: string;
  workbook: () => Workbook;
  edit: XlsxEdit;
}

export const xlsxSamples: XlsxSample[] = [
  {
    id: 'budget',
    title: 'Budget',
    description: 'A yearly budget with input cells, SUM, IF and SUMIFS, number formats, a frozen header and a conditional format.',
    workbook: budget,
    edit: {
      sheet: 0,
      cell: 'D9',
      input: '45800',
      recalculated: { E9: 700, F9: 'On track', E14: 4030, D17: 86970, D18: 18230, D21: 4557.5 },
      label: 'Changed the input cell D9 (Teachers, actual) from 47,900 to 45,800 and recalculated',
    },
  },
  {
    id: 'lookup-and-dates',
    title: 'Lookups and dates',
    description: 'A rental list that uses XLOOKUP, INDEX and MATCH, EDATE, NETWORKDAYS with holidays, ISOWEEKNUM and TEXT.',
    workbook: lookupAndDates,
    edit: {
      sheet: 0,
      cell: 'E7',
      input: '4',
      recalculated: { F7: 1040, H7: serial('2026-06-16'), I7: 84, K7: 'Return by 16 June 2026' },
      label: 'Changed the input cell E7 (months of rental R-103) from 3 to 4 and recalculated',
    },
  },
  {
    id: 'formatting',
    title: 'Formatting',
    description: 'A monthly report with a merged header, borders, column widths, custom number formats and a native bar chart.',
    workbook: formatting,
    edit: {
      sheet: 0,
      cell: 'B8',
      input: '1500',
      recalculated: { B11: 8980, F8: 1500 / 1480 - 1, F9: 1690 / 1500 - 1 },
      label: 'Changed the input cell B8 (trips in April) from 1,425 to 1,500 and recalculated',
    },
  },
];

export async function buildXlsx(
  sample: XlsxSample,
  calculate: (bytes: Uint8Array, cells: [sheet: number, address: string][]) => Promise<Value[]>,
): Promise<Uint8Array> {
  const book = sample.workbook();
  const formulas = book.sheets.flatMap((sheet, index) =>
    Object.entries(sheet.cells)
      .filter(([, cell]) => cell.formula)
      .map(([address, cell]) => ({ at: [index, address] as [number, string], cell })),
  );
  const values = await calculate(buildWorkbook(book), formulas.map(({ at }) => at));
  formulas.forEach(({ cell }, index) => (cell.value = values[index]));
  return buildWorkbook(book);
}
