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

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const SPREADSHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

export interface Style {
  font?: string;
  fill?: string;
  border?: string;
  format?: string;
  align?: string;
  unlocked?: boolean;
}

export type Value = string | number | boolean;

export interface Cell {
  value?: Value;
  formula?: string;
  spill?: string;
  style?: string;
}

export interface Sheet {
  name: string;
  cells: Record<string, Cell>;
  columns?: number[];
  heights?: Record<number, number>;
  view?: string;
  merges?: string[];
  tail?: string;
  drawing?: string;
  drawingLinks?: [string, string][];
}

export interface Workbook {
  title: string;
  sheets: Sheet[];
  styles?: Record<string, Style>;
  differential?: string[];
  names?: Record<string, string>;
  parts?: Parts;
  overrides?: Record<string, string>;
}

export const column = (index: number): string =>
  index < 26 ? String.fromCharCode(65 + index) : column(Math.floor(index / 26) - 1) + column(index % 26);

function position(address: string): [row: number, column: number] {
  const [, letters, digits] = address.match(/^([A-Z]+)(\d+)$/)!;
  return [Number(digits), [...letters].reduce((sum, letter) => sum * 26 + letter.charCodeAt(0) - 64, 0)];
}

function stylesheet(styles: Record<string, Style>, differential: string[]): string {
  const fonts = ['<font><sz val="11"/><color rgb="FF1F2A37"/><name val="Calibri"/><family val="2"/></font>'];
  const fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
  const borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
  const formats: string[] = [];
  const intern = (list: string[], item: string | undefined): number => {
    if (!item) return 0;
    if (!list.includes(item)) list.push(item);
    return list.indexOf(item);
  };
  const xfs = Object.values(styles).map((style) => {
    const font = intern(
      fonts,
      style.font && `<font>${style.font}<name val="Calibri"/><family val="2"/></font>`,
    );
    const fill = intern(
      fills,
      style.fill &&
        `<fill><patternFill patternType="solid"><fgColor rgb="FF${style.fill}"/><bgColor indexed="64"/></patternFill></fill>`,
    );
    const border = intern(borders, style.border && `<border>${style.border}<diagonal/></border>`);
    const format = style.format ? 164 + intern(formats, style.format) : 0;
    const align = style.align ? `<alignment ${style.align}/>` : '';
    return `<xf numFmtId="${format}" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">${align}</xf>`;
  });
  const list = (tag: string, items: string[]): string =>
    items.length ? `<${tag} count="${items.length}">${items.join('')}</${tag}>` : '';
  return `${HEAD}<styleSheet xmlns="${MAIN}">${list(
    'numFmts',
    formats.map((code, index) => `<numFmt numFmtId="${164 + index}" formatCode="${esc(code)}"/>`),
  )}${list('fonts', fonts)}${list('fills', fills)}${list('borders', borders)}<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>${list('cellXfs', ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>', ...xfs])}<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>${list('dxfs', differential)}</styleSheet>`;
}

function worksheet(sheet: Sheet, styleNames: string[], strings: string[]): string {
  const rows = new Map<number, [number, string][]>();
  for (const [address, cell] of Object.entries(sheet.cells)) {
    const [row, col] = position(address);
    const style = cell.style ? ` s="${styleNames.indexOf(cell.style) + 1}"` : '';
    if (cell.style && !styleNames.includes(cell.style)) throw new Error(`Unknown style ${cell.style}`);
    const spill = cell.spill ? ` t="array" ref="${cell.spill}"` : '';
    const formula = cell.formula ? `<f${spill}>${esc(cell.formula)}</f>` : '';
    let type = '';
    let value = '';
    if (typeof cell.value === 'number') value = `<v>${cell.value}</v>`;
    if (typeof cell.value === 'boolean') [type, value] = [' t="b"', `<v>${Number(cell.value)}</v>`];
    if (typeof cell.value === 'string') {
      if (formula) [type, value] = [' t="str"', `<v>${esc(cell.value)}</v>`];
      else {
        if (!strings.includes(cell.value)) strings.push(cell.value);
        [type, value] = [' t="s"', `<v>${strings.indexOf(cell.value)}</v>`];
      }
    }
    if (!rows.has(row)) rows.set(row, []);
    rows.get(row)!.push([col, `<c r="${address}"${style}${type}>${formula}${value}</c>`]);
  }
  const data = [...rows.entries()]
    .sort(([a], [b]) => a - b)
    .map(([row, cells]) => {
      const height = sheet.heights?.[row];
      const size = height ? ` ht="${height}" customHeight="1"` : '';
      return `<row r="${row}"${size}>${cells.sort(([a], [b]) => a - b).map(([, xml]) => xml).join('')}</row>`;
    })
    .join('');
  const columns = sheet.columns
    ? `<cols>${sheet.columns.map((width, index) => `<col min="${index + 1}" max="${index + 1}" width="${width}" customWidth="1"/>`).join('')}</cols>`
    : '';
  const merges = sheet.merges
    ? `<mergeCells count="${sheet.merges.length}">${sheet.merges.map((ref) => `<mergeCell ref="${ref}"/>`).join('')}</mergeCells>`
    : '';
  return `${HEAD}<worksheet xmlns="${MAIN}" xmlns:r="${OFFICE_RELS}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews>${sheet.view ?? '<sheetView workbookViewId="0"/>'}</sheetViews><sheetFormatPr defaultRowHeight="15"/>${columns}<sheetData>${data}</sheetData>${merges}${sheet.tail ?? ''}<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToHeight="0"/>${sheet.drawing ? '<drawing r:id="rId1"/>' : ''}</worksheet>`;
}

export function buildWorkbook(book: Workbook): Uint8Array {
  const strings: string[] = [];
  const styles = book.styles ?? {};
  const parts: Parts = {};
  const overrides: Record<string, string> = {
    ...DOC_PROP_TYPES,
    'xl/workbook.xml': `${SPREADSHEET}.sheet.main+xml`,
  };
  book.sheets.forEach((sheet, index) => {
    const path = `xl/worksheets/sheet${index + 1}.xml`;
    parts[path] = worksheet(sheet, Object.keys(styles), strings);
    overrides[path] = `${SPREADSHEET}.worksheet+xml`;
    if (!sheet.drawing) return;
    const drawing = `xl/drawings/drawing${index + 1}.xml`;
    parts[`xl/worksheets/_rels/sheet${index + 1}.xml.rels`] = rels([['drawing', `../drawings/drawing${index + 1}.xml`]]);
    parts[drawing] = sheet.drawing;
    parts[`xl/drawings/_rels/drawing${index + 1}.xml.rels`] = rels(sheet.drawingLinks ?? []);
    overrides[drawing] = 'application/vnd.openxmlformats-officedocument.drawing+xml';
  });
  overrides['xl/styles.xml'] = `${SPREADSHEET}.styles+xml`;
  overrides['xl/sharedStrings.xml'] = `${SPREADSHEET}.sharedStrings+xml`;
  const names = Object.entries(book.names ?? {});
  const defined = names.length
    ? `<definedNames>${names.map(([name, ref]) => `<definedName name="${name}">${esc(ref)}</definedName>`).join('')}</definedNames>`
    : '';
  return pack({
    '[Content_Types].xml': contentTypes({}, { ...overrides, ...book.overrides }),
    '_rels/.rels': rootRels('xl/workbook.xml'),
    ...docProps(book.title, 'BetterOffice samples'),
    'xl/workbook.xml': `${HEAD}<workbook xmlns="${MAIN}" xmlns:r="${OFFICE_RELS}"><bookViews><workbookView xWindow="0" yWindow="0" windowWidth="24000" windowHeight="12000"/></bookViews><sheets>${book.sheets.map((sheet, index) => `<sheet name="${esc(sheet.name)}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`).join('')}</sheets>${defined}<calcPr calcId="191029"/></workbook>`,
    'xl/_rels/workbook.xml.rels': rels([
      ...book.sheets.map((_, index): [string, string] => ['worksheet', `worksheets/sheet${index + 1}.xml`]),
      ['styles', 'styles.xml'],
      ['sharedStrings', 'sharedStrings.xml'],
    ]),
    ...parts,
    'xl/styles.xml': stylesheet(styles, book.differential ?? []),
    'xl/sharedStrings.xml': `${HEAD}<sst xmlns="${MAIN}" count="${strings.length}" uniqueCount="${strings.length}">${strings.map((text) => `<si><t xml:space="preserve">${esc(text)}</t></si>`).join('')}</sst>`,
    ...book.parts,
  });
}

export function tableCells(rows: Value[][]): Record<string, Cell> {
  return Object.fromEntries(
    rows.flatMap((row, r) => row.map((value, c) => [`${column(c)}${r + 1}`, { value }])),
  );
}

export interface ChartSpec {
  sheet: string;
  title?: string;
  categories: string[];
  series: { name: string; color: string; values: number[] }[];
  format: string;
  labels?: boolean;
  firstRow?: number;
  external?: string;
}

export function barChart(spec: ChartSpec): string {
  const first = spec.firstRow ?? 1;
  const last = first + spec.categories.length;
  const text = (size: number, color: string): string =>
    `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`;
  const series = spec.series
    .map((item, index) => {
      const letter = column(index + 1);
      const labels = spec.labels
        ? `<c:dLbls><c:numFmt formatCode="${esc(spec.format)}" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${text(1200, '1F2A37')}<c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>`
        : '';
      return `<c:ser><c:idx val="${index}"/><c:order val="${index}"/><c:tx><c:strRef><c:f>${spec.sheet}!$${letter}$${first}</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${esc(item.name)}</c:v></c:pt></c:strCache></c:strRef></c:tx><c:spPr><a:solidFill>${item.color}</a:solidFill></c:spPr><c:invertIfNegative val="0"/>${labels}<c:cat><c:strRef><c:f>${spec.sheet}!$A$${first + 1}:$A$${last}</c:f><c:strCache><c:ptCount val="${spec.categories.length}"/>${spec.categories.map((name, at) => `<c:pt idx="${at}"><c:v>${esc(name)}</c:v></c:pt>`).join('')}</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>${spec.sheet}!$${letter}$${first + 1}:$${letter}$${last}</c:f><c:numCache><c:formatCode>${esc(spec.format)}</c:formatCode><c:ptCount val="${item.values.length}"/>${item.values.map((value, at) => `<c:pt idx="${at}"><c:v>${value}</c:v></c:pt>`).join('')}</c:numCache></c:numRef></c:val></c:ser>`;
    })
    .join('');
  const title = spec.title
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1300" b="0"/></a:pPr><a:r><a:rPr lang="en-US" sz="1300" b="0"/><a:t>${esc(spec.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`
    : '<c:autoTitleDeleted val="1"/>';
  const line = (color: string): string =>
    `<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:ln></c:spPr>`;
  return `${HEAD}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${OFFICE_RELS}"><c:roundedCorners val="0"/><c:chart>${title}<c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${series}<c:gapWidth val="70"/><c:overlap val="-8"/><c:axId val="111111111"/><c:axId val="222222222"/></c:barChart><c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${line('A9B4B8')}${text(1200, '5B6673')}<c:crossAx val="222222222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx><c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/><c:min val="0"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines>${line('E4DCCF')}</c:majorGridlines><c:numFmt formatCode="${esc(spec.format)}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr>${text(1200, '5B6673')}<c:crossAx val="111111111"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx></c:plotArea><c:legend><c:legendPos val="t"/><c:overlay val="0"/>${text(1200, '1F2A37')}</c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>${spec.external ? `<c:externalData r:id="${spec.external}"><c:autoUpdate val="0"/></c:externalData>` : ''}</c:chartSpace>`;
}
