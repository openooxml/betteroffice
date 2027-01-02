import type { DocxTableStyleBorder, DocxTableStyleOption, DocxTableStyleRegion, DocxTableStyleRegionName } from '@betteroffice/docx/yrs';
import type { DocxTableLook } from '../../commands/types';

const CELLS = 5;
const EDGE = CELLS - 1;
const WIDTH = 15;
const HEIGHT = 9;

type Range = readonly [first: number, last: number];
type Side = 'top' | 'right' | 'bottom' | 'left';
type CellFormat = Omit<DocxTableStyleRegion, 'borders'> & { borders: Partial<Record<Side, DocxTableStyleBorder>> };

/** The regions that hold a cell with the rows and columns they span, a stronger one after those it overrides. */
function regionsOf(look: DocxTableLook, row: number, column: number): [DocxTableStyleRegionName, Range, Range][] {
  const all: Range = [0, EDGE], first: Range = [0, 0], last: Range = [EDGE, EDGE];
  const header = look.firstRow && row === 0, total = look.lastRow && row === EDGE;
  const start = look.firstColumn && column === 0, end = look.lastColumn && column === EDGE;
  const held: [boolean, DocxTableStyleRegionName, Range, Range][] = [
    [true, 'wholeTable', all, all],
    [!look.noHBand && !header && !total, (row - Number(look.firstRow)) % 2 ? 'band2Horz' : 'band1Horz', [row, row], all],
    [!look.noVBand && !start && !end, (column - Number(look.firstColumn)) % 2 ? 'band2Vert' : 'band1Vert', all, [column, column]],
    [start, 'firstCol', all, first],
    [end, 'lastCol', all, last],
    [header, 'firstRow', first, all],
    [total, 'lastRow', last, all],
    [header && start, 'nwCell', first, first],
    [header && end, 'neCell', first, last],
    [total && start, 'swCell', last, first],
    [total && end, 'seCell', last, last],
  ];
  return held.flatMap(([holds, name, rows, columns]) => (holds ? [[name, rows, columns]] : []));
}

function formatOf(regions: DocxTableStyleOption['regions'], look: DocxTableLook, row: number, column: number): CellFormat {
  const format: CellFormat = { borders: {} };
  for (const [name, rows, columns] of regionsOf(look, row, column)) {
    const { borders = {}, ...text } = regions[name] ?? {};
    Object.assign(format, text);
    const sides = {
      top: borders[row === rows[0] ? 'top' : 'insideH'],
      bottom: borders[row === rows[1] ? 'bottom' : 'insideH'],
      left: borders[column === columns[0] ? 'left' : 'insideV'],
      right: borders[column === columns[1] ? 'right' : 'insideV'],
    };
    for (const side of ['top', 'right', 'bottom', 'left'] as const) {
      if (sides[side] !== undefined) format.borders[side] = sides[side];
    }
  }
  return format;
}

/** A small table as a table style draws it with the style options in `look`. */
export function TableStylePreview({ regions, look }: { regions: DocxTableStyleOption['regions']; look: DocxTableLook }) {
  const cells = Array.from({ length: CELLS * CELLS }, (_, index) => {
    const row = Math.floor(index / CELLS), column = index % CELLS;
    return { index, x: column * WIDTH + 1, y: row * HEIGHT + 1, format: formatOf(regions, look, row, column) };
  });
  return (
    <svg width={CELLS * WIDTH + 2} height={CELLS * HEIGHT + 2} aria-hidden="true" focusable="false">
      <rect width="100%" height="100%" fill="#FFFFFF" />
      {cells.map(({ index, x, y, format }) => format.fill && <rect key={index} x={x} y={y} width={WIDTH} height={HEIGHT} fill={`#${format.fill}`} />)}
      {cells.map(({ index, x, y, format }) => (
        <path key={index} d={`M${x + 4} ${y + HEIGHT / 2}h${WIDTH - 8}`} stroke={`#${format.color ?? '444444'}`} strokeWidth={format.bold ? 2 : 1} />
      ))}
      {cells.flatMap(({ index, x, y, format }) => {
        const lines: Record<Side, string> = { top: `M${x} ${y}h${WIDTH}`, bottom: `M${x} ${y + HEIGHT}h${WIDTH}`, left: `M${x} ${y}v${HEIGHT}`, right: `M${x + WIDTH} ${y}v${HEIGHT}` };
        return (Object.keys(lines) as Side[]).map((side) => {
          const border = format.borders[side];
          return border && <path key={`${index}-${side}`} d={lines[side]} stroke={`#${border.color ?? '000000'}`} strokeWidth={Math.min(2, Math.max(0.75, border.size / 8))} />;
        });
      })}
    </svg>
  );
}
