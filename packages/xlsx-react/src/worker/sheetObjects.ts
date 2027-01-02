import { chartRegionAtPoint } from '@betteroffice/xlsx';
import type { ChartRegion, DisplayList, PictureRegion, Viewport, WorkbookSheetView } from '@betteroffice/xlsx';
import { frozenGridExtent } from '../plugins/geometry';
import { chartResizeSpace, type ChartResizeSpace, type SelectedChart } from './chartResize';

type Objects = Pick<DisplayList, 'charts' | 'pictures'>;

/** The topmost chart or picture under a point of the frame. */
export function objectAtPoint({ charts, pictures }: Objects, x: number, y: number): SelectedChart | null {
  const chart = chartRegionAtPoint(charts, x, y);
  const picture = pictureAtPoint(pictures, x, y);
  if (picture && (!chart || (picture.order ?? 0) > (chart.order ?? 0))) {
    return { id: picture.id, picture: true, movable: picture.movable, resizable: picture.resizable, placeholder: false };
  }
  return chart && { id: chart.id, movable: chart.movable, resizable: chart.resizable, placeholder: chart.placeholder ?? false };
}

function pictureAtPoint(pictures: readonly PictureRegion[] | undefined, x: number, y: number): PictureRegion | null {
  let top: PictureRegion | null = null;
  for (const picture of pictures ?? []) {
    const { clip } = picture;
    if (x >= clip.x && x < clip.x + clip.w && y >= clip.y && y < clip.y + clip.h && isInside(picture.corners, x, y) &&
      (!top || (picture.order ?? 0) >= (top.order ?? 0))) top = picture;
  }
  return top;
}

/** Whether a point lies within the corners of a turned picture; they go around it clockwise. */
function isInside(corners: PictureRegion['corners'], x: number, y: number): boolean {
  return !corners || corners.every(([fromX, fromY], index) => {
    const [toX, toY] = corners[(index + 1) % corners.length]!;
    return (toX - fromX) * (y - fromY) >= (toY - fromY) * (x - fromX);
  });
}

/** The sheet around a region of the painted frame, up to the far edge of its last cell. */
export function sheetAround(
  region: Pick<ChartRegion, 'clip'>,
  painted: { displayList: Pick<DisplayList, 'grid'>; request: { viewport: Viewport } },
  view: Pick<WorkbookSheetView, 'frozenRows' | 'frozenCols'>,
  extent: { width: number; height: number } | null
): ChartResizeSpace {
  const frozen = frozenGridExtent(painted.displayList.grid, view.frozenRows, view.frozenCols);
  return chartResizeSpace(region, {
    x: painted.request.viewport.x, y: painted.request.viewport.y,
    frozenRows: view.frozenRows, frozenCols: view.frozenCols,
    frozenWidth: frozen?.width, frozenHeight: frozen?.height,
    sheetWidth: extent?.width, sheetHeight: extent?.height,
  });
}

/** Where the selected chart or picture lies in the frame, if the frame still has it. */
export function selectedRegion(frame: Objects | undefined, selected: SelectedChart | null): ChartRegion | PictureRegion | null {
  const regions: readonly (ChartRegion | PictureRegion)[] = (selected?.picture ? frame?.pictures : frame?.charts) ?? [];
  return regions.find(({ id }) => id === selected?.id) ?? null;
}
