import type { XlsxPosition, XlsxStructuralOp } from "@betteroffice/xlsx-react";

const LAST_ROW = 1_048_575;
const LAST_COL = 16_383;

/** Where someone else's structural edits leave a position, so it stays on the same cells. */
export function movedPosition(position: XlsxPosition, ops: readonly XlsxStructuralOp[]): XlsxPosition {
  return ops.reduce(moved, position);
}

function moved(position: XlsxPosition, op: XlsxStructuralOp): XlsxPosition {
  const { index } = position;
  switch (op.type) {
    case "addSheet":
      return op.index <= index ? { ...position, index: index + 1 } : position;
    case "removeSheet":
      return op.index < index ? { ...position, index: index - 1 } : position;
    case "moveSheet": {
      if (op.from === index) return { ...position, index: op.to };
      const without = op.from < index ? index - 1 : index;
      return { ...position, index: op.to <= without ? without + 1 : without };
    }
    case "renameSheet":
      return op.sheet === index ? { ...position, sheet: op.name } : position;
  }
  if (op.sheet !== index) return position;
  const rows = op.type === "insertRows" || op.type === "deleteRows";
  const last = rows ? LAST_ROW : LAST_COL;
  const shift = (at: number): number => {
    if (at < op.at) return at;
    if (op.type === "insertRows" || op.type === "insertCols") return Math.min(at + op.count, last);
    return Math.max(at - op.count, op.at);
  };
  const cell = (at: { row: number; col: number }) => rows ? { ...at, row: shift(at.row) } : { ...at, col: shift(at.col) };
  const { anchor, focus, range } = position.selection;
  return {
    ...position,
    selection: {
      anchor: cell(anchor),
      focus: cell(focus),
      ...(range ? {
        range: rows
          ? { ...range, top: shift(range.top), bottom: shift(range.bottom) }
          : { ...range, left: shift(range.left), right: shift(range.right) },
      } : {}),
    },
  };
}
