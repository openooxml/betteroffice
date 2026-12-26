import { expect, test } from "bun:test";

import type { XlsxPosition, XlsxStructuralOp } from "@betteroffice/xlsx-react";
import { movedPosition } from "./position";

const at = (row: number, col: number, sheet = "Data", index = 1): XlsxPosition =>
  ({ sheet, index, selection: { anchor: { row, col }, focus: { row, col } } });

test.each<[string, XlsxStructuralOp, XlsxPosition]>([
  ["rows inserted above", { type: "insertRows", sheet: 1, at: 2, count: 3 }, at(14, 4)],
  ["rows inserted at the cell", { type: "insertRows", sheet: 1, at: 11, count: 1 }, at(12, 4)],
  ["rows inserted below", { type: "insertRows", sheet: 1, at: 12, count: 1 }, at(11, 4)],
  ["rows inserted on another sheet", { type: "insertRows", sheet: 0, at: 0, count: 1 }, at(11, 4)],
  ["rows deleted above", { type: "deleteRows", sheet: 1, at: 2, count: 3 }, at(8, 4)],
  ["the cell's own rows deleted", { type: "deleteRows", sheet: 1, at: 10, count: 5 }, at(10, 4)],
  ["columns inserted before", { type: "insertCols", sheet: 1, at: 0, count: 2 }, at(11, 6)],
  ["columns deleted before", { type: "deleteCols", sheet: 1, at: 0, count: 2 }, at(11, 2)],
  ["the sheet renamed", { type: "renameSheet", sheet: 1, name: "New" }, at(11, 4, "New")],
  ["a sheet added before", { type: "addSheet", index: 0, name: "New" }, at(11, 4, "Data", 2)],
  ["a sheet removed before", { type: "removeSheet", index: 0 }, at(11, 4, "Data", 0)],
  ["the sheet moved", { type: "moveSheet", from: 1, to: 3 }, at(11, 4, "Data", 3)],
  ["a sheet moved from before to after", { type: "moveSheet", from: 0, to: 2 }, at(11, 4, "Data", 0)],
  ["a sheet moved from after to before", { type: "moveSheet", from: 2, to: 0 }, at(11, 4, "Data", 2)],
])("follows %s", (_name, op, expected) => {
  expect(movedPosition(at(11, 4), [op])).toEqual(expected);
});

test("a selected range moves and stays inside the sheet", () => {
  const position = at(0, 2);
  position.selection.range = { top: 0, left: 2, bottom: 1_048_575, right: 2 };
  expect(movedPosition(position, [
    { type: "insertRows", sheet: 1, at: 5, count: 1 },
    { type: "insertCols", sheet: 1, at: 1, count: 1 },
  ]).selection.range).toEqual({ top: 0, left: 3, bottom: 1_048_575, right: 3 });
});
