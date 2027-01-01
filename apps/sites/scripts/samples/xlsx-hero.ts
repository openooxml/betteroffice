import { openWorkbook } from "@betteroffice/xlsx";
import { openXlsx, readCell } from "./check-xlsx.ts";
import { HEAD, OFFICE_RELS, write } from "./package.ts";
import { barChart, buildWorkbook, column, type Cell, type Sheet, type Style } from "./xlsx-parts.ts";

const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const season = [-28, 0, -10, -5, 8, 18, 28, 21, 4, -3, -17, -16];
const weekdays = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
const footfall = [9, -13, -8, -4, 0, 0, 16];
const green = "077A45";
const dollars = '"$"#,##0.00;-"$"#,##0.00';
const font = (size: number, color: string, bold = false) =>
  `${bold ? "<b/>" : ""}<sz val="${size}"/><color rgb="FF${color}"/>`;
const line = '<left/><right/><top/><bottom style="thin"><color rgb="FFDDEBE2"/></bottom>';
const style = (face: string, fill: string, align: string, format?: string): Style => ({
  font: face, fill, format, align: `horizontal="${align}" vertical="center" indent="1"`,
});
const label = style(font(11, "304D3E"), "F3F9F4", "left");
const number = { ...style(font(11, "142D20"), "FFFFFF", "right"), border: line };
const input = style(font(14, green, true), "D9F3E3", "right");
const header = style(font(11, "FFFFFF", true), "143E2C", "left");
const total = style(font(12, "FFFFFF", true), green, "right", dollars);
const styles: Record<string, Style> = {
  header,
  rightHeader: { ...header, align: 'horizontal="right" vertical="center" indent="1"' },
  label, number, input, total,
  title: style(font(14, "FFFFFF", true), "143E2C", "left"),
  result: style(font(12, "FFFFFF", true), green, "left"),
  price: { ...input, format: dollars },
  cost: style(font(11, green, true), "F3F9F4", "right", dollars),
  hours: style(font(11, green, true), "F3F9F4", "right"),
  rate: style(font(11, green, true), "F3F9F4", "right", "0.0%"),
  month: { ...label, border: line },
  date: { ...label, format: "dd mmm yyyy" },
  offset: { ...number, format: "+0;-0;0" },
  money: { ...number, format: dollars },
  count: { ...number, format: "#,##0" },
  margin: { ...number, format: "0.0%" },
  profit: { ...style(font(11, "075F36", true), "EAF7EF", "right", dollars), border: line },
  volume: { ...total, format: "#,##0" },
  share: { ...total, format: "0.0%" },
};

const view = '<sheetView showGridLines="0" workbookViewId="0"/>';
const year: Sheet = {
  name: "Year",
  view,
  columns: [17, 18, 18, 13, 15, 14, 12, 14, 13, 12],
  heights: { 1: 25, 2: 23, 3: 23, 4: 23, 5: 25, 6: 21, 7: 22, 8: 22, 9: 22, 10: 22, 11: 22, 12: 22, 13: 22, 14: 21, 27: 24 },
  merges: ["A1:B1", "C1:D1", "A6:B6"],
  cells: {
    A1: { value: "Daybreak Coffee", style: "title" },
    C1: { value: "Costs   /   2027", style: "title" },
    A2: { value: "Cups per day", style: "label" }, B2: { value: 180, style: "input" },
    A3: { value: "Price per cup", style: "label" }, B3: { value: 3.2, style: "price" },
    A4: { value: "Baristas", style: "label" }, B4: { value: 2, style: "input" },
    A5: { value: "Year profit", style: "result" }, B5: { formula: "B27", style: "total" },
    A6: { value: "Monthly profit   /   USD", style: "header" },
    C2: { value: "Cost per cup", style: "label" }, D2: { value: 0.65, style: "cost" },
    C3: { value: "Hours per shift", style: "label" }, D3: { value: 8, style: "hours" },
    C4: { value: "Hourly pay", style: "label" }, D4: { value: 16, style: "cost" },
    C5: { value: "Daily rent", style: "label" }, D5: { value: 65, style: "cost" },
    C6: { value: "Card fee", style: "label" }, D6: { value: 0.025, style: "rate" },
    A27: { value: "Full year", style: "result" },
    C27: { style: "total" },
    J27: { formula: "IFERROR(B27/E27,0)", style: "share" },
  },
};
const days: Sheet = {
  name: "Days",
  view: '<sheetView showGridLines="0" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView>',
  columns: [17, 9, 11, 12, 10, 12, 12, 10, 11, 10, 12, 13, 11, 14],
  heights: { 1: 22 },
  cells: {},
};

function headings(sheet: Sheet, row: number, names: string[]) {
  names.forEach((value, i) => {
    sheet.cells[column(i) + row] = { value, style: i ? "rightHeader" : "header" };
  });
}
headings(year, 14, ["Month", "Profit", "Season", "Cups", "Sales", "Supplies", "Fees", "Wages", "Rent", "Margin"]);
headings(days, 1, ["Date", "Day", "Season", "Day +/-", "Cups", "Sales", "Supplies", "Fees", "Wages", "Rent", "Costs", "Profit", "Margin", "Net per cup"]);

function dailyRow(r: number, date: Date, monthRow: number): Cell[] {
  const day = date.getUTCDay();
  return [
    { value: date.getTime() / 86400000 + 25569, style: "date" },
    { value: weekdays[day], style: "month" },
    { formula: `Year!$C$${monthRow}`, style: "offset" },
    { value: footfall[day], style: "offset" },
    { formula: `MAX(0,Year!$B$2+C${r}+D${r})`, style: "count" },
    { formula: `ROUND(E${r}*Year!$B$3,2)`, style: "money" },
    { formula: `ROUND(E${r}*Year!$D$2,2)`, style: "money" },
    { formula: `ROUND(F${r}*Year!$D$6,2)`, style: "money" },
    { formula: "ROUND(Year!$B$4*Year!$D$3*Year!$D$4,2)", style: "money" },
    { formula: "Year!$D$5", style: "money" },
    { formula: `SUM(G${r}:J${r})`, style: "money" },
    { formula: `ROUND(F${r}-K${r},2)`, style: "profit" },
    { formula: `IFERROR(L${r}/F${r},0)`, style: "margin" },
    { formula: `IFERROR(L${r}/E${r},0)`, style: "money" },
  ];
}

const totals = { B: "L", D: "E", E: "F", F: "G", G: "H", H: "I", I: "J" };
let next = 2;
months.forEach((value, month) => {
  const row = month + 15;
  const first = next;
  const count = new Date(Date.UTC(2027, month + 1, 0)).getUTCDate();
  for (let day = 1; day <= count; day++, next++) {
    dailyRow(next, new Date(Date.UTC(2027, month, day)), row).forEach((cell, index) => {
      days.cells[column(index) + next] = cell;
    });
  }
  year.cells[`A${row}`] = { value, style: "month" };
  year.cells[`C${row}`] = { value: season[month], style: "offset" };
  year.cells[`J${row}`] = { formula: `IFERROR(B${row}/E${row},0)`, style: "margin" };
  for (const [col, source] of Object.entries(totals)) {
    year.cells[col + row] = {
      formula: `ROUND(SUM(Days!${source}${first}:${source}${next - 1}),2)`,
      style: col === "B" ? "profit" : col === "D" ? "count" : "money",
    };
  }
});
for (const col of Object.keys(totals)) {
  year.cells[col + "27"] = { formula: `ROUND(SUM(${col}15:${col}26),2)`, style: col === "D" ? "volume" : "total" };
}

const book = { title: "Daybreak Coffee", styles, sheets: [year, days] };
const engine = await openXlsx(buildWorkbook(book), { recalculate: "all" });
try {
  const catalog = engine.readCells({ ranges: [] });
  if (!catalog.ok) throw new Error(catalog.failure.message);
  const read = engine.readCells({
    ranges: catalog.sheets.map(({ sheetId }, i) => ({ sheetId, range: { kind: "a1", a1: i ? "A1:N366" : "A1:J27" } })),
  });
  if (!read.ok) throw new Error(read.failure.message);
  read.ranges.forEach(({ cells }, i) => {
    for (const { a1, value } of cells.flat()) {
      const cell = book.sheets[i].cells[a1];
      if (!cell?.formula) continue;
      if (value.kind !== "number") throw new Error(`Could not calculate ${book.sheets[i].name}!${a1}`);
      cell.value = value.value;
    }
  });
} finally {
  engine.dispose();
}

const corner = (tag: string, col: number, row: number) =>
  `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
year.drawing = `${HEAD}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${OFFICE_RELS}">
  <xdr:twoCellAnchor>${corner("from", 0, 6)}${corner("to", 4, 13)}
    <xdr:graphicFrame macro="">
      <xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Monthly profit"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
      <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
        <c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId1"/>
      </a:graphicData></a:graphic>
    </xdr:graphicFrame><xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>`;
year.drawingLinks = [["chart", "../charts/chart1.xml"]];
const chart = barChart({
  sheet: year.name,
  firstRow: 14,
  categories: months,
  series: [{ name: "Profit", color: `<a:srgbClr val="${green}"/>`, values: months.map((_, i) => Number(year.cells[`B${15 + i}`].value)) }],
  format: '#,##0',
})
  .replace('<c:min val="0"/>', "")
  .replaceAll('sz="1200"', 'sz="900"')
  .replace('<c:tickLblPos val="nextTo"/>', '<c:tickLblPos val="low"/>')
  .replace(/<c:legend>.*?<\/c:legend>/, "")
  .replace("E4DCCF", "E4EFE8");
const bytes = buildWorkbook({
  ...book,
  parts: { "xl/charts/chart1.xml": chart },
  overrides: { "xl/charts/chart1.xml": "application/vnd.openxmlformats-officedocument.drawingml.chart+xml" },
});
const file = openWorkbook(bytes, { collaborative: true, clientId: 101 });
const peer = openWorkbook(bytes, { collaborative: true, clientId: 202 });
try {
  function amount(address: string) {
    const { value } = readCell(file, 0, address);
    if (value.kind !== "number") throw new Error(`Expected a number at Year!${address}`);
    return value.value;
  }
  const initial = { cups: amount("B2"), price: amount("B3"), staff: amount("B4"), profit: amount("B5") };
  const catalog = file.readCells({ ranges: [] });
  if (!catalog.ok) throw new Error(catalog.failure.message);
  const vector = peer.encodeStateVector();
  const trial = file.applyEdits({
    expectVersion: catalog.version,
    steps: [{
      op: "setCellValues",
      target: { sheetId: catalog.sheets[0].sheetId, range: { kind: "a1", a1: "B2" } },
      values: [[{ kind: "number", value: 120 }]],
    }],
  });
  if (!trial.ok) throw new Error(trial.failure.message);
  peer.applyUpdate(file.encodeStateAsUpdate(vector));
  const mirrored = readCell(peer, 0, "B5").value;
  if (mirrored.kind !== "number" || mirrored.value !== amount("B5")) throw new Error("Peer profits differ.");
  if (initial.profit <= 0 || amount("B5") >= 0 || trial.calculation.changed.length < 2000) {
    throw new Error("The coffee bar did not switch from profit to loss across the daily formulas.");
  }
  const saved = openWorkbook(peer.save(), { recalculate: "stale" });
  try {
    const profit = readCell(saved, 0, "B5").value;
    if (profit.kind !== "number" || profit.value !== mirrored.value) throw new Error("Saved profit differs.");
  } finally {
    saved.dispose();
  }
  const destination = new URL("../../public/samples/xlsx/", import.meta.url).pathname;
  write(destination + "hero.xlsx", bytes);
  write(destination + "hero.json", JSON.stringify(initial, null, 2) + "\n");
} finally {
  file.dispose();
  peer.dispose();
}
