/** Lists the formulas of order.xlsx, the workbook that the script in the openpyxl article writes. */
import { readFileSync, writeFileSync } from "node:fs";
import { storedValues } from "../../lib/xlsx-values";

const root = new URL("../../", import.meta.url);
const values = storedValues(new Uint8Array(readFileSync(new URL("public/samples/xlsx/order.xlsx", root))));
writeFileSync(new URL("content/generated/xlsx-order.json", root), `${JSON.stringify(values, null, 1)}\n`);
console.log(values);
