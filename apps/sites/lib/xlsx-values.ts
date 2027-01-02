import { initWasm, openWorkbook } from "@betteroffice/xlsx";
import { strFromU8, unzipSync } from "fflate";

export interface Formula {
  sheet: string;
  cell: string;
  formula: string;
  before?: string;
  after?: string;
  skipped?: boolean;
  unknown?: boolean;
}

const NAMED: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };
const plain = (text: string) => text.replace(/&(\w+);/g, (all, name) => NAMED[name] ?? all);
const attribute = (xml: string, name: string) => plain(xml.match(new RegExp(`\\s${name}\\s*=\\s*(["'])(.*?)\\1`))?.[2] ?? "");

/** Reads formulas and their stored results straight from the XML, as openpyxl does with data_only=True. */
export function storedValues(file: Uint8Array): Omit<Formula, "after">[] {
  const names: string[] = [];
  const parts = unzipSync(file, {
    filter: ({ name }) => {
      names.push(name);
      return name === "_rels/.rels";
    },
  });
  const text = (name: string) => (parts[name] ? strFromU8(parts[name]).replace(/<(\/?)[\w.-]+:/g, "<$1") : "");
  const links = (name: string) => [...text(name).matchAll(/<Relationship\s[^>]*>/g)].map(([tag]) => tag);
  const linked = links("_rels/.rels").find((tag) => attribute(tag, "Type").endsWith("/officeDocument"));
  const target = linked ? attribute(linked, "Target").replace(/^\//, "") : "";
  const workbook = names.includes(target) ? target : "xl/workbook.xml";
  const folder = workbook.slice(0, workbook.lastIndexOf("/") + 1);
  const workbookLinks = `${folder}_rels/${workbook.slice(folder.length)}.rels`;
  Object.assign(parts, unzipSync(file, { filter: ({ name }) => name === workbook || name === workbookLinks || /^xl\/worksheets\/[^/]+\.xml$/.test(name) }));
  const targets = new Map(links(workbookLinks).map((tag) => [attribute(tag, "Id"), attribute(tag, "Target")]));
  return [...text(workbook).matchAll(/<sheet\s[^>]*>/g)].flatMap(([tag]) => {
    const target = targets.get(attribute(tag, "[\\w.-]+:id")) ?? "";
    const xml = text(target.startsWith("/") ? target.slice(1) : folder + target);
    return [...xml.matchAll(/<c\s([^>]*)(?<!\/)>([\s\S]*?)<\/c>/g)]
      .filter(([, , body]) => /<f[\s>/]/.test(body))
      .map(([, attributes, body]) => {
        const formula = body.match(/<f[^>]*>([^<]*)<\/f>/)?.[1];
        const value = body.match(/<v[^>]*>([^<]*)<\/v>/)?.[1];
        return {
          sheet: attribute(tag, "name"),
          cell: attribute(` ${attributes}`, "r"),
          formula: formula ? `=${plain(formula)}` : "shared formula",
          ...(value ? { before: plain(value) } : {}),
        };
      });
  });
}

export async function calculate(file: Uint8Array) {
  await initWasm();
  const book = openWorkbook(file);
  try {
    const { limitedCells, unevaluatedCells = [], budgetExhausted } = book.recalculate();
    const reportFull = unevaluatedCells.length >= 10_000;
    const skipped = new Set(limitedCells);
    for (const { address } of unevaluatedCells) skipped.add(address);
    const { sheetNames, activeSheet } = book.sheetInfo();
    const bytes = book.save();
    const after = new Map(storedValues(bytes).map((item) => [`${item.sheet}!${item.cell}`, item.before]));
    const formulas: Formula[] = storedValues(file).map((item) => {
      const key = `${item.sheet}!${item.cell}`;
      if (skipped.has(key) || (item.sheet === sheetNames[activeSheet] && skipped.has(item.cell))) {
        return { ...item, skipped: true };
      }
      if (reportFull) return { ...item, unknown: true };
      return { ...item, after: after.get(key) };
    });
    return { bytes, formulas, budgetExhausted, reportFull };
  } finally {
    book.dispose();
  }
}
