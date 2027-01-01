import { strFromU8, unzipSync } from "fflate";

type Records = Map<string, string>;

function inspect(file: Uint8Array) {
  const groups = {
    Cells: new Map<string, string>(),
    "Cell style references": new Map<string, string>(),
    "Column widths": new Map<string, string>(),
    "Merged ranges": new Map<string, string>(),
    "Custom number formats": new Map<string, string>(),
    Borders: new Map<string, string>(),
    "Cell formats": new Map<string, string>(),
    "Conditional formats": new Map<string, string>(),
    "Conditional styles": new Map<string, string>(),
    "Charts without cached numbers": new Map<string, string>(),
    "Cached chart numbers": new Map<string, string>(),
  };
  let size = 0;
  const parts = unzipSync(file, {
    filter({ name, originalSize }) {
      if (!/^xl\/(styles|worksheets\/[^/]+|charts\/[^/]+)\.xml$/.test(name)) return false;
      size += originalSize;
      if (size > 16_000_000) throw new Error("The XML is too large for this browser example.");
      return true;
    },
  });
  const parser = new DOMParser();
  let sheets = 0;
  for (const [path, bytes] of Object.entries(parts)) {
    const doc = parser.parseFromString(strFromU8(bytes), "application/xml");
    const all = (name: string) => Array.from(doc.getElementsByTagNameNS("*", name));
    if (all("parsererror").length) throw new Error("Cannot read " + path);
    const part = path.split("/").pop()!.slice(0, -4);
    if (doc.documentElement.localName === "worksheet") {
      sheets++;
      for (const cell of all("c")) {
        if (cell.parentElement?.localName !== "row") continue;
        const address = cell.getAttribute("r");
        if (!address) throw new Error("This check needs explicit cell addresses.");
        const key = part + "!" + address;
        groups.Cells.set(key, cell.outerHTML);
        groups["Cell style references"].set(key, cell.getAttribute("s") ?? "0");
      }
      for (const column of all("col")) {
        const range = column.getAttribute("min") + "-" + column.getAttribute("max");
        const width = column.getAttribute("width");
        if (width !== null) groups["Column widths"].set(part + "!" + range, width);
      }
      for (const merge of all("mergeCell")) {
        groups["Merged ranges"].set(part + "!" + merge.getAttribute("ref"), merge.outerHTML);
      }
      all("conditionalFormatting").forEach((rule, i) =>
        groups["Conditional formats"].set(part + "!" + i, rule.outerHTML));
    } else if (path === "xl/styles.xml") {
      function collect(parent: string, records: Records) {
        const children = all(parent)[0]?.children;
        if (children) Array.from(children).forEach((node, i) => records.set(String(i), node.outerHTML));
      }
      collect("numFmts", groups["Custom number formats"]);
      collect("borders", groups.Borders);
      collect("cellXfs", groups["Cell formats"]);
      collect("dxfs", groups["Conditional styles"]);
    } else if (doc.documentElement.localName === "chartSpace") {
      all("numCache").forEach((cache, i) => {
        for (const point of Array.from(cache.getElementsByTagNameNS("*", "pt"))) {
          const key = part + "/" + i + "/" + point.getAttribute("idx");
          groups["Cached chart numbers"].set(key, point.textContent ?? "");
          for (const v of Array.from(point.getElementsByTagNameNS("*", "v"))) v.textContent = "";
        }
      });
      groups["Charts without cached numbers"].set(part, doc.documentElement.outerHTML);
    }
  }
  if (!sheets) throw new Error("No worksheet XML found.");
  return groups;
}

export function compare(before: Uint8Array, after: Uint8Array) {
  const a = inspect(before);
  const b = inspect(after);
  return (Object.keys(a) as (keyof typeof a)[]).map(label => {
    const old = a[label];
    const saved = b[label];
    const details: string[] = [];
    let changed = 0;
    let same = 0;
    for (const [key, xml] of old) {
      const current = saved.get(key);
      if (current === xml) {
        same++;
        if (label === "Merged ranges" && details.length < 3) details.push(key);
      } else if (current !== undefined) {
        changed++;
        if (label === "Cells" && changed <= 12) details.push(key);
        if (label === "Cached chart numbers" && changed <= 3) details.push(xml + " to " + current);
      }
    }
    if (label === "Cells" && changed > 12) details.push("…");
    return {
      label, same, changed, details,
      removed: old.size - same - changed,
      added: saved.size - same - changed,
      total: old.size,
    };
  }).filter(row => row.total || row.added);
}
