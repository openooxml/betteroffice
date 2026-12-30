import { describe, expect, test } from "bun:test";
import JSZip from "jszip";

import { sourceBytes } from "../../test/replica/clients";
import { OpenError, openServerReplica } from "./replica";
import { hasTooManyCells } from "./xlsxSize";

async function workbook(sheets: string[], compression: "STORE" | "DEFLATE" = "DEFLATE"): Promise<Uint8Array> {
  const zip = new JSZip();
  sheets.forEach((xml, index) => zip.file(`xl/worksheets/sheet${index + 1}.xml`, xml));
  return zip.generateAsync({ type: "uint8array", compression });
}

describe("hasTooManyCells", () => {
  test("counts the cells of every sheet", async () => {
    const xml = '<sheetData><row><c r="A1"/><c/><x:c t="s"><v>1</v></x:c><cols/><c:pt/></row></sheetData>';
    for (const compression of ["STORE", "DEFLATE"] as const) {
      const bytes = await workbook([xml, xml], compression);
      expect(await hasTooManyCells(bytes, 5)).toBe(true);
      expect(await hasTooManyCells(bytes, 6)).toBe(false);
    }
  });

  test("counts each cell once across chunks", async () => {
    const cells = 400_000;
    const bytes = await workbook([`<sheetData>${'<c r="A1"/>'.repeat(cells)}</sheetData>`]);
    expect(await hasTooManyCells(bytes, cells - 1)).toBe(true);
    expect(await hasTooManyCells(bytes, cells)).toBe(false);
  });

  test("counts a formula cell once and goes on after a damaged part", async () => {
    const zip = new JSZip();
    zip.file("a.xml", "damaged part ".repeat(50));
    zip.file("xl/worksheets/sheet1.xml", "<c/><c/>");
    zip.file("xl/calcChain.xml", '<calcChain><c r="A1"/><c r="B1"/></calcChain>');
    const bytes = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
    // The data of the first part follows its 30 byte header and 5 byte name.
    bytes.fill(0xff, 35, 40);
    expect(await hasTooManyCells(bytes, 1)).toBe(true);
    expect(await hasTooManyCells(bytes, 2)).toBe(false);
  });

  test("leaves damaged files to the engine", async () => {
    const bytes = await workbook(["<c/><c/>"]);
    expect(await hasTooManyCells(bytes.slice(0, 40), 1)).toBe(false);
    expect(await hasTooManyCells(new Uint8Array(), 1)).toBe(false);
  });
});

describe("openServerReplica", () => {
  test("says why a file does not open", async () => {
    const kind = async (format: "xlsx" | "docx" | "pptx", bytes: Uint8Array): Promise<string> => {
      const error = await openServerReplica(format, bytes, { clientId: 1 }).then((replica) => { replica.destroy(); return null; }, (failure: unknown) => failure);
      return error instanceof OpenError ? error.kind : "opened";
    };
    expect(await kind("xlsx", await workbook(["<c/>".repeat(500_001)]))).toBe("tooLarge");
    for (const format of ["xlsx", "docx", "pptx"] as const) {
      expect(await kind(format, new Uint8Array([1, 2, 3]))).toBe("unreadable");
      expect(await kind(format, sourceBytes(format))).toBe("opened");
    }
  });
});
