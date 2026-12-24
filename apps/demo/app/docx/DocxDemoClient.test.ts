import { expect, test } from "bun:test";

test("the DOCX demo leaves the page-wide remote font provider alone", async () => {
  const source = await Bun.file(new URL("./DocxDemoClient.tsx", import.meta.url)).text();
  expect(source).not.toMatch(/\b(?:setRemoteFontProvider|setGoogleFontsEnabled)\s*\(/);
});
