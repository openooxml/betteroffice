import { readFileSync, writeFileSync } from "node:fs";
import { initWasm, openPresentation } from "@betteroffice/pptx";
import { chromium } from "playwright-core";
import { installed } from "./compare.ts";

const root = new URL("../../", import.meta.url);

await initWasm(installed("pptx", "dist/generated/pptx_wasm_bg.wasm") as Uint8Array<ArrayBuffer>);
function posterTitle() {
  const deck = openPresentation(new Uint8Array(readFileSync(new URL("public/samples/pptx/hero-narrow.pptx", root))));
  try {
    const read = deck.readContent();
    if (!read.ok) throw new Error(read.failure.message);
    const last = read.slides.at(-1)?.id;
    const title = read.stories.find((story) => story.slideId === last && story.text.trim())?.text;
    if (!title) throw new Error("Missing poster title.");
    return title;
  } finally {
    deck.dispose();
  }
}
const words = posterTitle();
const browser = await chromium.launch({ channel: "chrome", headless: true });
try {
  const page = await browser.newPage({ reducedMotion: "reduce" });
  await page.goto(`http://pptx.localhost:${process.env.PORT ?? 4310}/?still`);
  const input = page.locator("#poster-words");
  await input.fill("");
  await input.fill(words);
  const canvas = page.locator(`canvas[data-title=${JSON.stringify(words)}]`);
  await canvas.waitFor({ state: "visible", timeout: 60000 });
  const image = await canvas.evaluate((element) => (element as HTMLCanvasElement).toDataURL("image/png"));
  if (!image.startsWith("data:image/png;base64,")) throw new Error("Could not record the poster.");
  writeFileSync(new URL("finale/pptx/recorded.json", root), `${JSON.stringify({ words, image }, null, 2)}\n`);
  console.log("Recorded the last slide.");
} finally {
  await browser.close();
}
