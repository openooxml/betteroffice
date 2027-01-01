import { mkdirSync } from "node:fs";
import { chromium } from "playwright-core";
import sharp from "sharp";

const root = new URL("../public/img/", import.meta.url).pathname;
const origin = (site: string) => `http://${site}.localhost:${process.env.PORT ?? 4310}`;
const posters = { pptx: "text-and-shapes", xlsx: "budget", docx: "tracked-changes" } as const;
const only = process.argv[2] as keyof typeof posters | undefined;

const browser = await chromium.launch({ channel: "chrome", headless: true });

async function open(site: string, file: string, width: number, height: number, scale: number) {
  const page = await browser.newPage({ viewport: { width: width < 500 ? 390 : width + 500, height: height + 300 }, deviceScaleFactor: scale });
  await page.goto(`${origin(site)}/editor?file=${file}`);
  await page.addStyleTag({
    content: `[data-testid=editor]{width:${width}px!important;height:${height}px!important;border:0!important}`,
  });
  await page.waitForSelector("[data-testid=editor][data-ready=true]", { timeout: 40_000 });
  await page.waitForTimeout(1500);
  return page;
}

for (const [site, file] of Object.entries(posters)) {
  if (only && only !== site) continue;
  mkdirSync(`${root}${site}`, { recursive: true });
  for (const [name, width, height] of [["wide", 1200, 675], ["narrow", 390, 500]] as const) {
    const page = await open(site, file, width, height, 2);
    const shot = await page.locator("[data-testid=editor]").screenshot();
    await sharp(shot).webp({ quality: 78 }).toFile(`${root}${site}/editor-${name}.webp`);
    if (name === "wide") await sharp(shot).resize({ width: 1200 }).jpeg({ quality: 82 }).toFile(`${root}${site}/card.jpg`);
    await page.close();
  }
}

if (!only || only === "docx") {
  for (const colorScheme of ["light", "dark"] as const) {
    for (const [name, width] of [["wide", 1440], ["narrow", 390]] as const) {
      const page = await browser.newPage({ viewport: { width, height: 1200 }, deviceScaleFactor: width < 500 ? 2 : 1.5, colorScheme });
      await page.goto(`${origin("docx")}/`);
      const frame = page.locator("[data-testid=live]");
      if (width < 500) await page.locator("[data-testid=start-demo]").click();
      await page.waitForSelector("[data-testid=live][data-ready=true]", { timeout: 60_000 });
      await page.waitForTimeout(3000);
      const shot = await frame.screenshot({ animations: "disabled" });
      await sharp(shot).webp({ quality: 72 }).toFile(`${root}docx/hero-${name}${colorScheme === "dark" ? "-dark" : ""}.webp`);
      await page.close();
    }
  }
}

if (!only || only === "pptx") {
  const { samples } = await Bun.file(new URL("../content/generated/samples.json", import.meta.url)).json();
  for (const sample of samples.filter((entry: { format: string }) => entry.format === "pptx")) {
    const id = sample.id.split("/")[1];
    const page = await open("pptx", id, 1400, 900, 1);
    const box = await page.evaluate(() => {
      const canvases = [...document.querySelectorAll<HTMLCanvasElement>("[data-testid=editor] canvas")];
      const slide = canvases.map((canvas) => canvas.getBoundingClientRect()).sort((a, b) => b.width - a.width)[0];
      return { x: slide.x, y: slide.y, width: slide.width, height: slide.height };
    });
    const shot = await page.screenshot({ clip: box });
    await sharp(shot).resize({ width: 960 }).webp({ quality: 80 }).toFile(`${root}pptx/${id}.webp`);
    await page.close();
  }
}
await browser.close();
