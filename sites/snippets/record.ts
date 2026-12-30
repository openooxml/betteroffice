import { writeFileSync } from "node:fs";
import { chromium } from "playwright-core";
import type { SnippetId } from "./index";

const checks: Partial<Record<SnippetId, RegExp>> = {
  "pptx/agent-proposal": /Orange #FF5A1F → White #FFFFFF/,
  "pptx/comment-thread": /Ida · .*\nSol · /,
  "pptx/plot-data": /Bar 5/,
  "xlsx/agent-proposal": /Hourly pay .*→.*\nYearly profit .*→.*\nChange /,
  "xlsx/edit-receipt": /Retry: restored/,
  "xlsx/monthly-profit": /Lowest monthly profit: /,
};

const browser = await chromium.launch({ channel: "chrome", headless: true });
const outputs: Record<string, string> = {};
try {
  for (const [id, check] of Object.entries(checks)) {
    const [site] = id.split("/");
    const page = await browser.newPage({ reducedMotion: "reduce" });
    await page.goto(`http://${site}.localhost:${process.env.PORT ?? 4310}/?still`);
    const card = page.locator(`[data-snippet="${id}"]`);
    await card.getByRole("button", { name: "Run it" }).click();
    const output = await card.locator("[data-live-output]").innerText({ timeout: 60000 });
    if (!check.test(output)) throw new Error(`${id}: ${output}`);
    outputs[id] = output;
    await page.close();
  }
  writeFileSync(new URL("./recorded.json", import.meta.url), JSON.stringify(outputs, null, 2) + "\n");
} finally {
  await browser.close();
}
