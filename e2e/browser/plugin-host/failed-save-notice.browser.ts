import { expect, test, type Page } from 'playwright/test';
import { prepareFailingSaves, REFUSED, savesFail } from './failing-saves';

const editors = {
  docx: { url: '/?peerless=1', surface: 'canvas[data-page-index="0"]', noun: 'document' },
  xlsx: { url: '/xlsx-worker-editor.html?asyncApi=1', surface: '[data-testid="xlsx-scroll"]', ended: 'xlsx-error', noun: 'workbook' },
  pptx: { url: '/pptx-worker-editor.html?asyncApi=1', surface: '[data-testid="pptx-slide-canvas"]', ended: 'pptx-error', noun: 'presentation' },
  'xlsx in the page': { url: '/xlsx.html', surface: '[data-testid="xlsx-scroll"]', noun: 'workbook' },
  'pptx in the page': { url: '/pptx.html', surface: '[data-testid="pptx-slide-canvas"]', noun: 'presentation' },
} as const;

async function open(page: Page, format: keyof typeof editors) {
  const { url, surface, noun } = editors[format];
  await prepareFailingSaves(page);
  await page.goto(url);
  await expect(page.locator(surface).first()).toBeVisible({ timeout: 120_000 });
  await page.waitForTimeout(1_000);
  const box = (await page.locator(surface).first().boundingBox())!;
  await page.mouse.click(box.x + 200, box.y + 200);
  return page.getByText(`The ${noun} could not be saved. Your changes are still here.`);
}

for (const format of ['docx', 'xlsx', 'pptx', 'xlsx in the page', 'pptx in the page'] as const) {
  test(`${format}: a save the engine refuses says so on the page, without the technical text`, async ({ page }) => {
    const notice = await open(page, format);
    await page.keyboard.type('1');
    if (format.startsWith('xlsx')) await page.keyboard.press('Enter');
    await expect(notice).toHaveCount(0);
    await savesFail(page, 'refused');
    await page.keyboard.press('ControlOrMeta+s');
    await expect(notice).toBeVisible();
    await expect(page.getByText(REFUSED)).toHaveCount(0);
    await savesFail(page, null);
    await page.keyboard.press('ControlOrMeta+s');
    await expect(notice).toHaveCount(0, { timeout: 4_000 });
  });
}

for (const format of ['xlsx', 'pptx'] as const) {
  test(`${format}: a save in which the engine traps does not say the changes are still here`, async ({ page }) => {
    const notice = await open(page, format);
    await savesFail(page, 'trap');
    const seen = notice.waitFor({ state: 'visible', timeout: 5_000 }).then(() => true, () => false);
    await page.keyboard.press('ControlOrMeta+s');
    await expect(page.getByTestId(editors[format].ended)).toBeVisible();
    await page.keyboard.press('ControlOrMeta+s');
    expect(await seen).toBe(false);
  });
}

test('docx: a save in which the engine traps says the changes are still here once the document is back', async ({ page }) => {
  const notice = await open(page, 'docx');
  const paragraphs = () => page.evaluate(async () => {
    const { editor } = (window as unknown as {
      __probe: { editor: { readParagraphs(request: { view: 'accepted' }): Promise<{ paragraphs: { text: string }[] }> } };
    }).__probe;
    return (await editor.readParagraphs({ view: 'accepted' })).paragraphs.map(({ text }) => text).join('\n');
  });
  await page.keyboard.type('kept');
  await expect.poll(paragraphs).toContain('kept');
  await savesFail(page, 'trap');
  await page.keyboard.press('ControlOrMeta+s');
  await expect(notice).toBeVisible();
  expect(await paragraphs()).toContain('kept');
});
