import { expect, test } from 'playwright/test';

test('menus take the mouse and Ctrl+S saves inside a shadow root', async ({ page }) => {
  await page.goto('/?peerless=1&shadow=1');
  const canvas = page.locator('canvas[data-page-index="0"]');
  await expect(canvas).toBeVisible({ timeout: 120_000 });
  expect(await page.evaluate(() => document.querySelector('canvas'))).toBeNull();
  await page.waitForTimeout(1_000);
  const box = (await canvas.boundingBox())!;
  await page.mouse.dblclick(box.x + 200, box.y + 200);
  await page.keyboard.press('ControlOrMeta+a');

  const size = page.locator('[aria-haspopup][aria-label^="Select font size: "]');
  await size.click();
  await page.getByRole('option', { name: '48', exact: true }).click();
  const { default: JSZip } = await import('jszip');
  await expect.poll(async () => {
    const bytes = await page.evaluate(async () => {
      const { editor } = (window as unknown as { __probe: { editor: { save(): Promise<ArrayBuffer> } } }).__probe;
      return Array.from(new Uint8Array(await editor.save()));
    });
    return (await JSZip.loadAsync(new Uint8Array(bytes))).file('word/document.xml')!.async('string');
  }).toContain('<w:sz w:val="96"/>');

  await size.click();
  await expect(page.getByRole('option', { name: '48', exact: true })).toBeVisible();
  const toolbar = (await page.getByRole('toolbar').first().boundingBox())!;
  await page.mouse.click(toolbar.x + toolbar.width - 4, toolbar.y + 3);
  await expect(page.getByRole('option', { name: '48', exact: true })).toHaveCount(0);

  await page.mouse.click(box.x + 200, box.y + 200);
  const download = page.waitForEvent('download');
  await page.keyboard.press('ControlOrMeta+s');
  expect((await download).suggestedFilename()).toMatch(/\.docx$/);
});

for (const [name, query, kind] of [
  ['a web component in the toolbar', '', 'component'],
  ['a web component in the toolbar, inside a shadow root', '&shadow=1', 'component'],
  ['a slot in the toolbar, inside a shadow root', '&shadow=1', 'slot'],
] as const) {
  test(`a field of the host in ${name} keeps its own undo`, async ({ page }) => {
    await page.goto(`/?peerless=1${query}`);
    const canvas = page.locator('canvas[data-page-index="0"]');
    await expect(canvas).toBeVisible({ timeout: 120_000 });
    await page.waitForTimeout(1_000);
    const text = () => page.evaluate(async () => {
      const { editor } = (window as unknown as {
        __probe: { editor: { readParagraphs(request: { view: 'accepted' }): Promise<{ paragraphs: { text: string }[] }> } };
      }).__probe;
      return (await editor.readParagraphs({ view: 'accepted' })).paragraphs.map(({ text }) => text).join('\n');
    });
    const box = (await canvas.boundingBox())!;
    await page.mouse.click(box.x + 200, box.y + 200);
    await page.keyboard.type('kept');
    await expect.poll(text).toContain('kept');
    await page.getByRole('toolbar').first().evaluate((toolbar, kind) => {
      const field = document.createElement('input');
      field.setAttribute('aria-label', 'Host field');
      if (kind === 'component') {
        toolbar.appendChild(document.createElement('div')).attachShadow({ mode: 'open' }).append(field);
      } else {
        toolbar.appendChild(document.createElement('slot'));
        document.getElementById('root')!.append(field);
      }
    }, kind);
    const field = page.getByLabel('Host field');
    await field.focus();
    await page.keyboard.type('mine');
    await expect(field).toHaveValue('mine');
    await page.keyboard.press('ControlOrMeta+z');
    await expect(field).toHaveValue('');
    await page.waitForTimeout(500);
    expect(await text()).toContain('kept');
  });
}
