import JSZip from 'jszip';
import { expect, test, type Page } from 'playwright/test';

declare global {
  interface Window {
    __hiddenShared: {
      people: { replicas: number; saves: number[][]; errors: string[] }[];
      ready: Promise<void>;
      hide(): void;
      show(): void;
      leave(): void;
      cut(index: number): void;
      mend(index: number): void;
      sees(index: number): string;
    };
  }
}

const formats = ['docx', 'xlsx', 'pptx'] as const;
type Format = typeof formats[number];
/** Longer than an unseen person is kept, which is 45 seconds in every format. */
const LONG_MS = 52_000;

function person(page: Page, format: Format, index: number) {
  const slot = page.locator(`[data-person="${index}"]`);
  const surface = slot.locator({ docx: 'canvas[data-page-index="0"]', xlsx: '[data-testid="xlsx-scroll"]', pptx: '[data-testid="pptx-slide-canvas"]' }[format]);
  let row = index ? 11 : 1;
  async function focus() {
    await expect(surface).toBeVisible();
    const box = (await surface.boundingBox())!;
    if (format === 'xlsx') { await page.mouse.click(box.x + 60, box.y + 10); return; }
    const [x, y] = format === 'docx' ? [Math.min(200, box.width / 2), 105] : [box.width * 0.13, box.height * 0.23];
    await page.mouse.click(box.x + x, box.y + y);
    await expect(slot.locator(format === 'docx' ? '.paged-editor__input' : '[aria-label="Slide text"]')).toBeFocused();
  }
  return {
    async type(word: string) {
      await focus();
      if (format === 'xlsx') {
        for (let step = 0; step < row; step++) await page.keyboard.press('ArrowDown');
        row++;
      } else {
        if (format === 'docx') await page.keyboard.press('ControlOrMeta+Home');
        await page.keyboard.press(index ? 'End' : 'Home');
      }
      await page.keyboard.type(word);
      if (format === 'xlsx') await page.keyboard.press('Enter');
    },
    async undo() { await focus(); await page.keyboard.press('ControlOrMeta+z'); },
    text: () => slot.evaluate((element, selector) => [...element.querySelectorAll(selector)].map((host) => host.textContent).join('|'),
      { docx: '.canvas-page-mirror', xlsx: '[role="gridcell"]', pptx: '[data-testid="pptx-slide-mirror"]' }[format]),
    async saved() {
      const before = await page.evaluate((i) => window.__hiddenShared.people[i]!.saves.length, index);
      await focus();
      await page.keyboard.press('ControlOrMeta+s');
      await expect.poll(() => page.evaluate((i) => window.__hiddenShared.people[i]!.saves.length, index), { timeout: 15_000 }).toBeGreaterThan(before);
      const { files } = await JSZip.loadAsync(new Uint8Array(await page.evaluate((i) => window.__hiddenShared.people[i]!.saves.at(-1)!, index)));
      return (await Promise.all(Object.values(files).filter(({ name }) => name.endsWith('.xml')).map((part) => part.async('string')))).join('');
    },
    replicas: () => page.evaluate((i) => window.__hiddenShared.people[i]!.replicas, index),
    sees: () => page.evaluate((i) => window.__hiddenShared.sees(i), index),
  };
}

async function room(page: Page, format: Format, hidden: number) {
  await page.goto(`/hidden-shared.html?editor=${format}&hidden=${hidden}`);
  await page.waitForFunction(() => '__hiddenShared' in window);
  await page.evaluate(() => window.__hiddenShared.ready);
  const people = [person(page, format, 0), person(page, format, 1)] as const;
  return { away: people[hidden]!, here: people[1 - hidden]! };
}
type Person = ReturnType<typeof person>;

const hide = async (page: Page) => { await page.evaluate(() => window.__hiddenShared.hide()); await expect(page.getByText('Loading panel', { exact: true })).toBeVisible(); };
const show = async (page: Page) => { await page.evaluate(() => window.__hiddenShared.show()); await expect(page.getByText('Panel', { exact: true })).toBeVisible(); };

async function bothRead(both: readonly Person[], words: string[], gone: string[] = []) {
  for (const one of both) {
    for (const word of words) await expect.poll(one.text, { timeout: 15_000 }).toContain(word);
    for (const word of gone) await expect.poll(one.text, { timeout: 15_000 }).not.toContain(word);
  }
}

async function nobodyComplains(page: Page) {
  expect(await page.evaluate(() => window.__hiddenShared.people.flatMap(({ errors }) => errors))).toEqual([]);
}

test.describe('two people, one hidden by Suspense', () => {
  test.setTimeout(180_000);
  for (const format of formats) {
    for (const [who, hidden] of [['who opened the document first', 0], ['who joined', 1]] as const) {
      for (const hides of [false, true]) {
        test(`${format}: ${hides ? 'the one hidden' : 'the one never hidden'} ${who} and the other read and save the same`, async ({ page }) => {
          const { away, here } = await room(page, format, hidden);
          await away.type('quartz');
          await bothRead([away, here], ['quartz']);
          if (hides) await hide(page);
          await here.type('marble');
          await expect.poll(here.text).toContain('marble');
          if (hides) await show(page);
          await bothRead([away, here], ['quartz', 'marble']);
          await away.type('basalt');
          await bothRead([away, here], ['quartz', 'marble', 'basalt']);
          await here.type('copper');
          await bothRead([away, here], ['quartz', 'marble', 'basalt', 'copper']);
          for (const one of [away, here]) {
            const file = await one.saved();
            for (const word of ['quartz', 'marble', 'basalt', 'copper']) expect(file).toContain(word);
          }
          expect(await away.replicas()).toBe(1);
          await nobodyComplains(page);
        });
      }
    }

    test(`${format}: the connection of the hidden one breaks and comes back`, async ({ page }) => {
      const { away, here } = await room(page, format, 0);
      await away.type('quartz');
      await bothRead([away, here], ['quartz']);
      await hide(page);
      await page.evaluate(() => window.__hiddenShared.cut(0));
      await here.type('marble');
      await page.waitForTimeout(1_500);
      await page.evaluate(() => window.__hiddenShared.mend(0));
      await page.waitForTimeout(1_000);
      await show(page);
      await away.type('basalt');
      await here.type('copper');
      await bothRead([away, here], ['quartz', 'marble', 'basalt', 'copper']);
      expect(await away.saved()).toContain('marble');
    });

    test(`${format}: the hidden one stays away longer than an unseen person is kept`, async ({ page }) => {
      const { away, here } = await room(page, format, 0);
      await away.type('quartz');
      await bothRead([away, here], ['quartz']);
      await here.type('early');
      await expect.poll(here.sees).toBe('1/1');
      await hide(page);
      const seen: string[] = [];
      for (let waited = 0; waited < LONG_MS; waited += LONG_MS / 4) { await page.waitForTimeout(LONG_MS / 4); seen.push(await here.sees()); }
      await here.type('marble');
      await show(page);
      await bothRead([away, here], ['quartz', 'early', 'marble']);
      await expect.poll(here.sees).toBe('1/1');
      console.log(`PRESENCE ${format}: the other sees the hidden one as ${seen.join(' ')} (people/cursors), then ${await here.sees()}`);
      expect(new Set(seen)).toEqual(new Set(['1/1']));
      await away.type('basalt');
      await bothRead([away, here], ['basalt']);
      await nobodyComplains(page);
    });

    for (const hides of [false, true]) {
      test(`${format}: undo takes back only what the one ${hides ? 'hidden before' : 'never hidden'} typed`, async ({ page }) => {
        const { away, here } = await room(page, format, 0);
        await away.type('quartz');
        await bothRead([away, here], ['quartz']);
        if (hides) await hide(page);
        await here.type('marble');
        await expect.poll(here.text).toContain('marble');
        if (hides) await show(page);
        await bothRead([away, here], ['quartz', 'marble']);
        await away.undo();
        await bothRead([away, here], ['marble'], ['quartz']);
        await nobodyComplains(page);
      });
    }

    test(`${format}: the hidden one goes for good while the other types`, async ({ page }) => {
      const { away, here } = await room(page, format, 0);
      await away.type('quartz');
      await bothRead([away, here], ['quartz']);
      await hide(page);
      await here.type('marble');
      await page.evaluate(() => window.__hiddenShared.leave());
      await here.type('copper');
      await bothRead([here], ['quartz', 'marble', 'copper']);
      await expect.poll(here.sees, { timeout: 60_000 }).toBe('0/0');
      expect(await here.saved()).toContain('copper');
      await nobodyComplains(page);
    });
  }
});
