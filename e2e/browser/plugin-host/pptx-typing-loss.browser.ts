import { test, expect, type Page } from 'playwright/test';
import { pinnedEvaluate } from '../pinned-evaluate';
import type {} from './pptx-peerless-editor-probe';

type HostHandle = {
  setShapeFill(slideId: string, shapeId: string, color: string): Promise<unknown>;
  setSlideNotes(slideId: string, notes: string): Promise<unknown>;
};
type HostCalls = { stop: boolean; refused: number; merges: number };

test.use({ launchOptions: { executablePath: process.env.CHROME || undefined } });

async function open(page: Page, query = '') {
  await page.goto(`/pptx-worker-editor.html?asyncApi=1${query}`);
  await expect.poll(() => page.evaluate(() => '__pptxPeerlessEditor' in window), { timeout: 30_000 }).toBe(true);
  await pinnedEvaluate(page, () => window.__pptxPeerlessEditor.ready);
  await expect.poll(() => page.evaluate(() => window.__pptxPeerlessEditor.paintedTexts())).toContain('initial');
  await pinnedEvaluate(page, () => window.__pptxPeerlessEditor.select(0, 0));
  await page.locator('[data-peerless-editor="0"]').getByRole('textbox', { name: 'Slide text' }).focus();
}

const text = async (page: Page) => (await pinnedEvaluate(page, () => window.__pptxPeerlessEditor.content())).stories[0]!.text;

for (const [color, remote] of [['not a color', false], ['FF0000', false], ['FF0000', true]] as const) {
  test(`keeps every key typed while the host sets a shape fill to ${color}${remote ? ' and a peer edits' : ''}`, async ({ page }) => {
    await open(page, remote ? '&collaboration' : '');
    await pinnedEvaluate(page, async (color) => {
      const probe = window.__pptxPeerlessEditor;
      const handle = await probe.editor().handleAsync() as unknown as HostHandle;
      const { slideId, shapeId } = (await probe.content()).stories[0]!;
      const state: HostCalls = { stop: false, refused: 0, merges: 0 };
      Object.assign(window, { hostCalls: state });
      void (async () => {
        while (!state.stop) {
          await handle.setShapeFill(slideId, shapeId, color).catch((error: unknown) => {
            if ((error as { code?: string })?.code === 'invalid-arguments') state.refused += 1;
          });
          await new Promise((resolve) => setTimeout(resolve, 100));
        }
      })();
    }, color);
    if (remote) await pinnedEvaluate(page, async () => {
      const probe = window.__pptxPeerlessEditor;
      const peer = await probe.editor(1).handleAsync() as unknown as HostHandle;
      const { slideId } = (await probe.content(1)).stories[1]!;
      const { hostCalls } = window as unknown as { hostCalls: HostCalls };
      void (async () => {
        while (!hostCalls.stop) {
          try {
            await peer.setSlideNotes(slideId, `note ${hostCalls.merges}`);
            await probe.queueRemoteMerge();
            await probe.settleRemoteMerge();
            hostCalls.merges += 1;
          } catch {}
          await new Promise((resolve) => setTimeout(resolve, 5));
        }
      })();
    });
    const typed = 'the quick brown fox jumps over the lazy dog '.repeat(5);
    await page.keyboard.type(typed, { delay: 30 });
    const { refused, merges } = await page.evaluate(() => {
      const { hostCalls } = window as unknown as { hostCalls: HostCalls };
      hostCalls.stop = true;
      return { refused: hostCalls.refused, merges: hostCalls.merges };
    });
    await pinnedEvaluate(page, () => window.__pptxPeerlessEditor.flush());
    if (color === 'not a color') expect(refused).toBeGreaterThan(0);
    if (remote) expect(merges).toBeGreaterThan(0);
    expect(await text(page)).toBe(`${typed}initial`);
  });
}
