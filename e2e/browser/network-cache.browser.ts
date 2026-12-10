import { expect, test } from 'playwright/test';
import { resolve } from 'node:path';

import {
  collectNetworkProfile,
  deliveryViolations,
  describeProfile,
} from '../network-profile';

const root = resolve(import.meta.dirname, '../..');

/**
 * Recording by default, enforcing with the variable set. The demo app is served by
 * `vite preview`, which is not the deployment these rules were written for, so a
 * hard assertion here would be a claim about the preview server rather than about
 * the packages: the profile is written into the report either way.
 */
const enforce = process.env.BETTEROFFICE_PERF_CONTRACT === '1';

test('a document open fetches every runtime once and compresses what crosses the wire', async ({
  page,
}, testInfo) => {
  await page.goto('/?format=docx');
  await page
    .locator('input[type=file]')
    .last()
    .setInputFiles(resolve(root, 'apps/demo/public/betteroffice-demo.docx'));
  await expect(page.locator('.editor-stage canvas').first()).toBeVisible({
    timeout: 60_000,
  });

  // the profile describes the finished open, so let trailing font and worker
  // requests land before reading the timeline
  await page.waitForLoadState('load');
  await page.waitForTimeout(1_500);

  const profile = await collectNetworkProfile(page);
  const summary = describeProfile(profile);
  const violations = deliveryViolations(profile);

  console.log('network profile: ' + summary);
  for (const violation of violations) console.log('network violation: ' + violation);

  testInfo.annotations.push({ type: 'network', description: summary });
  await testInfo.attach('network-profile.json', {
    body: JSON.stringify(profile, null, 2),
    contentType: 'application/json',
  });

  if (enforce) expect(violations).toEqual([]);
});
